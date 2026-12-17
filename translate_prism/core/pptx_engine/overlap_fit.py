"""英語書き戻し後のテキストボックス再フィットと重なり解消モジュール.

翻訳テキストを元(日本語)と同じフォントサイズで書き戻した後に適用する後処理。

ルール:
1. 各テキストボックスを英語テキストの長さに合わせた最小サイズに再計算する
   (フォントサイズは元のまま)
2. テキストボックス同士の重なりを検出する
   (元の日本語レイアウトで既に重なっていたペアは意図的な配置とみなし対象外)
3. 重なっている2つのテキストボックスのフォントサイズを元のサイズから
   1ptずつ下げ、重なりが解消されたかをテストする
4. 元のサイズから最大5ptまで下げる。5pt下げても重なりが解消しない場合は
   それ以上下げず、未解消として記録する
5. wrap="none"(折り返しなし)のボックスで推定幅がスライド幅を超える場合は、
   1行のままスライド幅に収まるまでフォントを縮小する(1行レイアウト維持を優先。
   縮小が5ptを超える場合は警告ログで通知 → 訳文短縮を推奨)。
   最小フォント(4pt)まで下げても収まらない極端な場合のみ、wrap="square" に
   変更してスライド幅で折り返す(縦方向のはみ出しは現状未検出・既知の制約)
6. 元々スライド中央(許容差: スライド幅1%・最大0.1インチ)に配置されていた
   ボックスは、再フィット後の新しい幅でもスライド中央に配置する(タイトル等)
7. 前処理で同一ボックスから分割されたボックス群(シェイプ名 "〜 (split k/n)")は、
   縮小量をグループ内の最大値に統一してフォントサイズの不揃いを防ぐ
   (同一pt数の縮小のため、元のサイズ差は維持される)

依存は python-pptx と標準ライブラリのみ(自己完結)。
"""

from __future__ import annotations

import logging
import math
import re
import unicodedata
from dataclasses import dataclass, field
from typing import Any

from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

logger = logging.getLogger(__name__)

EMU_PER_PT = 12700

# --- 調整パラメータ ---
MAX_REDUCTION_PT = 5.0    # 元サイズからの最大縮小量(pt)
STEP_PT = 1.0             # 縮小の刻み幅(pt)
MIN_FONT_PT = 4.0         # 絶対下限フォントサイズ(pt)
WIDTH_SAFETY = 1.06       # 幅推定の安全係数
LINE_HEIGHT_FACTOR = 1.25  # 行高さ = フォントサイズ × 係数
DEFAULT_FONT_SIZE_PT = 18.0

DEFAULT_LINS = 91440      # PowerPoint既定の左右インセット
DEFAULT_TINS = 45720      # 既定の上下インセット

# スライド中央配置とみなす許容差: スライド幅1%・最大0.1インチ(91440 EMU)
CENTER_TOL_RATIO = 0.01
CENTER_TOL_MAX_EMU = 91440

# 前処理(preprocess.py)が分割ボックスに付ける名前のパターン
_SPLIT_NAME_RE = re.compile(r"^(?P<base>.*) \(split (?P<idx>\d+)/(?P<total>\d+)\)$")

_A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_P_NS = "{http://schemas.openxmlformats.org/presentationml/2006/main}"

_NARROW = set("iljt!|.,:;'\"`()[]{} ")
_WIDE = set("mwMW@%&")


@dataclass
class OverlapReport:
    """重なり解消の結果1件."""

    slide: int
    shape_a: str
    shape_b: str
    resolved: bool
    reduction_a_pt: float
    reduction_b_pt: float


@dataclass
class OverlapFitResult:
    """重なり解消処理の全体結果."""

    refitted_count: int = 0
    reduced_count: int = 0
    reports: list[OverlapReport] = field(default_factory=list)

    @property
    def unresolved(self) -> list[OverlapReport]:
        return [r for r in self.reports if not r.resolved]


# ---------------------------------------------------------------------------
# フォントサイズ・文字幅の推定(自己完結)
# ---------------------------------------------------------------------------

_DEFAULT_SIZE_CACHE: dict[int, dict[int, float]] = {}


def _presentation_default_sizes(paragraph: Any) -> dict[int, float]:
    """presentation.xml の defaultTextStyle からレベル別既定サイズ(pt)を取得."""
    try:
        part = paragraph.part.package.main_document_part
    except Exception:
        return {}
    # part オブジェクト自体にキャッシュする(id() をキーにするとアドレス再利用で
    # 別デッキの値を拾う恐れがある)
    cached = getattr(part, "_tp_default_sizes", None)
    if cached is not None:
        return cached
    sizes: dict[int, float] = {}
    try:
        dts = part._element.find(f"{_P_NS}defaultTextStyle")
        if dts is not None:
            for lvl in range(1, 10):
                lvlpPr = dts.find(f"{_A_NS}lvl{lvl}pPr")
                if lvlpPr is None:
                    continue
                defRPr = lvlpPr.find(f"{_A_NS}defRPr")
                if defRPr is not None and defRPr.get("sz"):
                    sizes[lvl - 1] = int(defRPr.get("sz")) / 100.0
    except Exception:
        logger.debug("defaultTextStyle parsing failed", exc_info=True)
    try:
        part._tp_default_sizes = sizes
    except Exception:
        pass
    return sizes


def _resolve_run_size_pt(run: Any, paragraph: Any, text_frame: Any) -> float:
    """runの実効フォントサイズ(pt)を継承を辿って解決する."""
    if run.font.size is not None:
        return run.font.size.pt
    if paragraph.font.size is not None:
        return paragraph.font.size.pt
    lst = text_frame._txBody.find(f"{_A_NS}lstStyle")
    if lst is not None:
        lvlpPr = lst.find(f"{_A_NS}lvl{paragraph.level + 1}pPr")
        if lvlpPr is not None:
            defRPr = lvlpPr.find(f"{_A_NS}defRPr")
            if defRPr is not None and defRPr.get("sz"):
                return int(defRPr.get("sz")) / 100.0
    default_sizes = _presentation_default_sizes(paragraph)
    if paragraph.level in default_sizes:
        return default_sizes[paragraph.level]
    return DEFAULT_FONT_SIZE_PT


def _char_width_factor(ch: str) -> float:
    """文字1つの幅係数(フォントサイズ比).

    係数は一般的な欧文プロポーショナルフォント(Arial等)の平均字幅に
   基づく経験則。WIDTH_SAFETY と合わせて実測に近づくよう調整している。
    """
    eaw = unicodedata.east_asian_width(ch)
    if eaw in ("F", "W", "A"):
        return 1.0
    if ch in _NARROW:
        return 0.35
    if ch in _WIDE:
        return 0.85
    if ch.isupper():
        return 0.68
    return 0.52


def _body_insets(text_frame: Any) -> tuple[int, int, int, int]:
    bodyPr = text_frame._txBody.find(f"{_A_NS}bodyPr")

    def g(attr: str, default: int) -> int:
        v = bodyPr.get(attr)
        return int(v) if v is not None else default

    return (g("lIns", DEFAULT_LINS), g("rIns", DEFAULT_LINS),
            g("tIns", DEFAULT_TINS), g("bIns", DEFAULT_TINS))


def _is_wrap_none(text_frame: Any) -> bool:
    bodyPr = text_frame._txBody.find(f"{_A_NS}bodyPr")
    return bodyPr is not None and bodyPr.get("wrap") == "none"


def _bake_autofit_scale(text_frame: Any) -> None:
    """normAutofit の fontScale / lnSpcReduction を実サイズへ焼き込む.

    これを行わずに autofit 要素を除去すると、縮小表示されていたテキスト
    (脚注・引用等)が名目サイズへ「巨大化」する。
    """
    bodyPr = text_frame._txBody.find(f"{_A_NS}bodyPr")
    if bodyPr is None:
        return
    el = bodyPr.find(f"{_A_NS}normAutofit")
    if el is None:
        return
    try:
        scale = int(el.get("fontScale", "100000")) / 100000.0
    except (TypeError, ValueError):
        scale = 1.0
    try:
        red = int(el.get("lnSpcReduction", "0")) / 100000.0
    except (TypeError, ValueError):
        red = 0.0
    if scale < 1.0:
        for para in text_frame.paragraphs:
            for run in para.runs:
                cur = run.font.size.pt if run.font.size else 18.0
                from pptx.util import Pt as _Pt
                run.font.size = _Pt(max(1.0, cur * scale))
    if red > 0.0:
        for para in text_frame.paragraphs:
            base = para.line_spacing if isinstance(para.line_spacing, float) else 1.0
            para.line_spacing = max(0.5, base * (1.0 - red))


def _force_wrap_square_no_autofit(text_frame: Any) -> None:
    """折り返しを有効化し、PowerPoint側の自動調整(autofit)を無効化する.

    wrap="none" のままだとボックス幅に関係なく1行で描画されるため、
    スライド幅で折り返すボックスには wrap="square" への変更が必須。
    autofit 要素が残っていると PowerPoint が開いた時にフォントや箱サイズを
    再調整して縮小ルールと食い違うため、noAutofit を明示する。
    """
    _bake_autofit_scale(text_frame)
    bodyPr = text_frame._txBody.find(f"{_A_NS}bodyPr")
    if bodyPr is None:
        return
    bodyPr.set("wrap", "square")
    for tag in ("normAutofit", "spAutoFit", "noAutofit"):
        el = bodyPr.find(f"{_A_NS}{tag}")
        if el is not None:
            bodyPr.remove(el)
    bodyPr.append(bodyPr.makeelement(f"{_A_NS}noAutofit", {}))


# ---------------------------------------------------------------------------
# ボックスモデル
# ---------------------------------------------------------------------------

@dataclass
class _RunInfo:
    run: Any
    base_size_pt: float    # 元(日本語)のフォントサイズ
    factor_sum: float      # 文字幅係数の合計(ボールド補正込み)


@dataclass
class _ParaInfo:
    runs: list[_RunInfo]
    max_size_pt: float


@dataclass
class _BoxInfo:
    """再フィット対象テキストボックスの計測情報."""

    shape: Any
    paras: list[_ParaInfo]
    alignment: Any          # 先頭段落のalignment
    wrap_none: bool
    insets: tuple[int, int, int, int]
    orig_left: int
    orig_top: int
    orig_width: int
    orig_height: int
    # 1行のままスライド幅に収めるための事前縮小量(pt)。
    # 重なり解消ループの reduction とは独立に常時適用される。
    width_fit_reduction_pt: float = 0.0
    # 分割グループ内でフォントサイズを揃えるための追加縮小量(pt)
    uniform_extra_reduction_pt: float = 0.0
    # 元々スライド中央に配置されていたか(再フィット後も中央に配置する)
    slide_centered: bool = False

    def base_reduction_pt(self) -> float:
        """重なり解消ループとは独立に常時適用される縮小量(pt)を返す.

        幅収め縮小(width_fit_reduction_pt)と分割グループ統一の追加縮小
        (uniform_extra_reduction_pt)の合計。最終的な縮小量は
        これに重なり解消ループの reduction を加えたものになる。
        """
        return self.width_fit_reduction_pt + self.uniform_extra_reduction_pt

    def layout_at(
        self, reduction_pt: float, slide_width: int
    ) -> tuple[tuple[int, int, int, int], bool]:
        """フォントを reduction_pt 下げた場合のレイアウトを推定する.

        Returns:
            ((l, t, r, b), forced_wrap): 推定矩形と、wrap="none" ボックスを
            スライド幅で強制折り返ししたかどうか
        """
        lIns, rIns, tIns, bIns = self.insets
        # wrap="none" でもスライド幅は超えられない。幅収め縮小(width_fit_reduction_pt)
        # 適用後もなお超える段落は、スライド幅で折り返す前提で計算する
        # (適用時に wrap="square" へ変更)
        wrap_limit = max(1, slide_width - lIns - rIns)
        total_red = reduction_pt + self.base_reduction_pt()
        forced_wrap = False
        max_text_w = 0.0
        total_h = 0.0
        for para in self.paras:
            text_w = sum(
                ri.factor_sum * max(ri.base_size_pt - total_red, MIN_FONT_PT)
                for ri in para.runs
            ) * WIDTH_SAFETY * EMU_PER_PT
            line_h = max(para.max_size_pt - total_red, MIN_FONT_PT) \
                * LINE_HEIGHT_FACTOR * EMU_PER_PT
            if self.wrap_none:
                if text_w > wrap_limit:
                    forced_wrap = True
                    n_lines = max(1, math.ceil(text_w / wrap_limit))
                    max_text_w = max(max_text_w, float(wrap_limit))
                    total_h += n_lines * line_h
                else:
                    max_text_w = max(max_text_w, text_w)
                    total_h += line_h
            else:
                content_w = max(1, self.orig_width - lIns - rIns)
                n_lines = max(1, math.ceil(text_w / content_w))
                max_text_w = max(max_text_w, min(text_w, content_w))
                total_h += n_lines * line_h

        if self.wrap_none:
            w = int(max_text_w) + lIns + rIns
        else:
            w = self.orig_width  # 折り返しボックスは幅固定・高さのみ変動
        h = int(total_h) + tIns + bIns

        # アンカー決定: 元々スライド中央のボックスはスライド中央を最優先、
        # それ以外は元ボックスの基準辺(整列に応じた辺)を維持
        if self.slide_centered:
            left = slide_width // 2 - w // 2
        elif self.alignment == PP_ALIGN.CENTER:
            left = self.orig_left + self.orig_width // 2 - w // 2
        elif self.alignment == PP_ALIGN.RIGHT:
            left = self.orig_left + self.orig_width - w
        else:
            left = self.orig_left
        left = max(0, min(left, max(0, slide_width - w)))
        return (left, self.orig_top, left + w, self.orig_top + h), forced_wrap

    def rect_at(self, reduction_pt: float, slide_width: int) -> tuple[int, int, int, int]:
        """フォントを reduction_pt 下げた場合の (l, t, r, b) を推定する."""
        return self.layout_at(reduction_pt, slide_width)[0]


def _measure_box(shape: Any) -> _BoxInfo | None:
    """テキストボックスを計測して_BoxInfoを作る."""
    tf = shape.text_frame
    paras: list[_ParaInfo] = []
    alignment = None
    for p in tf.paragraphs:
        runs: list[_RunInfo] = []
        max_size = 0.0
        for r in p.runs:
            if not r.text:
                continue
            size = _resolve_run_size_pt(r, p, tf)
            bold = 1.03 if r.font.bold else 1.0
            factor = sum(_char_width_factor(c) for c in r.text) * bold
            runs.append(_RunInfo(run=r, base_size_pt=size, factor_sum=factor))
            max_size = max(max_size, size)
        if runs:
            if alignment is None:
                alignment = p.alignment
            paras.append(_ParaInfo(runs=runs, max_size_pt=max_size))
    if not paras:
        return None
    return _BoxInfo(
        shape=shape,
        paras=paras,
        alignment=alignment,
        wrap_none=_is_wrap_none(tf),
        insets=_body_insets(tf),
        orig_left=shape.left,
        orig_top=shape.top,
        orig_width=shape.width,
        orig_height=shape.height,
    )


def _rects_intersect(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> bool:
    """2つの矩形が正の面積で交差するか."""
    return a[0] < b[2] and b[0] < a[2] and a[1] < b[3] and b[1] < a[3]


def _compute_width_fit_reduction(box: _BoxInfo, slide_width: int) -> float:
    """wrap="none" ボックスが1行でスライド幅に収まるのに必要な縮小量(pt)を返す.

    英訳が日本語より長く1行ボックスがスライド幅を超える場合、折り返すと
    下のボックスと文字が衝突しやすいため、1行レイアウト維持を優先して
    フォント縮小で幅内に収める。最小フォント(MIN_FONT_PT)まで下げても
    収まらない場合はその時点の縮小量を返し、layout_at 側の折り返しに委ねる。
    """
    if not box.wrap_none:
        return 0.0
    lIns, rIns, _, _ = box.insets
    wrap_limit = max(1, slide_width - lIns - rIns)
    max_base = max(
        (ri.base_size_pt for para in box.paras for ri in para.runs),
        default=0.0,
    )
    if max_base <= MIN_FONT_PT:
        return 0.0
    r = 0.0
    while True:
        widest = max(
            (
                sum(
                    ri.factor_sum * max(ri.base_size_pt - r, MIN_FONT_PT)
                    for ri in para.runs
                ) * WIDTH_SAFETY * EMU_PER_PT
                for para in box.paras
            ),
            default=0.0,
        )
        if widest <= wrap_limit or max_base - r <= MIN_FONT_PT:
            return r
        r += STEP_PT


# ---------------------------------------------------------------------------
# メイン処理
# ---------------------------------------------------------------------------

def fit_and_resolve_overlaps(
    prs: Any,
    translated_keys: set[tuple[int, int]],
    max_reduction_pt: float = MAX_REDUCTION_PT,
    step_pt: float = STEP_PT,
    src_prs: Any = None,
) -> OverlapFitResult:
    """英語書き戻し後のPresentationに再フィット+重なり解消を適用する.

    Args:
        prs: python-pptx の Presentation オブジェクト(書き戻し済み・保存前)
        translated_keys: 翻訳が書き込まれたシェイプの (slide_index, shape_id) 集合
        max_reduction_pt: 元サイズからの最大縮小量(pt)
        step_pt: 縮小の刻み幅(pt)

    Returns:
        OverlapFitResult: 処理結果(未解消ペアは reports の resolved=False)
    """
    result = OverlapFitResult()
    slide_width = prs.slide_width

    for slide_idx, slide in enumerate(prs.slides):
        # 対象: 翻訳済みのトップレベルテキストボックス(グループ・テーブル除外)
        boxes: dict[int, _BoxInfo] = {}
        for shape in slide.shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                continue
            if (slide_idx, shape.shape_id) not in translated_keys:
                continue
            if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
                continue
            info = _measure_box(shape)
            if info is not None:
                boxes[shape.shape_id] = info

        if not boxes:
            continue

        ids = sorted(boxes)

        # 元々スライド中央に配置されていたボックスを検出(タイトル等)
        center_tol = min(int(slide_width * CENTER_TOL_RATIO), CENTER_TOL_MAX_EMU)
        for i in ids:
            box = boxes[i]
            orig_center = box.orig_left + box.orig_width // 2
            if abs(orig_center - slide_width // 2) <= center_tol:
                box.slide_centered = True

        # 前処理で同一ボックスから分割されたグループを名前から復元
        # (キーに分割総数も含め、同名シェイプの誤結合を防ぐ)
        split_groups: dict[tuple[str, str], list[int]] = {}
        for i in ids:
            m = _SPLIT_NAME_RE.match(boxes[i].shape.name or "")
            if m:
                key = (m.group("base"), m.group("total"))
                split_groups.setdefault(key, []).append(i)

        # 1行(wrap="none")ボックスがスライド幅を超える場合は先にフォントを縮小
        for i in ids:
            box = boxes[i]
            wred = _compute_width_fit_reduction(box, slide_width)
            if wred > 0:
                box.width_fit_reduction_pt = wred
                log = logger.warning if wred > max_reduction_pt else logger.info
                log(
                    "slide%d: '%s' は英訳がスライド幅を超えるため"
                    "フォントを%.0fpt縮小して幅内に収めます",
                    slide_idx + 1, box.shape.name, wred,
                )

        # 元(日本語)レイアウトで既に重なっていたペアは許容(意図的な配置)
        orig_rects = {
            i: (boxes[i].orig_left, boxes[i].orig_top,
                boxes[i].orig_left + boxes[i].orig_width,
                boxes[i].orig_top + boxes[i].orig_height)
            for i in ids
        }
        allowed_pairs = {
            frozenset((a, b))
            for ai, a in enumerate(ids) for b in ids[ai + 1:]
            if _rects_intersect(orig_rects[a], orig_rects[b])
        }

        # 1pt刻みで縮小しながら重なり解消をテスト
        reductions: dict[int, float] = {i: 0.0 for i in ids}
        overlaps: list[tuple[int, int]] = []
        while True:
            rects = {i: boxes[i].rect_at(reductions[i], slide_width) for i in ids}
            overlaps = [
                (a, b)
                for ai, a in enumerate(ids) for b in ids[ai + 1:]
                if frozenset((a, b)) not in allowed_pairs
                and _rects_intersect(rects[a], rects[b])
            ]
            if not overlaps:
                break
            progressed = False
            for a, b in overlaps:
                for x in (a, b):
                    if reductions[x] + step_pt <= max_reduction_pt:
                        reductions[x] += step_pt
                        progressed = True
            if not progressed:
                # 残る全重なりペアの両ボックスが縮小上限(max_reduction_pt)に
                # 達しており、これ以上進展しない → ルール4: 打ち切り
                break

        # 分割グループ内で縮小量を最大値に統一(フォントサイズの不揃いを防ぐ。
        # 同一pt数の縮小なので元のサイズ差は維持される)
        for (base, _total), members in split_groups.items():
            if len(members) < 2:
                continue
            totals = {
                i: reductions[i] + boxes[i].base_reduction_pt() for i in members
            }
            gmax = max(totals.values())
            if gmax <= 0:
                continue
            adjusted = [i for i in members if totals[i] < gmax]
            for i in adjusted:
                boxes[i].uniform_extra_reduction_pt += gmax - totals[i]
            if adjusted:
                logger.info(
                    "slide%d: 分割グループ '%s' のフォント縮小量を%.0fptに統一"
                    "(%d箱を追加縮小)",
                    slide_idx + 1, base, gmax, len(adjusted),
                )

        # 統一後の最終レイアウトで未解消ペアを取り直す(縮小のみなので増えない)
        if any(boxes[i].uniform_extra_reduction_pt > 0 for i in ids):
            rects = {i: boxes[i].rect_at(reductions[i], slide_width) for i in ids}
            overlaps = [
                (a, b)
                for ai, a in enumerate(ids) for b in ids[ai + 1:]
                if frozenset((a, b)) not in allowed_pairs
                and _rects_intersect(rects[a], rects[b])
            ]

        # 適用: フォントサイズ縮小 + ボックス再フィット
        for i in ids:
            box = boxes[i]
            r = reductions[i]
            total_red = r + box.base_reduction_pt()
            if total_red > 0:
                for para in box.paras:
                    for ri in para.runs:
                        ri.run.font.size = Pt(
                            max(ri.base_size_pt - total_red, MIN_FONT_PT)
                        )
                result.reduced_count += 1
            (left, top, right, bottom), forced_wrap = box.layout_at(r, slide_width)
            box.shape.left = left
            box.shape.top = top
            box.shape.width = right - left
            box.shape.height = bottom - top
            if forced_wrap:
                _force_wrap_square_no_autofit(box.shape.text_frame)
                logger.info(
                    "slide%d: '%s' は英訳がスライド幅を超えるため折り返しに変更",
                    slide_idx + 1, box.shape.name,
                )
            result.refitted_count += 1

        # 未解消ペアを記録(縮小量は幅収め・グループ統一を含む最終適用量)
        for a, b in overlaps:
            final_a = reductions[a] + boxes[a].base_reduction_pt()
            final_b = reductions[b] + boxes[b].base_reduction_pt()
            result.reports.append(OverlapReport(
                slide=slide_idx + 1,
                shape_a=boxes[a].shape.name,
                shape_b=boxes[b].shape.name,
                resolved=False,
                reduction_a_pt=final_a,
                reduction_b_pt=final_b,
            ))
            logger.warning(
                "slide%d: '%s' と '%s' は%.0fpt縮小後も重なりが解消しません",
                slide_idx + 1, boxes[a].shape.name, boxes[b].shape.name,
                max(final_a, final_b),
            )
        # 解消されたペア(縮小が発生したもの)を記録
        resolved_ids = {i for i in ids if reductions[i] > 0}
        if resolved_ids and not overlaps:
            logger.info(
                "slide%d: %d個のテキストボックスを最大%.0fpt縮小して重なりを解消",
                slide_idx + 1, len(resolved_ids),
                max(reductions[i] for i in resolved_ids),
            )

    # ── 第2段: 幾何正規化(枠引き締め・境界回収・比例縮小・最小貫通軸分離) ──
    # ペア縮小だけでは解消しない配置問題を、決定論的な幾何操作で仕上げる。
    from translate_prism.core.pptx_engine._geom_normalize import normalize_layout
    norm_stats = normalize_layout(prs, src_prs)

    logger.info(
        "再フィット=%d箱, フォント縮小=%d箱, 未解消ペア=%d件, 正規化=%s",
        result.refitted_count, result.reduced_count, len(result.unresolved),
        norm_stats,
    )
    return result


def overlap_fix_textboxes(prs: Any, translated_keys: set) -> OverlapFitResult:
    """パブリックAPI: 英語書き戻し後の再フィット+重なり解消."""
    return fit_and_resolve_overlaps(prs, translated_keys)
