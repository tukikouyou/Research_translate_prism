"""幾何正規化 — overlap_fit の第2段(決定論的、LLM 不使用).

overlap_fit(v1)の残存問題(枠の過拡張による新規重なり・スライド外はみ出し)
に対し、書き戻し済み Presentation へ以下を適用する:

  R0 枠の引き締め: 枠高をテキスト実寸+5%余白まで縮小(過拡張の解消。
     垂直アンカー ctr/b を保持)。折り返し無効の枠は幅も引き締め。
  R1 境界回収: スライド外にはみ出した枠を最小移動で盤面内へ戻す。
  R2 比例縮小: テキストが枠に収まらない場合、フォントを段階縮小
     (下限 = 元サイズの 60% または 8pt)。
  R3 最小貫通軸分離: 翻訳で新たに生じたテキスト枠同士の重なりを、
     貫通の浅い軸に沿って両枠を半分ずつ押し離す(相対順序を保持)。
  R4 折り返し有効化: wrap=none のまま衝突する枠は square に切替。

テキスト×図形の重なりは意味的制約(ラベルは図の近くにあるべき)を踏まえ、
貫通 0.15" 未満は放置(視認上無害)、それ以上は最大 15%/30% の緩やかな
縮小のみ行い、移動はしない。

判定・寸法推定は幾何近似であり、最終評価は人手(遮蔽基準)による。
"""

from __future__ import annotations

import logging
import math
import unicodedata
from typing import Any

from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu, Pt

logger = logging.getLogger(__name__)

# ── 定数(幾何近似) ─────────────────────────────────────────────────────────
EMU_PER_PT = 12700
DEFAULT_FONT_PT = 18.0
LATIN_CHAR_W = 0.56  # 修復側は保守側(端でのはみ出し防止;検出側は0.52)
LINE_H = 1.22
MARGIN_LR = 91440   # 0.1"
MARGIN_TB = 45720   # 0.05"
OVERLAP_MIN_FRAC = 0.02
FLOOR_RATIO = 0.6
MIN_PT = 8.0
SHRINK_STEP = 0.5
SEP_GAP = 18288          # 0.02"
SHALLOW_EMU = 137160     # 0.15"
DEEP_EMU = 457200        # 0.5"
TIGHTEN_HEADROOM = 1.05
PASSES = 3

_A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

VISUAL_TYPES = {
    MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.CHART, MSO_SHAPE_TYPE.TABLE,
    MSO_SHAPE_TYPE.GROUP, MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.FREEFORM,
}


# ── 幾何ヘルパ ──────────────────────────────────────────────────────────────

def _bbox(sh: Any):
    if None in (sh.left, sh.top, sh.width, sh.height):
        return None
    return (sh.left, sh.top, sh.left + sh.width, sh.top + sh.height)


def _inter(a, b) -> int:
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    return w * h if (w > 0 and h > 0) else 0


def _char_w(ch: str) -> float:
    return 1.0 if unicodedata.east_asian_width(ch) in ("F", "W", "A") else LATIN_CHAR_W


def _est_extent(tf: Any, avail_w: int) -> tuple[float, float]:
    """テキスト描画寸法の近似 → (最長行幅EMU, 総高EMU)。"""
    wrap = tf.word_wrap
    wrap = True if wrap is None else wrap
    max_w = total_h = 0.0
    for para in tf.paragraphs:
        runs = para.runs
        if not runs:
            total_h += DEFAULT_FONT_PT * EMU_PER_PT * LINE_H
            continue
        pw = 0.0
        lh = 0.0
        for run in runs:
            size = run.font.size.pt if run.font.size else DEFAULT_FONT_PT
            lh = max(lh, size)
            pw += sum(_char_w(c) for c in run.text) * size * EMU_PER_PT
        max_w = max(max_w, pw)
        lines = max(1, math.ceil(pw / avail_w)) if (wrap and avail_w > 0) else 1
        spacing = para.line_spacing if isinstance(para.line_spacing, float) else 1.0
        total_h += lines * lh * EMU_PER_PT * LINE_H * spacing
    return max_w, total_h


def _is_audio_icon(sh: Any) -> bool:
    try:
        return sh._element.find(f".//{_A_NS}audioFile") is not None
    except Exception:
        return False


def _visibly_filled(sh: Any) -> bool:
    try:
        from pptx.enum.dml import MSO_FILL
        if sh.fill.type is not None and sh.fill.type != MSO_FILL.BACKGROUND:
            return True
    except Exception:
        return True
    try:
        from pptx.enum.dml import MSO_FILL
        return sh.line.fill.type is not None and \
            sh.line.fill.type != MSO_FILL.BACKGROUND
    except Exception:
        return False


def _items(slide: Any) -> list:
    """修復対象の可視要素(空テキスト枠・不可視図形・音声アイコンは除外)。"""
    out = []
    for sh in slide.shapes:
        if _is_audio_icon(sh):
            continue
        has_text = getattr(sh, "has_text_frame", False) and \
            sh.text_frame.text.strip() != ""
        st = sh.shape_type
        if not has_text and st not in VISUAL_TYPES:
            continue
        if st == MSO_SHAPE_TYPE.PLACEHOLDER and not has_text:
            continue
        if not has_text and st in (MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.FREEFORM) \
                and not _visibly_filled(sh):
            continue
        out.append(sh)
    return out


# ── 個別操作 ────────────────────────────────────────────────────────────────

def _runs(sh):
    return [r for p in sh.text_frame.paragraphs for r in p.runs]


def _scale_font(sh, factor: float) -> None:
    for run in _runs(sh):
        cur = run.font.size.pt if run.font.size else DEFAULT_FONT_PT
        run.font.size = Pt(max(MIN_PT, cur * factor))


def _fits(sh) -> bool:
    if not (sh.has_text_frame and sh.text_frame.text.strip()):
        return True
    b = _bbox(sh)
    if b is None:
        return True
    avail = max(1, (b[2] - b[0]) - 2 * MARGIN_LR)
    ew, eh = _est_extent(sh.text_frame, avail)
    wrap = sh.text_frame.word_wrap
    wrap = True if wrap is None else wrap
    if not wrap:
        return ew <= (b[2] - b[0]) - 2 * MARGIN_LR
    return eh <= (b[3] - b[1]) - 2 * MARGIN_TB


def _tighten(sh, stats) -> None:
    if not (sh.has_text_frame and sh.text_frame.text.strip()):
        return
    b = _bbox(sh)
    if b is None:
        return
    box_w, box_h = b[2] - b[0], b[3] - b[1]
    avail = max(1, box_w - 2 * MARGIN_LR)
    ew, eh = _est_extent(sh.text_frame, avail)
    need_h = int(eh * TIGHTEN_HEADROOM + 2 * MARGIN_TB)
    if need_h < box_h:
        new_h = max(need_h, int(box_h * 0.3))
        try:
            from pptx.enum.text import MSO_ANCHOR
            anchor = sh.text_frame.vertical_anchor
        except Exception:
            anchor = None
        delta = box_h - new_h
        if anchor is not None:
            from pptx.enum.text import MSO_ANCHOR
            if anchor == MSO_ANCHOR.MIDDLE:
                sh.top = Emu(sh.top + delta // 2)
            elif anchor == MSO_ANCHOR.BOTTOM:
                sh.top = Emu(sh.top + delta)
        sh.height = Emu(new_h)
        stats["tightened"] += 1
    if sh.text_frame.word_wrap is False:
        need_w = int(ew + 2 * MARGIN_LR)
        if need_w < box_w:
            sh.width = Emu(need_w)
            stats["tightened"] += 1


def _reduce_spacing(sh, stats) -> bool:
    """フォント縮小の前に行間を段階圧縮(0.95→0.90→0.85)。収まれば True。"""
    for factor in (0.95, 0.90, 0.85):
        for para in sh.text_frame.paragraphs:
            cur = para.line_spacing if isinstance(para.line_spacing, float) else 1.0
            if cur > factor:
                para.line_spacing = factor
        if _fits(sh):
            stats["spacing_reduced"] += 1
            return True
    return False


def _shrink_to_fit(sh, stats, orig_sizes) -> None:
    if _reduce_spacing(sh, stats):
        _tighten(sh, stats)
        return
    guard = 40
    while not _fits(sh) and guard:
        guard -= 1
        runs = _runs(sh)
        if not runs:
            return
        sizes = [r.font.size.pt if r.font.size else DEFAULT_FONT_PT for r in runs]
        base = orig_sizes.setdefault(sh.shape_id, sizes)
        if all(s <= max(MIN_PT, s0 * FLOOR_RATIO) for s, s0 in zip(sizes, base)):
            stats["floor_hit"] += 1
            return
        _scale_font(sh, (max(sizes) - SHRINK_STEP) / max(sizes))
        stats["shrunk"] += 1
    _tighten(sh, stats)


def _clamp(sh, sw, sh_h, stats) -> None:
    b = _bbox(sh)
    if b is None:
        return
    dx = dy = 0
    if b[0] < 0:
        dx = -b[0]
    elif b[2] > sw:
        dx = sw - b[2]
    if b[1] < 0:
        dy = -b[1]
    elif b[3] > sh_h:
        dy = sh_h - b[3]
    if dx or dy:
        sh.left, sh.top = Emu(sh.left + dx), Emu(sh.top + dy)
        stats["clamped"] += 1
        if sh.width > sw:
            sh.left, sh.width = Emu(0), Emu(sw)
        if sh.height > sh_h:
            sh.top, sh.height = Emu(0), Emu(sh_h)


def _est_line_count(sh) -> int:
    """概算の折り返し行数(全段落合計)。"""
    b = _bbox(sh)
    if b is None:
        return 1
    avail = max(1, (b[2] - b[0]) - 2 * MARGIN_LR)
    import math as _m
    total = 0
    for para in sh.text_frame.paragraphs:
        pw = 0.0
        for run in para.runs:
            size = run.font.size.pt if run.font.size else DEFAULT_FONT_PT
            pw += sum(_char_w(c) for c in run.text) * size * EMU_PER_PT
        total += max(1, _m.ceil(pw / avail)) if pw else 1
    return total


def _nudge_away(txt, other, others, sw, sh_h, max_emu=457200) -> bool:
    """テキスト枠を other から最小距離で退避(≤0.5"、衝突・盤外は不可)。"""
    tb, ob = _bbox(txt), _bbox(other)
    if not (tb and ob):
        return False
    px = min(tb[2], ob[2]) - max(tb[0], ob[0])
    py = min(tb[3], ob[3]) - max(tb[1], ob[1])
    if px <= 0 or py <= 0:
        return False
    if px <= py:
        d = px + SEP_GAP
        dx = -d if tb[0] < ob[0] else d
        dy = 0
    else:
        d = py + SEP_GAP
        dy = -d if tb[1] < ob[1] else d
        dx = 0
    if abs(dx) + abs(dy) > max_emu:
        return False
    nb = (tb[0] + dx, tb[1] + dy, tb[2] + dx, tb[3] + dy)
    if nb[0] < 0 or nb[1] < 0 or nb[2] > sw or nb[3] > sh_h:
        return False
    for o in others:
        if o is txt or o is other:
            continue
        b2 = _bbox(o)
        if not b2:
            continue
        mn = min((nb[2]-nb[0])*(nb[3]-nb[1]), (b2[2]-b2[0])*(b2[3]-b2[1]))
        if mn > 0 and _inter(nb, b2) > OVERLAP_MIN_FRAC * mn:
            return False
    txt.left, txt.top = Emu(txt.left + dx), Emu(txt.top + dy)
    return True


def _separate_min_axis(a, b_sh, others, sw, sh_h, bound_ids=frozenset()) -> bool:
    a_bound = a.shape_id in bound_ids
    b_bound = b_sh.shape_id in bound_ids
    if a_bound and b_bound:
        return False  # 双方とも図に束縛:移動不可
    ba, bb = _bbox(a), _bbox(b_sh)
    if not (ba and bb):
        return False
    px = min(ba[2], bb[2]) - max(ba[0], bb[0])
    py = min(ba[3], bb[3]) - max(ba[1], bb[1])
    if px <= 0 or py <= 0:
        return False
    obstacles = [_bbox(o) for o in others if o is not a and o is not b_sh and _bbox(o)]

    def ok(sh_obj, nl, nt):
        nb = (nl, nt, nl + sh_obj.width, nt + sh_obj.height)
        if nb[0] < 0 or nb[1] < 0 or nb[2] > sw or nb[3] > sh_h:
            return None
        for ob in obstacles:
            mn = min((nb[2]-nb[0])*(nb[3]-nb[1]), (ob[2]-ob[0])*(ob[3]-ob[1]))
            if mn > 0 and _inter(nb, ob) > OVERLAP_MIN_FRAC * mn:
                return None
        return nb

    axis = "x" if px <= py else "y"
    need = (px if axis == "x" else py) + SEP_GAP
    if a_bound or b_bound:
        # 束縛側は固定し、自由側のみ全量移動
        free_is_a = not a_bound
        if axis == "x":
            d = -need if (ba[0] <= bb[0]) == free_is_a else need
            mv = a if free_is_a else b_sh
            n = ok(mv, mv.left + d, mv.top)
            other = _bbox(b_sh if free_is_a else a)
            if n and _inter(n, other) <= 0:
                mv.left = Emu(mv.left + d)
                return True
        else:
            d = -need if (ba[1] <= bb[1]) == free_is_a else need
            mv = a if free_is_a else b_sh
            n = ok(mv, mv.left, mv.top + d)
            other = _bbox(b_sh if free_is_a else a)
            if n and _inter(n, other) <= 0:
                mv.top = Emu(mv.top + d)
                return True
        return False
    if axis == "x":
        first = ba[0] <= bb[0]
        cand = [((-need // 2, 0), (need - need // 2, 0)),
                ((-need, 0), (0, 0)), ((0, 0), (need, 0))]
        if not first:
            cand = [((d2x * -1, 0), (d1x * -1, 0)) for (d1x, _), (d2x, _) in cand]
    else:
        first = ba[1] <= bb[1]
        cand = [((0, -need // 2), (0, need - need // 2)),
                ((0, -need), (0, 0)), ((0, 0), (0, need))]
        if not first:
            cand = [((0, d2y * -1), (0, d1y * -1)) for (_, d1y), (_, d2y) in cand]
    for (dax, day), (dbx, dby) in cand:
        na = ok(a, a.left + dax, a.top + day)
        nb2 = ok(b_sh, b_sh.left + dbx, b_sh.top + dby)
        if na and nb2 and _inter(na, nb2) <= 0:
            a.left, a.top = Emu(a.left + dax), Emu(a.top + day)
            b_sh.left, b_sh.top = Emu(b_sh.left + dbx), Emu(b_sh.top + dby)
            return True
    return False


# ── 本体 ────────────────────────────────────────────────────────────────────

def normalize_layout(prs: Any, src_prs: Any = None) -> dict:
    """書き戻し済み prs にレイアウト修復 v2 を適用(src_prs = 原文デッキ)。

    Returns: 操作統計 dict。
    """
    stats = {"tightened": 0, "clamped": 0, "shrunk": 0, "floor_hit": 0,
             "moved": 0, "pair_shrunk": 0, "txtpic_shrunk": 0, "wrap_on": 0,
             "spacing_reduced": 0, "aligned": 0,
             "pixel_blank_pass": 0, "pixel_occl_moved": 0,
             "label_nowrap_shrunk": 0}
    orig_sizes: dict = {}
    txtpic_used: dict = {}
    sw, sh_h = prs.slide_width, prs.slide_height
    n_src = len(src_prs.slides._sldIdLst) if src_prs is not None else 0

    for idx, slide in enumerate(prs.slides):
        # スライド単位で初期化し shape_id をキーにする。以前は id(shape) をキーに
        # デッキ全体で共有していたため、解放済みオブジェクトのアドレス再利用で
        # 別スライドの値を拾い、実行ごとに結果が変わることがあった。
        orig_sizes.clear()
        txtpic_used.clear()
        items = _items(slide)
        src_ov = set()
        src_offslide: set = set()
        bound_ids: set = set()
        src_lines: dict = {}
        align_groups: list = []
        if idx < n_src:
            src_items = _items(src_prs.slides[idx])
            sb = [(s.shape_id, _bbox(s)) for s in src_items]
            for i in range(len(sb)):
                for j in range(i + 1, len(sb)):
                    ki, bi = sb[i]
                    kj, bj = sb[j]
                    if bi and bj and _inter(bi, bj) > OVERLAP_MIN_FRAC * min(
                            (bi[2]-bi[0])*(bi[3]-bi[1]), (bj[2]-bj[0])*(bj[3]-bj[1])):
                        src_ov.add(frozenset((ki, kj)))
            # ラベル-図の束縛(原文で図と交差/隣接するテキスト)
            GAP = 91440  # 0.1"
            # 原文で盤外だった要素(意図的なはみ出しデザイン)は回収対象外
            for sid, b in sb:
                if b and (b[0] < 0 or b[1] < 0 or b[2] > sw or b[3] > sh_h):
                    src_offslide.add(sid)
            for s_sh in src_items:
                if not (s_sh.has_text_frame and s_sh.text_frame.text.strip()):
                    continue
                src_lines[s_sh.shape_id] = _est_line_count(s_sh)
                tb = _bbox(s_sh)
                if tb is None:
                    continue
                for p_sh in src_items:
                    if p_sh.shape_type != MSO_SHAPE_TYPE.PICTURE:
                        continue
                    pb = _bbox(p_sh)
                    if pb is None:
                        continue
                    expanded = (pb[0]-GAP, pb[1]-GAP, pb[2]+GAP, pb[3]+GAP)
                    if _inter(tb, expanded) > 0:
                        bound_ids.add(s_sh.shape_id)
                        break
        moved_ids: set = set()
        for _ in range(PASSES):
            changed = False
            for s in items:
                if s.has_text_frame and s.text_frame.text.strip():
                    if s.text_frame.word_wrap is False and not _fits(s):
                        s.text_frame.word_wrap = True
                        stats["wrap_on"] += 1
                        changed = True
                    # 図に束縛されたラベル: 原文の行数を超える折り返しは
                    # フォント縮小で回避(下限 60%)
                    if s.shape_id in bound_ids and s.shape_id in src_lines:
                        guard = 20
                        while (_est_line_count(s) > src_lines[s.shape_id]
                               and guard):
                            guard -= 1
                            runs = _runs(s)
                            if not runs:
                                break
                            sizes = [r.font.size.pt if r.font.size
                                     else DEFAULT_FONT_PT for r in runs]
                            base = orig_sizes.setdefault(s.shape_id, sizes)
                            if all(x <= max(MIN_PT, x0 * FLOOR_RATIO)
                                   for x, x0 in zip(sizes, base)):
                                break
                            _scale_font(s, 0.95)
                            stats["label_nowrap_shrunk"] += 1
                            changed = True
                    _tighten(s, stats)
                if (s.has_text_frame and s.text_frame.text.strip()
                        and s.shape_id not in src_offslide):
                    _clamp(s, sw, sh_h, stats)
                if not _fits(s):
                    _shrink_to_fit(s, stats, orig_sizes)
                    changed = True

            pairs = []
            for i in range(len(items)):
                for j in range(i + 1, len(items)):
                    a, b_sh = items[i], items[j]
                    ba, bb = _bbox(a), _bbox(b_sh)
                    if not (ba and bb):
                        continue
                    ia = _inter(ba, bb)
                    mn = min((ba[2]-ba[0])*(ba[3]-ba[1]), (bb[2]-bb[0])*(bb[3]-bb[1]))
                    if mn > 0 and ia > OVERLAP_MIN_FRAC * mn \
                            and frozenset((a.shape_id, b_sh.shape_id)) not in src_ov:
                        pairs.append((ia, a, b_sh))
            for _, a, b_sh in sorted(pairs, key=lambda x: -x[0]):
                ba, bb = _bbox(a), _bbox(b_sh)
                if not (ba and bb):
                    continue
                ia = _inter(ba, bb)
                mn = min((ba[2]-ba[0])*(ba[3]-ba[1]), (bb[2]-bb[0])*(bb[3]-bb[1]))
                if mn <= 0 or ia <= OVERLAP_MIN_FRAC * mn:
                    continue
                a_text = a.has_text_frame and a.text_frame.text.strip()
                b_text = b_sh.has_text_frame and b_sh.text_frame.text.strip()
                if a_text and b_text:
                    if _separate_min_axis(a, b_sh, items, sw, sh_h, bound_ids):
                        moved_ids.add(a.shape_id)
                        moved_ids.add(b_sh.shape_id)
                        stats["moved"] += 1
                    else:
                        for s in (a, b_sh):
                            _scale_font(s, 0.95)
                            _tighten(s, stats)
                        stats["pair_shrunk"] += 1
                    changed = True
                else:
                    # テキスト×図形: 画像は被覆領域のピクセルで実遮蔽を判定。
                    # 空白被覆=放置 / 内容遮蔽=退避移動→強め縮小 /
                    # 判定不能・非画像=貫通深さ方針。
                    txt = a if a_text else (b_sh if b_text else None)
                    if txt is None:
                        continue
                    other = b_sh if txt is a else a
                    px = min(ba[2], bb[2]) - max(ba[0], bb[0])
                    py = min(ba[3], bb[3]) - max(ba[1], bb[1])
                    depth = min(px, py)
                    verdict = None
                    if other.shape_type == MSO_SHAPE_TYPE.PICTURE:
                        from translate_prism.core.pptx_engine._pixel_check import (
                            picture_region_has_content)
                        inter_rect = (max(ba[0], bb[0]), max(ba[1], bb[1]),
                                      min(ba[2], bb[2]), min(ba[3], bb[3]))
                        verdict = picture_region_has_content(other, inter_rect)
                    if verdict is False:
                        stats["pixel_blank_pass"] += 1
                        continue
                    if verdict is True:
                        if _nudge_away(txt, other, items, sw, sh_h):
                            stats["pixel_occl_moved"] += 1
                            changed = True
                            continue
                        cap = 0.35
                    elif depth < SHALLOW_EMU:
                        continue  # 浅い接触は視認上無害(人手評価基準)
                    else:
                        cap = 0.30 if depth > DEEP_EMU else 0.15
                    used = txtpic_used.setdefault(txt.shape_id, 0.0)
                    if used < cap:
                        _scale_font(txt, 0.95)
                        _tighten(txt, stats)
                        txtpic_used[txt.shape_id] = used + 0.05
                        stats["txtpic_shrunk"] += 1
                        changed = True
            if not changed:
                break

    logger.info("幾何正規化 統計: %s", stats)
    return stats
