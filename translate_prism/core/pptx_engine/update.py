"""翻訳テキストをPPTXに書き戻すモジュール.

シェイプ単位で全段落を一括処理し、テキストフレームに収まるよう
フォントサイズを自動調整する。
"""

from __future__ import annotations

import logging
import math
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.shapes.base import BaseShape
from pptx.util import Pt

from translate_prism.core.pptx_engine.config import PptxTranslationConfig
from translate_prism.core.pptx_engine.models import UpdateResult

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# ユーティリティ
# ---------------------------------------------------------------------------

def _get_textframe_usable_area(
    shape: BaseShape,
) -> tuple[int, int] | None:
    """テキストフレームの使用可能領域（余白を除いた幅, 高さ）をEMU単位で取得."""
    try:
        tf = shape.text_frame
        box_w = shape.width
        box_h = shape.height

        DEFAULT_MARGIN_LR = 91440  # 0.1 inch
        DEFAULT_MARGIN_TB = 45720  # 0.05 inch

        margin_l = tf.margin_left if tf.margin_left is not None else DEFAULT_MARGIN_LR
        margin_r = tf.margin_right if tf.margin_right is not None else DEFAULT_MARGIN_LR
        margin_t = tf.margin_top if tf.margin_top is not None else DEFAULT_MARGIN_TB
        margin_b = tf.margin_bottom if tf.margin_bottom is not None else DEFAULT_MARGIN_TB

        usable_w = box_w - margin_l - margin_r
        usable_h = box_h - margin_t - margin_b

        if usable_w <= 0 or usable_h <= 0:
            return None
        return usable_w, usable_h
    except Exception:
        return None


_A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_P_NS = "{http://schemas.openxmlformats.org/presentationml/2006/main}"

# presentation.xml の defaultTextStyle キャッシュ(part id → {level: pt})
_DEFAULT_SIZE_CACHE: dict[int, dict[int, float]] = {}


def _presentation_default_sizes(paragraph: Any) -> dict[int, float]:
    """presentation.xml の defaultTextStyle からレベル別既定フォントサイズ(pt)を取得.

    サイズ未指定runはプレゼンテーション既定値を継承するため、一律のデフォルト値の
    代わりにこの値を使うことで縮小率の計算精度を高める。結果はキャッシュされる。
    """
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


def _get_paragraph_font_size_pt(paragraph: Any, default: float = 18.0) -> float:
    """段落の実効フォントサイズ(pt)を継承を辿って解決する.

    解決順: run明示サイズ → 段落pPr/defRPr → txBodyのlstStyle →
    presentationのdefaultTextStyle → default
    """
    # 1. run明示サイズ(最初に見つかったもの)
    for run in paragraph.runs:
        if run.font.size is not None:
            return run.font.size.pt

    # 2. 段落のpPr/defRPr
    pPr = paragraph._p.find(f"{_A_NS}pPr")
    if pPr is not None:
        defRPr = pPr.find(f"{_A_NS}defRPr")
        if defRPr is not None and defRPr.get("sz") is not None:
            return int(defRPr.get("sz")) / 100.0

    # 3. txBodyのlstStyle
    level = int(pPr.get("lvl", 0)) if pPr is not None else 0
    txBody = paragraph._p.getparent()
    if txBody is not None:
        lst = txBody.find(f"{_A_NS}lstStyle")
        if lst is not None:
            lvlpPr = lst.find(f"{_A_NS}lvl{level + 1}pPr")
            if lvlpPr is not None:
                defRPr = lvlpPr.find(f"{_A_NS}defRPr")
                if defRPr is not None and defRPr.get("sz"):
                    return int(defRPr.get("sz")) / 100.0

    # 4. presentationのdefaultTextStyle
    default_sizes = _presentation_default_sizes(paragraph)
    if level in default_sizes:
        return default_sizes[level]

    return default


def _get_paragraph_spacing_info(paragraph: Any) -> tuple[float | int | None, int]:
    """段落のline_spacingとspace_before+afterを取得.

    Returns:
        (line_spacing, total_para_spacing_emu)
    """
    line_spacing = paragraph.line_spacing
    sp_before = paragraph.space_before if paragraph.space_before is not None else 0
    sp_after = paragraph.space_after if paragraph.space_after is not None else 0
    return line_spacing, sp_before + sp_after


def _get_effective_line_height(
    font_size_emu: float,
    line_spacing: float | int | None,
    scale: float = 1.0,
    default_ratio: float = 1.5,
    font_factor: float = 1.2,
) -> float:
    """段落の実効行高さ(EMU)を計算する."""
    if line_spacing is None:
        return font_size_emu * default_ratio
    elif isinstance(line_spacing, float):
        return font_size_emu * line_spacing * font_factor
    else:
        # 固定値(EMU): フォント縮小時は比例して縮小する
        return float(line_spacing) * scale


def _estimate_total_height(
    paragraph_infos: list[tuple[str, float, float | int | None, int]],
    scale: float,
    usable_width_emu: int,
    config: PptxTranslationConfig,
) -> float:
    """全段落の合計高さ（EMU）を推定する.

    Args:
        paragraph_infos: [(テキスト, 元のフォントサイズpt, line_spacing, space_before+after EMU), ...]
        scale: フォントサイズの縮小率（1.0 = 元のサイズ）
        usable_width_emu: テキストフレームの使用可能幅（EMU）
        config: 設定.

    Returns:
        合計高さ（EMU）※安全マージン適用済み
    """
    total_height = 0.0

    for text, orig_size_pt, line_spacing, para_spacing in paragraph_infos:
        scaled_size_pt = max(orig_size_pt * scale, config.min_font_size_pt)
        font_size_emu = Pt(scaled_size_pt)
        char_width_emu = font_size_emu * config.avg_char_width_ratio
        line_height_emu = _get_effective_line_height(
            font_size_emu, line_spacing, scale,
            config.default_line_height_ratio, config.font_line_height_factor,
        )

        if not text.strip():
            total_height += line_height_emu + para_spacing
            continue

        chars_per_line = max(1, int(usable_width_emu / char_width_emu))
        lines_needed = max(1, -(-len(text) // chars_per_line))  # 切り上げ除算
        total_height += lines_needed * line_height_emu + para_spacing

    return total_height * config.safety_factor


def _find_optimal_scale(
    paragraph_infos: list[tuple[str, float, float | int | None, int]],
    usable_w: int,
    usable_h: int,
    config: PptxTranslationConfig,
) -> tuple[float, bool]:
    """全段落がテキストフレームに収まる最大のスケール率を求める.

    Returns:
        (スケール率, 収まったかどうか)
    """
    if _estimate_total_height(paragraph_infos, 1.0, usable_w, config) <= usable_h:
        return 1.0, True

    max_font = max((info[1] for info in paragraph_infos), default=config.default_font_size_pt)
    min_scale = config.min_font_size_pt / max_font if max_font > 0 else 0.1

    lo = min_scale
    hi = 1.0
    best = lo

    while hi - lo >= config.scale_step:
        mid = (lo + hi) / 2
        if _estimate_total_height(paragraph_infos, mid, usable_w, config) <= usable_h:
            best = mid
            lo = mid + config.scale_step
        else:
            hi = mid - config.scale_step

    fits = _estimate_total_height(paragraph_infos, best, usable_w, config) <= usable_h
    return best, fits


_LEGACY_FIRST_RUN = object()  # config.preserve_run_format=False のときの目印


def _update_paragraph_text(
    paragraph: Any,
    new_text: str,
    font_size_pt: float | None,
    aligner: Any = None,
) -> None:
    """段落のテキストを訳文に置き換える.

    段落内に色・太字・下線・上付き等の異なる書式が混在する場合は、
    run_format.rewrite_paragraph が強調部分を訳文に対応付けて保持する。
    書式が 1 種類だけなら従来どおり先頭 run に全文を入れる。
    """
    runs = paragraph.runs
    if not runs:
        run = paragraph.add_run()
        run.text = new_text
        if font_size_pt is not None:
            run.font.size = Pt(font_size_pt)
        return

    if aligner is _LEGACY_FIRST_RUN:
        # 旧方式: 先頭 run に全文、残りの run は削除
        runs[0].text = new_text
        if font_size_pt is not None:
            runs[0].font.size = Pt(font_size_pt)
        p_element = paragraph._p
        for r_elem in p_element.findall(f"{_A_NS}r")[1:]:
            p_element.remove(r_elem)
        return

    from translate_prism.core.pptx_engine.run_format import rewrite_paragraph
    rewrite_paragraph(paragraph, new_text, font_size_pt, aligner)


# ---------------------------------------------------------------------------
# 抽出マッピング構築
# ---------------------------------------------------------------------------

def _build_textbox_and_table_maps(
    rid_to_text: dict[int, str],
    extraction_records: list,
) -> tuple[
    dict[tuple[int, int, int], tuple[int, str]],
    dict[tuple[int, int, int, int, int], tuple[int, str]],
]:
    """テキストボックスとテーブルの翻訳マッピングを構築.

    Returns:
        (textbox_map, table_map)
        textbox_map: (slide_index, shape_id, paragraph_index) → (rid, 翻訳テキスト)
        table_map: (slide_index, shape_id, row_index, col_index, paragraph_index) → (rid, 翻訳テキスト)
    """
    textbox_map: dict[tuple[int, int, int], tuple[int, str]] = {}
    table_map: dict[tuple[int, int, int, int, int], tuple[int, str]] = {}

    for rec in extraction_records:
        if isinstance(rec, dict):
            rec_dict = rec
        else:
            from dataclasses import asdict
            rec_dict = asdict(rec)

        rid = rec_dict.get("rid")
        if rid is None or rid not in rid_to_text:
            continue

        if rec_dict.get("excluded"):
            continue

        source_type = rec_dict.get("source_type")
        translated_text = rid_to_text[rid]

        if source_type == "textbox":
            p_idx = rec_dict.get("paragraph_index")
            if p_idx is None:
                continue
            key = (rec_dict["slide_index"], rec_dict["shape_id"], p_idx)
            textbox_map[key] = (rid, translated_text)
        elif source_type == "table":
            row_idx = rec_dict.get("row_index")
            col_idx = rec_dict.get("col_index")
            if row_idx is None or col_idx is None:
                continue
            p_idx = rec_dict.get("paragraph_index")
            if p_idx is None:
                p_idx = 0
            key = (rec_dict["slide_index"], rec_dict["shape_id"], row_idx, col_idx, p_idx)
            table_map[key] = (rid, translated_text)

    return textbox_map, table_map


# ---------------------------------------------------------------------------
# シェイプ処理
# ---------------------------------------------------------------------------

def _process_shape_for_update(
    slide_index: int,
    shape: BaseShape,
    textbox_map: dict[tuple[int, int, int], tuple[int, str]],
    result: UpdateResult,
    config: PptxTranslationConfig,
    aligner: Any = None,
) -> None:
    """1つのシェイプ内の全段落を一括処理し、テキストフレームに収まるようフォント縮小."""
    if not shape.has_text_frame:
        return

    tf = shape.text_frame

    # このシェイプ内で翻訳対象の段落を収集
    translations: dict[int, tuple[int, str]] = {}  # p_idx → (rid, translated_text)
    for p_idx, paragraph in enumerate(tf.paragraphs):
        key = (slide_index, shape.shape_id, p_idx)
        if key in textbox_map:
            rid, text = textbox_map[key]
            if text.strip():
                translations[p_idx] = (rid, text)

    if not translations:
        return

    if config.fit_mode == "overlap":
        # 重なり解消モード: 元のフォントサイズのまま書き戻す。
        # ボックス再フィットと重なり解消は後段の fit_and_resolve_overlaps が行う。
        try:
            if tf.auto_size == MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT:
                from translate_prism.core.pptx_engine.overlap_fit import _bake_autofit_scale
                _bake_autofit_scale(tf)
                tf.auto_size = MSO_AUTO_SIZE.NONE
        except Exception:
            pass
        for p_idx, (rid, text) in translations.items():
            _update_paragraph_text(tf.paragraphs[p_idx], text, None, aligner)
            result.updated_count += 1
        return

    # テキストフレームの使用可能領域を取得
    area = _get_textframe_usable_area(shape)

    # 全段落の情報を構築（翻訳済みテキスト or 元テキスト + フォントサイズ + 行間情報）
    paragraph_infos: list[tuple[str, float, float | int | None, int]] = []
    for p_idx, paragraph in enumerate(tf.paragraphs):
        if p_idx in translations:
            text = translations[p_idx][1]
        else:
            text = paragraph.text
        font_size = _get_paragraph_font_size_pt(paragraph, config.default_font_size_pt)
        line_spacing, para_spacing = _get_paragraph_spacing_info(paragraph)
        paragraph_infos.append((text, font_size, line_spacing, para_spacing))

    # word_wrapを有効化、auto_sizeをNONEに変更（シェイプ拡大を防止）
    tf.word_wrap = True
    try:
        if tf.auto_size == MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT:
            from translate_prism.core.pptx_engine.overlap_fit import _bake_autofit_scale
            _bake_autofit_scale(tf)
            tf.auto_size = MSO_AUTO_SIZE.NONE
    except Exception:
        pass

    if area is None:
        # 寸法取得不可の場合はテキストのみ更新（フォント調整なし）
        for p_idx, (rid, text) in translations.items():
            _update_paragraph_text(tf.paragraphs[p_idx], text, None, aligner)
            result.updated_count += 1
        return

    usable_w, usable_h = area

    # 全段落が収まる最適スケール率を求める
    scale, fits = _find_optimal_scale(paragraph_infos, usable_w, usable_h, config)

    # 翻訳テキストを書き戻し
    for p_idx, (rid, text) in translations.items():
        orig_size = _get_paragraph_font_size_pt(
            tf.paragraphs[p_idx], config.default_font_size_pt
        )
        if scale < 1.0:
            new_size = max(orig_size * scale, config.min_font_size_pt)
            _update_paragraph_text(tf.paragraphs[p_idx], text, new_size, aligner)
            result.font_adjusted_count += 1
        else:
            _update_paragraph_text(tf.paragraphs[p_idx], text, None, aligner)
        result.updated_count += 1

    # 非翻訳段落もスケールが変わった場合はフォントサイズを縮小
    if scale < 1.0:
        for p_idx, paragraph in enumerate(tf.paragraphs):
            if p_idx in translations:
                continue
            if not paragraph.runs:
                continue
            orig_size = _get_paragraph_font_size_pt(
                paragraph, config.default_font_size_pt
            )
            new_size = max(orig_size * scale, config.min_font_size_pt)
            for run in paragraph.runs:
                run.font.size = Pt(new_size)

    # line_spacingをスケールに合わせて調整
    if scale < 1.0:
        for paragraph in tf.paragraphs:
            ls = paragraph.line_spacing
            if not paragraph.runs:
                # 空段落: font_size変更不可なのでline_spacingを固定値に変換してスケーリング
                scaled_font_emu = Pt(max(
                    _get_paragraph_font_size_pt(paragraph, config.default_font_size_pt) * scale,
                    config.min_font_size_pt,
                ))
                if ls is None:
                    target_h = scaled_font_emu * config.default_line_height_ratio
                elif isinstance(ls, float):
                    target_h = scaled_font_emu * ls * config.font_line_height_factor
                else:
                    target_h = float(ls) * scale
                paragraph.line_spacing = Pt(target_h / 12700)
            elif ls is not None and not isinstance(ls, float):
                # テキスト段落の固定line_spacing: 比例スケーリング
                paragraph.line_spacing = Pt(ls * scale / 12700)

    if not fits:
        rids = [rid for rid, _ in translations.values()]
        result.overflow_records.append({
            "rids": rids,
            "slide_index": slide_index,
            "shape_id": shape.shape_id,
            "shape_name": shape.name,
            "scale": round(scale, 3),
        })
        logger.warning(
            "slide=%d shape='%s': スケール%.0f%%でも収まりません (RID: %s)",
            slide_index + 1,
            shape.name,
            scale * 100,
            rids[:3],
        )


def _process_table_for_update(
    slide_index: int,
    shape: BaseShape,
    table_map: dict[tuple[int, int, int, int, int], tuple[int, str]],
    result: UpdateResult,
    config: PptxTranslationConfig,
    aligner: Any = None,
) -> None:
    """テーブルシェイプ内の各セルに翻訳テキストを書き戻す（セル単位で一括フォント調整）."""
    if not shape.has_table:
        return

    DEFAULT_MARGIN_LR = 91440
    DEFAULT_MARGIN_TB = 45720

    table = shape.table
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            tf = cell.text_frame

            # このセル内で翻訳対象の段落を収集
            translations: dict[int, tuple[int, str]] = {}
            for p_idx, paragraph in enumerate(tf.paragraphs):
                key = (slide_index, shape.shape_id, r_idx, c_idx, p_idx)
                if key in table_map:
                    rid, text = table_map[key]
                    if text.strip():
                        translations[p_idx] = (rid, text)

            if not translations:
                continue

            # セルの寸法を取得
            try:
                cell_width = table.columns[c_idx].width
                cell_height = row.height
                has_dims = cell_width and cell_height
            except Exception:
                has_dims = False

            if has_dims:
                paragraph_infos: list[tuple[str, float, float | int | None, int]] = []
                for p_idx, paragraph in enumerate(tf.paragraphs):
                    if p_idx in translations:
                        text = translations[p_idx][1]
                    else:
                        text = paragraph.text
                    font_size = _get_paragraph_font_size_pt(
                        paragraph, config.default_font_size_pt
                    )
                    line_spacing, para_spacing = _get_paragraph_spacing_info(paragraph)
                    paragraph_infos.append((text, font_size, line_spacing, para_spacing))

                margin = DEFAULT_MARGIN_LR * 2
                usable_w = cell_width - margin
                usable_h = cell_height - DEFAULT_MARGIN_TB * 2

                if usable_w > 0 and usable_h > 0:
                    scale, fits = _find_optimal_scale(
                        paragraph_infos, usable_w, usable_h, config
                    )
                else:
                    scale, fits = 1.0, True

                for p_idx, (rid, text) in translations.items():
                    orig_size = _get_paragraph_font_size_pt(
                        tf.paragraphs[p_idx], config.default_font_size_pt
                    )
                    if scale < 1.0:
                        new_size = max(orig_size * scale, config.min_font_size_pt)
                        _update_paragraph_text(tf.paragraphs[p_idx], text, new_size, aligner)
                        result.font_adjusted_count += 1
                    else:
                        _update_paragraph_text(tf.paragraphs[p_idx], text, None, aligner)
                    result.updated_count += 1

                # 非翻訳段落もスケール
                if scale < 1.0:
                    for p_idx, paragraph in enumerate(tf.paragraphs):
                        if p_idx in translations:
                            continue
                        if not paragraph.runs:
                            continue
                        orig_size = _get_paragraph_font_size_pt(
                            paragraph, config.default_font_size_pt
                        )
                        new_size = max(orig_size * scale, config.min_font_size_pt)
                        for run in paragraph.runs:
                            run.font.size = Pt(new_size)

                # line_spacing調整
                if scale < 1.0:
                    for paragraph in tf.paragraphs:
                        ls = paragraph.line_spacing
                        if not paragraph.runs:
                            scaled_font_emu = Pt(max(
                                _get_paragraph_font_size_pt(
                                    paragraph, config.default_font_size_pt
                                ) * scale,
                                config.min_font_size_pt,
                            ))
                            if ls is None:
                                target_h = scaled_font_emu * config.default_line_height_ratio
                            elif isinstance(ls, float):
                                target_h = scaled_font_emu * ls * config.font_line_height_factor
                            else:
                                target_h = float(ls) * scale
                            paragraph.line_spacing = Pt(target_h / 12700)
                        elif ls is not None and not isinstance(ls, float):
                            paragraph.line_spacing = Pt(ls * scale / 12700)
            else:
                for p_idx, (rid, text) in translations.items():
                    _update_paragraph_text(tf.paragraphs[p_idx], text, None, aligner)
                    result.updated_count += 1

            tf.word_wrap = True


def _process_shapes_for_update(
    slide_index: int,
    shapes: Any,
    textbox_map: dict[tuple[int, int, int], tuple[int, str]],
    table_map: dict[tuple[int, int, int, int, int], tuple[int, str]],
    result: UpdateResult,
    config: PptxTranslationConfig,
    _depth: int = 0,
    aligner: Any = None,
) -> None:
    """シェイプを再帰的に走査して翻訳テキストを書き戻す."""
    if _depth > config.max_group_depth:
        return

    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            _process_shapes_for_update(
                slide_index, shape.shapes,
                textbox_map, table_map, result, config, _depth + 1, aligner,
            )
            continue

        if shape.has_table:
            _process_table_for_update(slide_index, shape, table_map, result, config, aligner)
        else:
            _process_shape_for_update(slide_index, shape, textbox_map, result, config, aligner)


# ---------------------------------------------------------------------------
# エントリポイント
# ---------------------------------------------------------------------------

def update_pptx(
    pptx_path: str | Path,
    output_path: str | Path,
    rid_to_text: dict[int, str],
    extraction_records: list,
    config: PptxTranslationConfig | None = None,
    span_aligner: Any = None,
) -> UpdateResult:
    """PPTXに翻訳テキストを書き戻してフォントサイズを自動調整する.

    Args:
        pptx_path: 元のPPTXファイルパス.
        output_path: 出力PPTXファイルパス.
        rid_to_text: RID → 翻訳テキスト のマッピング.
        extraction_records: 抽出レコードのリスト（RID付きdict）.
        config: 設定（Noneの場合はデフォルト）.
        span_aligner: 段落内の強調(色・太字等)を訳文に対応付ける関数
            (run_format.SpanAligner)。None の場合は完全一致で特定できる
            強調だけを保持し、残りは段落の主要な書式に統一する。

    Returns:
        UpdateResult: 更新結果.
    """
    if config is None:
        config = PptxTranslationConfig()

    pptx_path = Path(pptx_path)
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    result = UpdateResult()

    # 翻訳マッピングを構築
    textbox_map, table_map = _build_textbox_and_table_maps(rid_to_text, extraction_records)
    logger.info("翻訳マッピング: textbox=%d件, table=%d件", len(textbox_map), len(table_map))

    # OCRレコード数をカウント
    ocr_count = sum(
        1 for rec in extraction_records
        if (rec.get("source_type") if isinstance(rec, dict) else getattr(rec, "source_type", None)) == "ocr"
    )
    result.skipped_ocr_count = ocr_count
    if ocr_count > 0:
        logger.info("OCRレコード: %d件（画像内テキストのため更新対象外）", ocr_count)

    # PPTXを開いて書き戻し
    logger.info("PPTXファイルを読み込み中: %s", pptx_path)
    prs = Presentation(str(pptx_path))

    # 前処理: 他環境に無いフォントの置換(書き出し時の文字化け対策)
    if config.normalize_fonts:
        from translate_prism.core.pptx_engine.font_normalize import normalize_fonts
        result.font_replacements = normalize_fonts(prs, config.font_fallbacks)

    for slide_index, slide in enumerate(prs.slides):
        _process_shapes_for_update(
            slide_index, slide.shapes,
            textbox_map, table_map, result, config,
            aligner=span_aligner if config.preserve_run_format else _LEGACY_FIRST_RUN,
        )

    # 重なり解消モード: ボックス再フィット + 重なり検出 + 段階的フォント縮小
    if config.fit_mode == "overlap":
        from translate_prism.core.pptx_engine.overlap_fit import fit_and_resolve_overlaps

        translated_keys = {(s, sid) for (s, sid, _p) in textbox_map}
        fit_result = fit_and_resolve_overlaps(
            prs, translated_keys, src_prs=Presentation(str(pptx_path)))
        result.font_adjusted_count = fit_result.reduced_count
        result.unresolved_overlaps = [
            {
                "slide": r.slide,
                "shape_a": r.shape_a,
                "shape_b": r.shape_b,
                "reduction_a_pt": r.reduction_a_pt,
                "reduction_b_pt": r.reduction_b_pt,
            }
            for r in fit_result.unresolved
        ]

    # 保存
    prs.save(str(output_path))
    logger.info("保存完了: %s", output_path)

    # 未更新のRIDチェック
    result.not_found_count = (len(textbox_map) + len(table_map)) - result.updated_count

    logger.info(
        "更新結果: 更新=%d件, フォント調整=%d件, OCRスキップ=%d件, 未更新=%d件, 未収容=%d件",
        result.updated_count,
        result.font_adjusted_count,
        result.skipped_ocr_count,
        result.not_found_count,
        len(result.overflow_records),
    )

    if result.overflow_records:
        logger.warning("--- 未収容シェイプ一覧 ---")
        for rec in result.overflow_records:
            logger.warning(
                "  slide=%d shape='%s' scale=%.0f%% (RIDs: %s)",
                rec["slide_index"] + 1,
                rec["shape_name"],
                rec["scale"] * 100,
                rec.get("rids", [])[:5],
            )

    return result
