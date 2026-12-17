"""PPTXファイルからテキストを抽出するモジュール."""

from __future__ import annotations

import hashlib
import io
import logging
import signal
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.shapes.base import BaseShape

import PIL.Image

from translate_prism.core.pptx_engine.config import PptxTranslationConfig
from translate_prism.core.pptx_engine.models import ExtractionResult, TextRecord

logger = logging.getLogger(__name__)


class _OcrTimeoutError(Exception):
    """OCR処理のタイムアウトエラー."""


def _timeout_handler(signum: int, frame: Any) -> None:
    """シグナルハンドラ: タイムアウト時に例外を送出する."""
    raise _OcrTimeoutError("OCR processing timed out")


def _validate_pptx_file(pptx_path: Path, config: PptxTranslationConfig) -> None:
    """PPTXファイルのバリデーションを行う.

    Args:
        pptx_path: PPTXファイルパス.
        config: 設定.

    Raises:
        FileNotFoundError: ファイルが存在しない場合.
        ValueError: 拡張子が.pptxでない、またはサイズ超過の場合.
    """
    if not pptx_path.exists():
        raise FileNotFoundError(f"File not found: {pptx_path}")
    if pptx_path.suffix.lower() != ".pptx":
        raise ValueError(f"Not a .pptx file: {pptx_path}")
    size_mb = pptx_path.stat().st_size / (1024 * 1024)
    if size_mb > config.max_pptx_size_mb:
        raise ValueError(
            f"File too large: {size_mb:.1f} MB "
            f"(max {config.max_pptx_size_mb} MB)"
        )


def _extract_textbox(
    shape: BaseShape,
    slide_index: int,
    records: list[TextRecord],
) -> None:
    """テキストフレームからテキストを段落単位で抽出する.

    全runのテキストを結合して1つのTextRecordとする。
    これにより、書き戻し時にparagraph単位で翻訳テキストを適用できる。

    Args:
        shape: 対象シェイプ.
        slide_index: スライドインデックス（0始まり）.
        records: 抽出結果を追加するリスト.
    """
    if not shape.has_text_frame:
        return
    text_frame = shape.text_frame
    for p_idx, paragraph in enumerate(text_frame.paragraphs):
        text = "".join(run.text for run in paragraph.runs).strip()
        if not text:
            continue
        records.append(
            TextRecord(
                slide_index=slide_index,
                shape_id=shape.shape_id,
                shape_name=shape.name or "",
                source_type="textbox",
                paragraph_index=p_idx,
                text=text,
            )
        )


def _extract_image_ocr(
    shape: BaseShape,
    slide_index: int,
    records: list[TextRecord],
    seen_hashes: set[str],
    config: PptxTranslationConfig,
) -> None:
    """画像シェイプからOCRでテキストを抽出する.

    Args:
        shape: 対象シェイプ（画像）.
        slide_index: スライドインデックス（0始まり）.
        records: 抽出結果を追加するリスト.
        seen_hashes: 重複排除用のハッシュセット.
        config: 設定.
    """
    try:
        import pytesseract  # noqa: F811
    except ImportError:
        logger.warning("pytesseract is not installed; skipping OCR")
        return

    try:
        image_blob = shape.image.blob
    except Exception:
        logger.debug(
            "Slide %d, shape '%s': no image blob", slide_index, shape.name
        )
        return

    sha256 = hashlib.sha256(image_blob).hexdigest()
    if sha256 in seen_hashes:
        logger.debug("Skipping duplicate image %s", sha256[:12])
        return
    seen_hashes.add(sha256)

    try:
        PIL.Image.MAX_IMAGE_PIXELS = config.max_image_pixels
        img = PIL.Image.open(io.BytesIO(image_blob))

        # タイムアウト設定（UNIXのみ）
        old_handler = None
        try:
            old_handler = signal.signal(signal.SIGALRM, _timeout_handler)
            signal.alarm(config.ocr_timeout_sec)
        except (AttributeError, ValueError):
            # Windows等でSIGALRMが使えない場合は無視
            pass

        try:
            ocr_data = pytesseract.image_to_data(
                img, lang=config.ocr_lang, output_type=pytesseract.Output.DICT
            )
        finally:
            try:
                signal.alarm(0)
                if old_handler is not None:
                    signal.signal(signal.SIGALRM, old_handler)
            except (AttributeError, ValueError):
                pass

        texts: list[str] = []
        confidences: list[float] = []
        for i, txt in enumerate(ocr_data.get("text", [])):
            txt_stripped = txt.strip()
            if not txt_stripped:
                continue
            conf = float(ocr_data["conf"][i])
            if conf < 0:
                continue
            texts.append(txt_stripped)
            confidences.append(conf)

        if texts:
            combined_text = " ".join(texts)
            avg_conf = sum(confidences) / len(confidences) if confidences else 0.0
            records.append(
                TextRecord(
                    slide_index=slide_index,
                    shape_id=shape.shape_id,
                    shape_name=shape.name or "",
                    source_type="ocr",
                    text=combined_text,
                    image_sha256=sha256,
                    ocr_confidence=round(avg_conf, 2),
                )
            )
    except _OcrTimeoutError:
        logger.warning(
            "OCR timed out for slide %d, shape '%s'", slide_index, shape.name
        )
        records.append(
            TextRecord(
                slide_index=slide_index,
                shape_id=shape.shape_id,
                shape_name=shape.name or "",
                source_type="ocr",
                image_sha256=sha256,
                error="OCR timeout",
            )
        )
    except Exception as exc:
        # EMF/WMF などベクター画像や極端に低解像度の図は OCR できないのが正常。
        # 想定内の失敗は debug に落として、ログを汚さないようにする。
        _msg = str(exc)
        _expected = (
            "Unsupported image format" in _msg
            or "cannot identify image file" in _msg
            or "Estimating resolution" in _msg
        )
        logger.log(
            logging.DEBUG if _expected else logging.WARNING,
            "OCR skipped/failed for slide %d, shape '%s': %s",
            slide_index,
            shape.name,
            exc,
        )
        records.append(
            TextRecord(
                slide_index=slide_index,
                shape_id=shape.shape_id,
                shape_name=shape.name or "",
                source_type="ocr",
                image_sha256=sha256,
                error=str(exc),
            )
        )


def _extract_table(
    shape: BaseShape,
    slide_index: int,
    records: list[TextRecord],
) -> None:
    """テーブルシェイプからセルテキストを抽出する.

    Args:
        shape: 対象シェイプ（テーブル）.
        slide_index: スライドインデックス（0始まり）.
        records: 抽出結果を追加するリスト.
    """
    if not shape.has_table:
        return
    table = shape.table
    for row_idx, row in enumerate(table.rows):
        for col_idx, cell in enumerate(row.cells):
            text = cell.text.strip()
            if not text:
                continue
            records.append(
                TextRecord(
                    slide_index=slide_index,
                    shape_id=shape.shape_id,
                    shape_name=shape.name or "",
                    source_type="table",
                    text=text,
                    row_index=row_idx,
                    col_index=col_idx,
                )
            )


def _process_shapes(
    shapes: Any,
    slide_index: int,
    records: list[TextRecord],
    seen_hashes: set[str],
    config: PptxTranslationConfig,
    depth: int = 0,
) -> None:
    """シェイプを再帰的に処理してテキストを抽出する.

    グループシェイプは max_group_depth まで再帰する。

    Args:
        shapes: シェイプコレクション.
        slide_index: スライドインデックス（0始まり）.
        records: 抽出結果を追加するリスト.
        seen_hashes: OCR重複排除用ハッシュセット.
        config: 設定.
        depth: 現在の再帰深度.
    """
    if depth > config.max_group_depth:
        logger.warning(
            "Slide %d: max group depth (%d) exceeded",
            slide_index,
            config.max_group_depth,
        )
        return

    for shape in shapes:
        # テキストボックス
        if shape.has_text_frame:
            _extract_textbox(shape, slide_index, records)

        # テーブル
        if shape.has_table:
            _extract_table(shape, slide_index, records)

        # 画像
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            _extract_image_ocr(shape, slide_index, records, seen_hashes, config)

        # グループシェイプ（再帰）
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            _process_shapes(
                shape.shapes,
                slide_index,
                records,
                seen_hashes,
                config,
                depth + 1,
            )


def extract_from_pptx(
    pptx_path: str | Path,
    config: PptxTranslationConfig,
) -> ExtractionResult:
    """PPTXファイルからテキストを抽出する.

    Args:
        pptx_path: PPTXファイルパス.
        config: 抽出設定.

    Returns:
        ExtractionResult: 抽出されたテキストレコード群.

    Raises:
        FileNotFoundError: ファイルが存在しない場合.
        ValueError: ファイル形式やサイズが不正な場合.
    """
    pptx_path = Path(pptx_path)
    _validate_pptx_file(pptx_path, config)

    logger.info("Opening PPTX: %s", pptx_path)
    prs = Presentation(str(pptx_path))

    records: list[TextRecord] = []
    seen_hashes: set[str] = set()

    for slide_index, slide in enumerate(prs.slides):
        logger.debug("Processing slide %d", slide_index)
        _process_shapes(
            slide.shapes, slide_index, records, seen_hashes, config
        )

    logger.info(
        "Extraction complete: %d records from %d slides",
        len(records),
        len(prs.slides),
    )
    return ExtractionResult(records=records)
