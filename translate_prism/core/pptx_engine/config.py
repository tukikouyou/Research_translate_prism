"""PPTX翻訳サブシステムの設定パラメータ."""

from __future__ import annotations

import os
from dataclasses import dataclass, field


@dataclass(frozen=True)
class PptxTranslationConfig:
    """PPTX翻訳パイプライン全体の設定.

    各フィールドはデフォルト値を持ち、必要に応じて上書きできる。
    frozen=True により生成後の変更を防止する。
    """

    # Extraction
    max_pptx_size_mb: int = 500
    max_image_pixels: int = 100_000_000
    ocr_timeout_sec: int = 30
    max_group_depth: int = 32
    # OCR 言語。日本語スライド向けに既定で "jpn+eng"。
    # 環境変数 PPTX_OCR_LANG で上書き可能（例: "eng" / "jpn"）。
    # 対応する tesseract 言語データのインストールが必要（jpn は tesseract-ocr-jpn）。
    ocr_lang: str = field(
        default_factory=lambda: os.getenv("PPTX_OCR_LANG", "jpn+eng")
    )

    # Splitting
    soft_limit: int = 2600
    hard_limit: int = 3200

    # Font fitting
    # "overlap": 元のフォントサイズで書き戻し、ボックスを英語の長さに再フィット。
    #            重なりが生じたペアのみ1ptずつ(最大5pt)縮小
    # "shrink":  ボックスサイズを固定し、収まるまでフォントを縮小(旧方式)
    fit_mode: str = "overlap"

    # 段落内の文字単位書式(色・太字・下線・上付き等)を訳文に引き継ぐ。
    # False にすると旧方式(訳文全体を先頭 run の書式にする)。
    preserve_run_format: bool = True

    # 書き戻し前の前処理: 他の環境に無いフォント(ヒラギノ等の macOS 専用フォント)を
    # 一般的なフォントに置き換える。書き出し時の文字化けを防ぐ。
    # font_fallbacks = ((フォント名の正規表現, 欧文用の置換先, 和文用の置換先), ...)
    normalize_fonts: bool = True
    font_fallbacks: tuple = (
        (r"ヒラギノ|Hiragino|^Osaka", "Arial", "游ゴシック"),
    )

    # Font scaling
    min_font_size_pt: float = 4.0
    default_font_size_pt: float = 18.0
    scale_step: float = 0.02
    avg_char_width_ratio: float = 0.52
    default_line_height_ratio: float = 1.5
    font_line_height_factor: float = 1.2
    safety_factor: float = 1.15
    default_margin_lr: int = 91440
    default_margin_tb: int = 45720
