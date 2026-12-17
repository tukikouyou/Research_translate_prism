"""PPTX翻訳サブシステムで使用するデータクラス群."""

from __future__ import annotations

from dataclasses import dataclass, field, asdict


@dataclass
class TextRecord:
    """抽出されたテキスト1件."""

    slide_index: int
    shape_id: int
    shape_name: str
    source_type: str  # "textbox", "ocr", "table"
    paragraph_index: int | None = None
    run_index: int | None = None
    text: str = ""
    image_sha256: str | None = None
    ocr_confidence: float | None = None
    error: str | None = None
    row_index: int | None = None
    col_index: int | None = None


@dataclass
class ExtractionResult:
    """全スライドの抽出結果."""

    records: list[TextRecord] = field(default_factory=list)

    def to_dicts(self) -> list[dict]:
        """全レコードを辞書リストに変換する."""
        return [asdict(r) for r in self.records]


@dataclass(frozen=True)
class PromptRecord:
    """RID付きのレコードラッパー."""

    rid: int
    record: TextRecord


@dataclass
class Chunk:
    """1つの出力ファイルに対応するチャンク."""

    chunk_id: int
    records: list[PromptRecord] = field(default_factory=list)

    @property
    def text_length(self) -> int:
        """チャンク内の総テキスト長を返す."""
        return sum(len(pr.record.text) for pr in self.records)

    @property
    def rid_list(self) -> list[str]:
        """チャンク内のRIDリストを0埋め文字列で返す."""
        return [f"{pr.rid:06d}" for pr in self.records]


@dataclass
class TranslatedRecord:
    """翻訳済みの1レコード."""

    rid: int
    text: str


@dataclass
class UpdateResult:
    """書き戻し結果."""

    updated_count: int = 0
    skipped_ocr_count: int = 0
    not_found_count: int = 0
    overflow_records: list[dict] = field(default_factory=list)
    font_adjusted_count: int = 0
    unresolved_overlaps: list[dict] = field(default_factory=list)
    font_replacements: dict = field(default_factory=dict)
