"""抽出テキストをチャンク分割してプロンプトファイルを生成するモジュール."""

from __future__ import annotations

import hashlib
import json
import logging
from datetime import datetime, timezone
from pathlib import Path

from translate_prism.core.pptx_engine.config import PptxTranslationConfig
from translate_prism.core.pptx_engine.models import (
    Chunk,
    ExtractionResult,
    PromptRecord,
    TextRecord,
)

logger = logging.getLogger(__name__)

PROMPT_HEADER = """\
以下はパワーポイントから抽出した日本語テキストです。
各テキストには一意のRID（レコードID）が付与されています。

【翻訳ルール】
1. 各RIDのテキストを英語に翻訳してください。
2. 出力フォーマットは必ず以下の形式に従ってください：
   [RID:XXXXXX]
   翻訳テキスト
3. RIDの順序は変更しないでください。
4. 翻訳不要なテキスト（数字のみ、記号のみ等）はそのまま出力してください。
5. 専門用語は適切な英語訳を使用してください。

---
"""


def _assign_rids(
    records: list[TextRecord],
) -> list[PromptRecord]:
    """各レコードに連番RIDを付与する.

    Args:
        records: テキストレコードリスト.

    Returns:
        RID付きレコードリスト.
    """
    prompt_records: list[PromptRecord] = []
    for idx, record in enumerate(records):
        if record.error:
            logger.debug("Skipping record with error: %s", record.error)
            continue
        if not record.text.strip():
            continue
        prompt_records.append(PromptRecord(rid=idx, record=record))
    logger.info("Assigned %d RIDs (from %d records)", len(prompt_records), len(records))
    return prompt_records


def _split_into_chunks(
    prompt_records: list[PromptRecord],
    config: PptxTranslationConfig,
) -> list[Chunk]:
    """プロンプトレコードをチャンクに分割する.

    soft_limitまでレコードを追加し、hard_limitを超える場合は
    新しいチャンクを開始する。

    Args:
        prompt_records: RID付きレコードリスト.
        config: 設定（soft_limit, hard_limit）.

    Returns:
        チャンクリスト.
    """
    if not prompt_records:
        return []

    chunks: list[Chunk] = []
    current_chunk = Chunk(chunk_id=0)

    for pr in prompt_records:
        text_len = len(pr.record.text)

        # 現在のチャンクがソフトリミットを超えている場合
        if current_chunk.text_length >= config.soft_limit:
            # 新しいチャンクを開始
            chunks.append(current_chunk)
            current_chunk = Chunk(chunk_id=len(chunks))

        # ハードリミットを超える場合も新しいチャンクを開始
        if (
            current_chunk.text_length + text_len > config.hard_limit
            and current_chunk.records
        ):
            chunks.append(current_chunk)
            current_chunk = Chunk(chunk_id=len(chunks))

        current_chunk.records.append(pr)

    # 最後のチャンクを追加
    if current_chunk.records:
        chunks.append(current_chunk)

    logger.info(
        "Split into %d chunks (soft=%d, hard=%d)",
        len(chunks),
        config.soft_limit,
        config.hard_limit,
    )
    return chunks


def _validate_chunk_rids(
    chunks: list[Chunk],
    prompt_records: list[PromptRecord],
) -> None:
    """チャンク分割後のRID整合性を検証する.

    Args:
        chunks: チャンクリスト.
        prompt_records: 元のRID付きレコードリスト.

    Raises:
        ValueError: RIDに重複や欠損がある場合.
    """
    all_rids: list[int] = []
    for chunk in chunks:
        for pr in chunk.records:
            all_rids.append(pr.rid)

    original_rids = [pr.rid for pr in prompt_records]

    if len(all_rids) != len(original_rids):
        raise ValueError(
            f"RID count mismatch: chunks have {len(all_rids)}, "
            f"expected {len(original_rids)}"
        )

    if set(all_rids) != set(original_rids):
        missing = set(original_rids) - set(all_rids)
        extra = set(all_rids) - set(original_rids)
        raise ValueError(
            f"RID mismatch: missing={missing}, extra={extra}"
        )

    if len(all_rids) != len(set(all_rids)):
        raise ValueError("Duplicate RIDs found in chunks")

    logger.debug("RID validation passed: %d RIDs", len(all_rids))


def _format_chunk(chunk: Chunk) -> str:
    """チャンクをプロンプトテキストにフォーマットする.

    Args:
        chunk: フォーマット対象のチャンク.

    Returns:
        プロンプト文字列.
    """
    lines: list[str] = [PROMPT_HEADER]

    for pr in chunk.records:
        rid_str = f"[RID:{pr.rid:06d}]"
        lines.append(rid_str)
        lines.append(pr.record.text)
        lines.append("")

    return "\n".join(lines)


def _compute_file_sha256(file_path: Path) -> str:
    """ファイルのSHA256ハッシュを計算する.

    Args:
        file_path: 対象ファイルパス.

    Returns:
        16進数ハッシュ文字列.
    """
    sha256 = hashlib.sha256()
    with open(file_path, "rb") as f:
        for block in iter(lambda: f.read(8192), b""):
            sha256.update(block)
    return sha256.hexdigest()


def _build_manifest(
    chunks: list[Chunk],
    output_dir: Path,
    source_pptx_path: Path | None = None,
) -> dict:
    """マニフェスト辞書を構築する.

    Args:
        chunks: チャンクリスト.
        output_dir: 出力ディレクトリ.
        source_pptx_path: 元PPTXファイルパス.

    Returns:
        マニフェスト辞書.
    """
    chunk_files: list[dict] = []
    for chunk in chunks:
        filename = f"chunk_{chunk.chunk_id:04d}.txt"
        file_path = output_dir / filename
        file_sha256 = ""
        if file_path.exists():
            file_sha256 = _compute_file_sha256(file_path)

        chunk_files.append(
            {
                "chunk_id": chunk.chunk_id,
                "filename": filename,
                "rid_list": chunk.rid_list,
                "text_length": chunk.text_length,
                "record_count": len(chunk.records),
                "sha256": file_sha256,
            }
        )

    manifest: dict = {
        "version": "1.0",
        "created_at": datetime.now(timezone.utc).isoformat(),
        "source_pptx": str(source_pptx_path) if source_pptx_path else None,
        "total_records": sum(len(c.records) for c in chunks),
        "total_chunks": len(chunks),
        "chunks": chunk_files,
    }

    return manifest


def _save_records_snapshot(
    prompt_records: list[PromptRecord],
    output_dir: Path,
) -> Path:
    """抽出レコードのスナップショットをJSON保存する.

    Args:
        prompt_records: RID付きレコードリスト.
        output_dir: 出力ディレクトリ.

    Returns:
        保存先パス.
    """
    snapshot_path = output_dir / "extraction_snapshot.json"
    snapshot_data: list[dict] = []
    for pr in prompt_records:
        from dataclasses import asdict

        rec_dict = asdict(pr.record)
        rec_dict["rid"] = pr.rid
        snapshot_data.append(rec_dict)

    with open(snapshot_path, "w", encoding="utf-8") as f:
        json.dump(snapshot_data, f, ensure_ascii=False, indent=2)

    logger.info("Saved extraction snapshot: %s", snapshot_path)
    return snapshot_path


def _clean_old_files(output_dir: Path) -> None:
    """出力ディレクトリ内の古いチャンクファイルを削除する.

    Args:
        output_dir: 出力ディレクトリ.
    """
    for old_file in output_dir.glob("chunk_*.txt"):
        old_file.unlink()
        logger.debug("Removed old chunk file: %s", old_file)

    manifest_path = output_dir / "manifest.json"
    if manifest_path.exists():
        manifest_path.unlink()
        logger.debug("Removed old manifest: %s", manifest_path)

    snapshot_path = output_dir / "extraction_snapshot.json"
    if snapshot_path.exists():
        snapshot_path.unlink()
        logger.debug("Removed old snapshot: %s", snapshot_path)


def split_and_save(
    result: ExtractionResult,
    output_dir: str | Path,
    source_pptx_path: str | Path | None = None,
    config: PptxTranslationConfig | None = None,
) -> Path:
    """抽出結果をチャンク分割してプロンプトファイルとマニフェストを保存する.

    Args:
        result: 抽出結果.
        output_dir: 出力ディレクトリ.
        source_pptx_path: 元PPTXファイルパス（マニフェスト用）.
        config: 設定（Noneの場合はデフォルト）.

    Returns:
        マニフェストファイルのパス.
    """
    if config is None:
        config = PptxTranslationConfig()

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    # 古いファイルを削除
    _clean_old_files(output_dir)

    # RID付与
    prompt_records = _assign_rids(result.records)

    if not prompt_records:
        logger.warning("No records to split")
        manifest_path = output_dir / "manifest.json"
        manifest = _build_manifest([], output_dir, Path(source_pptx_path) if source_pptx_path else None)
        with open(manifest_path, "w", encoding="utf-8") as f:
            json.dump(manifest, f, ensure_ascii=False, indent=2)
        return manifest_path

    # チャンク分割
    chunks = _split_into_chunks(prompt_records, config)

    # RID整合性検証
    _validate_chunk_rids(chunks, prompt_records)

    # チャンクファイル保存
    for chunk in chunks:
        filename = f"chunk_{chunk.chunk_id:04d}.txt"
        file_path = output_dir / filename
        content = _format_chunk(chunk)
        with open(file_path, "w", encoding="utf-8") as f:
            f.write(content)
        logger.info(
            "Saved chunk %d: %s (%d records, %d chars)",
            chunk.chunk_id,
            filename,
            len(chunk.records),
            chunk.text_length,
        )

    # 抽出スナップショット保存
    _save_records_snapshot(prompt_records, output_dir)

    # マニフェスト保存
    source_path = Path(source_pptx_path) if source_pptx_path else None
    manifest = _build_manifest(chunks, output_dir, source_path)
    manifest_path = output_dir / "manifest.json"
    with open(manifest_path, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)

    logger.info(
        "Manifest saved: %s (%d chunks, %d records)",
        manifest_path,
        len(chunks),
        manifest["total_records"],
    )
    return manifest_path
