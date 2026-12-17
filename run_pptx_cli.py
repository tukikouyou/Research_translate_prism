#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""PPTX translation pipeline evaluated in the study.

Call sequence:

    extract_from_pptx -> split_and_save (snapshot) -> translate_pptx_rid_batch
    -> rid_to_text (a record whose translation failed keeps its source text)
    -> update_pptx (write-back, inline formatting, font substitution, layout repair)

With --glossary, the course glossary is appended to the translation prompt.
Only the terms that occur in the deck being translated are supplied to the model.

Usage:
    python run_pptx_cli.py IN.pptx -o OUTDIR [--glossary glossary.csv]
                           [--model qwen3:8b] [--base-url http://localhost:11434]

Outputs (under OUTDIR):
    pptx_chunks/extraction_snapshot.json   extraction snapshot
    pptx_rid_to_text.json                  record id -> English text
    en_presentation.pptx                   English deck (editable)
    pipeline_log.json                      stage timings and counts

Glossary CSV (UTF-8, header required):
    term_ja,gold_en          Japanese term and the English term to use
    keep                     optional; when present, only rows with keep=1 are used
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import sys
import time
from pathlib import Path

# Make the `translate_prism` package next to this file importable from any cwd.
_here = Path(__file__).resolve().parent
if str(_here) not in sys.path:
    sys.path.insert(0, str(_here))
del _here

from translate_prism.core.pptx_engine.config import PptxTranslationConfig  # noqa: E402
from translate_prism.core.pptx_engine.extract import extract_from_pptx  # noqa: E402
from translate_prism.core.pptx_engine.run_format import make_ollama_span_aligner  # noqa: E402
from translate_prism.core.pptx_engine.split import split_and_save  # noqa: E402
from translate_prism.core.pptx_engine.update import update_pptx  # noqa: E402
from translate_prism.core.translator import (  # noqa: E402
    PromptRecord,
    translate_pptx_rid_batch,
)

TRANSLATE_PROMPT = "pptx_translate_en.txt"
GLOSSARY_HEADER = "\n\n[用語対応表] 以下の専門用語は、必ず指定された英訳を使用すること。\n"


def load_glossary(path: Path) -> list[tuple[str, str]]:
    """Read (term_ja, gold_en) pairs; honour the optional `keep` column."""
    pairs: list[tuple[str, str]] = []
    with path.open(encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        fields = reader.fieldnames or []
        missing = [c for c in ("term_ja", "gold_en") if c not in fields]
        if missing:
            raise SystemExit(f"glossary {path}: missing column(s) {', '.join(missing)}")
        has_keep = "keep" in fields
        for row in reader:
            ja = (row.get("term_ja") or "").strip()
            en = (row.get("gold_en") or "").strip()
            if not ja or not en:
                continue
            if has_keep and (row.get("keep") or "").strip() not in ("1", "y", "Y", "yes"):
                continue
            pairs.append((ja, en))
    return pairs


def glossary_block(pairs: list[tuple[str, str]], deck_text: str) -> tuple[str, int]:
    """Prompt block listing only the glossary terms that occur in this deck."""
    relevant = [(ja, en) for ja, en in pairs if ja in deck_text]
    if not relevant:
        return "", 0
    return GLOSSARY_HEADER + "\n".join(f"・{ja} = {en}" for ja, en in relevant), len(relevant)


def inject_glossary(block: str) -> None:
    """Append `block` to the PPTX translation prompt; nothing else is changed."""
    import translate_prism.core.prompt_loader as prompt_loader

    original = prompt_loader.load_prompt

    def patched(name: str, fallback: str = "") -> str:
        base = original(name, fallback)
        if name == TRANSLATE_PROMPT:
            return (base or fallback) + block
        return base

    prompt_loader.load_prompt = patched


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("pptx", type=Path, help="source presentation (.pptx)")
    ap.add_argument("-o", "--outdir", type=Path, required=True, help="output directory")
    ap.add_argument("--glossary", type=Path, help="glossary CSV (term_ja, gold_en[, keep])")
    ap.add_argument("--model", default=os.getenv("OLLAMA_MODEL", "qwen3:8b"),
                    help="Ollama model tag (default: $OLLAMA_MODEL or qwen3:8b)")
    ap.add_argument("--base-url", default=os.getenv("OLLAMA_BASE_URL", "http://localhost:11434"))
    ap.add_argument("--chunk", type=int, default=0,
                    help="records per request; 0 = automatic (records/10, at most 50)")
    args = ap.parse_args()

    if not args.pptx.is_file():
        raise SystemExit(f"not found: {args.pptx}")
    args.outdir.mkdir(parents=True, exist_ok=True)
    log: dict = {"input": str(args.pptx), "model": args.model, "stages": {}}
    config = PptxTranslationConfig()

    def run_stage(name, fn):
        t0 = time.time()
        print(f"[{time.strftime('%H:%M:%S')}] start {name}", flush=True)
        out = fn()
        dt = time.time() - t0
        log["stages"][name] = round(dt, 1)
        print(f"[{time.strftime('%H:%M:%S')}] done  {name} ({dt:.1f}s)", flush=True)
        return out

    # 1) Extract editable text (and OCR text of pictures)
    result = run_stage("extract", lambda: extract_from_pptx(args.pptx, config))
    log["records_total"] = len(result.records)

    # 2) Snapshot used later to locate each record in the file
    chunk_dir = args.outdir / "pptx_chunks"
    run_stage("split_save", lambda: split_and_save(result, chunk_dir, args.pptx, config))
    snapshot = json.loads((chunk_dir / "extraction_snapshot.json").read_text("utf-8"))

    # 3) Glossary: supply only the terms that occur in this deck
    if args.glossary:
        pairs = load_glossary(args.glossary)
        deck_text = "\n".join(r.text for r in result.records if r.text)
        block, n_terms = glossary_block(pairs, deck_text)
        log["glossary_terms_total"] = len(pairs)
        log["glossary_terms_supplied"] = n_terms
        print(f"glossary: {n_terms} of {len(pairs)} terms occur in this deck", flush=True)
        if block:
            inject_glossary(block)

    # 4) Translate
    prompt_records = [
        PromptRecord(rid=i, record=r.text)
        for i, r in enumerate(result.records) if r.text.strip()
    ]
    log["records_translatable"] = len(prompt_records)
    chunk_size = args.chunk or max(1, min(50, len(prompt_records) // 10))
    log["chunk_size"] = chunk_size
    print(f"records: {len(prompt_records)} translatable of {len(result.records)}; "
          f"chunk={chunk_size}", flush=True)

    def on_progress(current, total, chunk):
        print(f"[{time.strftime('%H:%M:%S')}]   progress {current}/{total}", flush=True)

    translated = run_stage("translate", lambda: translate_pptx_rid_batch(
        prompt_records,
        model_name=args.model,
        base_url=args.base_url,
        chunk_size=chunk_size,
        callback=on_progress,
    ))

    rid_to_text: dict[int, str] = {}
    for pr in translated:
        rid_to_text[pr.rid] = (pr.translated or pr.record).strip()
    for i, r in enumerate(result.records):
        if r.text.strip() and i not in rid_to_text:
            rid_to_text[i] = r.text
    log["records_left_untranslated"] = sum(
        1 for i, r in enumerate(result.records)
        if r.text.strip() and rid_to_text.get(i, "").strip() == r.text.strip()
    )
    (args.outdir / "pptx_rid_to_text.json").write_text(
        json.dumps({str(k): v for k, v in rid_to_text.items()}, ensure_ascii=False, indent=2),
        "utf-8",
    )

    # 5) Write back: inline formatting, font substitution, rule-based layout repair
    out_pptx = args.outdir / "en_presentation.pptx"
    upd = run_stage("write_back_layout_repair", lambda: update_pptx(
        args.pptx,
        out_pptx,
        rid_to_text,
        snapshot,
        config,
        span_aligner=make_ollama_span_aligner(args.model, args.base_url),
    ))
    log["updated_count"] = upd.updated_count
    log["font_adjusted_count"] = upd.font_adjusted_count
    log["not_found_count"] = upd.not_found_count

    (args.outdir / "pipeline_log.json").write_text(
        json.dumps(log, ensure_ascii=False, indent=1), "utf-8")
    print(json.dumps(log, ensure_ascii=False, indent=1), flush=True)
    print(f"wrote {out_pptx}", flush=True)


if __name__ == "__main__":
    main()
