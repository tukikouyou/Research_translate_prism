# On-premises machine translation of Japanese medical lecture slides into English

Code accompanying the manuscript:

> **On-premises machine translation of Japanese medical lecture slides into English: a blinded comparison with cloud-based services and human translation**
> Feng Han, et al.

This is the code repository for that study: the local pipeline (version 0.2.1) that translates
a Japanese PowerPoint deck into an editable English deck on a single workstation, without
sending slide content to an external service.

**This README describes what the code does and how it is run, and lists the main results.**
The study rationale, assessment procedures, statistical methods and interpretation are
described in the paper.

---

## Study design

Six publicly available Japanese lecture decks on radiology and medical AI (298 slides) were
translated by four methods and assessed by blinded raters.

| Method | Description | Coverage |
|---|---|---|
| Local | This repository: a locally served LLM, a course glossary and rule-based layout repair | 6 decks |
| DeepL | DeepL document translation API | 6 decks |
| Cloud LLM | Slide rewriting with Gemini 3.1 Pro and GPT-6.2 Sol (re-implementation of Kajita et al.) | 60 slides from 3 decks |
| Human | The institution's existing English versions | 5 decks |

Layout was assessed on 120 sampled slides; adequacy and fluency on 60 text segments;
post-editing on a separate 40 segments.

---

## Pipeline

| Stage | Module (`translate_prism/core/`) | What it does |
|---|---|---|
| 1. Extract | `pptx_engine/extract.py` | Reads the editable text of every slide element (and OCR text of pictures) |
| 2. Snapshot | `pptx_engine/split.py` | Saves the extracted records so that each can be located again at write-back |
| 3. Translate | `translator.py` | Translates the records with a local LLM served by Ollama (temperature 0, thinking mode off) |
| 4. Write back | `pptx_engine/update.py`, `run_format.py`, `font_normalize.py` | Writes the English text into the original file, carries over inline formatting (colour, bold, underline, superscript, subscript, hyperlinks) and replaces platform-specific fonts |
| 5. Layout repair | `pptx_engine/overlap_fit.py`, `_geom_normalize.py`, `_pixel_check.py` | Fixed rules: fit text boxes to their content, pull elements back onto the slide, reduce font size proportionally (to no less than 60%), separate overlapping text boxes, and keep text over an empty picture region in place. No model is used |

```bash
python run_pptx_cli.py lecture_ja.pptx -o out/ --glossary glossary.csv --model qwen3.8:27b-mtp-bf16
```

Outputs under `out/`: `en_presentation.pptx` (editable English deck),
`pptx_rid_to_text.json` (record-to-translation map), `pptx_chunks/extraction_snapshot.json`
and `pipeline_log.json` (stage timings and counts).

`--glossary` takes a UTF-8 CSV with the columns `term_ja` and `gold_en`, and optionally
`keep` (when present, only rows with `keep=1` are used). Only the glossary terms that occur
in the deck being translated are supplied to the model.

Prompt templates are not included in this repository; the code uses its built-in default
translation prompt.

---

## Results

Text quality (Local, DeepL and Human; Cloud LLM was not assessed for text quality):

| Measure | Local | DeepL | Human |
|---|:-:|:-:|:-:|
| Adequacy, mean of two raters (1–5; 60 segments) | 4.89 | 4.70 | 4.74 |
| Fluency, one rater (1–5; 60 segments) | 4.72 | 4.63 | 4.73 |
| Glossary terms, F1 (985 segments) | 0.81 | 0.70 | 0.72 |
| Critical glossary terms, recall | 0.96 | 0.82 | 0.83 |
| Segments edited by a native English speaker (of 40) | 1 | 7 | 10 |
| Words changed in post-editing (%) | 0.0 | 2.4 | 5.0 |

Agreement between the two adequacy raters was low (quadratic-weighted kappa = 0.14). Only
Local received the glossary, which was derived from the human translations of four of the
evaluated decks.

Layout error rate (LER: proportion of slide elements with at least one layout error,
averaged over slides; one rater; lower is better):

| Method | Slides | LER (%) | 95% CI |
|---|:-:|:-:|:-:|
| Human | 100 | 2.4 | 1.2 to 3.8 |
| Cloud LLM (GPT) | 60 | 2.7 | 0.2 to 6.1 |
| Cloud LLM (Gemini) | 60 | 4.2 | 1.6 to 7.3 |
| Local | 120 | 13.6 | 10.1 to 17.2 |
| DeepL | 120 | 29.2 | 24.9 to 33.4 |

The methods differ in slide coverage and assessment session. In paired comparisons within
one session, the LER of Local was 14.6 percentage points lower than that of DeepL (95% CI
7.4 to 21.9; 28 slides), 13.9 points higher than that of Human (9.0 to 19.3; 19 slides) and
9.3 points higher than that of Cloud LLM (GPT) (2.9 to 15.8; 60 slides). The rater noted
small text on 18 of 120 Local slides.

Completeness and time:

- Gemini and GPT each returned 6 of 60 slides entirely untranslated; Local and DeepL
  returned 0 of 120.
- Local automated processing averaged 27 minutes per deck (19–39 minutes), against an
  estimated 5.5 hours per deck for manual translation and revision. The time needed to
  review a locally translated deck was not measured.

---

## Requirements

Python 3.12 or later.

```bash
pip install -r requirements.txt
```

- [Ollama](https://ollama.com) serving the translation model. The study used Qwen3.8-27B
  (`qwen3.8:27b-mtp-bf16`, BF16 weights) on an NVIDIA DGX Spark workstation (GB10, 128 GB
  unified memory).
- Tesseract with Japanese language data, for OCR of text inside pictures. Without it, OCR
  is skipped.

---

## Data availability

This repository contains **code only**. It does not include lecture slides, human
translations, the course glossary, rating data, system outputs or model weights.

The six lecture decks are publicly available teaching materials of the Clinical AI Human
Resources Development Program (CLAP), Hokkaido University
(<https://ai.med.hokudai.ac.jp/en/clap/>). The study materials and supporting data will be
made available subject to applicable rights and author agreement.

---

## Ethics

Ethics review was not required because the study evaluated publicly available teaching
materials and translation outputs rather than involving students or patients as study
participants.

## Funding

Supported by AMED under Grant Number JP266f0137006.

## License

MIT License; see `LICENSE`.
