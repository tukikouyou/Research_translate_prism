"""段落書き戻し時の文字単位書式(色・太字・下線・上付き/下付き等)の保持.

翻訳は段落単位なので、従来は訳文全体を先頭 run に入れて残りの run を削除していた。
このため段落内で一部だけ色や太字が付いている場合、(1) 強調が消える、
(2) 先頭 run が強調側だと段落全体が強調書式になる、という書式崩れが起きていた。

本モジュールは次の順で書式を保持する:

1. 訳文が原文と同一(記号・数式・URL など翻訳不要だった段落)→ run を一切触らない。
2. 段落内の書式が 1 種類だけ → 従来どおり先頭 run に全文。
3. 書式が複数ある場合、文字数が最も多い書式を「地の書式」とし、それ以外の
   連続 run を「強調スパン」とする。各強調スパンに対応する訳文中の部分文字列を
   a. スパンが日本語を含まず訳文にそのまま現れる場合は完全一致で、
   b. それ以外は aligner(任意。LLM など)に問い合わせて、
   特定する。aligner の返答は「訳文の部分文字列であること」を検証し、
   検証に通らないものは捨てる(その部分は地の書式になる)。

フォントサイズだけの違い(和文と欧文でサイズを変えている等)は強調とみなさない。
"""

from __future__ import annotations

import copy
import json
import logging
import re
from typing import Any, Callable, Optional, Sequence

from lxml import etree

logger = logging.getLogger(__name__)

_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_CJK = re.compile(r"[぀-ヿ㐀-䶿一-鿿豈-﫿ｦ-ﾟ]")
_CONTENT = re.compile(r"\w", re.UNICODE)
_HIRAGANA_ONLY = re.compile(r"[\u3040-\u309f\s、。]+")

# 強調の判定に使う rPr 属性(既定値は無視)と子要素
_EMPH_ATTRS = ("b", "i", "u", "strike", "baseline")
_ATTR_OFF = {"b": ("0", "false"), "i": ("0", "false"), "u": ("none",),
             "strike": ("noStrike",), "baseline": ("0",)}
_EMPH_CHILDREN = ("solidFill", "gradFill", "noFill", "highlight", "hlinkClick", "uFill")

# aligner(src_paragraph, emphasized_src_spans, translation) -> 各スパンの訳文部分文字列
SpanAligner = Callable[[str, Sequence[str], str], Sequence[Optional[str]]]


def _emph_sig(r: Any) -> tuple:
    rpr = r.find(f"{_A}rPr")
    if rpr is None:
        return ()
    attrs = tuple(
        (k, rpr.get(k)) for k in _EMPH_ATTRS
        if rpr.get(k) is not None and rpr.get(k) not in _ATTR_OFF[k]
    )
    children = tuple(
        etree.tostring(c, method="c14n")
        for c in rpr if etree.QName(c).localname in _EMPH_CHILDREN
    )
    return attrs, children


def _text(r: Any) -> str:
    return r.findtext(f"{_A}t") or ""


def _set_text(r: Any, text: str) -> None:
    t = r.find(f"{_A}t")
    if t is None:
        t = etree.SubElement(r, f"{_A}t")
    t.text = text


def _set_size(r: Any, font_size_pt: Optional[float]) -> None:
    if font_size_pt is None:
        return
    rpr = r.find(f"{_A}rPr")
    if rpr is None:
        rpr = etree.Element(f"{_A}rPr")
        r.insert(0, rpr)
    rpr.set("sz", str(int(round(font_size_pt * 100))))


def _find_free(text: str, needle: str, taken: list[tuple[int, int]], nth: int = 0) -> Optional[tuple[int, int]]:
    """text 中で needle の、既に割当済み範囲と重ならない nth 番目の出現位置."""
    start, seen = 0, 0
    while True:
        i = text.find(needle, start)
        if i < 0:
            return None
        j = i + len(needle)
        if all(j <= a or i >= b for a, b in taken):
            if seen == nth:
                return i, j
            seen += 1
        start = i + 1


def rewrite_paragraph(
    paragraph: Any,
    new_text: str,
    font_size_pt: Optional[float] = None,
    aligner: Optional[SpanAligner] = None,
) -> str:
    """段落の run を訳文で置き換える。戻り値は処理種別.

    "empty" | "unchanged" | "single" | "spans" | "dominant"
    """
    p = paragraph._p
    r_elems = p.findall(f"{_A}r")
    if not r_elems:
        return "empty"

    src_text = "".join(_text(r) for r in r_elems)
    text_runs = [r for r in r_elems if _text(r)]

    # 1. 訳文 = 原文 → 触らない(上付き・下付き・リンク等をそのまま残す)
    if len(text_runs) > 1 and new_text.strip() == src_text.strip():
        for r in r_elems:
            _set_size(r, font_size_pt)
        return "unchanged"

    # 連続する同一書式の run をスパンにまとめる(空白だけの run は直前に吸収)
    spans: list[dict] = []
    offset = 0
    for r in text_runs:
        sig = _emph_sig(r)
        if spans and (sig == spans[-1]["sig"] or not _text(r).strip()):
            spans[-1]["text"] += _text(r)
        else:
            spans.append({"sig": sig, "text": _text(r), "run": r, "start": offset})
        offset += len(_text(r))

    def _single(template: Any) -> None:
        new_r = copy.deepcopy(template)
        _set_text(new_r, new_text)
        _set_size(new_r, font_size_pt)
        r_elems[0].addprevious(new_r)
        for r in r_elems:
            p.remove(r)

    # 2. 書式が 1 種類 → 従来どおり先頭 run の書式で全文
    if len({s["sig"] for s in spans}) <= 1:
        _single(r_elems[0])
        return "single"

    # 3a. 日本語を含まないスパン(英数字・URL・記号)は訳文中の同じ文字列を探す
    taken: list[tuple[int, int]] = []
    placed: list[tuple[int, int, Any]] = []
    open_spans: list[dict] = []   # 位置未確定のスパン(地の書式の候補)
    skip_llm: set[int] = set()    # そのうち aligner に尋ねないもの
    for s in spans:
        needle = s["text"].strip()
        if not _CONTENT.search(needle):
            continue
        hit = None
        if not _CJK.search(needle):
            n_src, n_new = src_text.count(needle), new_text.count(needle)
            if n_new and n_src == n_new:
                k = src_text[: s["start"]].count(needle)
                hit = _nth_occurrence(new_text, needle, k, taken)
            elif n_new == 1:
                hit = _find_free(new_text, needle, taken)
            if hit is None and n_new > 1:
                # 1〜2 文字の添字など、訳文に何度も現れる文字列は直前の文字を手掛かりにする
                # (例: 「μt」の下付き t を "water" の t と取り違えない)
                hit = _match_with_left_context(src_text, s["start"], s["text"], new_text, taken)
            if hit is None and n_new > 0:
                skip_llm.add(id(s))  # 訳文にあるが位置を特定できない → 地の書式
        elif _HIRAGANA_ONLY.fullmatch(needle):
            skip_llm.add(id(s))  # 助詞などひらがなだけの断片は強調として扱わない
        if hit:
            taken.append(hit)
            placed.append((hit[0], hit[1], s["run"]))
        else:
            open_spans.append(s)

    # 3b. 残りのスパンのうち文字数最多の書式を「地の書式」とする
    #     (同数なら強調属性の少ない方、さらに同じなら先に現れた方)
    weight: dict = {}
    for s in open_spans or spans:
        weight[s["sig"]] = weight.get(s["sig"], 0) + len(s["text"].strip())
    base_sig = max(weight, key=lambda k: (weight[k], -(len(k[0]) + len(k[1])) if k else 0))
    base_run = next(s["run"] for s in (open_spans or spans) if s["sig"] == base_sig)
    need_llm = [s for s in open_spans if s["sig"] != base_sig and id(s) not in skip_llm]

    # 3c. 地の書式以外の日本語スパンは aligner に対応箇所を尋ね、訳文の部分文字列か検証する
    if need_llm and aligner is not None:
        try:
            answers = list(aligner(src_text, [s["text"].strip() for s in need_llm], new_text))
        except Exception:
            logger.warning("span aligner failed; falling back to base format", exc_info=True)
            answers = []
        total = sum(len(s["text"].strip()) for s in spans)
        for s, ans in zip(need_llm, answers):
            ans = (ans or "").strip()
            if not ans:
                continue
            if ans == new_text.strip() and len(s["text"].strip()) * 2 < total:
                # 原文で半分未満だった強調が訳文全体になる対応は不自然 → 捨てる
                continue
            if len(ans) <= 3 and new_text.count(ans) > 1:
                continue  # 短すぎて訳文中の位置が一意に決まらない
            hit = _find_free(new_text, ans, taken)
            if hit:
                taken.append(hit)
                placed.append((hit[0], hit[1], s["run"]))

    if not placed:
        _single(base_run)
        return "dominant"

    placed.sort()
    pieces: list[tuple[str, Any]] = []
    pos = 0
    def _push(seg: str, run: Any) -> None:
        if pieces and pieces[-1][1] is run:
            pieces[-1] = (pieces[-1][0] + seg, run)
        else:
            pieces.append((seg, run))

    for i, j, run in placed:
        if i > pos:
            _push(new_text[pos:i], base_run)
        _push(new_text[i:j], run)
        pos = j
    if pos < len(new_text):
        _push(new_text[pos:], base_run)
    if len(pieces) == 1:
        _single(pieces[0][1])
        return "dominant"

    anchor = r_elems[0]
    for seg, template in pieces:
        new_r = copy.deepcopy(template)
        _set_text(new_r, seg)
        _set_size(new_r, font_size_pt)
        anchor.addprevious(new_r)
    for r in r_elems:
        p.remove(r)
    return "spans"


def _match_with_left_context(
    src_text: str, start: int, span_text: str, new_text: str, taken: list[tuple[int, int]],
) -> Optional[tuple[int, int]]:
    """直前 1〜4 文字(日本語以外)を付けると訳文中で一意になる場合、その位置を返す."""
    lead = len(span_text) - len(span_text.lstrip())
    needle = span_text.strip()
    begin = start + lead
    for n in range(1, 5):
        if begin - n < 0:
            break
        ctx = src_text[begin - n: begin]
        if _CJK.search(ctx) or not ctx.strip():
            break
        if new_text.count(ctx + needle) == 1:
            i = new_text.find(ctx + needle) + len(ctx)
            j = i + len(needle)
            if all(j <= a or i >= b for a, b in taken):
                return i, j
            return None
    return None


def _nth_occurrence(text: str, needle: str, nth: int, taken: list[tuple[int, int]]) -> Optional[tuple[int, int]]:
    start, seen = 0, 0
    while True:
        i = text.find(needle, start)
        if i < 0:
            return None
        if seen == nth:
            j = i + len(needle)
            return (i, j) if all(j <= a or i >= b for a, b in taken) else None
        seen += 1
        start = i + 1


# ---------------------------------------------------------------------------
# LLM による強調スパン対応付け(Ollama)
# ---------------------------------------------------------------------------

SPAN_ALIGN_SYSTEM_PROMPT = (
    "You align emphasized text between a Japanese sentence and its English translation.\n"
    "Input: the Japanese source, the English translation, and a numbered list of Japanese "
    "fragments that are visually emphasized (colored / bold / underlined) in the source.\n"
    "For each fragment, output the shortest contiguous substring of the English translation "
    "that expresses that fragment. Copy the characters EXACTLY from the translation "
    "(same spelling, case, spaces and punctuation). If the translation has no corresponding "
    "part, output an empty string.\n"
    'Answer with JSON only: {"spans": ["...", "..."]} with one entry per fragment, in order.'
)


def make_ollama_span_aligner(
    model_name: str,
    base_url: str,
    cache: Optional[dict] = None,
    timeout: int = 120,
) -> SpanAligner:
    """Ollama を使う SpanAligner を返す.

    cache を渡すと {キー: 返答} を読み書きする(同じ入力には LLM を呼ばない。
    保存すれば書き戻しを再現可能にできる)。
    """
    from translate_prism.core.translator import ollama_chat

    def aligner(src: str, fragments: Sequence[str], translation: str) -> list[Optional[str]]:
        key = json.dumps([src, list(fragments), translation], ensure_ascii=False)
        if cache is not None and key in cache:
            return cache[key]
        user = (
            f"Japanese source:\n{src}\n\nEnglish translation:\n{translation}\n\n"
            "Emphasized fragments:\n"
            + "\n".join(f"{i + 1}. {f}" for i, f in enumerate(fragments))
        )
        raw = ollama_chat(
            system_prompt=SPAN_ALIGN_SYSTEM_PROMPT, user_prompt=user,
            model_name=model_name, base_url=base_url, timeout=timeout,
            think=False, options={"temperature": 0, "num_predict": 512},
        )
        out: list[Optional[str]] = [None] * len(fragments)
        m = re.search(r"\{.*\}", raw or "", re.S)
        if m:
            try:
                spans = json.loads(m.group(0)).get("spans", [])
                for i, v in enumerate(spans[: len(fragments)]):
                    out[i] = v if isinstance(v, str) else None
            except Exception:
                logger.debug("span aligner: unparsable answer %r", raw)
        if cache is not None:
            cache[key] = out
        return out

    return aligner
