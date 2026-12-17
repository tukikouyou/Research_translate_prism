"""Ollama translation calls for the PPTX pipeline."""

from __future__ import annotations

import json
import os
import re
import time
from dataclasses import dataclass
from typing import Any, Callable, Dict, List, Optional
from urllib import error, request


# ── Ollama API constants ─────────────────────────────────────────────────────

_DEFAULT_TIMEOUT = int(os.getenv("OLLAMA_TIMEOUT_SECONDS", "36000")) if os else 36000

# 単発の再試行(1 件だけ訳し直す)で使う生成トークン上限。
_SRT_SINGLE_NUM_PREDICT = int(os.getenv("OLLAMA_SRT_SINGLE_NUM_PREDICT", "512"))

# PPTX 一括翻訳用の 1 リクエスト上限。既定の 10 時間だと、UI 側で中断された
# リクエストが Ollama 上に残り続け(ゾンビ化)次のジョブを待たせるため上限を設ける。
# ただし思考モデルは時間がかかるので、長めに 2 時間を既定とする。
# タイムアウトしても「半分に分割して再試行 → それでも不可なら原文維持」で
# 途中までの成果は失わない(translate_pptx_rid_batch を参照)。
_PPTX_CALL_TIMEOUT = int(os.getenv("OLLAMA_PPTX_CALL_TIMEOUT", "7200"))
_PPTX_NUM_PREDICT = int(os.getenv("OLLAMA_PPTX_NUM_PREDICT", "8192"))
# チャンク応答で「期待 RID のうち何割以上が解析できれば成功とみなすか」。
# これ未満なら半分に割って再試行する(丸ごと原文維持を防ぐ)。
_PPTX_MIN_PARSE_RATIO = float(os.getenv("OLLAMA_PPTX_MIN_PARSE_RATIO", "0.6"))


def _env_think(name: str) -> Optional[bool]:
    """think の指定を env から読む。未設定なら None(モデル既定に任せる)。"""
    raw = os.getenv(name)
    if raw is None or raw.strip() == "":
        return None
    return raw.strip().lower() not in ("0", "false", "no", "off")


# PPTX 翻訳の思考(thinking)。既定は OFF(字幕翻訳と同じ)。
# 思考 ON だと qwen3 系で思考文や中国語が訳文に漏れる事故があったため
# (例: "A.原则上 is still in my head..." がスライドに書き込まれた)。
# どうしても ON にしたい場合は OLLAMA_PPTX_THINK=1 を設定する。
_PPTX_THINK = _env_think("OLLAMA_PPTX_THINK")
if _PPTX_THINK is None:
    _PPTX_THINK = False


# ── Core non-streaming call ──────────────────────────────────────────────────

def ollama_chat(
    *,
    system_prompt: str,
    user_prompt: str,
    model_name: str,
    base_url: str,
    timeout: int = _DEFAULT_TIMEOUT,
    options: Optional[Dict[str, Any]] = None,
    think: Optional[bool] = None,
) -> str:
    """
    Call Ollama /api/chat with stream=False.

    Args:
        think: For thinking-capable models (e.g. Qwen3), pass False to disable
            chain-of-thought so the answer goes to `message.content` directly
            instead of being eaten by `message.thinking` (which leaves content
            empty when num_predict is small). None leaves the model default.

    Returns the assistant content as a string.
    """
    url = base_url.rstrip("/") + "/api/chat"
    payload: dict[str, Any] = {
        "model": model_name,
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt},
        ],
        "stream": False,
    }
    if think is not None:
        payload["think"] = think
    if options:
        payload["options"] = options

    data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req = request.Request(url, data=data, headers={"Content-Type": "application/json"}, method="POST")

    try:
        with request.urlopen(req, timeout=timeout) as resp:
            body = resp.read().decode("utf-8")
    except error.HTTPError as e:
        detail = e.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"Ollama HTTP error {e.code}: {detail}") from e
    except Exception as e:
        raise RuntimeError(
            f"Failed to connect to Ollama. base_url={base_url}, model={model_name}, error={e}"
        ) from e

    obj = json.loads(body)
    content = obj.get("message", {}).get("content")
    if not content:
        print(f"[WARN] Ollama returned empty content: {obj}")
        return ""
    return content


# ── 訳文の検査(思考モデルの漏れ・文字化け対策) ────────────────────────────

_CJK_RE = re.compile(r"[\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\uff66-\uff9f]")
# BOM / ゼロ幅 / 制御文字。PowerPoint や一部ビューアで □ に化ける。
_INVISIBLE_RE = re.compile(r"[\ufeff\u200b-\u200f\u2060\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def sanitize_translation(text: str) -> str:
    """訳文から BOM・ゼロ幅・制御文字を取り除く。"""
    return _INVISIBLE_RE.sub("", text or "").strip()


def is_bad_ja_to_en(src: str, out: str) -> bool:
    """日→英の訳文として受け入れられないか。

    原文に日本語(漢字/かな)があるのに訳文にも CJK 文字が残っている場合は、
    未翻訳・思考文の漏れ・中国語混入(例: 受託→受托)のいずれかなので拒否する。
    原文と全く同じ(数字・記号のみ等で翻訳不要と判断された)場合は許容する。
    """
    out = out or ""
    if not out.strip():
        return True
    if out.strip() == (src or "").strip():
        return False
    if not _CJK_RE.search(src or ""):
        return False
    return bool(_CJK_RE.search(out))


# ── PPTX batch RID translation ────────────────────────────────────────────────

PPTX_RID_TRANSLATE_SYSTEM_PROMPT = (
    "You are a professional subtitle translator.\n"
    "Translate the following Japanese text lines into concise, natural English.\n"
    "Each line is prefixed with 'RID<id>' — preserve these RIDs in your output.\n"
    "Output ONLY the translated lines. Do not add explanations or formatting.\n"
)

# コード制御の出力フォーマット指示。prompts/pptx_translate_en.txt を使う場合でも
# 解析(1行 = 'RID<番号>: 訳文')が壊れないよう、末尾に必ず付加する。
_PPTX_RID_FORMAT_ENFORCE = (
    "\n\n【OUTPUT FORMAT — strict, overrides any format described above】\n"
    "Output exactly one line per input line as 'RID<number>: <English translation>', "
    "keeping the same RID numbers and order. Do NOT use '[RID:...]' blocks, "
    "line breaks inside a translation, commentary, or blank lines."
)


@dataclass
class PromptRecord:
    """A text snippet assigned a sequential RID for batch translation."""
    rid: int = 0
    record: str = ""
    translated: Optional[str] = None


def translate_pptx_rid_batch(
    records: List[PromptRecord],
    *,
    model_name: str,
    base_url: str,
    chunk_size: int = 20,
    callback: callable = None,
) -> List[PromptRecord]:
    """
    Translate PPTX text records in batch via Ollama.

    Uses a prompt template like:
        RID1: <original_text>
        RID2: <original_text>
        ...

    And expects output like:
        RID1: <translated_text>
        RID2: <translated_text>
        ...

    Returns the records list with `translated` populated.
    
    Args:
        records: List of PromptRecord to translate.
        model_name: Ollama model name.
        base_url: Ollama base URL.
        chunk_size: Number of records to translate per batch.
        callback: Optional callable(current: int, total: int, chunk: list) for progress updates.
    """
    from translate_prism.core.prompt_loader import load_prompt
    # prompts/pptx_translate_en.txt をベースに、コード側で出力フォーマットを強制付加。
    system_prompt = (
        load_prompt("pptx_translate_en.txt", PPTX_RID_TRANSLATE_SYSTEM_PROMPT)
        + _PPTX_RID_FORMAT_ENFORCE
    )

    total = max(len(records), 1)
    all_translated: List[PromptRecord] = []

    def _translate_chunk(sub: List[PromptRecord]) -> dict[int, str]:
        """1 チャンクを翻訳して {rid: 訳文} を返す(失敗時は例外を送出)。"""
        user_text = "\n".join(f"RID{r.rid}: {r.record}" for r in sub)
        kwargs: Dict[str, Any] = dict(
            system_prompt=system_prompt,
            user_prompt=user_text,
            model_name=model_name,
            base_url=base_url,
            timeout=_PPTX_CALL_TIMEOUT,
            options={"temperature": 0, "num_predict": _PPTX_NUM_PREDICT},
        )
        # 未設定ならモデル既定(思考モデルは思考ON)。env で明示指定も可能。
        if _PPTX_THINK is not None:
            kwargs["think"] = _PPTX_THINK

        result = ollama_chat(**kwargs)

        # Parse returned lines: "RID<N>: <translation>"
        parsed: dict[int, str] = {}
        for line in result.strip().split("\n"):
            if ":" not in line:
                continue
            rid_part, _, trans_text = line.partition(":")
            rid_str = rid_part.strip().replace("RID", "").strip()
            try:
                parsed[int(rid_str)] = sanitize_translation(trans_text)
            except ValueError:
                continue
        return parsed

    def _translate_single(r: PromptRecord) -> Optional[str]:
        """1 件だけ思考 OFF で訳し直す。失敗・CJK 残存なら None。"""
        try:
            out = sanitize_translation(ollama_chat(
                system_prompt=system_prompt,
                user_prompt=f"RID{r.rid}: {r.record}",
                model_name=model_name,
                base_url=base_url,
                timeout=_PPTX_CALL_TIMEOUT,
                think=False,
                options={"temperature": 0, "num_predict": _SRT_SINGLE_NUM_PREDICT},
            ))
        except Exception as exc:  # noqa: BLE001
            print(f"[WARN] PPTX single retry failed RID{r.rid}: {exc}")
            return None
        line = out.strip().split("\n")[0] if out else ""
        _, _, body = line.partition(":") if line.upper().startswith("RID") else ("", "", line)
        body = body.strip()
        return None if is_bad_ja_to_en(r.record, body) else body

    def _translate_with_retry(sub: List[PromptRecord], depth: int = 0) -> dict[int, str]:
        """チャンクを翻訳。例外だけでなく「応答は来たが解析できた RID が少なすぎる」
        場合も失敗とみなし、半分に割って再試行する。

        思考モデルの書式ドリフトや途中切れで RID が 0 件しか解析できないと、
        以前は例外にならず**そのチャンク丸ごと原文維持**になっていた(未翻訳の主因)。
        小さく割り直すと書式が安定して解析できることが多い。
        """
        expected = [r.rid for r in sub]
        try:
            parsed = _translate_chunk(sub)
        except Exception as exc:  # noqa: BLE001
            print(f"[WARN] PPTX chunk (size {len(sub)}) error: {exc}")
            parsed = {}

        got = sum(1 for rid in expected if (parsed.get(rid) or "").strip())
        # 十分に取れた / これ以上割れない / 深すぎ → 確定(足りない分は原文維持)
        if got >= len(expected) * _PPTX_MIN_PARSE_RATIO or len(sub) <= 1 or depth >= 5:
            if got < len(expected):
                print(f"[WARN] PPTX: {len(expected) - got}/{len(expected)} 件が"
                      f"未解析のため原文維持")
            return parsed

        # 取りこぼしが多い → 半分に割って再試行(部分的に取れた分は残す)
        print(f"[WARN] PPTX chunk under-parsed ({got}/{len(expected)}); "
              f"splitting and retrying")
        mid = len(sub) // 2
        merged = dict(parsed)
        for part in (sub[:mid], sub[mid:]):
            if part:
                merged.update(_translate_with_retry(part, depth + 1))
        return merged

    for i in range(0, len(records), chunk_size):
        chunk = records[i:i + chunk_size]

        if callback:
            callback(i, total, chunk)

        translated_map = _translate_with_retry(chunk)

        for r in chunk:
            out = translated_map.get(r.rid)
            if out is not None and is_bad_ja_to_en(r.record, out):
                # 思考文の漏れ・中国語混入・未翻訳 → 思考 OFF で 1 件だけ再試行。
                # それでも駄目なら原文維持(中国語の簡体字は日本語フォントで □ になるため、
                # 変な訳文を書き込むより原文のままの方が安全)。
                print(f"[WARN] PPTX RID{r.rid}: CJK remained in translation, retrying: {out[:60]!r}")
                out = _translate_single(r)
                if out is None:
                    print(f"[WARN] PPTX RID{r.rid}: retry failed, keeping source text")
            r.translated = out if out is not None else r.record

        all_translated.extend(chunk)

    return all_translated
