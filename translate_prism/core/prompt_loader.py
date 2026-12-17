"""prompts/*.txt を読み込む共通ヘルパー.

各ステップのプロンプトを `prompts/` のテキストファイルで管理できるようにする。
ファイルが存在すればその内容を使い、無ければコード側のフォールバックを使う。
出力フォーマット(RID 形式や strict SRT など、解析に必須の部分)は
呼び出し側でコード制御の指示として付加するため、ファイル編集で解析が壊れない。
"""

from __future__ import annotations

import logging
from pathlib import Path

logger = logging.getLogger(__name__)

# core/ の親 = パッケージルート (translate_prism/) 直下の prompts/
_PROMPTS_DIR = Path(__file__).resolve().parent.parent / "prompts"


def prompts_dir() -> Path:
    """prompts/ ディレクトリの絶対パスを返す。"""
    return _PROMPTS_DIR


def load_prompt(name: str, fallback: str = "") -> str:
    """prompts/<name> を読み込む。

    ファイルが存在し中身が空でなければ、その内容(前後空白を除去)を返す。
    見つからない・読めない・空の場合は fallback を返す。

    Args:
        name: prompts/ 配下のファイル名 (例: "srt_restructure.txt")
        fallback: ファイルが使えないときに使うプロンプト文字列

    Returns:
        使用するプロンプト文字列
    """
    path = _PROMPTS_DIR / name
    try:
        if path.exists():
            text = path.read_text(encoding="utf-8").strip()
            if text:
                return text
            logger.warning("prompt file is empty, using fallback: %s", path)
    except Exception as exc:  # noqa: BLE001
        logger.warning("failed to load prompt file %s: %s", path, exc)
    return fallback
