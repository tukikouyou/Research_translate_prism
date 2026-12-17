"""書き戻し前の前処理: 他の環境に無いフォントを一般的なフォントへ置き換える.

背景: macOS 専用フォント(ヒラギノ等)がテーマや run に指定された PPTX を
そのフォントが無い環境(Windows 等)の PowerPoint で PDF/画像に書き出すと、
代替フォントの埋め込みが壊れて文字化け(□ や無関係な文字)になることがある。
訳文は欧文なので、欧文用フォント(latin)が該当フォントのままだと英語の文字まで化ける。

対象: テーマ(majorFont / minorFont)、スライド・レイアウト・マスター内の
a:latin / a:ea / a:cs / a:sym / a:buFont の typeface。
"+mn-lt" などのテーマ参照や、置換規則に一致しないフォントは変更しない。
"""

from __future__ import annotations

import logging
import re
from typing import Any, Iterable

from lxml import etree

logger = logging.getLogger(__name__)

_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

# (フォント名の正規表現, 欧文用の置換先, 和文用の置換先)
DEFAULT_FONT_FALLBACKS: tuple[tuple[str, str, str], ...] = (
    (r"ヒラギノ|Hiragino|^Osaka", "Arial", "游ゴシック"),
)

_LATIN_TAGS = {"latin", "cs", "sym", "buFont"}
_EA_TAGS = {"ea", "font"}
_STALE_ATTRS = ("panose", "pitchFamily", "charset")


def _replace_in_tree(root: Any, rules: list[tuple[Any, str, str]], counts: dict[str, int]) -> int:
    n = 0
    for el in root.iter():
        if not isinstance(el.tag, str) or not el.tag.startswith(_A):
            continue
        local = el.tag[len(_A):]
        if local not in _LATIN_TAGS and local not in _EA_TAGS:
            continue
        face = el.get("typeface")
        if not face or face.startswith("+"):
            continue
        for pat, latin, ea in rules:
            if pat.search(face):
                el.set("typeface", latin if local in _LATIN_TAGS else ea)
                for a in _STALE_ATTRS:
                    if a in el.attrib:
                        del el.attrib[a]
                counts[face] = counts.get(face, 0) + 1
                n += 1
                break
    return n


def normalize_fonts(
    prs: Any,
    fallbacks: Iterable[tuple[str, str, str]] = DEFAULT_FONT_FALLBACKS,
) -> dict[str, int]:
    """prs 内の「他環境に無いフォント」を置き換える。戻り値は {元のフォント名: 置換箇所数}."""
    rules = [(re.compile(p), latin, ea) for p, latin, ea in fallbacks]
    counts: dict[str, int] = {}
    if not rules:
        return counts
    for part in prs.part.package.iter_parts():
        name = str(part.partname)
        try:
            if re.search(r"/ppt/(slides|slideLayouts|slideMasters)/[^/]+\.xml$", name):
                _replace_in_tree(part._element, rules, counts)
            elif re.search(r"/ppt/theme/[^/]+\.xml$", name):
                root = etree.fromstring(part.blob)
                if _replace_in_tree(root, rules, counts):
                    part._blob = etree.tostring(
                        root, xml_declaration=True, encoding="UTF-8", standalone=True)
        except Exception:
            logger.warning("font normalization failed for %s", name, exc_info=True)
    if counts:
        logger.info("フォント置換: %s", counts)
    return counts
