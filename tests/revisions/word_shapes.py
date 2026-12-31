"""What a document's paragraphs hold, a line each, to compare a resolved copy with Word's save of the same. Not a test.

Of ``word/document.xml`` alone, read with lxml and no model of this package::

    to {«REF tab1»|Table 1} and
    cell:text /jc=center
    box:one /ind /mark=ins

``{``, ``|`` and ``}`` are a complex field's begin, separate and end, and
``«...»`` its code, with its spaces trimmed. A tracked run stands in
``[ins ...]`` or ``[del ...]``. Runs are not told apart, nor are markers,
ids, dates or rsids, which Word's save rewrites.
"""

from __future__ import annotations

import io
import zipfile
from typing import Any

from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_FIELD = {"begin": "{", "separate": "|", "end": "}"}
_PLACES = {"tc": "cell:", "sdtContent": "sdt:", "txbxContent": "box:"}


def shape(document: Any) -> list[str]:
    """The lines of a ``.docx``: a path, or its bytes."""
    with zipfile.ZipFile(io.BytesIO(document) if isinstance(document, bytes) else document) as package:
        root = etree.fromstring(package.read("word/document.xml"))
    out: list[str] = []
    _blocks(root.find(f"{W}body"), "", out)
    return out


def _blocks(node: Any, at: str, out: list[str]) -> None:
    for child in node:
        if child.tag == f"{W}p":
            boxes: list[Any] = []
            text: list[str] = []
            _runs(child, text, boxes)
            out.append(at + "".join(text).replace("»«", " ") + _properties(child.find(f"{W}pPr")))
            for box in boxes:
                _blocks(box, at + "box:", out)
        elif isinstance(child.tag, str) and child.tag.startswith(W):
            _blocks(child, at + _PLACES.get(child.tag[len(W) :], ""), out)


def _runs(node: Any, text: list[str], boxes: list[Any]) -> None:
    for child in node:
        local = etree.QName(child).localname if isinstance(child.tag, str) else ""
        if local == "txbxContent":
            boxes.append(child)
        elif local in ("t", "delText"):
            text.append(child.text or "")
        elif local in ("instrText", "delInstrText"):
            text.append(f"«{(child.text or '').strip()}»")
        elif local == "fldChar":
            text.append(_FIELD[child.get(f"{W}fldCharType")])
        elif local in ("ins", "del"):
            text.append(f"[{local} ")
            _runs(child, text, boxes)
            text.append("]")
        elif local not in ("pPr", "Fallback"):
            _runs(child, text, boxes)


def _properties(p_pr: Any) -> str:
    if p_pr is None:
        return ""
    out = ""
    jc = p_pr.find(f"{W}jc")
    if jc is not None:
        out += f" /jc={jc.get(f'{W}val')}"
    if p_pr.find(f"{W}ind") is not None:
        out += " /ind"
    for kind in ("ins", "del"):
        if p_pr.find(f"{W}rPr/{W}{kind}") is not None:
            out += f" /mark={kind}"
    return out
