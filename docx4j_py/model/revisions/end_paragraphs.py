"""A paragraph whose mark was taken away and that joined nothing, judged once the rest is resolved. CR-010 section 16.

docx4j's ``EndParagraphs`` (``2ad9245bb``, its CR-043 section 19), and a second
case of its own kind. What is left of such a paragraph is known only when every
change in it is resolved, and its mark, listed after its runs, is resolved
before them.

* **The last paragraph of a body or a text box, its inserted mark rejected**
  (docx4j-core-ts's round ``core-ts-last-mark``, Word 16.0.20326.20440, 31
  December 2026): with nothing left in it Word takes it away, after a paragraph
  or, in the body, a table; with text left it stays, with no paragraph
  properties. A table cell and a content control keep one empty paragraph. Not
  measured, and left as they were: a note, a comment, a header or footer, a
  deleted mark accepted, and a paragraph after anything else.
* **An emptied paragraph with a table or a block control next**, which goes
  (check 54 case 9; ``_no_paragraph_next``'s first rule), where it was emptied
  after its mark was resolved: an empty paragraph was left there.
"""

from __future__ import annotations

from typing import Any

from docx4j_py.model.revisions import trees

__all__ = ["can_go_after", "ends_story", "settle"]


def ends_story(p: Any) -> bool:
    """Whether the paragraph is directly in a body or a text box, and ends no section of its own."""
    if not isinstance(getattr(p, "parent", None), (trees.cls("Body"), trees.cls("CTTxbxContent"))):
        return False
    return p.p_pr is None or p.p_pr.sect_pr is None


def can_go_after(before: Any, p: Any) -> bool:
    """Whether the emptied paragraph goes when `before` is the block before it: something must be left that can be last."""
    if isinstance(before, trees.cls("P")):
        return True
    return isinstance(before, trees.cls("Tbl")) and isinstance(p.parent, trees.cls("Body"))


def settle(p: Any, inserted: bool, removals: Any, story: Any) -> None:
    """Judge one, everything else being resolved. `inserted`: it was an insertion rejected that took its mark away."""
    from docx4j_py.model.revisions.resolver import _as_word_reads, _is_marker

    container = trees.list_of(getattr(p, "parent", None))
    at = trees.index_of(container, p)
    if at < 0:
        return
    emptied = all(_is_marker(item) for item in p.content)
    following = next((item for item in container[at + 1 :] if not _is_marker(item)), None)
    if following is not None:
        block = _as_word_reads(following)
        if emptied and (isinstance(block, trees.cls("Tbl")) or (block is not None and trees.is_holder(block))):
            if p.p_pr is not None:
                removals.discard(story, p.p_pr)
            del container[at]
        return
    if not inserted or not ends_story(p):
        return
    before = next((item for item in reversed(container[:at]) if not _is_marker(item)), None)
    if emptied and not can_go_after(before, p):
        return
    if p.p_pr is not None:
        removals.discard(story, p.p_pr)
    if not emptied:
        p.p_pr = None
        return
    # the range markers it held, a bookmark's or a comment's end, stay where they stood
    markers = list(p.content)
    p.content.clear()
    del container[at]
    if isinstance(before, trees.cls("P")):
        trees.splice(before.content, len(before.content), 0, markers)
    else:
        trees.splice(container, at, 0, markers)
