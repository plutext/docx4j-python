# A relationships part in a wrong namespace, and Word's reading of it

CR-033 Phase C's oracle (`tests/openpackaging/test_relationships_namespace.py`; WD REQ-207 and section 8's NOTE).

**Copied unedited** on 2026-11-09 from the Word bridge's share, `bridge/portfolio/`, the `-a` run of each job of the
portfolio's `rels-namespace` round (7 November 2026, read by docx4j; Word 16.0.20326.20232). Each input ran twice, and
the two runs' inputs and text saves agree.

| Files | What they hold | Word |
|---|---|---|
| `rn-00-control-plain` | A paragraph in a style, the relationships right | Opens silent |
| `rn-01-control-rich` | Also a header and a footnote | Opens silent |
| `rn-02-plain-wrong` | `word/_rels/document.xml.rels`, root and children in `urn:docx4j:wrong` | Repairs; reads it as `rn-00` |
| `rn-03-rich-wrong` | The same, in the rich document | Repairs; reads it as `rn-01` |
| `rn-04-plain-no-namespace` | Root and children in no namespace | Repairs; reads it as `rn-00` |
| `rn-05-plain-root-wrong` | The root alone in a wrong namespace | Repairs; reads it as `rn-00` |
| `rn-06-plain-children-wrong` | The children alone | Repairs; reads it as `rn-00` |
| `rn-07-plain-one-wrong` | One child of two | Repairs; reads it as `rn-00` |
| `rn-08-rich-no-part` | The rich document with no `document.xml.rels` at all | Repairs; its save keeps neither the header nor the style |
| `rn-09-package-rels-wrong` | `_rels/.rels` in a wrong namespace | Repairs; reads it as `rn-00` |
| `*-word365.docx` | Word's save of each | |
| `*-word365.txt` | Word's text save | |

Word's prompt for each repaired file is "Word found unreadable content in ... Do you want to recover the contents of
this document?". `rn-08` is the orphan rule, not this round's question: this package reads only what the package
relationships reach, as Word does. `SHA1SUMS` holds every file here.
