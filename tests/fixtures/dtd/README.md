# A document type declaration in a part, and Word's reading of it

CR-031 section 14's oracle (`tests/openpackaging/test_dtd.py`; WD REQ-801).

**Copied unedited** on 2026-11-10 from the Word bridge's share, `bridge/portfolio/`. Each file is from the `-a` run of
one job of the portfolio's `dtd-word-check` round (10 November 2026, Word 16.0.20326.20232). Each input ran twice, and
the two runs' inputs and text saves agree. The round's control job for another round, `dtd-mu-control`, isn't copied.

**The control** holds every part a DOCTYPE could stand in. Each part carries a value that Word's save shows if the
part was read:

| Part | The value |
|---|---|
| the main part | `DTD_BEGIN`, `Case dtd-NN`, `TARGET TEXT`, `DTD_END` |
| styles | `StyleOne`, which centres `TARGET TEXT` |
| settings | `w:defaultTabStop` 1440 (Word's default is 720) |
| a header | `HEADER_TEXT` |
| the core properties | `dc:title` `CORE_TITLE` |
| a custom XML store | `STORE_VALUE` |

Each other file puts one DOCTYPE in one part, the rest as the control.

| File | Part | DOCTYPE | Word |
|---|---|---|---|
| `dtd-00-control` | none | none | Opens silent; every value shown |
| `dtd-01-document-bare` | `word/document.xml` | `<!DOCTYPE w:document>` | Won't open it |
| `dtd-02-document-empty-subset` | `word/document.xml` | `<!DOCTYPE w:document []>` | Won't open it |
| `dtd-03-document-element-declaration` | `word/document.xml` | `<!DOCTYPE w:document [<!ELEMENT w:document ANY>]>` | Won't open it |
| `dtd-04-document-attribute-default` | `word/document.xml` | `<!DOCTYPE w:document [<!ATTLIST w:b w:val CDATA "0">]>`, over a run in `<w:b/>` | Won't open it |
| `dtd-05-document-entity-unused` | `word/document.xml` | `<!DOCTYPE w:document [<!ENTITY bp "ENTITY_EXPANDED">]>` | Won't open it |
| `dtd-06-document-entity-used` | `word/document.xml` | the same, `DTD_BEGIN &bp;` in the text | Won't open it |
| `dtd-07-document-external-dtd` | `word/document.xml` | `<!DOCTYPE w:document SYSTEM "http://example.invalid/wordprocessingml.dtd">`, the declaration without `standalone` | Won't open it |
| `dtd-10-styles-bare` | `word/styles.xml` | `<!DOCTYPE w:styles>` | Repairs; the styles read as absent: no `StyleOne` in the save, `TARGET TEXT` not centred |
| `dtd-11-styles-entity-used` | `word/styles.xml` | `<!DOCTYPE w:styles [<!ENTITY jc "center">]>`, `StyleOne`'s `w:jc w:val="&jc;"` | Repairs; as `dtd-10` |
| `dtd-12-settings-bare` | `word/settings.xml` | `<!DOCTYPE w:settings>` | Repairs; the settings read as absent: `w:defaultTabStop` 720 in the save |
| `dtd-13-header-bare` | `word/header1.xml` | `<!DOCTYPE w:hdr>` | Won't open it |
| `dtd-14-core-bare` | `docProps/core.xml` | `<!DOCTYPE cp:coreProperties>` | Repairs; no title in the save |
| `dtd-15-store-bare` | `customXml/item1.xml` | `<!DOCTYPE root>` | Repairs; the store dropped from the save |
| `dtd-16-content-types-bare` | `[Content_Types].xml` | `<!DOCTYPE Types>` | Prompts for a repair, then won't open it |
| `dtd-17-package-rels-bare` | `_rels/.rels` | `<!DOCTYPE Relationships>` | Prompts for a repair, then won't open it |
| `dtd-18-document-rels-bare` | `word/_rels/document.xml.rels` | `<!DOCTYPE Relationships>` | Repairs; every relationship lost: no styles, settings, header or store in the save |
| `*-word365.docx` | | | Word's save of each file it opened |
| `*-word365.txt` | | | Word's text save of each, the header's text after the body's |

So any DOCTYPE makes a part read as one not well formed, whatever the DOCTYPE holds. The family's not-well-formed parts
read the same way (`../broken-part/`).

**Word's dialogs**, quoted once:
- Where Word won't open the file: "Word experienced an error trying to open the file. Try these suggestions. * Check
  the file permissions for the document or drive. * Make sure there is sufficient free memory and disk space. * Open
  the file with the Text Recovery converter." Nothing in it names the DTD.
- Where it repairs: "Word found unreadable content in <file>. Do you want to recover the contents of this document? If
  you trust the source of this document, click Yes." The round answered Yes.
- For the styles and settings files, Word then lists its repairs: "Errors were detected in this file, but Word was
  able to open the file by making the repairs listed below. Save the file to make the repairs permanent."
- `dtd-16` and `dtd-17` show the repair prompt and then the error.

Each job opened its input twice, once for each save, so each prompt shows twice in the run's record.

`SHA1SUMS` holds every file here but this README.
