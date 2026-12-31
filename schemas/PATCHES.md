# Patches to the schema copy

`schemas/` is docx4j's `xsd/` tree — the 95-file transitive closure of `wml/wml.xsd`, plus
`relationships.xsd` and `docProps/` (CR-002 section 9), the five VML schemas in `vml/` (CR-012
Phase C, [below](#the-vml-schemas-cr-012-phase-c)), docx4j's own `wml/wml__ROOT.xsd` (kept
from the first copy, referenced by nothing here) and `docx4j_python__ROOT.xsd`, which is not
a docx4j schema at all but the one entry point `codegen/generate.sh` hands the generator — copied
verbatim except for the patches listed here. Every patch is marked in the XSD by a
comment beginning `docx4j-python:` on the line before it, so
`grep -rn 'docx4j-python' schemas/` finds all of them and a re-copy from docx4j can be
re-patched mechanically.

**`shared/shared-math-2ed.xsd` alone is from docx4j commit `28b5a4e91` (2026-12-20, copied for CR-050 on 2027-01-01, verbatim, no patch):** `EG_MathRunTrackChangeContent` takes `EG_MathRunTrackChanges`, a `w:ins` or `w:del` inside a math run's own, three lines and docx4j's only change to the file since the previous copy. **`wml/wml.xsd` alone is from docx4j commit `46c727bf8` (2026-10-24, refreshed for CR-018 Phase A, [below](#wmlwmlxsd-refreshed-from-docx4j-46c727bf8-cr-018-phase-a)): docx4j's #697 and CR-059 corrected its on/off attribute defaults, and nothing else in `xsd/` changed between the two commits.** **The copy is from docx4j commit `2853b7280` (2026-10-21, refreshed for CR-012 Phase A; its section 9 lists every docx4j change to the closure since the previous copy, and how each was checked).** The closure is the same 103 files: docx4j's CR-051 phase 1 (`1cff2cd5c`) admits `mc:AlternateContent` in `EG_ContentBlockContent`, `EG_ContentRowContent` and `EG_ContentCellContent` (`wml/wml.xsd`), `dae2dfc8b` declares `CT_Settings`' `w14:docId` before `w15:chartTrackingRefBased` (which retires patch 4), `8e8f6ea83` makes `a:graphicData`'s wildcard `lax` (`dml/dml-graphicalObject.xsd`; no generated change, the generator writing `process_contents` only for `skip`), and `409aade38` renames docx4j 17.1.1 to 17.2.0 in comments across `wml.xsd`, `dml-chart.xsd`, `dml-spreadsheetDrawing.xsd`, `dml-textParagraph.xsd`, the mce schema and `oart14docprop.xsd`. VML (`acd0defc9`, docx4j CR-048) and the other changed files (digital signatures, FOP, SpreadsheetML, the bibliography) are outside the closure and not copied. The previous copy was from docx4j commit `c363a969f` (2026-09-20; three files --- `shared/shared-math-2ed.xsd`, `dml/dml-textCharacter.xsd`, `odrawxml/office_drawing_2017_03_chart_.xsd`, docx4j's CR-025 and its c16r3 fix --- copied on top of the `58cce65a8` refresh the same day, CR-001 section 14.11; none of the three carries a patch). One more file has been copied since: `odrawxml/office_drawing_2014_chartex.xsd`, from docx4j `14fcb2f4e` (2026-10-15, docx4j CR-040 phases 1 and 2, CR-001 section 14.12; first copied from `28bdf831c` the day before). It carries docx4j's own two corrections, each commented in place: a histogram's `cx:binSize` and `cx:binCount` are bound as Excel writes them, with a `val` attribute, and `CT_ExternalData`'s `autoUpdate` is bound in the chartex namespace (`form="qualified"`), as Word and PowerPoint write it. Those are docx4j's departures from [MS-ODRAWXML], not patches of this repository's.** It was first taken at `6b8048aab`
(2026-09-05, 90 files in the WML closure) and refreshed on 2026-09-20 (CR-001 section 14.10):
docx4j's CR-018, CR-021 phase 2, CR-023 and CR-024 and the lax mce wildcards changed nine files
of the closure (`wml/wml.xsd`, `wml/w14_word_2010_wordml.xsd`, `wml/w15_word_2012_wordml.xsd`,
`dml/dml-chart.xsd`, `dml/dml-documentProperties.xsd`, `dml/dml-spreadsheetDrawing.xsd`,
`dml/dml-textParagraph.xsd`, `mce/markup-compatibility-2006-MINIMAL.xsd`,
`odrawxml/oart14docprop.xsd`) and added five that `wml/wml.xsd` now imports (`wml/w15symex.xsd`,
`wml/w16cid.xsd`, `wml/w16du.xsd`, `wml/w16sdtdh.xsd`, `wml/w16sdtfl.xsd`, docx4j's CR-023).
Line endings are docx4j's: four files docx4j normalised to LF came across as LF
(`dml-textParagraph`, the mce schema, `oart14docprop`, `w15_word_2012_wordml`), and two the first
copy had normalised itself went back to docx4j's CRLF (`customXml/shared-customXmlSchemaProperties.xsd`,
`dml/dml-stylesheet.xsd`), which is why their diffs at the refresh are whole-file. `cei.xsd`,
`w16cex.xsd` and `w16.xsd` exist in docx4j's `xsd/wml/` but are outside `wml.xsd`'s closure (bound
through docx4j's `ROOT.xsd`) and are not copied; SML (`xsd/xlsx`, `sml`) is CR-001 Phase D's.

Nothing else is changed. In particular `default="..."` is **not** stripped — the schema
default is kept and the generator's `<SchemaDefaults>metadata</SchemaDefaults>` option puts
it in the field metadata instead of the field default (CR-001 section 7).

## The VML schemas (CR-012 Phase C)

**Copied 2026-10-22 from docx4j `2853b7280`, the commit the rest of the copy is at, verbatim and
with no patch.** The five files of docx4j's `xsd/vml/` that `vml-main.xsd`'s imports reach:

| file | namespace | blob at `2853b7280` |
| --- | --- | --- |
| `vml/vml-main.xsd` | `urn:schemas-microsoft-com:vml` (`v:`) | `254eb6715bf4` |
| `vml/vml-officedrawing.xsd` | `urn:schemas-microsoft-com:office:office` (`o:`) | `a5121ecb6314` |
| `vml/vml-wordprocessingdrawing.xsd` | `urn:schemas-microsoft-com:office:word` (`w10:`) | `e37ebdaab1d9` |
| `vml/vml-spreadsheetDrawing.xsd` | `urn:schemas-microsoft-com:office:excel` (`x:`, `xvml` in the prefix table) | `01b97c2e6089` |
| `vml/vml-presentationDrawing.xsd` | `urn:schemas-microsoft-com:office:powerpoint` (`pvml`) | `444510777771` |

* **The checks.** Each file was taken with `git -C ../docx4j show 2853b7280:xsd/vml/<file>`,
  never from docx4j's working tree, and its `git hash-object` here equals its blob at
  `2853b7280` and at `acd0defc9` (docx4j CR-048, which added `w14:anchorId` to
  `AG_AllCoreAttributes` and `o:gfxdata` to the nine shape types that lacked it):
  `git log acd0defc9..2853b7280 -- xsd/vml` is empty, and `acd0defc9` is an ancestor. Line endings
  are docx4j's (CRLF, `vml-main.xsd`'s CR-048 lines LF), each file starts with docx4j's UTF-8 BOM,
  and this repository has no `.gitattributes`, so the files are stored byte for byte.
* **Reached from `docx4j_python__ROOT.xsd`**, which imports all five. `vml-main.xsd` imports
  `../wml/w14_word_2010_wordml.xsd`, `../wml/wml.xsd` and `../shared/shared-relationshipReference.xsd`,
  all three already in the copy, and the four other VML schemas; `vml-officedrawing.xsd` imports
  `vml-main.xsd` back. `wml/wml.xsd` imports none of them: `CT_Picture`'s and `CT_Object`'s lax
  wildcards name the VML and `o:` namespaces without an import, which is why the copy had no VML
  until now.
* **Not copied: `vml/vml__ROOT.xsd`.** It declares a vmlDrawing part's root, `<xml>` in no
  namespace (docx4j CR-026). That part is SpreadsheetML's and PresentationML's (CR-001 Phase D,
  CR-002 Phase C); WordprocessingML never holds one. Nor `vml/README.txt`.
* **No patch.** The generator takes every construct (no new fork item for the generator), nothing
  is skipped over the 422-document survey (CR-012 section 12), and VML's booleans are
  `ST_TrueFalse`, a string enumeration (`t`, `f`, `true`, `false`), whose values are written as read.
  The two VML values the converter would have spelled otherwise, `o:spt` (`xsd:float`) and
  `o:gfxdata` (`xsd:base64Binary`), keep their source spelling through the fork's
  `ParserConfig(lexical_types=)` (stage 12, item 28), not by a patch: the types stay docx4j's.
* `grep -ro 'docx4j-python' schemas --include='*.xsd'` still finds 26 matches: the VML files carry
  none. (28 since patches 6 and 7, 30 since patch 8, 33 since patch 9 and 34 since patch 10, none of which is in the VML files.)

## `wml/wml.xsd` refreshed from docx4j `46c727bf8` (CR-018 Phase A)

**Refreshed 2026-10-24 from docx4j `46c727bf8`** (CR-059 phase 2, "the CR is complete"; it changes no
schema itself). `git -C ../docx4j log 2853b7280..46c727bf8 -- xsd` lists two commits, and both
change only `wml/wml.xsd`:

| commit | docx4j's change | checked |
| --- | --- | --- |
| `77ba784d6` | #697: `w:fldChar`'s and `w:fldSimple`'s `fldLock` and `dirty`, and `w:documentProtection`'s `enforcement`, `default="false"` where docx4j's 2008 conversion (`6cbe2e057`) wrote `"true"` | regenerated: `FldChar`, `CTSimpleField`, `CTDocProtect` |
| `ac97b56c5` | CR-059 phases 0 and 1: 25 more on/off attributes `default="false"` (borders' `shadow` and `frame`, `w:eastAsianLayout`'s three, `w:framePr`'s `anchorLock`, `nlCheck`, `w:documentProtection`'s `formatting`, every hyperlink's `history`, `customMarkFollows`, `recommended`, `tentative`, `null`, `legacy`, `subsetted`, `w:docPart`'s `all` and `decorated`, `w:style`'s `customStyle`, `w:latentStyles`' three `def*`, `w:caption`'s `chapNum` and `noLabel`, `w:cols`' `sep`, `w:text`'s `multiLine`); 10 with no default (`w:lsdException`'s `locked`, `semiHidden`, `unhideWhenUsed`; `w:revisionView`'s five; `w:spacing`'s `beforeAutospacing` and `afterAutospacing`); `w:cols`' `equalWidth` kept `"true"` | regenerated, below |

* **The procedure.** `git -C ../docx4j diff 2853b7280 46c727bf8 -- xsd/wml/wml.xsd | patch -p3
  schemas/wml/wml.xsd`: 29 hunks, every one clean, at offsets of 31 to 66 lines (the patches'
  lines above them). Nothing was taken from docx4j's working tree.
* **The patches are unchanged.** The lines by which the copy now differs from docx4j's blob at
  `46c727bf8` (`0915b7fb4292`) are exactly the lines by which it differed from docx4j's at
  `2853b7280` (both `diff`s, line numbers aside, compared equal): the 17 markers of `wml.xsd`
  (patch 1's, patch 2's 13 part roots, patch 3's two and patch 6's) and their hunks. `grep -ro 'docx4j-python'
  schemas --include='*.xsd'` still finds 28.
* **What regenerated.** `codegen/generate.sh` changed only `docx4j_py/wml/__init__.py`, and only
  `schema_default` metadata: 36 fields (counted with the classes that inherit them) from `"true"`
  to `"false"`, 8 `"true"` and 2 `"false"` gone, 76 lines in all. The `wml` classes' fields
  declaring a default go from 62 to 52 (counted as `dataclasses.fields` sees them). No type, no
  name and no `el` table changed; the module count is 298. `generate.sh --check` is byte identical.
* **No answer moves.** Nothing reads a schema default until CR-018 Phase C's `effective()`
  (`docx4j_py/model/values.py`); `tests/test_schema_defaults.py` holds the model's `w` defaults to
  the copy's and the copy's to docx4j's at `46c727bf8`, so the next refresh is checked
  mechanically.
* **Not taken: docx4j's later `wml.xsd` commits.** `893658f68` (CR-060 phase 1) and `1d1b824a9`
  (CR-060 phase 4) bind docx4j's `OnOffAdapter` and `UnderlineValueAdapter` with 47 `annox`
  annotations and add revision-history and inline comments. They change no type and no default,
  and this package's reading of those values is CR-018's, in `docx4j_py`, not the schema's. A later
  refresh may take them verbatim; the generator ignores `xsd:appinfo`.

## 1. `CT_Dir` / `CT_Bdo`: anonymous types promoted (pre-existing, Phase A)

`wml/wml.xsd` line ~8631 and the two `xsd:complexType` declarations that follow.

`w:dir` and `w:bdo` were declared inside the recursive group `EG_ContentRunContent` with
anonymous `xsd:complexType`s that themselves reference `EG_PContent`. xsdata 26.2 fails with
`Error: Missing inner class` (`REPORT.md` section 2.1; deferred upstream report 2). The two
anonymous types are promoted to named `CT_Dir` and `CT_Bdo`; semantics are unchanged. XJC
accepts the original, so docx4j's own build is unaffected.

Its marker reads `docx4j-python patch:` rather than `docx4j-python:`; both match the grep.

**Status at the 2026-09-20 refresh: kept.** docx4j `58cce65a8` still declares the two anonymous
types inside the group.

## 2. `xsd:anyAttribute` on every part-root complexType (Phase B)

```xml
<!-- docx4j-python: part root; anyAttribute so mc:Ignorable and future
     root attributes survive the round trip (CR-001 section 7) -->
<xsd:anyAttribute namespace="##other" processContents="lax"/>
```

inserted as the last child of the complexType (XSD requires `anyAttribute` after all
`attribute` / `attributeGroup` declarations).

**Why.** A part root carries attributes the schema does not declare — `mc:Ignorable` above
all, and in future any `w16*` root attribute. xsdata drops an undeclared attribute silently
(`REPORT.md` 7.2 and 7.5); with the wildcard it maps them to an `other_attributes: dict`
field and round-trips them exactly. Ten of the corpus's fifty parts lost
`mc:Ignorable='w14 …'` on `/w:fonts` before this patch.

**Why `##other` and not `##any`.** `##other` is every namespace but the schema's own target
namespace, which is exactly the undeclared-attribute case (`mc:`, `w14:`, `w16se:`); it is
also the form `REPORT.md` 7.2 verified. `##any` would put the wildcard in competition with
the type's own declared attributes. Where the type already declares
`<xsd:attribute ref="mc:Ignorable"/>` the declared attribute still wins — a named attribute
use takes precedence over the wildcard — so `mc:Ignorable` stays a typed field and the
wildcard only catches the rest.

**Not stripped:** the existing `<xsd:attribute ref="mc:Ignorable" use="optional"/>`
declarations are left exactly where they were.

### The 21 part-root complexTypes patched

**Status at the 2026-09-20 refresh: all 21 kept.** docx4j's CR-018 and CR-023 declared
`mc:Ignorable` on six more of these roots (the last column), which makes `mc:Ignorable` a typed
field there as it already was on the others; the wildcard stays for every attribute the schema
does not declare (a future `w16*` root attribute), and docx4j added no `anyAttribute` of its own to
any of the 21. Each wildcard is re-inserted as the last child, after docx4j's new declaration.

| File | Type | Part | Had `mc:Ignorable` at `6b8048aab`? | At `58cce65a8`? |
|---|---|---|---|---|
| `wml/wml.xsd` | `w:document` (anonymous) | `word/document.xml` | yes | yes |
| `wml/wml.xsd` | `w:styles` (anonymous) | `word/styles.xml`, `stylesWithEffects.xml` | yes | yes |
| `wml/wml.xsd` | `w:numbering` (anonymous) | `word/numbering.xml` | yes | yes |
| `wml/wml.xsd` | `w:fonts` (anonymous) | `word/fontTable.xml` | **no** | yes (CR-023) |
| `wml/wml.xsd` | `w:comments` (anonymous) | `word/comments.xml` | **no** | yes (CR-018) |
| `wml/wml.xsd` | `w:hdr` (anonymous) | `word/headerN.xml` | yes | yes |
| `wml/wml.xsd` | `w:ftr` (anonymous) | `word/footerN.xml` | yes | yes |
| `wml/wml.xsd` | `w:glossaryDocument` (anonymous) | `word/glossary/document.xml` | **no** | yes (CR-023) |
| `wml/wml.xsd` | `CT_Settings` | `word/settings.xml` | yes | yes |
| `wml/wml.xsd` | `CT_WebSettings` | `word/webSettings.xml` | **no** | yes (CR-023) |
| `wml/wml.xsd` | `CT_Footnotes` | `word/footnotes.xml` | yes | yes |
| `wml/wml.xsd` | `CT_Endnotes` | `word/endnotes.xml` | yes | yes |
| `wml/wml.xsd` | `CT_Recipients` | mail-merge recipients part | **no** | no |
| `wml/w15_word_2012_wordml.xsd` | `CT_CommentsEx` | `word/commentsExtended.xml` | no | yes (CR-018) |
| `wml/w15_word_2012_wordml.xsd` | `CT_People` | `word/people.xml` | no | yes (CR-018) |
| `offmacro/office-word-2006-wordml.xsd` | `CT_VbaSuppData` | `word/vbaData.xml` | no | no |
| `offmacro/office-word-2006-wordml.xsd` | `CT_Tcg` | `word/attachedToolbars.bin` companion | no | no |
| `customXml/shared-customXmlSchemaProperties.xsd` | `sl:schemaLibrary` (anonymous) | custom XML schema library part | no | no |
| `dml/dml-stylesheet.xsd` | `a:theme` (anonymous) | `word/theme/themeN.xml` | no | no |
| `dml/dml-stylesheet.xsd` | `CT_BaseStylesOverride` | `a:themeOverride` part | no | no |
| `dml/dml-stylesheet.xsd` | `CT_EmptyElement` | `a:themeManager` part | no | no |

Deliberately **not** patched, though they are the types of global elements:

* `CT_Body`, `CT_TxbxContent`, `w:docDefaults`, `w:style`, `w:p`, `w:r`, … — they are never a
  part root, only content inside one.
* Everything in PML, SML and the chart/diagram namespaces — Phase D.

Known side effect: `CT_EmptyElement` is shared with `a:masterClrMapping` and
`a:overrideClrMapping`, which therefore also gain an `other_attributes` dict. It is lossless
and harmless, but it is the one patch that widens a type used outside a part root.

## Verification

* `lxml.etree.XMLSchema` parses each patched schema with exactly the same result as before the
  patch (`wml.xsd`, `w15_…`, `office-word-2006-wordml.xsd` all carry one pre-existing,
  unrelated error about a `chartex` QName; the customXml schema is valid before and after;
  `dml-stylesheet.xsd` was valid at `6b8048aab` and since docx4j's CR-021 phase 3 rewrote
  `odrawxml/oart14docprop.xsd` reports, patched or not, an import-order error about `a:AG_Locking`
  that only lxml's standalone parse of that one file sees — the generator starts from the root).
* `grep -ro 'docx4j-python' schemas --include='*.xsd' | wc -l` = **34** matches: **33** marker
  comments --- 21 wildcards, one for `CT_Dir`/`CT_Bdo`, two for patch 3 (the new complexType and
  the element's `type=`), one each for patches 6 and 7, two for patch 8 (`w:start` and `w:end`),
  three for patch 9 (the new group, and the two types that take it), one for patch 10,
  and one in `docx4j_python__ROOT.xsd`,
  which is ours in its entirety and not a patch --- and one mention in docx4j's own comment in
  `odrawxml/office_drawing_2017_03_chart_.xsd` (since `c363a969f`, "Found by the docx4j-python
  session's schema refresh"), which is not a marker. Thirty-two patch markers, then. (There were
  27 matches between CR-003 Phase A and the 2026-09-20 refresh, when patch 5 was retired, 27
  again from `c363a969f`, with docx4j's mention, until patch 4 was retired on 2026-10-21, 26
  until patches 6 and 7, 2026-10-22, 28 until patch 8, 2026-11-29, 30 until patch 9 and 33 until patch 10, both
  2026-12-29.)
* Patches 6 and 7 leave lxml's report over the root, `wml/wml.xsd` and `odrawxml/inkml.xsd` as it
  was (the chartex QName for the first two; for `inkml.xsd` alone, its unimported `xml:id`), and
  each is checked for the language it accepts in its own section.
* The refresh itself: each re-patched file differs from the previous copy by exactly docx4j's
  own commits (the hunks of `git diff` between the two copies, less the marker lines, equal
  `git diff 6b8048aab..58cce65a8 -- xsd/<file>`).
* The 2026-10-21 refresh, the same way, as a three-way merge of each patched file (docx4j at
  `c363a969f` the base, the old copy ours, docx4j at `2853b7280` theirs): only patch 4's region
  conflicted, and took docx4j's; the lines by which each patched file differs from docx4j at
  `2853b7280` are exactly the lines by which the old copy differed from docx4j at `c363a969f`,
  less patch 4's; every other file of the closure is docx4j's at `2853b7280` byte for byte.
* Round trip: `attribute-dropped` falls from 10 to 0 (see `codegen/README.md`).

## 3. `w:stylePaneFormatFilter`: `CT_StylePaneFilter` (CR-002 Phase A)

`wml/wml.xsd`, two marked places: the new `CT_StylePaneFilter` complexType, just after
`CT_ShortHexNumber`, and the `w:stylePaneFormatFilter` element declaration in `CT_Settings`,
whose `type=` changes from `CT_ShortHexNumber` to it.

**Status at the 2026-09-20 refresh: kept**; docx4j `58cce65a8` still types the element
`CT_ShortHexNumber` and declares no `CT_StylePaneFilter`.

**Why.** ECMA-376 2nd edition types this element `CT_StylePaneFilter`, with fifteen `ST_OnOff`
attributes; docx4j's copy is 1st edition and types it `CT_ShortHexNumber`, which declares only
`w:val`. Word writes all sixteen. CR-001 section 14.8 point 5 found that **15 attributes were
dropped from `samples/toc.docx`'s `settings.xml`**, which the skipped-content report caught; it is
0 now, and `settings.xml` and `webSettings.xml` joined the round trip that CR-002 section 12.2
measures.

```xml
<xsd:complexType name="CT_StylePaneFilter">
  <xsd:attribute name="allStyles" type="xsd:boolean" use="optional"/>
  … customStyles, latentStyles, stylesInUse, headingStyles, numberingStyles, tableStyles,
    directFormattingOnRuns, directFormattingOnParagraphs, directFormattingOnNumbering,
    directFormattingOnTables, clearFormatting, top3HeadingStyles, visibleStyles,
    alternateStyleNames …
  <xsd:attribute name="val" type="ST_ShortHexNumber" use="optional"/>
</xsd:complexType>
```

**Two choices worth stating.** The `ST_OnOff` attributes are written `xsd:boolean` rather than as
the schema's `ST_OnOff` enumeration (`true|false|on|off`), because the enumeration cannot hold
Word's `1`/`0`; `xsd:boolean` can hold all four of `1 0 true false` and the serialiser writes
`1`/`0` as Word does. A producer that wrote `on`/`off` *here* would lose them, and none does.
And `w:val` is kept `use="optional"` so that a 1st-edition document with only `w:val="3F01"` still
round-trips.

## 4. `w14:docId` before `w15:chartTrackingRefBased` (CR-002 Phase A) — retired 2026-10-21

**Retired at the 2026-10-21 refresh (CR-012 Phase A), subsumed by docx4j commit `dae2dfc8b`,** as the status below foresaw: docx4j's `CT_Settings` declares `w14:docId`, `w15:chartTrackingRefBased`, `w15:docId` in that order, with its own comment, so the region is docx4j's verbatim and the marker is gone. The generated `Settings` is unchanged, and so is every saved `settings.xml`. The text below is the record of the patch.

`wml/wml.xsd`, in `CT_Settings`: the two element declarations were swapped.

**Status at the 2026-09-20 refresh: kept**; docx4j `58cce65a8` still declares
`w15:chartTrackingRefBased` first. **Subsumed at docx4j `dae2dfc8b`** (2026-09-23, on its
`VERSION_17_2_1` branch, reported by the docx4j session): docx4j now declares `w14:docId`,
`w15:chartTrackingRefBased`, `w15:docId` in that order --- **exactly this patch's order**,
measured on Word 365 output --- with `SettingsDocIdOrderTest` pinning it. So this patch retires at
the next refresh, and nothing this repository writes changes: the two corpus documents that carry
all three already write them in that order and the round trip is clean either way. docx4j's note
that **Word Online writes `w15:chartTrackingRefBased` first** is the accepted cost on both sides:
a serialiser that follows the schema reorders those two elements of a Word Online document it had
only read, which `canon.py` reports as `child-order`. No such document is in `samples/`.

**Why.** docx4j's copy declares `w15:chartTrackingRefBased` first. Every `settings.xml` in
`samples/` that has both writes `w14:docId` first, so a serialiser that followed the schema
reordered two elements of a part it had only read —
`2016_image_with_text_effects.docx` and `DrawingML_GraphicData_wps.docx` each showed a two-element
`child-order` difference. Both elements are `minOccurs="0"` and nothing depends on their relative
order.

## 5. `CT_NonVisualDrawingProps/@title` (CR-003 Phase A) — retired 2026-09-20

**Retired at the 2026-09-20 refresh, subsumed by docx4j commit `d487076d3` (CR-018 item 2,
2026-09-16):** docx4j's `dml-documentProperties.xsd` carries the identical attribute, so the copy
is docx4j's file verbatim and no marker remains. The text below is the record of the patch.

`dml/dml-documentProperties.xsd`, in `CT_NonVisualDrawingProps`, between `descr` and `hidden`:

```xml
<xsd:attribute name="title" type="xsd:string" use="optional" default=""/>
```

**Why.** `wp:docPr/@title` is Office JS's `InlinePicture.altTextTitle` and the twin of `@descr`
(`altTextDescription`), and CR-003 Phase A's `inline_picture(..., title=)` writes it. It is in
ECMA-376 4th edition Part 1 20.1.2.2.8 (Transitional) and Word reads and writes it; docx4j's
`xsd/` has carried it since its own CR-018 item 2, so this patch makes the copy **identical to
docx4j's current schema** rather than adding anything of ours — it is the one attribute
`diff -r schemas/dml ~/git/docx4j/xsd/dml` reported, and that diff is now empty for this file.

The whole regeneration it caused is seven lines: `title: None | str` on
`docx4j_py.dml.main.CTNonVisualDrawingProps`. No element name, and therefore no `el` entry,
changes; `codegen/generate.sh --check` passes.

## 6. `CT_PictureBase`: one wildcard over both namespaces (CR-012 section 12.15)

`wml/wml.xsd` line ~4580, `CT_PictureBase`, the base of `CT_Picture` (`w:pict`), `CT_Object`
(`w:object`) and `CT_Background` (`w:background`). docx4j's copy:

```xml
<xsd:sequence maxOccurs="unbounded">
  <xsd:any processContents="lax" namespace="urn:schemas-microsoft-com:vml" minOccurs="0"/>
  <xsd:any processContents="lax" namespace="urn:schemas-microsoft-com:office:office" minOccurs="0"/>
</xsd:sequence>
```

patched to

```xml
<xsd:sequence>
  <xsd:any processContents="lax"
    namespace="urn:schemas-microsoft-com:vml urn:schemas-microsoft-com:office:office"
    minOccurs="0" maxOccurs="unbounded"/>
</xsd:sequence>
```

**Why.** The generator binds a repeating `xsd:sequence` of two particles as two lists, one per
particle (`schemas_microsoft_com_vml_element`, `schemas_microsoft_com_office_office_element`),
whose metadata carries `"sequence": 1`, and the serialiser writes such lists interleaved, one item
of each in turn, whatever order they were read in. So a `w:object`'s `v:shapetype`, `v:shape`,
`o:OLEObject` was saved `v:shapetype`, `o:OLEObject`, `v:shape`: the `o:OLEObject` before the
`v:shape` its `ShapeID` names. Word shows that object's icon and quietly will not activate it
(CR-012 section 12.14, file 3, confirmed with two files differing from their bases in that order
alone). docx4j-python 0.1.0 writes the same order. One wildcard is one list, read and written in
document order.

**It accepts exactly the same documents.** Both particles are optional, so the repeating sequence
is `(v? o?)*`, which is `(v | o)*`: any number of VML and `o:` elements in any order, as the one
wildcard over both namespaces says. Checked with lxml: a schema holding each content model,
validating every child sequence of length 0 to 4 over a VML element, an `o:` element and an element
of a third namespace (121 sequences), agrees on all 121 (31 accepted).

**It is JAXB's own reading of the type:** XJC binds the type to one content list in document order,
docx4j's `Pict.getAnyAndAny()`, `CTObject.getAnyAndAny()` and `CTBackground.getAnyAndAny()`
(`org/docx4j/TraversalUtil.java` at docx4j `2853b7280`, lines 500 and 562; its
`docx4j-samples-docx4j` `BackgroundImage.java` line 97). So docx4j's own build is unaffected, and
the field takes docx4j's name, `any_and_any`, by a field `Substitution` in `.xsdata.phase-b.xml`
(the generator's own name for it is `schemas_microsoft_com_vml_schemas_microsoft_com_office_office_element`).

**Regeneration:** `CTPictureBase`'s two fields become one, `any_and_any: list[object]`, a
`Wildcard` over both namespaces with no `sequence` key; `Pict`, `CTObject` and `CTBackground`
inherit it and are otherwise unchanged. No `el` entry and no other module changes.

## 7. inkml `traceGroup.type`: a repeating choice (CR-012 section 12.15)

`odrawxml/inkml.xsd` line ~727, `traceGroup.type` (`inkml:traceGroup`), the same shape as patch 6:
docx4j's `<xsd:sequence maxOccurs="unbounded">` of `trace`, `traceGroup`, `traceView`,
`annotation` and `annotationXML`, each `minOccurs="0"`, patched to
`<xsd:choice minOccurs="0" maxOccurs="unbounded">` of the same five elements, each with the default
occurrence (one per turn of the choice).

**Why.** The generator made five lists with `"sequence": 1`, written interleaved. With
`CompoundFields` on, the repeating choice is one compound list, `content`, read and written in
document order (five element names exceed `maxNameParts`, so the field takes the default name).

**The same documents:** every particle is optional, so `(a? b? c? d? e?)*` is
`(a | b | c | d | e)*`. Checked as patch 6 was: every child sequence of length 0 to 4 over the five
elements and a sixth, undeclared one (1,555 sequences), the two content models agree on all (781
accepted). No corpus document holds ink, and docx4j's sources at `2853b7280` name no
`traceGroup` accessor, so the field keeps the generator's name.

**No other repeating sequence of several particles.** An audit of the 110 schema files (every
`xsd:sequence` of two or more particles that can repeat, group references expanded) finds two whose
own `maxOccurs` is above one, these two, and six sequences repeated only through a
`<xsd:group ref="EG_RPrBase" minOccurs="0" maxOccurs="unbounded">`: `EG_RPrBase` and its two `w14`
groups (`EG_RPrTextEffects`, `EG_RPrOpenType`), from `CT_ParaRPrOriginal` and `CT_RPrChange`'s
`w:rPr`. The generator does not interleave those (its repeatability test reads the outermost
sequence on the path, which does not repeat, so no field carries a `sequence` key): each element is
a list written in turn, the schema's order, as any run properties are. Before these two patches the
generated model carried seven fields with a `sequence` key, all in `CTPictureBase` (two) and
`TraceGroupType` (five); after them, none.

## 8. `CT_TcMar`: `w:start` and `w:end` (CR-044 Phase A)

`wml/wml.xsd` line ~9665, `CT_TcMar` (`w:tcMar`, a cell's own margins), two marked places: `w:start`
inserted after `w:left`, and `w:end` after `w:right`. Each is typed `CT_TblWidth`, `minOccurs="0"
maxOccurs="1"`, with its documentation, exactly as docx4j `5a2d20619` (CR-089 phase 5, 2026-11-29)
declares them: the type's region, less comments, equals docx4j's at that commit.

**Why.** ECMA-376 gives a cell's margins `w:start` and `w:end` from its second edition, as
`w:tblCellMar` already has them in this copy. docx4j's copy at `46c727bf8` gives `CT_TcMar` only
`w:top`, `w:left`, `w:bottom` and `w:right`, so a cell's `w:start` or `w:end` was skipped at load
("Skipped unknown element ... start in CT_TcMar"): listed in `part.skipped`, refused under
`LoadOptions(strict=True)`, and an edited save raised `SaveLossError`, the gate unable to call the loss
Word's own. Word 365 reads `w:start` over `w:left` and `w:end` over `w:right`, in either order, and its
save writes the winner as `w:left` or `w:right` (docx4j's round `cr089-w2`, CR-044 section 2).

**Not a refresh.** docx4j's `wml.xsd` has changed by about 440 lines since `46c727bf8`, CR-091's
`mc:AlternateContent` in run properties (this repository's CR-042, open) among them, so the one change
is taken as a patch (CR-044 D1).

**The language.** Both elements are optional, so every document the old type accepted it still accepts;
it adds `w:start` and `w:end` in the schema's order. The fork's parser binds the margin elements by name
in any order (docx4j-xsdata, CR-044's **Depends on**); a save writes them in the schema's order, which
Word accepts (CR-044 D5). lxml's report over `wml/wml.xsd` is the one it was (the chartex QName).

**Regeneration:** `docx4j_py.wml.TcMar` gains `start` and `end`, `None | TblWidth`, after `left` and
`right`; `codegen/el_tables/wml.json` adds `TcMar` to the scopes of its `start` and `end` defaults
(`el.start` and `el.end` are `TblWidth` still). No other module and no other `el` entry changes;
`resources/universal-measures.json` is unchanged (its width rows are by element name, and `w:start` and
`w:end` were there from `w:tblCellMar`). `generate.sh --check` is byte identical.

**Retires** at the next refresh, if docx4j's copy then declares the same (it does at `5a2d20619`).

## 9. `AG_Password`: ISO's four password attributes (CR-033 section 15)

`wml/wml.xsd` line ~2998 and the two types that take it, three marked places. ISO/IEC 29500 gives
`w:documentProtection` and `w:writeProtection` two groups of password attributes: `AG_Password`, which is
`w:algorithmName`, `w:hashValue`, `w:saltValue` and `w:spinCount`, and `AG_TransitionalPassword`, the 1st edition's
`w:crypt*`, `w:hash` and `w:salt`. docx4j's copy at `46c727bf8` has the second alone, under the first's name. The
patch is docx4j `6ba991b67`'s change (its CR-088 part 1, 2026-12-29), exactly: the new `AG_Password`, the old group
renamed `AG_TransitionalPassword`, and `CT_DocProtect` and `CT_WriteProtection` taking both.

**Why.** The four were skipped at load, so a save that wrote the settings part anew kept the restriction and lost its
password (CR-033 section 15).

**Not a refresh**, for patch 8's reason: docx4j's `wml.xsd` has moved on by much that isn't wanted here yet.

**The language.** The four are optional, so every document the old types accepted they still accept. lxml's report over
`wml/wml.xsd` is the one it was (the chartex QName).

**Regeneration:** `docx4j_py.wml.CTDocProtect` and `CTWriteProtection` gain `algorithm_name` (`str`), `hash_value` and
`salt_value` (`bytes`) and `spin_count` (`int`). No other class, module or `el` entry changes, the group's name being
no part of the model.

**Retires** at the next refresh past docx4j's `6ba991b67`.

## 10. `CT_Cnf`: ISO's twelve attributes, and `w:val` optional (CR-033 section 16)

`wml/wml.xsd` line ~9992, `CT_Cnf` (`w:cnfStyle`), one marked place. ISO/IEC 29500 gives it twelve on/off attributes,
`w:firstRow` to `w:lastRowLastColumn`, and makes `w:val` optional. docx4j's copy at `46c727bf8` has `w:val` alone,
required. The type is now docx4j's at `56c8370a4` (its CR-088 part 2, 2026-12-29), exactly.

**Why.** Word writes both forms. The twelve were skipped at load, and since CR-033 Phase B a changed part holding them
was refused with `SaveLossError` (section 16).

**Not a refresh**, for patch 8's reason.

**The language.** The twelve are optional, and so now is `w:val`, so every document the old type accepted it still
accepts. lxml's report over `wml/wml.xsd` is the one it was (the chartex QName).

**Regeneration:** `docx4j_py.wml.CTCnf` gains twelve fields, `first_row` to `last_row_last_column`, each
`None | SharedTypesStOnOff` as `CTTblLook`'s are, and moves within the module, since it now needs that enumeration. No
other class, module or `el` entry changes.

**Retires** at the next refresh past docx4j's `56c8370a4`.

## 11. A list's custom number format: `CT_NumFmt`, `NumberFormat` and `CT_Lvl` (CR-033 section 17)

`wml/wml.xsd`, four marked places. ISO/IEC 29500 gives `w:numFmt` a `w:format` attribute and its type three more values,
`custom`, `bahtText` and `dollarText`. Word writes a custom format inside an `mc:AlternateContent` in the `w:lvl`. docx4j's
copy at `46c727bf8` has none of these. The patch is docx4j `6ccfaaa53`'s (its CR-088 part 3, 2026-12-29), with one
departure:

- `NumberFormat` (line ~5440) takes the three values;
- `CT_NumFmt` (line ~10679) takes `w:format`, and docx4j's `annox` annotation making it a root, which is what the cross-check of
  `codegen/names/root_elements.json` reads (two places);
- `CT_Lvl` (line ~13190) admits one `mc:AlternateContent` after `w:numFmt`. **docx4j has a choice of the two; here each is
  optional.** The generator makes a choice one compound field, which would take `Lvl.num_fmt` away. The classes are then
  docx4j's (`getNumFmt()` and `getAlternateContent()`), and the language is wider by a level holding both.

**Why.** The element and the attribute were skipped at load, so a changed numbering part holding one was refused with
`SaveLossError`, and its labels were numbered in decimal (section 17).

**Not a refresh**, for patch 8's reason.

**The language.** Everything added is optional, so every document the old types accepted they still accept. lxml's report
over `wml/wml.xsd` is the one it was (the chartex QName).

**Regeneration:** `NumberFormat` gains `BAHT_TEXT`, `DOLLAR_TEXT` and `CUSTOM`; `NumFmt` gains `format` (`str`); `Lvl` gains
`alternate_content` (`AlternateContent`) after `num_fmt`. `el_index.ROOT_ELEMENTS` gains `w:numFmt`, so one in a branch is a
`NumFmt`. No other class, module or `el` entry changes.

**Retires** at the next refresh past docx4j's `6ccfaaa53`, but for `CT_Lvl`'s: keep that one as it is here, or `Lvl.num_fmt`
goes.

## 12. `CT_RPrChange`: a `w:del` in an equation structure's `w:ins` (CR-050 section 4.5)

`wml/wml.xsd`, one marked place (line ~3701). ECMA-376's `CT_MathCtrlIns`, the `w:ins` in an equation structure's
`m:ctrlPr`, holds a `w:rPr` or a `w:del`. docx4j types it `CT_RPrChange`, which had the `w:rPr` alone. The patch is docx4j
`c8c09a13d`'s (2026-12-22): an optional `w:del` after the `w:rPr`, with one departure:

- **docx4j types the `w:del` `CT_RPrChange` itself; here it is an anonymous type extending it**, with nothing added. A
  `CTRPrChange` is then still `w:rPrChange`'s class alone. Typed as docx4j's, the class would stand for two element names, so
  `element_name` would answer for neither and `el` would gain a `r_pr_change` that builds a `w:del`.

**Why.** Word writes the form for a structure one author inserted and another deleted (round `mathrev-w2`, 22 December 2026).
The load skipped the `w:del`, so a changed part was refused with `SaveLossError`.

**Not a refresh**, for patch 8's reason.

**The language.** The element is optional, so every document the old type accepted it still accepts. It also admits one in a
`w:rPrChange`, which shares the type and where Word writes none, as docx4j's does. lxml's report over `wml/wml.xsd` is the one
it was (the chartex QName).

**Regeneration** (with the math schema's copy above): `CTRPrChange` gains `del_value` (`CtRprChangeDel`);
`CTMathRunTrackChange.content` takes `CtMathRunTrackChangeIns` and `CtMathRunTrackChangeDel`. Those two are named in
`codegen/names/wml_overrides.json`: left alone the generator calls them `Ins1` and `Del1`, and the classes that had those names
`Ins2` and `Del2`. Three classes are added (1,972) and three scoped `el` factories; no other class, module or `el` entry changes.

**Retires** at the next refresh past docx4j's `c8c09a13d`, but for the anonymous type: keep it, for the reason above.

## For the next refresh: keep `mc:AlternateContent` out of `EG_RPrBase` (CR-042 Q2)

**Not a patch yet**: nothing in this copy changes. A note for whoever next refreshes `wml/wml.xsd` past docx4j's
CR-091 (docx4j 17.3.7), which admits `mc:AlternateContent` in `EG_RPrBase`, so in every run-properties type
(`CT_RPr`, `CT_ParaRPr`, `CT_RPrOriginal`, `CT_ParaRPrOriginal`).

**What to do at the refresh.** Take that one change back out with a marked patch, `<!-- docx4j-python: CR-042 Q2 ... -->`
on the line before the element's declaration in `EG_RPrBase`, and record it here as the next patch with the lines it touches.
The regeneration must then be byte identical to today's for the four types (`generate.sh --check`), and
`tests/openpackaging/test_mc_run_properties.py::test_the_fork_still_skips_the_element_so_nothing_reaches_it_silently`
must still pass.

**Why** (CR-042 section 4.1, Q2 (a), decided 2026-12-22). This package resolves the element on a part's bytes before
the parse (`openpackaging/mc_run_properties.py`), so the typed model never needs it. Admitted, it would be typed into
a field that no reader here looks inside, and anything that reached the fork without the pass would be read as
nothing. Kept out, the fork skips it and lists it in `part.skipped`, which is the backstop CR-042 section 8 relies on.
The departure is docx4j's D4, building the element in code, which Word never needs: its own save resolves it.
