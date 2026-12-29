"""East Asian and right-to-left theme fonts as Word draws them. CR-047 section 15, docx4j CR-085 ``7acd34e4f``.

docx4j's ``ThemelessScriptFontsTest`` and docx4j-core-ts's ``word-defaults.test.mjs`` on the ten packages of
core-ts's Word check 85 (Word 16.0.20326.20440, Windows), rebuilt here from its ``word-defaults/build.mjs``: no
styles part, five with no theme part and five with the 2023 Office theme, each under a ``w:themeFontLang``. The faces
are the ones in Word's PDFs of them. What each paragraph is *drawn* in may differ where the face has no glyph for the
script (Hangul under a Japanese face is Batang): the document font is the face all the same.
"""

from __future__ import annotations

import io
import zipfile
from collections.abc import Callable, Iterator
from typing import Any

import pytest

from docx4j_py import create_package, load
from docx4j_py.model.fonts import (
    THEME_2007,
    THEME_2023,
    default_east_asia_language_setting,
    run_locale,
    set_default_east_asia_language_setting,
    to_english,
)
from docx4j_py.wml import CTLanguage, wml

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG = "http://schemas.openxmlformats.org/package/2006"
_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
_CT = "application/vnd.openxmlformats-officedocument"

SCRIPTS = {
    "Latin": ("Latin text in the minor font.", False),
    "Japanese": ("日本語の文章です。ひらがなとカタカナ。", False),
    "Simplified Chinese": ("这是简体中文的句子。", False),
    "Traditional Chinese": ("這是繁體中文的句子。", False),
    "Korean": ("한국어 문장입니다.", False),
    "Arabic": ("هذه جملة باللغة العربية.", True),
    "Hebrew": ("זהו משפט בעברית.", True),
}
EAST_ASIAN = ("Japanese", "Simplified Chinese", "Traditional Chinese", "Korean")

#: Each ``w:themeFontLang`` of the check, with the East Asian and the right-to-left face Word drew.
LANGUAGES = {
    "none": ("", "Yu Mincho", "Times New Roman"),
    "ja-ar": ('w:val="en-US" w:eastAsia="ja-JP" w:bidi="ar-SA"', "Yu Mincho", "Arial"),
    "zhcn-he": ('w:val="en-US" w:eastAsia="zh-CN" w:bidi="he-IL"', "DengXian", "Arial"),
    "ko": ('w:val="en-US" w:eastAsia="ko-KR"', "Malgun Gothic", "Times New Roman"),
    "zhtw": ('w:val="en-US" w:eastAsia="zh-TW"', "PMingLiU", "Times New Roman"),
}


def _probe(language: str, theme: bool, arabic_r_pr: str = "") -> bytes:
    """One package of check 85: no styles part, the settings' ``w:themeFontLang``, a theme part or none."""
    paragraphs = []
    for script, (text, rtl) in SCRIPTS.items():
        extra = arabic_r_pr if script == "Arabic" else ""
        r_pr = f"<w:rPr>{extra}<w:rtl/></w:rPr>" if rtl else ""
        p_pr = "<w:pPr><w:bidi/></w:pPr>" if rtl else ""
        paragraphs.append(f'<w:p>{p_pr}<w:r>{r_pr}<w:t xml:space="preserve">{text}</w:t></w:r></w:p>')
    lang = f"<w:themeFontLang {language}/>" if language else ""
    overrides = [("document", "wordprocessingml.document.main"), ("settings", "wordprocessingml.settings")]
    relationships = [("settings", "settings.xml")]
    parts = {
        "word/document.xml": f'<w:document xmlns:w="{_W}"><w:body>{"".join(paragraphs)}<w:sectPr/></w:body></w:document>',
        "word/settings.xml": f'<w:settings xmlns:w="{_W}">{lang}</w:settings>',
    }
    if theme:
        overrides.append(("theme/theme1", "theme"))
        relationships.append(("theme", "theme/theme1.xml"))
    types = "".join(
        f'<Override PartName="/word/{name}.xml" ContentType="{_CT}.{kind}+xml"/>' for name, kind in overrides
    )
    rels = "".join(
        f'<Relationship Id="rId{n}" Type="{_R}/{kind}" Target="{target}"/>'
        for n, (kind, target) in enumerate(relationships, 1)
    )
    parts["[Content_Types].xml"] = (
        f'<Types xmlns="{_PKG}/content-types"><Default Extension="rels" '
        f'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        f'<Default Extension="xml" ContentType="application/xml"/>{types}</Types>'
    )
    parts["_rels/.rels"] = (
        f'<Relationships xmlns="{_PKG}/relationships"><Relationship Id="rId1" '
        f'Type="{_R}/officeDocument" Target="word/document.xml"/></Relationships>'
    )
    parts["word/_rels/document.xml.rels"] = f'<Relationships xmlns="{_PKG}/relationships">{rels}</Relationships>'
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as container:
        for name, xml in parts.items():
            container.writestr(name, _XML + xml)
        if theme:
            container.writestr("word/theme/theme1.xml", THEME_2023.xml)
    return out.getvalue()


def _faces(source: bytes, configure: Callable[[Any], None] | None = None) -> dict[str, str]:
    """The document font of each paragraph's first character, by its English name."""
    package = load(io.BytesIO(source))
    if configure is not None:
        configure(package)
    selector = package.get_run_font_selector()
    out = {}
    paragraphs = package.main_document_part.contents.body.content
    for script, p in zip(SCRIPTS, paragraphs, strict=True):
        run = p.content[0]
        font = selector.spans(p.p_pr, run.r_pr, SCRIPTS[script][0])[0].document_font
        out[script] = to_english(font) or font
    return out


@pytest.fixture
def process_wide() -> Iterator[None]:
    """The process-wide language, put back afterwards."""
    before = default_east_asia_language_setting()
    yield
    set_default_east_asia_language_setting(before)


@pytest.mark.parametrize("theme", [False, True], ids=["notheme", "theme"])
@pytest.mark.parametrize("name", LANGUAGES)
def test_each_script_takes_the_face_word_draws(name: str, theme: bool) -> None:
    """The 2023 Office theme's faces by ``w:themeFontLang``, with a theme part or without."""
    language, east_asian, right_to_left = LANGUAGES[name]
    faces = _faces(_probe(language, theme))
    assert faces == {
        "Latin": "Aptos",
        **dict.fromkeys(EAST_ASIAN, east_asian),
        "Arabic": right_to_left,
        "Hebrew": right_to_left,
    }


@pytest.mark.parametrize("theme", [False, True], ids=["notheme", "theme"])
def test_the_language_where_the_document_names_none_is_the_callers(theme: bool, process_wide: None) -> None:
    """``pkg.default_east_asia_language``, else the process-wide setting, ``ja-JP``."""
    source = _probe("", theme)

    def of(language: str | None) -> Callable[[Any], None]:
        return lambda package: setattr(package, "default_east_asia_language", language)

    assert load(io.BytesIO(source)).default_east_asia_language is None
    assert _faces(source, of("ko-KR"))["Korean"] == "Malgun Gothic"
    # none: the theme's own a:ea, which is empty, so the text takes the Latin face
    assert _faces(source, of(""))["Korean"] == "Aptos"
    assert set_default_east_asia_language_setting(" zh-CN ") == "zh-CN"
    assert _faces(source)["Korean"] == "DengXian"
    assert _faces(source, of("ko-KR"))["Korean"] == "Malgun Gothic"


def test_a_language_the_document_names_stands() -> None:
    """The caller's is for a document that names none; a blank one names none."""

    def korean(package: Any) -> None:
        package.default_east_asia_language = "ko-KR"

    assert _faces(_probe('w:eastAsia="zh-TW"', False), korean)["Korean"] == "PMingLiU"
    assert _faces(_probe('w:val="en-US" w:eastAsia=" "', False), korean)["Korean"] == "Malgun Gothic"


def test_a_themeless_latin_face_does_not_depend_on_the_language() -> None:
    """Word supplies the Office theme's own Latin faces, whatever ``w:val`` says."""
    assert _faces(_probe('w:val="ja-JP" w:eastAsia="ja-JP"', False))["Latin"] == "Aptos"


@pytest.mark.parametrize("theme", [False, True], ids=["notheme", "theme"])
def test_a_stated_complex_script_font_stands_under_a_reference_to_nothing(theme: bool) -> None:
    """Times New Roman is for a run that names no complex-script font either."""
    faces = _faces(_probe("", theme, arabic_r_pr='<w:rFonts w:cs="David"/>'))
    assert (faces["Arabic"], faces["Hebrew"]) == ("David", "Times New Roman")


def test_the_faces_a_theme_implies_are_fonts_in_use() -> None:
    """The mapper is offered the East Asian face by its English name, from the caller's theme and language."""
    source = _probe("", False)
    assert load(io.BytesIO(source)).main_document_part.fonts_in_use() == {"Aptos", "Yu Mincho"}
    package = load(io.BytesIO(source))
    package.default_theme = THEME_2007.value
    package.default_east_asia_language = "zh-CN"
    assert package.main_document_part.fonts_in_use() == {"Calibri", "DengXian"}


def test_the_2023_themes_native_names_are_known_in_english() -> None:
    """docx4j ``CJKToEnglish`` at 17.3.9."""
    assert [to_english(name) for name in ("游明朝", "游ゴシック Light", "游ゴシック", "等线", "等线 Light", "微软雅黑")] == [
        "Yu Mincho",
        "Yu Gothic Light",
        "Yu Gothic",
        "DengXian",
        "DengXian Light",
        "Microsoft YaHei",
    ]


def test_a_language_given_as_a_hex_code_is_read() -> None:
    """``ST_Lang``'s other form, which the model reads as bytes: no script and no Chinese, as docx4j reads it."""
    package = create_package()
    package.document_settings_part.contents.theme_font_lang = CTLanguage(val=b"\x04\x09", east_asia=b"\x04\x11")
    selector = package.get_run_font_selector()
    assert selector.theme_font("minorHAnsi") == "Aptos"
    assert selector.theme_font("minorEastAsia") is None  # a language is named, and selects no face
    assert package.body.insert_paragraph("Text").font.name == "Aptos"

    run = wml(
        f'<w:r xmlns:w="{_W}"><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="SimSun" w:hint="eastAsia"/>'
        '<w:lang w:val="0409" w:eastAsia="0804"/></w:rPr><w:t>à</w:t></w:r>'
    )
    assert selector.spans(None, run.r_pr, "à")[0].document_font == "Arial"
    assert run_locale(run.r_pr) == "0409"
