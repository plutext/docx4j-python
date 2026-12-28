"""A password on ``w:documentProtection`` or ``w:writeProtection`` in ISO's form is kept. CR-033 section 15.

ISO/IEC 29500 gives both elements ``w:algorithmName``, ``w:hashValue``, ``w:saltValue`` and ``w:spinCount``, beside
ECMA-376 1st edition's ``w:crypt*``, ``w:hash`` and ``w:salt``. The schema copy had the 1st edition's alone, so a save
that wrote the settings part anew kept the restriction, lost its password, and said Word's own save would too. Schema
patch 9 is docx4j's (``6ba991b67``, its CR-088 part 1), whose ``IsoPasswordAttributesTest`` these cases follow.
"""

from __future__ import annotations

import base64
import io
import re
import zipfile

import pytest

from docx4j_py import create_package, load
from docx4j_py.fragments import to_xml, wml
from docx4j_py.openpackaging import LoadOptions

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

#: "Docx4jTest", hashed; Word for Windows opened a document protected with it (docx4j CR-088 D4, 2026-12-29).
HASH = "n+iRrEfu2Td2Ez0ONbEwGgKa4Sg98ycTxl9th8AE6wA4UGvjjtMXp1NLnY+HASTSNzxcHpg5t8hRHsumG8cYHw=="
SALT = "jfDXuTbcseUfcSq8CV+3dw=="
ISO = f'w:algorithmName="SHA-512" w:hashValue="{HASH}" w:saltValue="{SALT}" w:spinCount="100000"'
#: The 1st edition's form, as Word writes it.
OLDER = (
    'w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" '
    f'w:cryptSpinCount="100000" w:hash="{HASH}" w:salt="{SALT}"'
)
FORMS = {"iso": ISO, "older": OLDER, "both": f"{ISO} {OLDER}"}


def protected(attributes: str) -> bytes:
    """A new document's bytes, its settings protected both ways with `attributes`."""
    elements = (
        f'<w:writeProtection w:recommended="1" {attributes}/>'
        f'<w:documentProtection w:edit="readOnly" w:enforcement="1" {attributes}/>'
    )
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(create_package().save())) as zin, zipfile.ZipFile(out, "w") as zout:
        for info in zin.infolist():
            content = zin.read(info.filename)
            if info.filename == "word/settings.xml":
                content, count = re.subn(rb"<w:settings\b[^>]*>", lambda m: m.group(0) + elements.encode(), content, count=1)
                assert count == 1
            zout.writestr(info, content)
    return out.getvalue()


def attributes_of(data: bytes) -> dict[str, dict[str, str]]:
    """Each protection element's attributes in a package's settings part."""
    settings = zipfile.ZipFile(io.BytesIO(data)).read("word/settings.xml").decode()
    found = re.findall(r"<w:(writeProtection|documentProtection)\b([^>]*)/>", settings)
    return {name: dict(re.findall(r'(w:\w+)="([^"]*)"', attributes)) for name, attributes in found}


@pytest.mark.parametrize("normalise", [True, False])
@pytest.mark.parametrize("form", FORMS)
def test_a_password_is_kept_when_the_settings_part_is_written_anew(form: str, normalise: bool) -> None:
    source = protected(FORMS[form])
    package = load(source)
    settings = package.document_settings_part
    package.change_tracking_mode = "TrackAll"  # a setting: read and changed
    package.body.insert_paragraph("tracked", location="End")
    saved = package.save(normalise=normalise)
    assert attributes_of(saved) == attributes_of(source)
    assert set(attributes_of(saved)) == {"writeProtection", "documentProtection"}
    assert b"trackRevisions" in zipfile.ZipFile(io.BytesIO(saved)).read("word/settings.xml"), "written anew"
    assert not settings.skipped
    assert package.last_save.dropped == [] and package.last_save.lost == []


def test_the_four_are_typed() -> None:
    contents = load(protected(ISO), options=LoadOptions(strict=True)).document_settings_part.contents
    for protection in (contents.document_protection, contents.write_protection):
        assert protection.algorithm_name == "SHA-512"
        assert protection.hash_value == base64.b64decode(HASH)
        assert protection.salt_value == base64.b64decode(SALT)
        assert protection.spin_count == 100000
        assert protection.hash is None, "nothing in the other form"


def test_a_strict_fragment_takes_them() -> None:
    xml = f'<w:documentProtection xmlns:w="{W_NS}" w:edit="comments" w:enforcement="1" {ISO}/>'
    written = to_xml(wml(xml))
    for attribute in ISO.split():
        assert attribute in written
