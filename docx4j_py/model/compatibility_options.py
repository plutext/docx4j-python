"""Word's own compatibility settings, read without unmarshalling the settings part. docx4j ``CompatibilityOptions``.

CR-008 section 3.4. ``w:settings/w:compat`` holds a ``w:compatSetting`` per
setting of Word's, by ``w:name`` under Word's ``w:uri``. This is the reading
half, for the property resolver, which must not import the content API;
:mod:`docx4j_py.model.content.compatibility` (``pkg.compatibility_mode``) is over
it. Of docx4j's class it has :meth:`~CompatibilityOptions.setting` and the mode;
the ``w:compat`` layout flags, which only its PDF output reads, are not here.
"""

from __future__ import annotations

from typing import Any

from docx4j_py.namespaces import WML_NS

__all__ = ["COMPATIBILITY_SETTING", "COMPAT_URI", "DEFAULT_MODE", "CompatibilityOptions"]

#: The ``w:uri`` every one of Word's own compatibility settings carries.
COMPAT_URI = "http://schemas.microsoft.com/office/word"

#: The ``w:name`` of the compatibility mode.
COMPATIBILITY_SETTING = "compatibilityMode"

#: What Word takes a document stating no mode to be: Word 2007.
DEFAULT_MODE = 12

_ON = frozenset({"1", "true", "yes", "on"})


class CompatibilityOptions:
    """A document's ``w:compatSetting`` values, by name: Word's own, the first of a name."""

    __slots__ = ("_settings",)

    def __init__(self, settings: dict[str, str | None] | None = None) -> None:
        """Over settings by name."""
        self._settings = dict(settings or {})

    @staticmethod
    def of(package: Any) -> CompatibilityOptions:
        """The options of a package: none stated where it has no settings part, or none that can be read."""
        part = getattr(package, "document_settings_part", None) if package is not None else None
        if part is None:
            return CompatibilityOptions()
        if getattr(part, "is_unmarshalled", False):
            compat = getattr(part.contents, "compat", None)
            stated = [(s.name, s.uri, s.val) for s in getattr(compat, "compat_setting", None) or ()]
        else:
            stated = _from_xml(part)
        out: dict[str, str | None] = {}
        for name, uri, value in stated:
            if name is not None and uri == COMPAT_URI:
                out.setdefault(name, value)
        return CompatibilityOptions(out)

    @property
    def mode(self) -> int:
        """The compatibility mode: 11, 12, 14 or 15; :data:`DEFAULT_MODE` where none is stated, or no number."""
        try:
            return int(str(self._settings[COMPATIBILITY_SETTING]))
        except (KeyError, ValueError):
            return DEFAULT_MODE

    def setting(self, name: str, default: bool) -> bool:
        """An on/off setting by name; `default` where the document states none."""
        value = self._settings.get(name)
        return default if value is None else str(value).strip().lower() in _ON


def _from_xml(part: Any) -> list[tuple[str | None, str | None, str | None]]:
    """The settings of a part nobody has read, from the bytes it would be saved as, which stay as they are."""
    from lxml import etree

    try:
        root = etree.fromstring(part.read_xml())
    except Exception:  # noqa: BLE001 - a part that will not parse states nothing
        return []
    w = f"{{{WML_NS}}}"
    compat = root.find(f"{w}compat")
    if compat is None:
        return []
    return [
        (node.get(f"{w}name"), node.get(f"{w}uri"), node.get(f"{w}val"))
        for node in compat.findall(f"{w}compatSetting")
    ]
