"""Advisory editability checks for loaded workbooks.

``Workbook.editability_report()`` reports features that xlspy preserves but
does not model or cannot edit, before a caller writes an edit and discovers a
refusal at save time. The report is advisory: it describes known preserved-only
features, not every possible invalid edit.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import TYPE_CHECKING

from .._package_handle import PackageHandle

if TYPE_CHECKING:
    from ._workbook import Workbook


@dataclass(frozen=True, slots=True)
class EditabilityIssue:
    """One preserved-only or read-only feature reported by ``Workbook.editability_report()``.

    Attributes:
        code: Stable machine-readable category, for example ``"preserved.pivot"`` or
            ``"readonly.external_link"``.
        message: What is preserved or read-only and what editing is refused.
        sheet: Sheet name the issue belongs to, or None for a workbook-level feature.
        object: Object name or part label within the sheet or workbook, or None.
        alternative: Suggested workaround or safe use.
    """

    code: str
    message: str
    sheet: str | None = None
    object: str | None = None
    alternative: str | None = None

    def describe(self) -> str:
        """Return one human-readable line with the location and message."""
        if self.sheet is not None and self.object is not None:
            location = f"{self.sheet}!{self.object}: "
        elif self.sheet is not None:
            location = f"{self.sheet}: "
        elif self.object is not None:
            location = f"{self.object}: "
        else:
            location = ""
        text = f"{location}{self.message}"
        if self.alternative:
            text += f" Alternative: {self.alternative}"
        return text

    def as_dict(self) -> dict[str, str | None]:
        """Return the issue as a JSON-ready mapping."""
        return {
            "code": self.code,
            "sheet": self.sheet,
            "object": self.object,
            "message": self.message,
            "alternative": self.alternative,
        }


_PRESERVED_DIRECTORIES = (
    (
        "preserved.embedding",
        ("xl/embeddings/",),
        "embedded OLE objects",
        "Embedded OLE objects are preserved; they cannot be added, edited or removed.",
        "Keep the embedded objects unchanged.",
    ),
    (
        "preserved.control",
        ("xl/activeX/", "xl/ctrlProps/"),
        "ActiveX/form controls",
        "ActiveX and form controls are preserved; they cannot be added, edited or removed.",
        "Keep the controls unchanged and edit their settings in Excel.",
    ),
)
_SCENARIOS_XML = re.compile(rb"<(?:[A-Za-z_][\w.-]*:)?scenarios?\b")


def editability_issues(workbook: Workbook) -> list[EditabilityIssue]:
    """Build the advisory editability report for ``workbook``."""
    issues: list[EditabilityIssue] = []
    for sheet in getattr(workbook, "_sheets", ()):
        for pivot in getattr(sheet, "pivots", ()):
            if getattr(pivot, "supports_edit", True) is not False:
                continue
            reason = getattr(pivot, "unsupported_reason", None) or "not supported"
            issues.append(
                EditabilityIssue(
                    code="preserved.pivot",
                    sheet=sheet.title,
                    object=str(getattr(pivot, "name", "") or "pivot"),
                    message=f"pivot {getattr(pivot, 'name', '')!r} is preserved; edits are refused: {reason}",
                    alternative="Keep the pivot as loaded, or remove it from ws.pivots to delete it on save.",
                )
            )
    for link in getattr(workbook, "external_links", ()) or ():
        index = getattr(link, "index", "?")
        target = getattr(link, "target", None) or "unknown target"
        issues.append(
            EditabilityIssue(
                code="readonly.external_link",
                object=f"[{index}]",
                message=f"external link {index} ({target}) is read-only and preserved at save.",
                alternative="Keep the link unchanged; edit the referenced workbook or formula in Excel.",
            )
        )
    updater = getattr(workbook, "_updater", None)
    if updater is None:
        return issues
    handle = PackageHandle(updater)
    names = list(handle.package.names())
    for code, prefixes, label, message, alternative in _PRESERVED_DIRECTORIES:
        if any(name.startswith(prefixes) for name in names):
            issues.append(
                EditabilityIssue(
                    code=code,
                    object=label,
                    message=message,
                    alternative=alternative,
                )
            )
    sheets_by_part = {path: title for title, path in handle.sheets.items()}
    for name in names:
        if not (name.startswith("xl/worksheets/") and name.endswith(".xml")):
            continue
        data = handle.package.get(name) or b""
        if _SCENARIOS_XML.search(data):
            issues.append(
                EditabilityIssue(
                    code="preserved.scenarios",
                    sheet=sheets_by_part.get(name),
                    object="scenarios",
                    message="scenarios are preserved, not modelled; assigning scenarios raises UnsupportedFeatureError.",
                    alternative="Keep the scenarios unchanged.",
                )
            )
    return issues
