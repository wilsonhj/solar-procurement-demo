"""Spreadsheet helpers adapted from procurement-agent under Apache-2.0.

Modified for this demo to keep only text escaping and XLSX normalization.
"""

import os
import re
import tempfile
import zipfile
from pathlib import Path

DETERMINISTIC_TIMESTAMP = (1980, 1, 1, 12, 0, 0)

DETERMINISTIC_APPLICATION = "Solar Procurement Demo"

CONTENT_TYPES = "[Content_Types].xml"

DETERMINISTIC_COMPRESSLEVEL = 6

_CREATE_SYSTEM_UNIX = 3
_EXTERNAL_ATTR = 0o644 << 16

_APPLICATION_RE = re.compile(rb"<Application>[^<]*</Application>")
_APP_VERSION_RE = re.compile(rb"<AppVersion>[^<]*</AppVersion>")
_DCTERMS_RE = re.compile(rb"(<dcterms:(?:created|modified)[^>]*>)[^<]*(</dcterms:)")

_CORE_XML_EPOCH = b"1980-01-01T12:00:00Z"


def normalize_archive(path: Path) -> Path:
    """Fix workbook and ZIP metadata so repeated exports are byte-identical."""
    with zipfile.ZipFile(path) as source:
        members = {
            info.filename: source.read(info.filename) for info in source.infolist()
        }

    ordered = sorted(members, key=lambda name: (name != CONTENT_TYPES, name))

    # `mkstemp`, not pid: two callers in one process share a pid, and the loser
    # of the race raised FileNotFoundError out of a call that had succeeded.
    handle, staging_name = tempfile.mkstemp(
        dir=path.parent, prefix=f"{path.name}.", suffix=".normalizing"
    )
    os.close(handle)
    staging = Path(staging_name)
    try:
        with zipfile.ZipFile(staging, "w", zipfile.ZIP_DEFLATED) as target:
            for name in ordered:
                payload = members[name]
                # OPC part names are case-insensitive; openpyxl always writes
                # this casing, but a foreign workbook need not.
                lowered = name.casefold()
                if lowered == "docprops/app.xml":
                    payload = _APPLICATION_RE.sub(
                        f"<Application>{DETERMINISTIC_APPLICATION}</Application>".encode(),
                        payload,
                    )
                    payload = _APP_VERSION_RE.sub(
                        b"<AppVersion>1.0</AppVersion>", payload
                    )
                elif lowered == "docprops/core.xml":
                    payload = _DCTERMS_RE.sub(
                        rb"\g<1>" + _CORE_XML_EPOCH + rb"\g<2>", payload
                    )

                info = zipfile.ZipInfo(name, date_time=DETERMINISTIC_TIMESTAMP)
                info.compress_type = zipfile.ZIP_DEFLATED
                info.create_system = _CREATE_SYSTEM_UNIX
                info.external_attr = _EXTERNAL_ATTR
                # Set compression per entry because each has its own ZipInfo.
                target.writestr(
                    info, payload, compresslevel=DETERMINISTIC_COMPRESSLEVEL
                )
        # os.replace, not shutil.move: same directory, so this is an atomic
        # rename. shutil.move falls back to copy-then-unlink across filesystems,
        # and a copy that dies partway leaves the destination truncated - at
        # which point unlinking the staging file destroys the only intact copy.
        os.replace(staging, path)
    except BaseException:
        staging.unlink(missing_ok=True)
        raise
    return path


_FORMULA_PREFIXES = ("=", "+", "-", "@", "|", "\t", "\r", "\n", "\v", "\f")


def safe_excel_text(value: str) -> str:
    """Keep untrusted text from becoming a spreadsheet formula.

    Supplier and model names originate outside the application.  Excel and
    LibreOffice interpret cells beginning with ``=``, ``+``, ``-`` or ``@`` as
    formulas, and tab/newline/whitespace prefixes are also used to bypass shallow
    checks. A leading apostrophe forces text semantics while preserving the
    visible content in spreadsheet applications.
    """
    if value.startswith(_FORMULA_PREFIXES) or value.lstrip().startswith(
        _FORMULA_PREFIXES
    ):
        return "'" + value
    return value
