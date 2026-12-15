from __future__ import annotations

import csv
import zipfile
import io
import re
from copy import copy
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook
from urllib.parse import unquote, urlsplit


BASE_DIR = Path(__file__).resolve().parent
MASTER_TEMPLATE = BASE_DIR / "master_template.xlsm"

PRISMA_SHEET = "Prisma Export - Paste as values"
TRAFFIC_SHEET = "Traffic_Doc"
ROTATION_SHEET = "Multi-Ad or Creative Rotation"


BRAND_ALIASES = {
    # Put the more specific sub-brands first. Creative files can still
    # begin with a generic PLT/Pulte account prefix.
    "Centex": {"centex", "ctx"},
    "Del Webb": {"delwebb", "dwb"},
    "DiVosta": {"divosta"},
    "John Wieland": {"johnwieland"},
    "Wieland": {"wieland"},
    "Pulte": {"pulte", "pult", "plt"},
}


def _detect_brand_from_text(text: str) -> str:
    normalized = _normalize(text)
    if not normalized:
        return ""

    for brand, aliases in BRAND_ALIASES.items():
        for alias in aliases:
            if _normalize(alias) in normalized:
                return brand

    return ""

TRAFFIC_HEADER_ROW = 6
TRAFFIC_FIRST_DATA_ROW = 7
TRAFFIC_LAST_COLUMN = 23  # Column W


def _clean(value) -> str:
    return "" if value is None else str(value).strip()


def _normalize(value) -> str:
    return re.sub(r"[^a-z0-9]+", "", _clean(value).lower())


def _read_uploaded_bytes(uploaded_file) -> bytes:
    uploaded_file.seek(0)
    return uploaded_file.read()


def _decode_text(data: bytes) -> str:
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def _read_csv_rows(uploaded_file) -> list[list[str]]:
    text = _decode_text(_read_uploaded_bytes(uploaded_file))

    try:
        dialect = csv.Sniffer().sniff(
            text[:10000],
            delimiters=",;\t|",
        )
        reader = csv.reader(io.StringIO(text), dialect)
    except csv.Error:
        reader = csv.reader(io.StringIO(text))

    return [list(row) for row in reader]


def _find_header_row(raw_rows: list[list[str]]) -> tuple[int, list[str]]:
    for index, row in enumerate(raw_rows):
        headers = [_clean(cell).replace("\n", " ") for cell in row]
        normalized = {_normalize(header) for header in headers}

        if "placementname" in normalized:
            return index, headers

    raise ValueError(
        "The Prisma header row could not be found. "
        "The uploaded file must contain a Placement Name column."
    )


def _header_value(
    record: dict[str, str],
    *possible_names: str,
) -> str:
    normalized_record = {
        _normalize(key): value
        for key, value in record.items()
    }

    for name in possible_names:
        value = normalized_record.get(_normalize(name))
        if value is not None:
            return _clean(value)

    return ""


def read_prisma_export(
    uploaded_file,
) -> tuple[list[list[str]], list[dict[str, str]]]:
    """
    Returns:
      1. Every row from the Prisma export, for pasting into the Prisma tab.
      2. Only valid placement records, including the original Excel row number.

    Package/header rows are not sent to Traffic_Doc.
    """
    raw_rows = _read_csv_rows(uploaded_file)
    header_index, headers = _find_header_row(raw_rows)

    records: list[dict[str, str]] = []

    for raw_index in range(header_index + 1, len(raw_rows)):
        row = raw_rows[raw_index]
        padded = row + [""] * max(0, len(headers) - len(row))
        record = dict(zip(headers, padded[:len(headers)]))

        placement_name = _header_value(record, "Placement Name")
        if not placement_name:
            continue

        # Ignore obvious package rows.
        row_type = _header_value(
            record,
            "Row Type",
            "Type",
            "Package / Placement",
        ).lower()

        if row_type == "package":
            continue

        normalized_name = placement_name.lower()
        if normalized_name.startswith("package:"):
            continue

        record["Placement Name"] = placement_name

        # Excel row number after pasting the full raw export at row 1.
        record["_source_excel_row"] = str(raw_index + 1)
        records.append(record)

    if not records:
        raise ValueError(
            "The Placement Name header was found, but no placement rows "
            "were detected below it."
        )

    return raw_rows, records


def _clear_sheet_values(
    sheet,
    min_row: int,
    max_row: int,
    min_col: int,
    max_col: int,
) -> None:
    for row in sheet.iter_rows(
        min_row=min_row,
        max_row=max_row,
        min_col=min_col,
        max_col=max_col,
    ):
        for cell in row:
            cell.value = None


def paste_prisma_export(
    workbook,
    raw_rows: list[list[str]],
) -> None:
    if PRISMA_SHEET not in workbook.sheetnames:
        raise KeyError(f"Missing worksheet: {PRISMA_SHEET}")

    sheet = workbook[PRISMA_SHEET]

    _clear_sheet_values(
        sheet,
        min_row=1,
        max_row=sheet.max_row,
        min_col=1,
        max_col=max(sheet.max_column, 60),
    )

    for row_number, row_values in enumerate(raw_rows, start=1):
        for column_number, value in enumerate(row_values, start=1):
            sheet.cell(
                row=row_number,
                column=column_number,
                value=value,
            )


def _find_dimension(text: str) -> str:
    match = re.search(
        r"(?<!\d)(\d{1,4})\s*[xX×]\s*(\d{1,4})(?!\d)",
        _clean(text),
    )
    return f"{match.group(1)}x{match.group(2)}" if match else ""


def _placement_parts(placement_name: str) -> list[str]:
    return [_clean(part) for part in placement_name.split("_")]


def _parse_pulte_placement(placement_name: str) -> dict[str, str]:
    parts = _placement_parts(placement_name)

    brand_lookup = {
        "pulte": "Pulte",
        "delwebb": "Del Webb",
        "centex": "Centex",
        "divosta": "DiVosta",
        "johnwieland": "John Wieland",
        "wieland": "Wieland",
    }

    brand_index = None
    brand = "Pulte"

    for index, part in enumerate(parts):
        normalized_part = _normalize(part)
        if normalized_part in brand_lookup:
            brand_index = index
            brand = brand_lookup[normalized_part]
            break

    division = ""
    campaign = ""
    community = ""

    if brand_index is not None:
        if brand_index >= 1:
            division = parts[brand_index - 1]
        if brand_index + 1 < len(parts):
            campaign = parts[brand_index + 1]
        if brand_index + 2 < len(parts):
            community = parts[brand_index + 2]

    community_id = ""
    for part in reversed(parts):
        match = re.search(r"(?<!\d)(\d{5,7})(?!\d)", part)
        if match:
            community_id = match.group(1)
            break

    return {
        "division": division,
        "brand": brand,
        "campaign": campaign,
        "community": community,
        "community_id": community_id,
        "dimension": _find_dimension(placement_name),
    }


def build_ad_name(placement_name: str) -> str:
    parsed = _parse_pulte_placement(placement_name)

    values = [
        parsed["division"],
        parsed["brand"],
        parsed["campaign"],
        parsed["community"],
        parsed["dimension"],
    ]

    return "_".join(value for value in values if value)


def _creative_file_names(creative_files: Iterable) -> list[str]:
    """Read names only. Keep dimensioned HTML5 ZIP creatives as single assets."""
    names = []
    if hasattr(creative_files, "read"):
        creative_files = [creative_files]
    for file in creative_files or []:
        raw = getattr(file, "name", file if isinstance(file, str) else "")
        name = Path(str(raw).replace(chr(92), "/")).name
        if not name:
            continue
        if not name.lower().endswith(".zip") or _find_dimension(name):
            names.append(name)
            continue
        if not hasattr(file, "read"):
            raise ValueError(f"Upload the JPGs inside {name} individually.")
        position = file.tell()
        try:
            file.seek(0)
            with zipfile.ZipFile(file) as archive:
                members = []
                for info in archive.infolist():
                    path = Path(info.filename.replace(chr(92), "/"))
                    if info.is_dir() or any(part.startswith(".") or part == "__MACOSX"
                                            for part in path.parts):
                        continue
                    if path.suffix.lower() in {".jpg", ".jpeg", ".png", ".gif", ".webp", ".zip", ".mp4"}:
                        members.append(path.name)
                if not members:
                    raise ValueError(f"No supported creative files found in {name}.")
                if len(set(x.casefold() for x in members)) != len(members):
                    raise ValueError(f"Duplicate filenames in {name}. Upload the intended versions separately.")
                names.extend(members)
        except zipfile.BadZipFile as exc:
            raise ValueError(f"Cannot read {name}. Upload the creatives individually.") from exc
        finally:
            file.seek(position)
    return names


def _keys(text: str) -> set[str]:
    """Contiguous whole words, allowing SpringBranchPreserve or Spring-Branch-Preserve."""
    words = re.findall(r"[a-z0-9]+", unquote(text).lower())
    return {"".join(words[i:j]) for i in range(len(words))
            for j in range(i + 1, min(i + 14, len(words)) + 1)}


def _community_keys(parsed):
    name = _normalize(parsed["community"])
    keys = {name} if name else set()
    brand = _normalize(parsed["brand"])
    if name.startswith(brand) and len(name) > len(brand) + 2:
        keys.add(name[len(brand):])
    return keys


def _brand(text):
    # PLT26 is an account prefix shared by multiple brands.
    words = set(re.findall(r"[a-z]+", text.lower()))
    for code, brand in (("ctx", "Centex"), ("cen", "Centex"),
                        ("dwb", "Del Webb"), ("pul", "Pulte")):
        if code in words:
            return brand
    return _detect_brand_from_text(re.sub(r"(?i)\bplt\d+", "", text))


def _ids(text):
    return set(re.findall(r"(?<!\d)\d{5,7}(?!\d)", text))


def _unique_best(scores):
    if not scores:
        return ""
    best = max(scores.values())
    winners = [key for key, score in scores.items() if score == best]
    return winners[0] if len(winners) == 1 else ""


_SIZE_TOKEN = re.compile(r"(?<!\d)(\d{1,4})\s*[xX×]\s*(\d{1,4})(?!\d)")


def _creative_identity(placement_name):
    parsed = _parse_pulte_placement(placement_name)
    parts = _placement_parts(placement_name)
    market = ""
    for part in parts:
        match = re.fullmatch(r"([A-Z]{2,5})\s+[A-Z]{2}", part)
        if match:
            market = match[1].lower()
    return tuple(parsed.values()) + (market,)


def _creative_score(creative_name: str, placement_name: str) -> int:
    """Compare complete community fields. Never search for a partial name."""
    parsed = _parse_pulte_placement(placement_name)
    stem = Path(creative_name).stem
    sizes = list(_SIZE_TOKEN.finditer(stem))
    if len(sizes) != 1 or _find_dimension(stem) != parsed["dimension"]:
        return -1
    suffix = stem[sizes[0].end():].strip("_ -")
    if suffix and not re.fullmatch(r"(?i)(?:(?:r|rev|v|version)?\d+|final|backup)(?:[_ -]+(?:r|rev|v)?\d+)*", suffix):
        return -1
    brand = _brand(stem)
    if brand and brand != parsed["brand"]:
        return -1
    cid = parsed["community_id"]
    ids = _ids(stem)
    if ids and ids != {cid}:
        return -1
    market = _creative_identity(placement_name)[-1]
    # PLT26_Q4_[brand_]HOU_Community_Size[_revision]
    fields = [_normalize(x) for x in stem[:sizes[0].start()].split("_") if x]
    # NCO identifies the Northeast Corridor division, spanning NY and PHL.
    # Require a complete community or ID match below, even for division files.
    accepted = {market} if market else set()
    if _normalize(parsed["division"]) == "northeastcorridor":
        accepted.add("nco")
        if ({"ny", "phl"} & set(fields)) - accepted:
            return -1
    codes = [i for i, field in enumerate(fields) if field in accepted]
    if codes:
        fields = fields[codes[-1] + 1:]
    elif re.match(r"(?i)^plt\d+_q[1-4]_", stem) and market:
        return -1
    aliases = {_normalize(a) for a in BRAND_ALIASES[parsed["brand"]]}
    aliases.update({"Centex": {"cen"}, "Pulte": {"pul"}}.get(parsed["brand"], set()))
    metadata = aliases | {cid, _normalize(parsed["division"]), ""}
    campaign = _normalize(parsed["campaign"])
    for token in fields:
        if token in {"hu", "heavyup", "go", "sustaining"}:
            if token != campaign and {token, campaign} != {"hu", "heavyup"}:
                return -1
            metadata.add(token)
    fields = [x for x in fields if x not in metadata]
    name = "".join(fields)
    if name and name not in _community_keys(parsed):
        return -1
    if not name and cid not in ids:
        return -1
    return 1 + 100 * (cid in ids) + 5 * bool(brand)


def match_creative(creative_names: list[str], placement_name: str) -> str:
    scores = {}
    for name in creative_names:
        score = _creative_score(name, placement_name)
        if score > 0:
            scores[name] = score
    return _unique_best(scores)


def _placement_with_size(record):
    placement = record["Placement Name"]
    size = _find_dimension(_header_value(record, "Tag size", "Ad size"))
    if size and not _find_dimension(placement):
        return placement + "_" + size
    return placement


def _creative_assignments(records, files):
    """Reuse a file across targeting rows only for the same ad and community ID."""
    groups = {}
    for record in records:
        placement = _placement_with_size(record)
        groups.setdefault(_creative_identity(placement), placement)
    owners = {}
    choices = {}
    for identity, placement in groups.items():
        for name in files:
            score = _creative_score(name, placement)
            if score > 0:
                owners.setdefault(name.casefold(), set()).add(identity)
                choices.setdefault(identity, {})[name] = score
    return {key: _unique_best({file: score for file, score in candidates.items()
                               if len(owners[file.casefold()]) == 1})
            for key, candidates in choices.items()}


def _parse_complete_urls(text: str) -> list[str]:
    return [line.strip() for line in (text or "").splitlines() if line.strip()]


def _extract_url(line: str) -> str:
    match = re.search(r'https?://[^\s"<>]+', line, re.I)
    return match.group(0) if match else ""


def match_complete_url(
    url_lines: list[str],
    placement_name: str,
    ad_name: str,
    placement_index: int,
    total_placements: int,
) -> str:
    """Use original URL bytes as supplied. Never assign by row order."""
    parsed = _parse_pulte_placement(placement_name)
    cid = parsed["community_id"]
    names = _community_keys(parsed)
    scores = {}
    for line in url_lines:
        url = _extract_url(line)
        if not url:
            continue
        label = _normalize(line.split(url, 1)[0])
        try:
            parts = urlsplit(url)
            host = parts.hostname
        except ValueError:
            continue
        if not host or re.search(r'https?://', line.split(url, 1)[1], re.I):
            continue
        brand = _brand(host)
        if brand and brand != parsed["brand"]:
            continue
        path = unquote(parts.path)
        # Ignore unrelated numeric campaign parameters.
        ids = set(re.findall(r'(?i)(?:^|[-/])(\d{5,7})(?=[/.\-]|$)', path))
        ids.update(re.findall(
            r'(?i)(?:CEN|CTX|DWB|PUL|PLT|DIV|community[_-]?id=)(\d{5,7})(?!\d)',
            unquote(parts.query)))
        if cid and ids and ids != {cid}:
            continue
        if label:
            if label == _normalize(placement_name):
                score = 100
            elif label == _normalize(ad_name):
                score = 90
            elif label == cid:
                score = 80
            elif label in names:
                score = 70
            elif label in ("all", "allplacements") and not ids:
                score = 1
            else:
                continue
        elif cid in ids:
            score = 60
        elif names & _keys(path):
            score = 50
        elif total_placements == 1 and len(url_lines) == 1 and not ids:
            score = 1
        else:
            continue
        scores[url] = max(score, scores.get(url, 0))
    return _unique_best(scores)


def _copy_row_style(
    sheet,
    source_row: int,
    target_row: int,
) -> None:
    for column in range(1, TRAFFIC_LAST_COLUMN + 1):
        source = sheet.cell(source_row, column)
        target = sheet.cell(target_row, column)

        if source.has_style:
            target._style = copy(source._style)

        target.number_format = source.number_format
        target.font = copy(source.font)
        target.fill = copy(source.fill)
        target.border = copy(source.border)
        target.alignment = copy(source.alignment)
        target.protection = copy(source.protection)

    sheet.row_dimensions[target_row].height = (
        sheet.row_dimensions[source_row].height
    )


def _clear_old_traffic_rows(sheet) -> None:
    """
    Clears every old Traffic_Doc value below the header.
    Styles remain available in the workbook.
    """
    _clear_sheet_values(
        sheet,
        min_row=TRAFFIC_FIRST_DATA_ROW,
        max_row=sheet.max_row,
        min_col=1,
        max_col=max(sheet.max_column, TRAFFIC_LAST_COLUMN),
    )


def _clear_rotation_sheet(workbook) -> None:
    if ROTATION_SHEET not in workbook.sheetnames:
        return

    sheet = workbook[ROTATION_SHEET]

    _clear_sheet_values(
        sheet,
        min_row=2,
        max_row=sheet.max_row,
        min_col=1,
        max_col=max(sheet.max_column, 10),
    )


def _traffic_formulas(
    traffic_row: int,
    prisma_row: int,
) -> dict[int, str]:
    """
    Builds the formulas used by the shared master template.

    The Prisma row is the original placement row from the pasted export,
    so package rows do not break the Traffic_Doc references.
    """
    r = traffic_row
    p = prisma_row

    return {
        1: (
            f'=IF(D{r}<>"",CONCATENATE('
            f'IF(OR(\'Additional Pixels\'!A$2="Y",'
            f'\'Additional Pixels\'!A$2="Yes"),'
            f'\'Additional Pixels\'!B$2,""),'
            f'IF(OR(\'Additional Pixels\'!A$3="Y",'
            f'\'Additional Pixels\'!A$3="Yes"),'
            f'", "&\'Additional Pixels\'!B$3,""),'
            f'IF(OR(\'Additional Pixels\'!A$4="Y",'
            f'\'Additional Pixels\'!A$4="Yes"),'
            f'", "&\'Additional Pixels\'!B$4,""),'
            f'IF(OR(\'Additional Pixels\'!A$5="Y",'
            f'\'Additional Pixels\'!A$5="Yes"),'
            f'", "&\'Additional Pixels\'!B$5,""),'
            f'IF(OR(\'Additional Pixels\'!A$6="Y",'
            f'\'Additional Pixels\'!A$6="Yes"),'
            f'", "&\'Additional Pixels\'!B$6,""),'
            f'IF(OR(\'Additional Pixels\'!A$7="Y",'
            f'\'Additional Pixels\'!A$7="Yes"),'
            f'", "&\'Additional Pixels\'!B$7,""),'
            f'IF(OR(\'Additional Pixels\'!A$8="Y",'
            f'\'Additional Pixels\'!A$8="Yes"),'
            f'", "&\'Additional Pixels\'!B$8,""),'
            f'IF(OR(\'Additional Pixels\'!A$9="Y",'
            f'\'Additional Pixels\'!A$9="Yes"),'
            f'", "&\'Additional Pixels\'!B$9,""),'
            f'IF(OR(\'Additional Pixels\'!A$10="Y",'
            f'\'Additional Pixels\'!A$10="Yes"),'
            f'", "&\'Additional Pixels\'!B$10,""),'
            f'IF(OR(\'Additional Pixels\'!A$11="Y",'
            f'\'Additional Pixels\'!A$11="Yes"),'
            f'", "&\'Additional Pixels\'!B$11,"")),"")'
        ),
        2: (
            f'=IF(ISNUMBER(SEARCH("*DELETE*",D{r})),"",'
            f'IF(\'{PRISMA_SHEET}\'!J{p}="","",'
            f'\'{PRISMA_SHEET}\'!J{p}))'
        ),
        3: (
            f'=IF(ISNUMBER(SEARCH("*DELETE*",D{r})),"",'
            f'IF(\'{PRISMA_SHEET}\'!O{p}="","",'
            f'\'{PRISMA_SHEET}\'!O{p}))'
        ),
        4: (
            f'=IF(AND(\'{PRISMA_SHEET}\'!U{p}="",'
            f'\'{PRISMA_SHEET}\'!W{p}=""),"",'
            f'IF(\'{PRISMA_SHEET}\'!U{p}="",'
            f'"DELETE BLANK COLUMN Q - SEE INSTRUCTION TAB",'
            f'\'{PRISMA_SHEET}\'!U{p}))'
        ),
        5: (
            f'=IF(ISNUMBER(SEARCH("*DELETE*",D{r})),"",'
            f'IF(\'{PRISMA_SHEET}\'!T{p}="","",'
            f'SUBSTITUTE(\'{PRISMA_SHEET}\'!T{p}," ","")))'
        ),
        6: (
            f'=IFERROR(IF(ISNUMBER(SEARCH("*DELETE*",D{r})),"",'
            f'IF(ISNUMBER(MID(D{r},FIND(":",D{r})+1,2))="TRUE",'
            f'MID(D{r},FIND(":",D{r})+1,2),'
            f'IF(ISNUMBER(SEARCH("*15s*",D{r})),"15",'
            f'IF(ISNUMBER(SEARCH("*30s*",D{r})),"30",'
            f'IF(ISNUMBER(SEARCH("*60s*",D{r})),"60",'
            f'IF(ISNUMBER(SEARCH("*90s*",D{r})),"90",'
            f'IF(ISNUMBER(SEARCH("*6s*",D{r})),"6",""))))))),"")'
        ),
        7: (
            f'=IF(ISNUMBER(SEARCH("*DELETE*",D{r})),"",'
            f'IF(E{r}="0x0",'
            f'IF(ISNUMBER(SEARCH("HULU",D{r})),"Vast",'
            f'IF(ISNUMBER(SEARCH("ROKU",D{r})),"Vast",'
            f'IF(ISNUMBER(SEARCH("ESPN",D{r})),"Vast","Vpaid"))),""))'
        ),
        9: (
            f'=IF(ISNUMBER(SEARCH("*DELETE*",D{r})),"",'
            f'IF(K{r}="","",IF(E{r}="1x1","",'
            f'IF(F{r}="",'
            f'IF(COUNTIF(K{r},"*"&E{r}&"*")>0,"","CHECK DIMENSION"),'
            f'IF(COUNTIF(K{r},"*"&F{r}&"*")>0,"",'
            f'IF(AND(B{r}="*NBC*",D{r}="*Hulu*"),'
            f'"Select ONLY 1920x1080 (15,00-30,000 kbps bitrate) on creative",'
            f'"CHECK DIMENSIONS"))))))'
        ),
        13: (
            f'=IF(H{r}="","100%",'
            f'IF(COUNTIF(\'{ROTATION_SHEET}\'!A:A,H{r})>0,'
            f'"SEE MULTI TAB",'
            f'IFERROR(IF(COUNTIF(\'{ROTATION_SHEET}\'!A:A,'
            f'LEFT(H{r},FIND(",",H{r})-1))>0,'
            f'"SEE MULTI TAB","100%"),"100%")))'
        ),
        14: (
            f'=IF(AND(\'{PRISMA_SHEET}\'!W{p}="",'
            f'\'{PRISMA_SHEET}\'!W{p}=""),"",'
            f'IF(\'{PRISMA_SHEET}\'!W{p}="",'
            f'"DELETE BLANK COLUMN Q - SEE INSTRUCTION TAB",'
            f'\'{PRISMA_SHEET}\'!W{p}))'
        ),
        15: (
            f'=IF(AND(\'{PRISMA_SHEET}\'!X{p}="",'
            f'\'{PRISMA_SHEET}\'!X{p}=""),"",'
            f'IF(\'{PRISMA_SHEET}\'!X{p}="",'
            f'"DELETE BLANK COLUMN Q - SEE INSTRUCTION TAB",'
            f'\'{PRISMA_SHEET}\'!X{p}))'
        ),
    }


def populate_pulte_normal(
    workbook,
    records: list[dict[str, str]],
    creative_files: Iterable,
    complete_urls_text: str,
) -> list[str]:
    if TRAFFIC_SHEET not in workbook.sheetnames:
        raise KeyError(f"Missing worksheet: {TRAFFIC_SHEET}")

    sheet = workbook[TRAFFIC_SHEET]

    # Preserve one clean style row before clearing old output.
    style_source_row = TRAFFIC_FIRST_DATA_ROW
    style_snapshot = {}

    for column in range(1, TRAFFIC_LAST_COLUMN + 1):
        cell = sheet.cell(style_source_row, column)
        style_snapshot[column] = {
            "style": copy(cell._style),
            "number_format": cell.number_format,
            "font": copy(cell.font),
            "fill": copy(cell.fill),
            "border": copy(cell.border),
            "alignment": copy(cell.alignment),
            "protection": copy(cell.protection),
        }

    source_height = sheet.row_dimensions[style_source_row].height

    _clear_old_traffic_rows(sheet)
    _clear_rotation_sheet(workbook)

    creative_names = _creative_file_names(creative_files)
    assignments = _creative_assignments(records, creative_names)
    url_lines = _parse_complete_urls(complete_urls_text)
    warnings: list[str] = []

    if not creative_names:
        warnings.append("No creative filenames received. Upload the individual files or a ZIP bundle.")
    for index, record in enumerate(records):
        traffic_row = TRAFFIC_FIRST_DATA_ROW + index
        prisma_row = int(record["_source_excel_row"])
        placement_name = record["Placement Name"]
        tag_size = _find_dimension(_header_value(record, "Tag size", "Ad size"))
        if tag_size and not _find_dimension(placement_name):
            placement_name += "_" + tag_size

        # Restore the template formatting.
        for column in range(1, TRAFFIC_LAST_COLUMN + 1):
            target = sheet.cell(traffic_row, column)
            snapshot = style_snapshot[column]
            target._style = copy(snapshot["style"])
            target.number_format = snapshot["number_format"]
            target.font = copy(snapshot["font"])
            target.fill = copy(snapshot["fill"])
            target.border = copy(snapshot["border"])
            target.alignment = copy(snapshot["alignment"])
            target.protection = copy(snapshot["protection"])

        sheet.row_dimensions[traffic_row].height = source_height

        # Formula-driven columns.
        for column, formula in _traffic_formulas(
            traffic_row=traffic_row,
            prisma_row=prisma_row,
        ).items():
            sheet.cell(traffic_row, column).value = formula

        # Manual columns.
        ad_name = build_ad_name(placement_name)
        creative_name = assignments.get(_creative_identity(placement_name), "")
        if tag_size and _find_dimension(placement_name) != tag_size:
            creative_name = ""
            warnings.append(f"K{traffic_row}: Prisma tag size conflicts with placement size.")
        complete_url = match_complete_url(
            url_lines=url_lines,
            placement_name=record["Placement Name"],
            ad_name=ad_name,
            placement_index=index,
            total_placements=len(records),
        )

        sheet.cell(traffic_row, 8).value = ad_name       # H: AD Name
        sheet.cell(traffic_row, 10).value = "New"       # J: Action
        sheet.cell(traffic_row, 11).value = creative_name  # K
        sheet.cell(traffic_row, 12).value = "N"         # L
        sheet.cell(traffic_row, 16).value = complete_url  # P

        if not creative_name:
            warnings.append(
                f"K{traffic_row}: Missing or ambiguous creative for {ad_name} — {placement_name}"
            )
        else:
            placement_dimension = _find_dimension(placement_name)
            creative_dimension = _find_dimension(creative_name)

            if (
                placement_dimension
                and creative_dimension
                and placement_dimension.lower()
                != creative_dimension.lower()
            ):
                warnings.append(
                    f"Dimension mismatch — placement "
                    f"{placement_dimension}, creative "
                    f"{creative_dimension}: {placement_name}"
                )

        if not complete_url:
            warnings.append(
                f"P{traffic_row}: Missing or ambiguous URL for {ad_name} — {placement_name}"
            )

    return warnings


def generate_normal_pulte_tsheet(
    prisma_file,
    creative_files,
    complete_urls_text: str,
) -> tuple[bytes, list[str]]:
    """
    Entry point used by Tsheet.py.

    Paste one complete URL per line. For explicit mapping, put a community
    ID, ad name or placement name before a tab and the URL. Use ALL followed
    by a tab for a deliberately shared generic URL. Review warnings before use.
    

    Normal Pulte rules:
      - Uses the same master_template.xlsm as every other account.
      - Uses the complete URL/UTM supplied by the team.
      - Never generates, appends, or changes the UTM.
      - Generates Ad Name.
      - Matches Creative File Name.
      - Keeps the template's CHECK DIMENSION formula.
    """
    if not MASTER_TEMPLATE.exists():
        raise FileNotFoundError(
            f"{MASTER_TEMPLATE.name} was not found in the GitHub repository."
        )

    raw_rows, records = read_prisma_export(prisma_file)

    workbook = load_workbook(
        MASTER_TEMPLATE,
        keep_vba=True,
    )

    paste_prisma_export(
        workbook,
        raw_rows,
    )

    warnings = populate_pulte_normal(
        workbook=workbook,
        records=records,
        creative_files=creative_files,
        complete_urls_text=complete_urls_text,
    )

    # Ask Excel to recalculate formulas when the downloaded file is opened.
    try:
        workbook.calculation.fullCalcOnLoad = True
        workbook.calculation.forceFullCalc = True
        workbook.calculation.calcMode = "auto"
    except Exception:
        pass

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)

    return output.getvalue(), warnings
