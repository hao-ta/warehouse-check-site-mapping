"""Import Huawei serials from legacy .xls and modern .xlsx workbooks.

Supports the standard SN LIST sheet and Serial Number List tables. The original
workbook is never modified, and identifiers are kept as strings.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re
from typing import Iterable, Iterator


@dataclass(frozen=True)
class ExpectedItem:
    source_row: int
    case_no: str
    ctn_no: str
    part_no: str
    description: str
    qty: str
    serial: str
    box_name: str
    contract_no: str
    packing_no: str
    po_no: str
    uom: str = ""
    site: str = ""

    @property
    def serial_key(self) -> str:
        return normalize_serial(self.serial)


@dataclass
class ImportData:
    items: list[ExpectedItem]
    packing_no: str
    warnings: list[str] = field(default_factory=list)

    @property
    def serial_count(self) -> int:
        return sum(bool(item.serial_key) for item in self.items)

    @property
    def nonserial_count(self) -> int:
        return sum(not item.serial_key for item in self.items)

    @property
    def case_count(self) -> int:
        return len({(item.site, item.case_no) for item in self.items})

    @property
    def box_count(self) -> int:
        return len({(item.site, item.case_no, item.box_name) for item in self.items if item.box_name})


@dataclass(frozen=True)
class SerialLocation:
    case_no: str
    box_name: str
    site: str


def to_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return format(value, '.15g')
    return str(value).strip()


def normalize_case(value: object) -> str:
    return to_text(value).strip().upper()


def normalize_serial(value: object) -> str:
    """Ignore case/outer whitespace only; NEVER discard internal characters."""
    return to_text(value).replace("\x00", "").strip().upper()


def parse_decimal(value: object, row: int) -> str:
    text = to_text(value).replace(",", "")
    if not text:
        raise ValueError(f"Dòng {row}: thiếu QTY.")
    try:
        d = Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"Dòng {row}: QTY không hợp lệ: {text!r}.") from exc
    if not d.is_finite() or d < 0:
        raise ValueError(f"Dòng {row}: QTY không được âm/NaN.")
    return format(d.normalize(), "f")


def _header_key(value: object) -> str:
    return re.sub(r"[^A-Z0-9]", "", to_text(value).upper())


def load_location_mapping(
    path: str | Path, packing_no: str, serials: Iterable[str] | None = None
) -> dict[str, SerialLocation]:
    p = Path(path)
    if not p.is_file():
        raise FileNotFoundError(f"Không tìm thấy file: {p}")
    if not packing_no.strip():
        raise ValueError("Lô hàng đang chọn không có Packing List No. để đối chiếu mapping.")

    required = {"CASENO", "BOXNAME", "HWSERIALNO", "PACKINGLIST"}
    sheet_names = _workbook_sheet_names(p)
    for sheet_name in sheet_names:
        rows = _iter_workbook_rows(p, sheet_name)
        indexes = None
        header_row = 0
        for row_no, values in enumerate(rows, 1):
            headers = {_header_key(value): idx for idx, value in enumerate(values) if _header_key(value)}
            if required.issubset(headers):
                indexes = headers
                header_row = row_no
                break
            if row_no >= 30:
                break
        if indexes is None:
            rows.close()
            continue

        locations: dict[str, SerialLocation] = {}
        target_packing = packing_no.strip().upper()
        for row_no, values in enumerate(rows, header_row + 1):
            def value(column: str) -> str:
                index = indexes.get(column)
                return to_text(values[index]) if index is not None and index < len(values) else ""

            if value("PACKINGLIST").upper() != target_packing:
                continue
            serial = value("HWSERIALNO")
            serial_key = normalize_serial(serial)
            if not serial_key:
                continue

            case_no = normalize_case(value("CASENO"))
            box_name = value("BOXNAME")
            site = value("PHYSICALSITENAME") or value("LOGICALNODENAME")
            if not case_no or not box_name:
                raise ValueError(
                    f"Sheet {sheet_name}, dòng {row_no}: mapping S/N {serial!r} thiếu CASE NO. hoặc BOX NAME."
                )
            location = SerialLocation(case_no, box_name, site)
            previous = locations.get(serial_key)
            if previous is not None and previous != location:
                raise ValueError(
                    f"Mapping S/N {serial!r} bị trùng với nhiều vị trí trong Packing List {packing_no}."
                )
            locations[serial_key] = location

        if locations:
            return locations

    if serials is not None:
        locations = _load_shipment_plan_locations(p, sheet_names, packing_no, serials)
        if locations:
            return locations

    raise ValueError(
        f"Không tìm thấy S/N thuộc Packing List {packing_no!r} trong file mapping "
        "có các cột CASE NO., BOX NAME, HW SERIAL NO. và Packing List; "
        "hoặc dòng Shipment plan by site khớp ELCOM, DWDM/Power for DWDM, contract và batch."
    )


def _load_shipment_plan_locations(
    path: Path, sheet_names: list[str], packing_no: str, serials: Iterable[str]
) -> dict[str, SerialLocation]:
    serial_keys = {normalize_serial(serial) for serial in serials if normalize_serial(serial)}
    if not serial_keys:
        raise ValueError("Lô hiện tại không có S/N để ghép với Shipment plan by site.")

    packing_key = packing_no.strip().upper()
    required = ("PARTNER", "LOGICALSITENAME", "PHYSICALSITENAME",
                "HUAWEICONTRACTNO", "SHIPMENTBATCH")
    candidates: list[tuple[str, str]] = []
    for sheet_name in sheet_names:
        if "SHIPMENT PLAN BY SITE" not in sheet_name.strip().upper():
            continue
        rows = _iter_workbook_rows(path, sheet_name)
        indexes = None
        header_row = 0
        for row_no, values in enumerate(rows, 1):
            headers = {_header_key(value): idx for idx, value in enumerate(values) if _header_key(value)}
            domain_index = next(
                (idx for key, idx in headers.items() if key == "DOMAIN" or key.startswith("DOMAIN")),
                None,
            )
            if domain_index is not None and all(column in headers for column in required):
                indexes = {**headers, "DOMAIN": domain_index}
                header_row = row_no
                break
            if row_no >= 30:
                break
        if indexes is None:
            rows.close()
            continue

        def value(values: tuple, column: str) -> str:
            index = indexes[column]
            return to_text(values[index]) if index < len(values) else ""

        for row_no, values in enumerate(rows, header_row + 1):
            partner = value(values, "PARTNER").upper()
            domain = value(values, "DOMAIN").upper()
            if partner != "ELCOM" or domain not in {"DWDM", "POWER FOR DWDM"}:
                continue

            contract = value(values, "HUAWEICONTRACTNO").upper()
            if not contract or not packing_key.startswith(contract):
                continue
            batch_suffix = packing_key[len(contract):].lstrip(" _-")
            batches = {
                batch.strip().upper()
                for batch in re.split(r"[;,\r\n]+", value(values, "SHIPMENTBATCH"))
                if batch.strip()
            }
            if not batch_suffix or batch_suffix not in batches:
                continue

            site = value(values, "LOGICALSITENAME") or value(values, "PHYSICALSITENAME")
            if not site:
                raise ValueError(
                    f"Sheet {sheet_name}, dòng {row_no}: "
                    "thiếu Logical Site Name và Physical Site Name."
                )
            candidates.append((site, domain))

    if not candidates:
        return {}
    unique_candidates = set(candidates)
    if len(unique_candidates) != 1:
        sites = ", ".join(sorted({candidate[0] for candidate in unique_candidates}))
        raise ValueError(
            f"Packing List {packing_no!r} khớp nhiều dòng Shipment plan by site "
            f"của ELCOM (DWDM/Power for DWDM): {sites}."
        )

    site, _ = unique_candidates.pop()
    return {serial_key: SerialLocation("", "", site) for serial_key in serial_keys}


def _workbook_sheet_names(path: Path) -> list[str]:
    if path.suffix.lower() == ".xls":
        try:
            import xlrd
        except ImportError as exc:
            raise RuntimeError("Chưa cài xlrd. Trong PyCharm chạy: pip install -r requirements.txt") from exc
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            return book.sheet_names()
        finally:
            book.release_resources()
    if path.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            return list(wb.sheetnames)
        finally:
            wb.close()
    raise ValueError("Chỉ hỗ trợ file Excel .xls hoặc .xlsx.")


def _iter_workbook_rows(path: Path, sheet_name: str = "SN LIST") -> Iterator[tuple]:
    sheet_name = sheet_name.strip().upper()
    if path.suffix.lower() == ".xls":
        try:
            import xlrd
        except ImportError as exc:
            raise RuntimeError("Chưa cài xlrd. Trong PyCharm chạy: pip install -r requirements.txt") from exc
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            names = {name.strip().upper(): name for name in book.sheet_names()}
            if sheet_name not in names:
                if sheet_name == "SN LIST":
                    raise ValueError("Không tìm thấy sheet 'SN LIST' trong file Excel.")
                return
            sheet = book.sheet_by_name(names[sheet_name])
            for index in range(sheet.nrows):
                yield tuple(sheet.row_values(index))
        finally:
            book.release_resources()
    elif path.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            names = {name.strip().upper(): name for name in wb.sheetnames}
            if sheet_name not in names:
                if sheet_name == "SN LIST":
                    raise ValueError("Không tìm thấy sheet 'SN LIST' trong file Excel.")
                return
            yield from wb[names[sheet_name]].iter_rows(values_only=True)
        finally:
            wb.close()
    else:
        raise ValueError("Chỉ hỗ trợ file Excel .xls hoặc .xlsx.")


def _packing_units(path: Path) -> dict[tuple[str, str, str], str]:
    columns = ('CASENO', 'BOXNAME', 'PARTNUMBER', 'UOM')
    units: dict[tuple[str, str, str], set[str]] = {}
    last_case = ''
    rows = _iter_workbook_rows(path, 'PACKING LIST')
    column_indexes = None
    for row_no, values in enumerate(rows, 1):
        headers = {_header_key(v): i for i, v in enumerate(values)}
        if all(column in headers for column in columns):
            column_indexes = tuple(headers[column] for column in columns)
            break
        if row_no >= 30:
            break
    if column_indexes is None:
        rows.close()
        return {}
    for values in rows:
        case, box, part, unit = (to_text(values[i]) if i < len(values) else '' for i in column_indexes)
        last_case = normalize_case(case) or last_case
        if last_case and box and part:
            units.setdefault((last_case, box, part), set()).add(unit.upper())
    return {key: next(iter(values)) for key, values in units.items() if len(values) == 1}


def _packing_sites(path: Path) -> dict[tuple[str, str], str]:
    """Read per-box site labels embedded in PACKING LIST NOTE cells."""
    columns = ('CASENO', 'BOXNAME', 'NOTE')
    sites: dict[tuple[str, str], set[str]] = {}
    last_case = ''
    last_box = ''
    rows = _iter_workbook_rows(path, 'PACKING LIST')
    indexes = None
    for row_no, values in enumerate(rows, 1):
        headers = {_header_key(v): i for i, v in enumerate(values)}
        if all(column in headers for column in columns):
            indexes = tuple(headers[column] for column in columns)
            break
        if row_no >= 30:
            break
    if indexes is None:
        rows.close()
        return {}
    for values in rows:
        case, box, note = (to_text(values[i]) if i < len(values) else '' for i in indexes)
        last_case = normalize_case(case) or last_case
        last_box = box or last_box
        match = re.search(r'\bSITE\s*:\s*(.*?)(?=\s{2,}|$)', note, re.IGNORECASE)
        site = match.group(1).strip() if match else ''
        if site and last_case and last_box:
            sites.setdefault((last_case, last_box), set()).add(site)
    return {key: next(iter(values)) for key, values in sites.items() if len(values) == 1}


def _load_serial_number_list(path: Path, sheet_names: list[str]) -> ImportData:
    packing_no = ""
    contract_no = ""
    results: list[ExpectedItem] = []
    seen_serials: set[str] = set()
    serial_number = 0

    for sheet_name in sheet_names:
        rows = list(_iter_workbook_rows(path, sheet_name))
        header_row = None
        headers = None
        for row_num, values in enumerate(rows, 1):
            keys = {_header_key(value): idx for idx, value in enumerate(values) if _header_key(value)}
            for label, target in (("PACKINGLISTNO", "packing"), ("CONTRACTNO", "contract")):
                index = keys.get(label)
                if index is not None and index + 1 < len(values):
                    value = to_text(values[index + 1])
                    if value:
                        if target == "packing":
                            packing_no = value
                        else:
                            contract_no = value

            if not {"MODEL", "SERIALNUMBER"}.issubset(keys):
                continue
            header_row = row_num
            headers = keys
            break

        if headers is None or header_row is None:
            continue

        model_index = headers["MODEL"]
        serial_index = headers["SERIALNUMBER"]
        last_model = ""
        for data in rows[header_row:]:
            model = to_text(data[model_index]) if model_index < len(data) else ""
            model = model or last_model
            serials = to_text(data[serial_index]) if serial_index < len(data) else ""
            if not serials:
                continue
            if not model:
                raise ValueError("Serial Number List có S/N nhưng thiếu MODEL.")
            last_model = model

            tokens = re.split(r"\s*[–—−]\s*|\s+-\s+|[,;\r\n]+", serials)
            for serial in (token.strip() for token in tokens):
                if not serial:
                    continue
                serial_number += 1
                serial_key = normalize_serial(serial)
                if serial_key in seen_serials:
                    raise ValueError(f"Serial bị trùng trong Serial Number List: {serial!r}.")
                seen_serials.add(serial_key)
                results.append(ExpectedItem(
                    source_row=serial_number,
                    case_no="1",
                    ctn_no="",
                    part_no=model,
                    description="Serial Number List",
                    qty="1",
                    serial=serial,
                    box_name="",
                    contract_no=contract_no,
                    packing_no=packing_no,
                    po_no="",
                ))
        if results:
            break

    if not results:
        raise ValueError(
            "Không nhận diện được tiêu đề SN LIST hoặc bảng Serial Number List có MODEL và SERIAL NUMBER."
        )
    warnings = [
        "Packing List không gán S/N theo CASE/BOX; các S/N được đưa vào CASE 1, "
        "không có BOX NAME. Mở nhóm thiếu BOX NAME để kiểm."
    ]
    return ImportData(items=results, packing_no=packing_no or path.stem, warnings=warnings)


def load_sn_list(path: str | Path) -> ImportData:
    p = Path(path)
    if not p.is_file():
        raise FileNotFoundError(f"Không tìm thấy file: {p}")

    sheet_names = _workbook_sheet_names(p)
    if "SN LIST" not in {name.strip().upper() for name in sheet_names}:
        return _load_serial_number_list(p, sheet_names)

    iterator = iter(_iter_workbook_rows(p))
    headers: dict[str, int] | None = None
    header_row = 0
    for row_num, values in enumerate(iterator, start=1):
        keys = {_header_key(value): idx for idx, value in enumerate(values) if _header_key(value)}
        if {"CASENO", "PARTNUMBER", "HWSERIALNO", "QTY"}.issubset(keys):
            headers = keys
            header_row = row_num
            break
        if row_num >= 30:
            break
    if headers is None:
        raise ValueError("Không nhận diện được tiêu đề SN LIST: cần CASE NO., PART NUMBER, QTY, HW SERIAL NO.")
    packing_units = _packing_units(p)
    packing_sites = _packing_sites(p)

    def get(row: tuple, column: str) -> object:
        idx = headers.get(column)
        return row[idx] if idx is not None and idx < len(row) else ""

    results: list[ExpectedItem] = []
    warnings: list[str] = []
    seen_box_serials: dict[tuple[str, str], int] = {}
    last_case = ""
    for row_num, values in enumerate(iterator, start=header_row + 1):
        raw_case = get(values, "CASENO")
        raw_part = get(values, "PARTNUMBER")
        raw_serial = get(values, "HWSERIALNO")
        case_no = normalize_case(raw_case) or last_case
        part_no = to_text(raw_part)
        serial = to_text(raw_serial)
        if not part_no and not serial:
            # Skip empty lines, totals, and report footers. Never count them as items.
            continue
        if not case_no:
            raise ValueError(f"Dòng {row_num}: có vật tư nhưng thiếu CASE NO.")
        if not part_no:
            raise ValueError(f"Dòng {row_num}: có serial nhưng thiếu PART NUMBER.")
        last_case = case_no
        qty = parse_decimal(get(values, "QTY"), row_num)
        box_name = to_text(get(values, "BOXNAME"))
        if not box_name:
            warnings.append(f"Dòng {row_num}: thiếu BOX NAME; mở nhóm không có mã hộp theo kiện để kiểm.")
        if raw_serial is not None and isinstance(raw_serial, (float, int)) and not isinstance(raw_serial, bool):
            warnings.append(f"Dòng {row_num}: serial đang ở định dạng số; có thể mất số 0 đầu.")
        serial_key = normalize_serial(serial)
        if serial_key:
            box_serial = (box_name, serial_key)
            if box_serial in seen_box_serials:
                raise ValueError(
                    f"Serial trùng trong cùng BOX NAME {box_name or '(trống)'!r}: "
                    f"{serial!r} (dòng {seen_box_serials[box_serial]} và {row_num})."
                )
            seen_box_serials[box_serial] = row_num
            if Decimal(qty) != 1:
                warnings.append(f"Dòng {row_num}: có serial và QTY={qty}; cần quét S/N và xác nhận số lượng riêng.")
        results.append(ExpectedItem(
            source_row=row_num,
            case_no=case_no,
            ctn_no=to_text(get(values, "CTNNO")),
            part_no=part_no,
            description=to_text(get(values, "DESCRIPTION")),
            qty=qty,
            serial=serial,
            box_name=box_name,
            contract_no=to_text(get(values, "CONTRACTNO")),
            packing_no=to_text(get(values, "PLNO")),
            po_no=to_text(get(values, "PONO")),
            uom=to_text(get(values, "UOM")).upper() or packing_units.get((case_no, box_name, part_no), ''),
            site=to_text(get(values, "SITE")) or packing_sites.get((case_no, box_name), ""),
        ))

    if not results:
        raise ValueError("Sheet SN LIST không có dòng dữ liệu hợp lệ.")
    packing_nos = {item.packing_no for item in results if item.packing_no}
    packing_no = next(iter(packing_nos)) if len(packing_nos) == 1 else p.stem
    if not packing_nos:
        warnings.append("Không có P/L No. trong SN LIST; dùng tên file làm tên lô.")
    return ImportData(items=results, packing_no=packing_no, warnings=warnings)
