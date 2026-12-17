"""Excel → Word. No Office process or internet connection is required."""
from __future__ import annotations

import csv
import io
import json
import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime, time
from decimal import Decimal, InvalidOperation
from pathlib import Path
from threading import Event
from typing import Callable
from zipfile import ZipFile

from lxml import etree
from openpyxl import load_workbook

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}
SPACE = "{http://www.w3.org/XML/1998/namespace}space"
TOKEN = re.compile(r"(?<![\w@])@[A-Za-z_][A-Za-z0-9_]*")
ALIASES = {"@litf": "@lit", "@truban": "@trucban"}
LABELS = {
    "@ngay": "Ngày lập", "@thang": "Tháng lập", "@lydo": "Lý do sử dụng xe",
    "@loaixe": "Loại xe", "@tugio": "Giờ đi", "@tuphut": "Phút đi",
    "@tungay": "Ngày đi", "@tuthang": "Tháng đi", "@dengio": "Giờ về",
    "@denphut": "Phút về", "@denngay": "Ngày về", "@denthang": "Tháng về",
    "@quangduong": "Tuyến đường", "@km": "Số km", "@lit": "Số lít",
    "@laixe": "Lái xe", "@trucban": "Người đề nghị", "@chihuy": "Người điều xe",
    "@phophong": "Lãnh đạo duyệt", "@nam": "Năm", "@bienso": "Biển kiểm soát",
    "@diemden": "Điểm đến", "@sochuyen": "Số chuyến", "@typesep": "Chức vụ lãnh đạo",
}
# Chosen in the app rather than Excel: PTP = phó trưởng phòng, TP = trưởng phòng.
APP_FIELDS = {"@typesep"}


def app_values(head_of_department: bool = False) -> dict[str, str]:
    return {"@typesep": "TP" if head_of_department else "PTP"}


class InputError(ValueError):
    """An actionable error that can be shown directly to the user."""


def clean_header(value: object) -> str:
    text = str(value or "").strip()
    if not text.startswith("@"):
        text = "@" + text
    return ALIASES.get(text, text)


def cell_text(cell) -> str:
    value = cell.value
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%d/%m/%Y %H:%M") if value.time() != time() else value.strftime("%d/%m/%Y")
    if isinstance(value, date):
        return value.strftime("%d/%m/%Y")
    if isinstance(value, time):
        return value.strftime("%H:%M")
    if isinstance(value, bool):
        return "Có" if value else "Không"
    if isinstance(value, (int, float)):
        if not math.isfinite(value):
            raise InputError(f"Ô {cell.coordinate}: số không hợp lệ.")
        # Honor simple Excel masks such as 00 for hours, minutes, and days.
        if re.fullmatch(r"0+", cell.number_format) and float(value).is_integer():
            return str(int(value)).zfill(len(cell.number_format))
        return str(int(value)) if float(value).is_integer() else format(value, ".15g")
    return str(value).strip().replace("\r\n", "\n").replace("\r", "\n")


@dataclass
class DataRow:
    number: int
    values: dict[str, str]
    errors: list[str] = field(default_factory=list)


@dataclass
class SheetData:
    name: str
    headers: list[str]
    rows: list[DataRow]
    last_row: int
    header_row: int
    source: str

    def select(self, start: int | None = None, end: int | None = None) -> list[DataRow]:
        if start is None and end is None:
            return self.rows[:]
        if start is None or end is None or start <= self.header_row or end < start:
            raise InputError(f"Chọn khoảng dòng hợp lệ: từ dòng {self.header_row + 1}, dòng cuối ≥ dòng đầu.")
        if end > self.last_row:
            raise InputError(f"Dòng cuối vượt quá dòng có dữ liệu cuối cùng ({self.last_row}).")
        return [r for r in self.rows if start <= r.number <= end]


def sheet_names(path: Path | str) -> list[str]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return wb.sheetnames[:]
    finally:
        wb.close()


def read_sheet(path: Path | str, name: str, header_row: int = 1) -> SheetData:
    if header_row < 1:
        raise InputError("Dòng tiêu đề phải từ 1 trở lên.")
    wb = load_workbook(path, read_only=True, data_only=False)
    cached = None
    try:
        if name not in wb.sheetnames:
            raise InputError(f"Không tìm thấy sheet '{name}'.")
        ws = wb[name]
        raw = next(ws.iter_rows(min_row=header_row, max_row=header_row), ())
        columns: list[tuple[int, str]] = []
        for i, c in enumerate(raw):
            if c.value is None or not str(c.value).strip():
                continue
            header = clean_header(c.value)
            if not TOKEN.fullmatch(header):
                raise InputError(f"Tiêu đề ô {c.coordinate} không hợp lệ: '{c.value}'. Chọn sheet dữ liệu có các cột @ngay, @thang…")
            if header in [h for _, h in columns]:
                raise InputError(f"Trùng tên cột {header} ở dòng tiêu đề.")
            columns.append((i, header))
        if not columns:
            raise InputError(f"Dòng {header_row} không có tiêu đề. Hãy chọn đúng sheet và dòng tiêu đề.")
        rows: list[DataRow] = []
        cached_rows = None
        for number, cells in enumerate(ws.iter_rows(min_row=header_row + 1, max_col=max(i for i, _ in columns) + 1), header_row + 1):
            # Inspect original values so that a formula with a missing cache isn't treated as blank.
            if not any(cells[i].value is not None and str(cells[i].value).strip() for i, _ in columns):
                continue
            values: dict[str, str] = {}
            errors: list[str] = []
            for i, key in columns:
                c = cells[i]
                if c.data_type == "f":
                    if cached is None:
                        cached = load_workbook(path, read_only=True, data_only=True)
                        cached_rows = iter(cached[name].iter_rows(min_row=header_row + 1, max_col=max(j for j, _ in columns) + 1))
                        cache_number = header_row
                    while cache_number < number:
                        cache_cells = next(cached_rows)
                        cache_number += 1
                    c = cache_cells[i]
                    if c.value is None:
                        errors.append(f"{key}: công thức chưa có kết quả. Mở Excel, tính lại và lưu file.")
                if c.data_type == "e":
                    errors.append(f"{key}: lỗi Excel {c.value}.")
                try:
                    values[key] = cell_text(c)
                except InputError as exc:
                    values[key] = ""
                    errors.append(str(exc))
            rows.append(DataRow(number, values, errors))
        return SheetData(name, [h for _, h in columns], rows, rows[-1].number if rows else header_row,
                         header_row, str(Path(path).resolve()))
    finally:
        wb.close()
        if cached is not None:
            cached.close()


def paragraph_nodes(root):
    """Group text by its nearest paragraph, including paragraphs in text boxes."""
    for p in root.iter(f"{{{W}}}p"):
        nodes = []
        for node in p.iter(f"{{{W}}}t"):
            if next(node.iterancestors(f"{{{W}}}p"), None) is p:
                nodes.append(node)
        if nodes:
            yield nodes


def replace_nodes(nodes, values: dict[str, str]) -> None:
    original = "".join(n.text or "" for n in nodes)
    positions = []
    offset = 0
    for node in nodes:
        positions.append((offset, offset + len(node.text or ""), node))
        offset += len(node.text or "")
    # Reverse replacement keeps original offsets valid even across several runs.
    for match in reversed(list(TOKEN.finditer(original))):
        key = ALIASES.get(match.group(), match.group())
        if key not in values:
            raise InputError(f"Mẫu Word yêu cầu cột {key} nhưng Excel chưa có.")
        touched = [(a, b, n) for a, b, n in positions if a < match.end() and b > match.start()]
        for index, (a, b, node) in enumerate(touched):
            text = node.text or ""
            left, right = max(0, match.start() - a), min(b - a, match.end() - a)
            node.text = text[:left] + (values[key] if index == 0 else "") + text[right:]
            node.set(SPACE, "preserve")
    # Word needs explicit line-break/tab elements, not literal newlines in w:t.
    for node in nodes:
        text = node.text or ""
        if "\n" not in text and "\t" not in text:
            continue
        parts = re.split(r"([\n\t])", text)
        node.text = parts[0]
        anchor = node
        for part in parts[1:]:
            if part in ("\n", "\t"):
                new = etree.Element(f"{{{W}}}{'br' if part == chr(10) else 'tab'}")
            else:
                new = etree.Element(f"{{{W}}}t")
                new.text = part
                new.set(SPACE, "preserve")
            anchor.addnext(new)
            anchor = new


# Thứ tự con của <w:style> theo chuẩn OOXML. WPS Office ghi <w:uiPriority> sau <w:qFormat>,
# Microsoft Word coi đó là sai cấu trúc và báo "unreadable content".
STYLE_ORDER = {f"{{{W}}}{tag}": i for i, tag in enumerate((
    "name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden", "uiPriority",
    "semiHidden", "unhideWhenUsed", "qFormat", "locked", "personal", "personalCompose",
    "personalReply", "rsid", "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr"))}


def normalize_styles(content: bytes) -> bytes:
    """Sắp lại thứ tự phần tử trong styles.xml cho đúng chuẩn mà Word yêu cầu."""
    root = WordTemplate.parse(content)
    changed = False
    for style in root.iter(f"{{{W}}}style"):
        children = list(style)
        ordered = sorted(children, key=lambda n: STYLE_ORDER.get(n.tag, len(STYLE_ORDER)))
        if ordered != children:
            changed = True
            for child in children:
                style.remove(child)
            style.extend(ordered)
    if not changed:
        return content
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


class WordTemplate:
    def __init__(self, path: Path | str):
        self.path = str(Path(path).resolve())
        self.content = Path(path).read_bytes()
        self.tokens: set[str] = set()
        self.parts: list[str] = []
        self.fixed_years: set[str] = set()
        with ZipFile(io.BytesIO(self.content)) as z:
            if "word/document.xml" not in z.namelist():
                raise InputError("File đã chọn không phải mẫu Word .docx hợp lệ.")
            for name in z.namelist():
                if not name.startswith("word/") or not name.endswith(".xml"):
                    continue
                root = self.parse(z.read(name))
                texts = ["".join(n.text or "" for n in nodes) for nodes in paragraph_nodes(root)]
                found = {m.group() for text in texts for m in TOKEN.finditer(text)}
                if found:
                    self.parts.append(name)
                    self.tokens.update(found)
                for text in texts:
                    self.fixed_years.update(re.findall(r"năm\s+(20\d{2})", text, re.I))
        if not self.tokens:
            raise InputError("Mẫu Word chưa có trường @ten_cot để điền dữ liệu.")
        self.required = {ALIASES.get(t, t) for t in self.tokens} - APP_FIELDS

    @staticmethod
    def parse(content: bytes):
        return etree.fromstring(content, parser=etree.XMLParser(resolve_entities=False, no_network=True))

    def check_columns(self, headers: list[str]) -> None:
        missing = self.required - set(headers)
        if missing:
            raise InputError("Excel thiếu các cột trong mẫu Word: " + ", ".join(sorted(missing)))

    def render(self, values: dict[str, str]) -> bytes:
        # App fields default to their unchecked state so callers only pass Excel values when they want.
        values = app_values() | values
        result = io.BytesIO()
        with ZipFile(io.BytesIO(self.content)) as source, ZipFile(result, "w") as target:
            for info in source.infolist():
                content = source.read(info.filename)
                if info.filename in self.parts:
                    root = self.parse(content)
                    for nodes in paragraph_nodes(root):
                        replace_nodes(nodes, values)
                    content = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                elif info.filename == "word/styles.xml":
                    content = normalize_styles(content)
                target.writestr(info, content)
        return result.getvalue()

    def preview_text(self, values: dict[str, str]) -> str:
        with ZipFile(io.BytesIO(self.render(values))) as z:
            root = self.parse(z.read("word/document.xml"))
            paragraphs = []
            for paragraph in root.iter(f"{{{W}}}p"):
                text = []
                for node in paragraph.iter():
                    if next(node.iterancestors(f"{{{W}}}p"), None) is not paragraph:
                        continue
                    if node.tag == f"{{{W}}}t":
                        text.append(node.text or "")
                    elif node.tag in (f"{{{W}}}br", f"{{{W}}}cr"):
                        text.append("\n")
                    elif node.tag == f"{{{W}}}tab":
                        text.append("\t")
                paragraphs.append("".join(text))
            return "\n".join(paragraphs)


def validate_row(row: DataRow, template: WordTemplate) -> list[str]:
    errors = row.errors[:]
    values = row.values
    for key in sorted(template.required):
        if not values.get(key, "").strip():
            errors.append(f"Thiếu {LABELS.get(key, key)} ({key}).")
    bounds = {
        "@ngay": (1, 31), "@thang": (1, 12), "@tugio": (0, 23), "@dengio": (0, 23),
        "@tuphut": (0, 59), "@denphut": (0, 59), "@tungay": (1, 31), "@denngay": (1, 31),
        "@tuthang": (1, 12), "@denthang": (1, 12), "@nam": (1900, 9999),
    }
    numbers: dict[str, int] = {}
    for key, (low, high) in bounds.items():
        text = values.get(key, "")
        if not text:
            continue
        try:
            number = Decimal(text.replace(",", "."))
            if not number.is_finite() or number != number.to_integral_value() or not low <= number <= high:
                raise ValueError
            numbers[key] = int(number)
        except (InvalidOperation, ValueError):
            errors.append(f"{LABELS[key]} ({key}) phải là số nguyên từ {low} đến {high}.")
    for key in ("@km", "@lit", "@sochuyen"):
        if not values.get(key):
            continue
        try:
            number = Decimal(values[key].replace(",", "."))
            if not number.is_finite() or number < 0:
                raise ValueError
        except (InvalidOperation, ValueError):
            errors.append(f"{LABELS[key]} ({key}) phải là số không âm.")
    year = numbers.get("@nam") if "@nam" in template.required else None
    if year is None and len(template.fixed_years) == 1:
        year = int(next(iter(template.fixed_years)))
    if year is not None:
        for day, month, label in (("@ngay", "@thang", "Ngày lập"), ("@tungay", "@tuthang", "Ngày đi"), ("@denngay", "@denthang", "Ngày về")):
            if day in numbers and month in numbers:
                try:
                    date(year, numbers[month], numbers[day])
                except ValueError:
                    errors.append(f"{label} {numbers[day]:02}/{numbers[month]:02}/{year} không tồn tại.")
    return list(dict.fromkeys(errors))


def safe_filename(text: str) -> str:
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", text)
    text = re.sub(r"\s+", " ", text).strip(" .")[:85].rstrip(" .")
    if not text:
        text = "Lenh_dieu_xe"
    if text.split(".")[0].upper() in {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}:
        text = "_" + text
    return text


def document_name(row: DataRow, prefix: str) -> str:
    v = row.values
    detail = "_".join(filter(None, [v.get("@ngay"), v.get("@thang"), v.get("@loaixe"), v.get("@laixe")]))
    return f"{safe_filename(prefix)}_dong_{row.number:04d}_{safe_filename(detail)}.docx"


def export_batch(data: SheetData, template: WordTemplate, output: Path | str,
                 rows: list[DataRow], prefix: str = "Lenh_dieu_xe", skip_invalid: bool = False,
                 cancel: Event | None = None, progress: Callable | None = None,
                 extra: dict[str, str] | None = None) -> dict:
    template.check_columns(data.headers)
    extra = extra or {}
    if not rows:
        raise InputError("Không có dòng dữ liệu nào trong phạm vi đã chọn.")
    checked = [(row, validate_row(row, template)) for row in rows]
    bad = [(r, e) for r, e in checked if e]
    if bad and not skip_invalid:
        first, errors = bad[0]
        raise InputError(f"Có {len(bad)} dòng cần sửa. Dòng {first.number}: " + " ".join(errors)
                         + "\nSửa Excel rồi nạp lại, hoặc bật ‘Bỏ qua dòng lỗi’ để xuất các dòng hợp lệ.")
    if len(bad) == len(checked):
        raise InputError("Tất cả dòng đã chọn đều có lỗi. Hãy kiểm tra chi tiết và sửa Excel trước khi xuất.")
    base = Path(output).expanduser()
    base.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    directory = base / f"XangDau_{stamp}"
    suffix = 1
    while True:
        try:
            directory.mkdir()
            break
        except FileExistsError:
            directory = base / f"XangDau_{stamp}_{suffix}"
            suffix += 1
    records = []
    cancelled = False
    for index, (row, errors) in enumerate(checked):
        if cancel is not None and cancel.is_set():
            cancelled = True
            for pending, _ in checked[index:]:
                records.append({"row": pending.number, "status": "Chưa xuất (đã dừng)", "file": "", "message": ""})
            break
        filename = ""
        if errors:
            status, message = "Bỏ qua", " ".join(errors)
        else:
            try:
                filename = document_name(row, prefix)
                content = template.render(row.values | extra)
                destination = directory / filename
                # Exclusive creation prevents silent overwrites even if another process writes here.
                with destination.open("xb") as handle:
                    try:
                        handle.write(content)
                    except Exception:
                        handle.close()
                        destination.unlink(missing_ok=True)
                        raise
                status, message = "Thành công", ""
            except Exception as exc:
                status, message, filename = "Lỗi", str(exc), ""
        records.append({"row": row.number, "status": status, "file": filename, "message": message})
        if progress:
            progress(index + 1, len(rows), row.number)
    result = {
        "folder": str(directory.resolve()), "source": data.source, "sheet": data.name,
        "template": template.path, "created_at": datetime.now().isoformat(timespec="seconds"),
        "selected": len(rows), "success": sum(r["status"] == "Thành công" for r in records),
        "skipped": sum(r["status"] == "Bỏ qua" for r in records),
        "failed": sum(r["status"] == "Lỗi" for r in records), "cancelled": cancelled,
        "records": records,
    }
    # Reports are useful even when the batch was stopped or a particular row failed.
    with (directory / "Bao_cao.csv").open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Dòng Excel", "Trạng thái", "Tên file", "Chi tiết"])
        for record in records:
            # Avoid interpreting template/user text as formulas when the report is opened in Excel.
            writer.writerow([("'" + str(value)) if str(value).startswith(("=", "+", "-", "@")) else value
                             for value in record.values()])
    (directory / "Bao_cao.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    return result
