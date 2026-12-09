"""Четене на таблици (.xlsx, .xlsm, .xls, .ods) като решетка от стойности.

Резултатът е dict: име на лист -> списък от редове, всеки ред е списък от стойности.
Индексите са 0-базирани (ред 0 = ред 1 в Excel).
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

Grid = dict[str, list[list]]

SUPPORTED_EXT = {".xlsx", ".xlsm", ".xls", ".ods"}

_NUM_RE = re.compile(r"^[+-]?(\d{1,3}([  ]\d{3})+|\d+)([.,]\d+)?$")


def to_number(v):
    """Връща число или None. Приема и текст като '1 234,5'."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        s = v.strip()
        if not s or not _NUM_RE.match(s):
            return None
        s = s.replace(" ", "").replace(" ", "").replace(",", ".")
        try:
            return float(s)
        except ValueError:
            return None
    return None


class ReadError(ValueError):
    """Файлът не може да се прочете; съобщението е на български и назовава файла."""


def detect_format(path: str | Path) -> str:
    """Истинският формат на файла по съдържанието, а не по разширението:
    ooxml (.xlsx/.xlsm), ooxml_encrypted (защитен .xlsx), xls, ods, xml2003, html, empty, unknown."""
    path = Path(path)
    with open(path, "rb") as fh:
        head = fh.read(4096)
    if not head:
        return "empty"
    if head.startswith(b"PK\x03\x04"):
        try:
            with zipfile.ZipFile(path) as z:
                names = set(z.namelist())
        except zipfile.BadZipFile:
            return "unknown"
        if "content.xml" in names and "xl/workbook.xml" not in names:
            return "ods"
        return "ooxml"
    if head.startswith(b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"):
        try:
            import olefile
            with olefile.OleFileIO(str(path)) as ole:
                if ole.exists("EncryptionInfo"):
                    return "ooxml_encrypted"
        except Exception:  # noqa: BLE001
            pass
        return "xls"
    text = head.lstrip(b"\xef\xbb\xbf \t\r\n").lower()
    if text.startswith(b"<"):
        if b"urn:schemas-microsoft-com:office:spreadsheet" in head.lower() and b"<html" not in text[:300]:
            return "xml2003"
        if b"<html" in text or b"<table" in text or b"<!doctype" in text[:20]:
            return "html"
        if b"urn:schemas-microsoft-com:office:spreadsheet" in head.lower():
            return "xml2003"
    return "unknown"


FORMAT_LABEL = {
    "ooxml": "Excel (.xlsx)", "ooxml_encrypted": "защитен Excel (.xlsx)", "xls": "стар Excel (.xls)",
    "ods": "OpenDocument (.ods)", "xml2003": "XML таблица на Excel 2003", "html": "уеб страница (HTML)",
}


def _read_error(path: Path, fmt: str, err: Exception | None = None) -> ReadError:
    if fmt == "empty":
        why = "файлът е празен (0 байта)."
    elif fmt == "unknown":
        why = ("това не е Excel файл, въпреки разширението (може да е повреден, недоизтеглен "
               "или временен файл на Excel). Отворете го в Excel и го запишете отново като .xlsx.")
    else:
        why = f"файлът е {FORMAT_LABEL.get(fmt, fmt)}, но не се чете: {err}"
    return ReadError(f"Файлът „{path.name}“ не може да се прочете: {why}\n({path})")


def _decrypt_ooxml(path: Path):
    """Отключва .xlsx, защитен само с паролата по подразбиране на Excel (само за четене)."""
    import io
    import msoffcrypto
    with open(path, "rb") as fh:
        office = msoffcrypto.OfficeFile(fh)
        try:
            office.load_key(password="VelvetSweatshop")
            buf = io.BytesIO()
            office.decrypt(buf)
        except Exception as e:  # noqa: BLE001
            raise ReadError(f"Файлът „{path.name}“ е защитен с парола. Отворете го в Excel, махнете паролата "
                            f"(Файл → Информация → Защита на работната книга) и го запишете отново.\n({path})") from e
    buf.seek(0)
    return buf


def open_openpyxl(path: str | Path, keep_vba: bool = False, data_only: bool = False, read_only: bool = False):
    """Отваря файла с openpyxl, ако по съдържание е .xlsx/.xlsm (вкл. защитен с паролата по подразбиране).
    Връща None, ако файлът е в друг формат (.xls, .ods, HTML...)."""
    import openpyxl
    path = Path(path)
    fmt = detect_format(path)
    if fmt == "ooxml":
        src = path
    elif fmt == "ooxml_encrypted":
        src = _decrypt_ooxml(path)
    else:
        return None
    try:
        return openpyxl.load_workbook(src, keep_vba=keep_vba, data_only=data_only, read_only=read_only)
    except Exception as e:  # noqa: BLE001
        raise _read_error(path, fmt, e) from e


def load_grid(path: str | Path) -> Grid:
    """Чете файла според истинския му формат (разширението може да е грешно)."""
    path = Path(path)
    if not path.is_file():
        raise ReadError(f"Файлът „{path.name}“ не съществува.\n({path})")
    fmt = detect_format(path)
    try:
        if fmt in ("ooxml", "ooxml_encrypted"):
            return _load_openpyxl(path)
        if fmt == "xls":
            return _load_xls(path)
        if fmt == "ods":
            return _load_ods(path)
        if fmt == "xml2003":
            return _load_xml2003(path)
        if fmt == "html":
            return _load_html(path)
    except ReadError:
        raise
    except Exception as e:  # noqa: BLE001
        raise _read_error(path, fmt, e) from e
    raise _read_error(path, fmt)


def sheet_names(path: str | Path) -> list[str]:
    try:
        path = Path(path)
        fmt = detect_format(path)
        if fmt in ("ooxml", "ooxml_encrypted"):
            wb = open_openpyxl(path, read_only=True)
            names = list(wb.sheetnames)
            wb.close()
            return names
        if fmt == "xls":
            return _open_xls(path).sheet_names()
        return list(load_grid(path).keys())
    except Exception:  # noqa: BLE001
        return []


def _load_openpyxl(path: Path) -> Grid:
    wb = open_openpyxl(path, data_only=True)
    out: Grid = {}
    for ws in wb.worksheets:
        rows = []
        for row in ws.iter_rows(min_row=1, min_col=1, max_row=ws.max_row,
                                max_col=ws.max_column, values_only=True):
            rows.append(list(row))
        out[ws.title] = rows
    wb.close()
    return out


def _open_xls(path: Path):
    import xlrd
    try:
        return xlrd.open_workbook(path)
    except xlrd.biffh.XLRDError as e:
        if "encrypted" not in str(e).lower():
            raise
    # Файлът е "заключен" с паролата по подразбиране на Excel (само за четене)
    import io
    import msoffcrypto
    with open(path, "rb") as fh:
        office = msoffcrypto.OfficeFile(fh)
        office.load_key(password="VelvetSweatshop")
        buf = io.BytesIO()
        office.decrypt(buf)
    return xlrd.open_workbook(file_contents=buf.getvalue())


def _load_xls(path: Path) -> Grid:
    import xlrd
    wb = _open_xls(path)
    out: Grid = {}
    for sh in wb.sheets():
        rows = []
        for r in range(sh.nrows):
            row = []
            for c in range(sh.ncols):
                t = sh.cell_type(r, c)
                v = sh.cell_value(r, c)
                if t in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    v = None
                elif t == xlrd.XL_CELL_ERROR:
                    v = None
                row.append(v)
            rows.append(row)
        out[sh.name] = rows
    return out


_ODS_NS = {
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
}


def _q(prefix: str, tag: str) -> str:
    return f"{{{_ODS_NS[prefix]}}}{tag}"


def _load_ods(path: Path) -> Grid:
    """Лек четец на .ods без външни библиотеки (само стойности)."""
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("content.xml"))
    out: Grid = {}
    MAX_REPEAT = 2000  # пазим се от "безкрайни" повторени празни редове/колони
    for table in root.iter(_q("table", "table")):
        name = table.get(_q("table", "name"))
        rows: list[list] = []
        for row in table.iter(_q("table", "table-row")):
            rrep = int(row.get(_q("table", "number-rows-repeated"), "1"))
            cells: list = []
            for cell in row:
                if cell.tag not in (_q("table", "table-cell"), _q("table", "covered-table-cell")):
                    continue
                crep = int(cell.get(_q("table", "number-columns-repeated"), "1"))
                vtype = cell.get(_q("office", "value-type"))
                val = None
                if vtype in ("float", "percentage", "currency"):
                    try:
                        val = float(cell.get(_q("office", "value")))
                    except (TypeError, ValueError):
                        val = None
                elif vtype is not None:
                    texts = ["".join(p.itertext()) for p in cell.iter(_q("text", "p"))]
                    val = "\n".join(texts) if texts else None
                cells.extend([val] * min(crep, MAX_REPEAT))
            while cells and cells[-1] is None:
                cells.pop()
            rows.extend([list(cells) for _ in range(min(rrep, MAX_REPEAT))])
        while rows and not rows[-1]:
            rows.pop()
        width = max((len(r) for r in rows), default=0)
        for r in rows:
            r.extend([None] * (width - len(r)))
        out[name] = rows
    return out


_EN_NUM_RE = re.compile(r"^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$")


def _cell_value(text: str | None):
    if text is None:
        return None
    t = text.strip()
    if not t:
        return None
    if _EN_NUM_RE.match(t):   # 1,234.56 (английски запис)
        return float(t.replace(",", ""))
    n = to_number(t)
    return n if n is not None else t


def _pad(rows: list[list]) -> list[list]:
    width = max((len(r) for r in rows), default=0)
    for r in rows:
        r.extend([None] * (width - len(r)))
    return rows


def _load_xml2003(path: Path) -> Grid:
    """XML таблица на Excel 2003 (често се записва с разширение .xls)."""
    ns = "urn:schemas-microsoft-com:office:spreadsheet"
    q = lambda t: f"{{{ns}}}{t}"  # noqa: E731
    root = ET.parse(path).getroot()
    out: Grid = {}
    for ws in root.iter(q("Worksheet")):
        name = ws.get(q("Name")) or f"Лист{len(out) + 1}"
        rows: list[list] = []
        table = ws.find(q("Table"))
        if table is not None:
            for row in table.iter(q("Row")):
                idx = row.get(q("Index"))
                if idx:
                    while len(rows) < int(idx) - 1:
                        rows.append([])
                cells: list = []
                for cell in row.iter(q("Cell")):
                    ci = cell.get(q("Index"))
                    if ci:
                        cells.extend([None] * (int(ci) - 1 - len(cells)))
                    data = cell.find(q("Data"))
                    val = None
                    if data is not None:
                        txt = "".join(data.itertext())
                        if data.get(q("Type")) == "Number":
                            try:
                                val = float(txt)
                            except ValueError:
                                val = _cell_value(txt)
                        else:
                            val = _cell_value(txt)
                    cells.append(val)
                    cells.extend([None] * int(cell.get(q("MergeAcross"), "0")))
                rows.append(cells)
        out[name] = _pad(rows)
    return out


def _load_html(path: Path) -> Grid:
    """Таблици от уеб страница, записана като .xls (често при изтеглени справки). Всяка таблица е лист."""
    from html.parser import HTMLParser

    raw = path.read_bytes()
    m = re.search(rb'charset=["\']?([\w-]+)', raw[:4000], re.I)
    enc = m.group(1).decode() if m else "utf-8"
    try:
        html = raw.decode(enc)
    except (LookupError, UnicodeDecodeError):
        html = raw.decode("cp1251", errors="replace")

    class P(HTMLParser):
        def __init__(self):
            super().__init__()
            self.tables: list[list[list]] = []
            self.depth = 0
            self.row: list | None = None
            self.cell: list[str] | None = None
            self.span = 1

        def handle_starttag(self, tag, attrs):
            if tag == "table":
                self.depth += 1
                if self.depth == 1:
                    self.tables.append([])
            elif self.depth == 1 and tag == "tr":
                self.row = []
            elif self.depth == 1 and tag in ("td", "th") and self.row is not None:
                self.cell = []
                try:
                    self.span = max(1, int(dict(attrs).get("colspan") or 1))
                except ValueError:
                    self.span = 1
            elif tag == "br" and self.cell is not None:
                self.cell.append("\n")

        def handle_endtag(self, tag):
            if tag == "table":
                self.depth -= 1
            elif self.depth == 1 and tag in ("td", "th") and self.cell is not None and self.row is not None:
                self.row.append(_cell_value(" ".join("".join(self.cell).split(" "))))
                self.row.extend([None] * (self.span - 1))
                self.cell = None
            elif self.depth == 1 and tag == "tr" and self.row is not None:
                self.tables[-1].append(self.row)
                self.row = None

        def handle_data(self, data):
            if self.cell is not None:
                self.cell.append(data)

    p = P()
    p.feed(html)
    out: Grid = {}
    for i, t in enumerate(p.tables, start=1):
        if t:
            out[f"Лист{i}"] = _pad(t)
    if not out:
        raise ValueError("в страницата няма таблици")
    return out
