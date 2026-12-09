"""Обобщаване на произволни Excel файлове с еднаква структура.

- Първият файл е образецът: от него се взимат оформлението, текстовете и формулите.
- Обработват се всички листове. Листовете се съпоставят по име, а ако името е различно,
  по позиция (когато файловете имат еднакъв брой листове).
- Числата се сумират клетка по клетка. Клетките с формули в образеца не се пипат
  (Excel ги преизчислява от сумите).
- Заглавни числа (години, номера на колони, кодове на редове) не се сумират: това са
  числа, които са еднакви във всички файлове (виж header_cells).
- Редовете със „средна“, „процент“ или „%“ в надписа се осредняват, а не се сумират
  (може да се изключи).
- По желание във файла се добавят и листовете на всеки входен файл, а сумите стават
  формули, които сочат към тях.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from .budget_common import (GREEN_HEX, RED_HEX, clean_number, copy_sheet, is_formula, open_for_edit,
                            ready_folder, safe_title, sheet_ref)
from .readers import SUPPORTED_EXT, Grid, detect_format, load_grid

SOURCES_SHEET = "Източници"


def _norm(name: str) -> str:
    return " ".join(str(name).lower().split())


def is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _is_year(v: float) -> bool:
    return float(v).is_integer() and 1990 <= v <= 2100


def _fmt(p: Path) -> str:
    try:
        return detect_format(p)
    except OSError:
        return "unknown"


def default_output(files: list[Path]) -> Path:
    """Папка „... ГОТОВИ“ до първия файл, име „Обобщено - <първия файл>“."""
    base = choose_base(files)
    ext = ".xlsm" if base.suffix.lower() == ".xlsm" and _fmt(base).startswith("ooxml") else ".xlsx"
    return ready_folder(files[0].parent) / f"Обобщено - {base.stem}{ext}"


def choose_base(files: list[Path], unreadable: set[Path] | frozenset = frozenset()) -> Path:
    """Образецът е първият файл, който по съдържание е .xlsx/.xlsm (за да се запази оформлението);
    ако няма такъв - първият прочетен файл."""
    readable = [p for p in files if p not in unreadable] or files
    return next((p for p in readable if _fmt(p).startswith("ooxml")), readable[0])


def match_sheets(base_names: list[str], names: list[str]) -> dict[str, str]:
    """Кой лист на файла отговаря на кой лист на образеца: по име, иначе по позиция
    (листът на същото място, ако не е съпоставен с друг по име)."""
    by_norm = {_norm(n): n for n in names}
    out = {}
    for b in base_names:
        if _norm(b) in by_norm:
            out[b] = by_norm[_norm(b)]
    used = set(out.values())
    for i, b in enumerate(base_names):
        if b not in out and i < len(names) and names[i] not in used:
            out[b] = names[i]
            used.add(names[i])
    return out


def numeric_cells(rows_list: list[list[list]]) -> dict[tuple[int, int], list[float]]:
    """Всички клетки (0-базирани), в които поне един файл има число -> числата от всички файлове."""
    vals: dict[tuple[int, int], list[float]] = {}
    for rows in rows_list:
        for r, row in enumerate(rows):
            for c, v in enumerate(row):
                if is_number(v):
                    vals.setdefault((r, c), []).append(float(v))
    return vals


AVG_RX = re.compile(r"\bсредн\w*\s+\w{3,}|процент|%")


def _row_label(row: list, before: int) -> str:
    return " ".join(x for x in row[:before] if isinstance(x, str) and not is_formula(x)).lower()


def is_average_row(row: list, before: int) -> bool:
    """Ред със средна стойност или процент - такива не се сумират, а се осредняват."""
    return bool(AVG_RX.search(_row_label(row, before)))


def _has_label(row: list, before: int) -> bool:
    return any(isinstance(x, str) and len(x.strip()) > 3 and not is_formula(x) for x in row[:before])


def header_cells(vals: dict[tuple[int, int], list[float]], n_files: int,
                 base_rows: list[list] | None = None) -> set[tuple[int, int]]:
    """Клетки, които не са данни, а заглавни числа:
    - години (1990-2100), еднакви във всички файлове;
    - ред без текстов надпис, в който всички числа са еднакви във всички файлове (номера на колони);
    - колона с поне 3 различни числа, еднакви във всички файлове (кодове на редове)."""
    skip = {k for k, v in vals.items() if all(_is_year(x) for x in v) and len(set(v)) == 1}
    if n_files < 2:
        return skip
    base_rows = base_rows or []

    def same(k):
        v = vals[k]
        return len(v) == n_files and len(set(v)) == 1

    by_row: dict[int, list] = {}
    by_col: dict[int, list] = {}
    for (r, c) in vals:
        by_row.setdefault(r, []).append((r, c))
        by_col.setdefault(c, []).append((r, c))
    for r, group in by_row.items():
        nonzero = [k for k in group if any(x != 0 for x in vals[k])]
        first = min(c for _, c in group)
        row = base_rows[r] if r < len(base_rows) else []
        if nonzero and all(same(k) for k in nonzero) and not _has_label(row, first):
            skip.update(nonzero)
    for c, group in by_col.items():
        nonzero = [k for k in group if any(x != 0 for x in vals[k])]
        distinct = {vals[k][0] for k in nonzero}
        if len(nonzero) >= 3 and len(distinct) == len(nonzero) and all(same(k) for k in nonzero):
            skip.update(nonzero)
    return skip


@dataclass
class FileInfo:
    path: Path
    matched: dict[str, str] = field(default_factory=dict)   # лист в образеца -> лист във файла
    extra: list[str] = field(default_factory=list)          # листове, които ги няма в образеца
    error: str | None = None


@dataclass
class SheetInfo:
    name: str
    files: int = 0
    summed: int = 0
    skipped_header: int = 0
    skipped_text: int = 0
    kept_formulas: int = 0
    averaged: int = 0


def _short(path: Path, used: set[str]) -> str:
    s = re.sub(r"\s+", " ", path.stem).strip()[:18] or "Файл"
    base, k = s, 2
    while s in used:
        s = f"{base[:15]} {k}"
        k += 1
    used.add(s)
    return s


def _freeze_external_formulas(ws, rows: list[list]):
    """В копието на лист формулите с препратки към други листове се заменят със стойностите им."""
    for row in ws.iter_rows():
        for cell in row:
            if type(cell).__name__ == "MergedCell" or not is_formula(cell.value):
                continue
            if "!" in cell.value or "[" in cell.value:
                r, c = cell.row - 1, cell.column - 1
                cell.value = rows[r][c] if r < len(rows) and c < len(rows[r]) else None


def run(files: list[Path], out_path: Path | None = None, with_sources: bool = True, average_rows: bool = True,
        log: Callable[[str], None] = print, progress: Callable[[int, int], None] | None = None):
    """Обобщава файловете в един нов файл. Връща (път до файла, информация за листовете, за файловете)."""
    from openpyxl.styles import Font, PatternFill

    files = [Path(p) for p in files]
    files = [p for p in files if p.suffix.lower() in SUPPORTED_EXT and not p.name.startswith("~$")]
    if len(files) < 2:
        raise RuntimeError("Изберете поне два файла (.xlsx, .xlsm, .xls или .ods).")
    total_steps = len(files) + 2
    step = 0

    def tick():
        nonlocal step
        step += 1
        if progress:
            progress(step, total_steps)

    log(f"Файлове за обобщаване: {len(files)}")

    # --- четене (един нечетим файл не спира обобщаването на останалите)
    loaded: dict[Path, Grid] = {}
    errors: dict[Path, str] = {}
    for p in files:
        try:
            loaded[p] = load_grid(p)
        except Exception as e:  # noqa: BLE001
            errors[p] = str(e)
            log(f"  ✗ {e}")
        tick()
    if len(loaded) < 2:
        msg = "Прочетени са по-малко от два файла - няма какво да се обобщи."
        if errors:
            msg += "\n\nНечетими файлове:\n" + "\n\n".join(errors.values())
        raise RuntimeError(msg)
    base = choose_base(files, set(errors))
    files = [base] + [p for p in files if p != base]
    log(f"Образец (оформление, текстове и формули): {base.name}")
    base_grid = loaded[base]
    base_names = list(base_grid)
    grids: list[Grid | None] = []
    infos: list[FileInfo] = []
    for p in files:
        info = FileInfo(p)
        infos.append(info)
        if p in errors:
            info.error = errors[p]
            grids.append(None)
            continue
        g = loaded[p]
        info.matched = match_sheets(base_names, list(g))
        info.extra = [n for n in g if n not in info.matched.values()]
        grids.append(g)
        missing = [b for b in base_names if b not in info.matched]
        note = f"листове: {len(info.matched)} от {len(base_names)}"
        if missing:
            note += f"; липсват: {', '.join(missing)}"
        if info.extra:
            note += f"; не са в образеца (пропуснати): {', '.join(info.extra)}"
        log(f"  {'✓' if not missing else '!'} {p.name}: {note}")
    ok = [(i, g) for i, g in zip(infos, grids) if g is not None]

    # --- сумиране
    wb, ext = open_for_edit(base)
    if out_path is None:
        out_path = default_output(files)
    out_path = Path(out_path)
    if out_path.suffix.lower() != ext:
        out_path = out_path.with_suffix(ext)   # .xlsm с макроси не може да се запише като .xlsx

    sheet_infos: list[SheetInfo] = []
    sums: dict[str, dict[tuple[int, int], float]] = {}
    averaged: dict[str, set[tuple[int, int]]] = {}
    for j, sname in enumerate(base_names):
        ws = wb.worksheets[j]
        rows_list = [(info, g[info.matched[sname]]) for info, g in ok if sname in info.matched]
        si = SheetInfo(sname, files=len(rows_list))
        sheet_infos.append(si)
        vals = numeric_cells([rows for _, rows in rows_list])
        skip = header_cells(vals, len(rows_list), base_grid[sname])
        acc = {}
        avgs: set[tuple[int, int]] = set()
        for (r, c), v in vals.items():
            if (r, c) in skip:
                si.skipped_header += 1
                continue
            cell = ws.cell(r + 1, c + 1)
            if type(cell).__name__ == "MergedCell":
                continue
            if is_formula(cell.value):
                si.kept_formulas += 1
                continue
            if isinstance(cell.value, str) and cell.value.strip():
                si.skipped_text += 1
                continue
            base_row = base_grid[sname][r] if r < len(base_grid[sname]) else []
            if average_rows and is_average_row(base_row, c):
                avgs.add((r, c))
                total = sum(v) / len(v)
                si.averaged += 1
            else:
                total = sum(v)
                si.summed += 1
            acc[(r, c)] = total
            cell.value = clean_number(round(total, 6))
        sums[sname] = acc
        averaged[sname] = avgs

    # --- листове на всеки файл и формули към тях
    if with_sources:
        used: set[str] = set()
        titles: dict[str, list[str]] = {s: [] for s in base_names}
        for info, g in ok:
            short = _short(info.path, used)
            try:
                swb, _ = open_for_edit(info.path)
                for sname in base_names:
                    src_name = info.matched.get(sname)
                    if src_name is None:
                        continue
                    sws = swb[src_name]
                    t = short if len(base_names) == 1 else f"{short} - {src_name}"
                    new_ws = copy_sheet(sws, wb, t)
                    _freeze_external_formulas(new_ws, g[src_name])
                    new_ws.sheet_properties.tabColor = "92D050"
                    titles[sname].append(new_ws.title)
            except Exception as e:  # noqa: BLE001
                info.error = (info.error + "; " if info.error else "") + f"листовете не са копирани: {e}"
                log(f"  ! {info.path.name}: листовете не са копирани: {e}")
        for j, sname in enumerate(base_names):
            ws = wb.worksheets[j]
            for (r, c) in sums[sname]:
                refs = [sheet_ref(t, r + 1, c + 1) for t in titles[sname]]
                if not refs:
                    continue
                if (r, c) in averaged[sname]:
                    ws.cell(r + 1, c + 1).value = f"=AVERAGE({','.join(refs)})"
                else:
                    ws.cell(r + 1, c + 1).value = "=" + "+".join(refs)
        wb.calculation.fullCalcOnLoad = True
    tick()

    # --- лист с източниците
    chk = wb.create_sheet(safe_title(SOURCES_SHEET, wb))
    chk.append(["Файл", "Съпоставени листове", "Липсващи листове", "Листове извън образеца", "Бележка"])
    for info in infos:
        missing = [b for b in base_names if b not in info.matched]
        pairs = [b if b == s else f"{b} ← {s}" for b, s in info.matched.items()]
        chk.append([str(info.path), ", ".join(pairs), ", ".join(missing), ", ".join(info.extra),
                    info.error or ("образец" if info.path == base else "")])
        color = RED_HEX if (info.error or missing) else GREEN_HEX
        chk.cell(chk.max_row, 1).fill = PatternFill("solid", start_color=color, end_color=color)
    chk.append([])
    chk.append(["Лист", "Файлове", "Сумирани клетки", "Осреднени клетки (средни стойности и %)",
                "Заглавни числа (не са сумирани)", "Текст в образеца (не е сумиран)", "Формули от образеца"])
    hdr2 = chk.max_row
    for si in sheet_infos:
        chk.append([si.name, si.files, si.summed, si.averaged, si.skipped_header, si.skipped_text,
                    si.kept_formulas])
    for r in (1, hdr2):
        for c in chk[r]:
            c.font = Font(bold=True)
    for col, w in zip("ABCDEFG", (60, 40, 25, 30, 30, 30, 22)):
        chk.column_dimensions[col].width = w

    wb.active = 0
    for w in wb.worksheets:
        w.sheet_view.tabSelected = w is wb.worksheets[0]
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    tick()
    total = sum(si.summed for si in sheet_infos)
    avg_total = sum(si.averaged for si in sheet_infos)
    log(f"Листове: {len(base_names)}, сумирани клетки: {total}"
        + (f", осреднени (средни стойности и %): {avg_total}" if avg_total else ""))
    if errors:
        log(f"ВНИМАНИЕ: не са включени {len(errors)} нечетими файла (виж по-горе и лист „{SOURCES_SHEET}“).")
    log(f"Готово. Обобщеният файл е: {out_path}")
    return out_path, sheet_infos, infos
