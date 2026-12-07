"""Detecta cambios en todas las hojas de dos libros de matrices."""

from collections import Counter
from pathlib import Path
import re

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter, coordinate_to_tuple


def _texto(value):
    return "" if value is None else str(value).strip()


def _clave(value):
    return re.sub(r"\s+", " ", _texto(value)).casefold()


def _tipo(nombre):
    n = _clave(nombre)
    return "Carpeta" if any(x in n for x in ("carpeta", "compartid", "\\\\", "/")) else "Sistema o servicio"


def _permiso(value):
    text = _texto(value)
    return "" if text in {"-", "–", "—"} else text


def _principal(book):
    matches = [s for s in book if _clave(s.title) == "matriz de accesos"]
    if len(matches) != 1:
        raise ValueError("Debe existir una única hoja llamada 'Matriz de Accesos'.")
    sheet = matches[0]
    header = next(sheet.iter_rows(min_row=6, max_row=6, values_only=True))
    last = max((i for i, v in enumerate(header, 1) if _texto(v)), default=0)
    if last < 4:
        raise ValueError("La hoja principal no tiene encabezados de accesos en la fila 6.")
    resources = {}
    counts = Counter()
    for col in range(4, last + 1):
        name = _texto(header[col - 1])
        if name:
            key = _clave(name)
            counts[key] += 1
            resources[(key, counts[key])] = (name, col)
    cargos = {}
    counts.clear()
    for row_no, row in enumerate(sheet.iter_rows(min_row=7, max_col=last, values_only=True), 7):
        name = _texto(row[1])
        if not name:
            continue
        department = _texto(row[2])
        key = (_clave(name), _clave(department))
        counts[key] += 1
        permissions = {}
        for resource_key, (_, col) in resources.items():
            value = _permiso(row[col - 1])
            if value:
                permissions[resource_key] = value
        cargos[(key, counts[key])] = (name, department, row_no, permissions)
    return sheet.title, resources, cargos


def _value_key(value):
    """Compare displayed cell values while ignoring surrounding whitespace."""
    if value is None or value == "":
        return None
    if isinstance(value, str):
        return (str, value.strip())
    return (type(value), value)


def _cell_map(sheet):
    """Return cells with content without scanning style-only worksheet columns."""
    return {
        cell.coordinate: cell.value
        for cell in sheet._cells.values()
        if cell.value is not None and cell.value != ""
    }


def _row_reference(sheet, row, column):
    """Use the nearest non-empty cell to the left to identify the changed record."""
    return next(
        (_texto(sheet.cell(row, col).value)
         for col in range(column - 1, 0, -1)
         if _texto(sheet.cell(row, col).value)),
        "",
    )


def _other_sheet_changes(old_book, new_book):
    """Compare every sheet except the main access matrix cell by cell."""
    main_key = "matriz de accesos"
    old_sheets = {_clave(sheet.title): sheet for sheet in old_book
                  if _clave(sheet.title) != main_key}
    new_sheets = {_clave(sheet.title): sheet for sheet in new_book
                  if _clave(sheet.title) != main_key}
    changes = []
    counts = Counter()

    def add(category, sheet_name, coordinate="", row_reference="",
            before="", after=""):
        changes.append((category, sheet_name, coordinate, row_reference,
                        before, after))
        counts[_clave(sheet_name)] += 1

    for sheet_key in old_sheets.keys() | new_sheets.keys():
        old_sheet = old_sheets.get(sheet_key)
        new_sheet = new_sheets.get(sheet_key)
        sheet_name = (new_sheet or old_sheet).title
        if old_sheet is None or new_sheet is None:
            sheet = new_sheet or old_sheet
            category = "Hoja agregada" if new_sheet else "Hoja retirada"
            cells = _cell_map(sheet)
            if not cells:
                add(category, sheet_name, before=old_sheet.title if old_sheet else "",
                    after=new_sheet.title if new_sheet else "")
                continue
            for coordinate, value in cells.items():
                row, column = coordinate_to_tuple(coordinate)
                row_ref = _row_reference(sheet, row, column)
                add(category, sheet_name, coordinate, row_ref,
                    "" if new_sheet else value, value if new_sheet else "")
            continue

        if old_sheet.title != new_sheet.title:
            add("Nombre de hoja modificado", sheet_name,
                before=old_sheet.title, after=new_sheet.title)

        old_cells, new_cells = _cell_map(old_sheet), _cell_map(new_sheet)
        for coordinate in old_cells.keys() | new_cells.keys():
            before = old_cells.get(coordinate)
            after = new_cells.get(coordinate)
            if _value_key(before) == _value_key(after):
                continue
            row, column = coordinate_to_tuple(coordinate)
            row_ref = _row_reference(new_sheet, row, column)
            if not row_ref:
                row_ref = _row_reference(old_sheet, row, column)
            category = (
                "Valor agregado" if before is None or before == "" else
                "Valor retirado" if after is None or after == "" else
                "Valor modificado"
            )
            add(category, sheet_name, coordinate, row_ref,
                before if before is not None else "",
                after if after is not None else "")

    changes.sort(key=lambda item: tuple(_clave(value) for value in item[:3]))
    return changes, counts


def comparar_matrices(antigua: Path, actual: Path, destino: Path):
    """Compara todas las hojas y devuelve (ruta del XLSX, cambios detectados)."""
    old = load_workbook(antigua, read_only=False, data_only=False)
    new = load_workbook(actual, read_only=False, data_only=False)
    changes = []
    try:
        old_name, old_resources, old_jobs = _principal(old)
        new_name, new_resources, new_jobs = _principal(new)

        def add(category, job="", department="", resource="", before="", after=""):
            changes.append((category, job, department, resource, before, after))

        for key in old_resources.keys() | new_resources.keys():
            before, after = old_resources.get(key), new_resources.get(key)
            if before and not after:
                kind = _tipo(before[0])
                add(kind + (" retirada" if kind == "Carpeta" else " retirado"), resource=before[0])
            elif after and not before:
                kind = _tipo(after[0])
                add(kind + (" nueva" if kind == "Carpeta" else " nuevo"), resource=after[0])
            elif before[0] != after[0]:
                add("Encabezado modificado", resource=after[0], before=before[0], after=after[0])

        for key in old_jobs.keys() | new_jobs.keys():
            before, after = old_jobs.get(key), new_jobs.get(key)
            job, dept, _, _ = after or before
            if not before or not after:
                add("Cargo nuevo" if after else "Cargo retirado", job, dept)
            old_perms = before[3] if before else {}
            new_perms = after[3] if after else {}
            for resource_key in old_perms.keys() | new_perms.keys():
                old_value, new_value = old_perms.get(resource_key, ""), new_perms.get(resource_key, "")
                resource = (new_resources.get(resource_key) or old_resources.get(resource_key))[0]
                if _clave(old_value) == _clave(new_value):
                    continue
                category = ("Acceso añadido" if not old_value else
                            "Acceso retirado" if not new_value else "Rol o acceso modificado")
                add(category, job, dept, resource, old_value, new_value)

        other_changes, other_counts = _other_sheet_changes(old, new)

    finally:
        old.close()
        new.close()

    changes.sort(key=lambda x: tuple(_clave(v) for v in x[:4]))
    book = Workbook()
    headers = ("Categoría", "Cargo", "Gerencia/Jefatura", "Sistema o carpeta", "Valor antiguo", "Valor actual")
    sheet = book.active
    sheet.title = "Cambios Matriz de Accesos"
    sheet.append(headers)
    category_colors = {
        "Acceso añadido": "DCEEF9",
        "Acceso retirado": "8FBBDD",
        "Cargo retirado": "F4B8B8",
        "Carpeta retirada": "F4B8B8",
        "Sistema o servicio retirado": "F4B8B8",
        "Cargo nuevo": "C7EBC5",
        "Carpeta nueva": "C7EBC5",
        "Sistema o servicio nuevo": "C7EBC5",
        "Rol o acceso modificado": "5B9BD5",
    }
    for row in changes:
        sheet.append(row)
        color = category_colors.get(row[0])
        if color:
            sheet.cell(sheet.max_row, 1).fill = PatternFill("solid", fgColor=f"FF{color}")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, sheet.max_row)}"
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="FF17365D")
        cell.font = Font(color="FFFFFF", bold=True)
    for i in range(1, len(headers) + 1):
        sheet.column_dimensions[get_column_letter(i)].width = 32 if i < 6 else 24

    other_sheet = book.create_sheet("Cambios en otras hojas")
    other_headers = (
        "Categoría", "Hoja", "Celda", "Referencia de fila",
        "Valor antiguo", "Valor actual",
    )
    other_sheet.append(other_headers)
    if other_changes:
        for row in other_changes:
            other_sheet.append(row)
            color = {
                "Valor agregado": "C7EBC5",
                "Hoja agregada": "C7EBC5",
                "Valor retirado": "F4B8B8",
                "Hoja retirada": "F4B8B8",
                "Valor modificado": "5B9BD5",
            }.get(row[0])
            if color:
                other_sheet.cell(other_sheet.max_row, 1).fill = PatternFill(
                    "solid", fgColor=f"FF{color}"
                )
    else:
        other_sheet.append(("Sin diferencias", "No hubo cambios en las demás hojas."))
    other_sheet.freeze_panes = "A2"
    other_sheet.auto_filter.ref = (
        f"A1:{get_column_letter(len(other_headers))}"
        f"{max(1, other_sheet.max_row)}"
    )
    for cell in other_sheet[1]:
        cell.fill = PatternFill("solid", fgColor="FF17365D")
        cell.font = Font(color="FFFFFF", bold=True)
    for i, width in enumerate((22, 30, 14, 38, 48, 48), 1):
        other_sheet.column_dimensions[get_column_letter(i)].width = width

    summary = book.create_sheet("Resumen por hoja")
    summary.append(("Hoja", "Cambios detectados", "Estado"))
    main_name = old_name.strip()
    summary.append((main_name, len(changes),
                    "Con cambios" if changes else "Sin cambios"))
    summary_names = [name for name in old.sheetnames
                     if _clave(name) != "matriz de accesos"]
    old_sheet_keys = {_clave(name) for name in summary_names}
    summary_names.extend(
        name for name in new.sheetnames
        if _clave(name) != "matriz de accesos" and _clave(name) not in old_sheet_keys
    )
    for name in summary_names:
        change_count = other_counts.get(_clave(name), 0)
        summary.append((name, change_count,
                        "Con cambios" if change_count else "Sin cambios"))
    for cell in summary[1]:
        cell.fill = PatternFill("solid", fgColor="FF17365D")
        cell.font = Font(color="FFFFFF", bold=True)
    summary.freeze_panes = "A2"
    summary.auto_filter.ref = f"A1:C{summary.max_row}"
    summary.column_dimensions["A"].width = 34
    summary.column_dimensions["B"].width = 22
    summary.column_dimensions["C"].width = 18

    destino.parent.mkdir(parents=True, exist_ok=True)
    book.save(destino)
    return destino, len(changes) + len(other_changes)
