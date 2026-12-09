"""Lee listados de cargos y detecta diferencias entre SGA y la matriz."""

from __future__ import annotations

import csv
import re
import unicodedata
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook


_TIPO_HEADERS = ("tipo", "categoria", "rubro", "regimen")
_CARGO_HEADERS = ("cargo", "puesto", "denominacion", "nombrecargo")
_GERENCIA_HEADERS = ("gerencia", "jefatura", "unidad")
_VALOR_HEADERS = (
    "estado", "valor", "rol", "acceso", "habilitado", "marca", "activo"
)
_NO_ACCESO = {"", "-", "—", "–", "no", "false", "0", "inactivo", "deshabilitado"}


def _texto(value) -> str:
    return "" if value is None else str(value).strip()


def _clave(value) -> str:
    text = unicodedata.normalize("NFKD", _texto(value))
    text = "".join(char for char in text if not unicodedata.combining(char))
    return re.sub(r"[^a-zA-Z0-9]+", "", text).casefold()


_NO_ACCESO_KEYS = {_clave(item) for item in _NO_ACCESO}


def _tipo_visible(value) -> str:
    text = _texto(value)
    return text


def _es_encabezado(row) -> bool:
    values = {_clave(value) for value in row if _texto(value)}
    has_cargo = any(any(token in value for token in _CARGO_HEADERS) for value in values)
    has_comparable = any(
        any(token in value for token in (*_GERENCIA_HEADERS, *_VALOR_HEADERS))
        for value in values
    )
    return has_cargo and has_comparable


def _registros_con_encabezado(rows, header_index: int):
    headers = [_clave(value) for value in rows[header_index]]

    def find_column(tokens):
        return next(
            (index for index, value in enumerate(headers)
             if any(token in value for token in tokens)),
            None,
        )

    cargo_col = find_column(_CARGO_HEADERS)
    if cargo_col is None:
        return []
    tipo_col = find_column(_TIPO_HEADERS)
    gerencia_col = find_column(_GERENCIA_HEADERS)
    valor_col = find_column(_VALOR_HEADERS)
    records = []
    for row in rows[header_index + 1:]:
        if cargo_col >= len(row):
            continue
        cargo = _texto(row[cargo_col])
        if not cargo:
            continue
        tipo = _tipo_visible(
            row[tipo_col] if tipo_col is not None and tipo_col < len(row) else ""
        )
        gerencia = (
            _texto(row[gerencia_col])
            if gerencia_col is not None and gerencia_col < len(row) else ""
        )
        valor = _texto(row[valor_col]) if valor_col is not None and valor_col < len(row) else ""
        records.append((tipo, cargo, gerencia, valor))
    return records


def _registros_sin_encabezado(rows):
    """Lee el formato tabular de los adjuntos: tipo, cargo y estado/marca."""
    records = []
    for row in rows:
        values = list(row)
        while values and not _texto(values[-1]):
            values.pop()
        if not values:
            continue
        if len(values) == 1:
            tipo, cargo, gerencia, valor = "General", _texto(values[0]), "", ""
        elif len(values) == 2:
            tipo, cargo, gerencia, valor = (
                "General", _texto(values[0]), "", _texto(values[1])
            )
        elif len(values) == 3:
            tipo, cargo = _tipo_visible(values[0]), _texto(values[1])
            gerencia, valor = "", _texto(values[2])
        else:
            tipo, cargo = _tipo_visible(values[0]), _texto(values[1])
            gerencia = _texto(values[2])
            valor = " | ".join(_texto(item) for item in values[3:] if _texto(item))
        if cargo and _clave(cargo) not in {"cargo", "puesto", "tipo"}:
            records.append((tipo, cargo, gerencia, valor))
    return records


def _leer_excel(path: Path):
    workbook = load_workbook(path, read_only=False, data_only=True)
    records = []
    try:
        for sheet in workbook.worksheets:
            # La matriz institucional concentra los cargos en A:B y puede tener
            # miles de columnas con formato; para esta hoja solo se compara la
            # presencia del cargo, como en el listado de referencia (marca X).
            if (
                _clave(sheet.title) == "matrizdeaccesos"
                and "cargo" in _clave(sheet.cell(6, 2).value)
            ):
                for row_number in range(7, sheet.max_row + 1):
                    tipo = _tipo_visible(sheet.cell(row_number, 1).value)
                    cargo = _texto(sheet.cell(row_number, 2).value)
                    if cargo:
                        records.append((tipo, cargo, "", "X"))
                continue

            # Trabaja solo con celdas que contienen datos: algunos libros tienen
            # columnas vacías con formato que inflan mucho su dimensión declarada.
            cells_by_row = defaultdict(dict)
            for cell in sheet._cells.values():
                if cell.value is not None and _texto(cell.value):
                    cells_by_row[cell.row][cell.column] = cell.value
            rows = []
            for row_number in sorted(cells_by_row):
                values = cells_by_row[row_number]
                row = [None] * max(values)
                for column, value in values.items():
                    row[column - 1] = value
                rows.append(row)
            if not rows:
                continue
            header_index = next(
                (index for index, row in enumerate(rows[:30]) if _es_encabezado(row)),
                None,
            )
            if header_index is None:
                records.extend(_registros_sin_encabezado(rows))
            else:
                records.extend(_registros_con_encabezado(rows, header_index))
    finally:
        workbook.close()
    if not records:
        raise ValueError(f"No se encontraron cargos con datos en '{path.name}'.")
    return records


def _leer_texto_delimitado(content: str, origen: str):
    if not content.strip():
        raise ValueError(f"Pega los datos de {origen} antes de analizar.")
    sample = content[:8192]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters="\t;|,")
    except csv.Error:
        dialect = csv.excel_tab
    rows = list(csv.reader(content.splitlines(), dialect))
    header_index = next(
        (index for index, row in enumerate(rows[:30]) if _es_encabezado(row)), None
    )
    records = (
        _registros_con_encabezado(rows, header_index)
        if header_index is not None
        else _registros_sin_encabezado(rows)
    )
    if not records:
        raise ValueError(f"No se encontraron cargos con datos en {origen}.")
    return records


def _leer_delimitado(path: Path):
    content = None
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            content = path.read_text(encoding=encoding)
            break
        except UnicodeDecodeError:
            continue
    if content is None:
        raise ValueError(f"No se pudo leer el archivo '{path.name}'.")
    return _leer_texto_delimitado(content, path.name)


def _leer_archivo(path: Path):
    if not path.is_file():
        raise ValueError(f"No existe el archivo: {path}")
    suffix = path.suffix.casefold()
    if suffix in {".xlsx", ".xlsm"}:
        return _leer_excel(path)
    if suffix in {".txt", ".tsv", ".csv"}:
        return _leer_delimitado(path)
    raise ValueError(
        f"Formato no compatible para '{path.name}'. Usa XLSX, XLSM, TXT, TSV o CSV."
    )


def _alias_groups(pairs):
    """Builds transitive equivalence groups from pairs of source values."""
    parent = {}

    def find(value):
        parent.setdefault(value, value)
        if parent[value] != value:
            parent[value] = find(parent[value])
        return parent[value]

    for left, right in pairs or ():
        left_key, right_key = _clave(left), _clave(right)
        if not left_key or not right_key:
            continue
        left_root, right_root = find(left_key), find(right_key)
        if left_root != right_root:
            parent[right_root] = left_root

    return {value: find(value) for value in parent}


def _indexar(records, cargo_aliases):
    indexed = defaultdict(list)
    display = {}
    for tipo, cargo, gerencia, valor in records:
        cargo_key = _clave(cargo)
        key = (_clave(tipo), cargo_aliases.get(cargo_key, cargo_key))
        indexed[key].append((gerencia, valor))
        display[key] = (tipo, cargo)
    return indexed, display


def _valor_atom_key(value: str, value_aliases):
    key = _clave(value)
    if key in value_aliases:
        return ("equivalente", value_aliases[key])
    if key in _NO_ACCESO_KEYS:
        return ("sin acceso", False)
    return ("texto", key)


def _valor_key(value: str, value_aliases):
    """Compara valores de rol como conjuntos, sin depender del orden escrito."""
    whole_key = _clave(value)
    if whole_key in value_aliases:
        return ("equivalente", value_aliases[whole_key])

    parts = [part.strip() for part in re.split(r"[,;\r\n]+", _texto(value)) if part.strip()]
    if len(parts) > 1:
        normalized_parts = {
            _valor_atom_key(part, value_aliases) for part in parts
        }
        return ("lista", tuple(sorted(normalized_parts, key=str)))
    return _valor_atom_key(value, value_aliases)


def _unir_campos(records, field_index):
    return "; ".join(dict.fromkeys(value for record in records
                                     if (value := record[field_index])))


def _comparar_registros(
    sga_records, matrix_records, equivalencias_valores, equivalencias_cargos,
    equivalencias_gerencias=(),
):
    value_aliases = _alias_groups(equivalencias_valores)
    cargo_aliases = _alias_groups(equivalencias_cargos)
    gerencia_aliases = _alias_groups(equivalencias_gerencias)
    sga, sga_display = _indexar(sga_records, cargo_aliases)
    matrix, matrix_display = _indexar(matrix_records, cargo_aliases)
    changes = []

    for key in sorted(sga.keys() | matrix.keys()):
        sga_values = sga.get(key, [])
        matrix_values = matrix.get(key, [])
        tipo, cargo = sga_display.get(key) or matrix_display[key]
        gerencia_sga = _unir_campos(sga_values, 0)
        gerencia_matriz = _unir_campos(matrix_values, 0)
        valor_sga = _unir_campos(sga_values, 1)
        valor_matriz = _unir_campos(matrix_values, 1)
        if not sga_values:
            category = "Falta en SGA"
        elif not matrix_values:
            category = "Falta en matriz"
        else:
            sga_roles = {_valor_key(value, value_aliases) for _, value in sga_values}
            matrix_roles = {_valor_key(value, value_aliases) for _, value in matrix_values}
            sga_gerencias = {
                gerencia_aliases.get(_clave(gerencia), _clave(gerencia))
                for gerencia, _ in sga_values if _texto(gerencia)
            }
            matrix_gerencias = {
                gerencia_aliases.get(_clave(gerencia), _clave(gerencia))
                for gerencia, _ in matrix_values if _texto(gerencia)
            }
            gerencia_difiere = sga_gerencias != matrix_gerencias
            category = (
                "Coincide"
                if sga_roles == matrix_roles and not gerencia_difiere
                else "Valor distinto"
            )
        changes.append({
            "categoria": category, "tipo": tipo, "cargo": cargo,
            "gerencia_sga": gerencia_sga, "gerencia_matriz": gerencia_matriz,
            "valor_sga": valor_sga, "valor_matriz": valor_matriz,
        })
    return changes


def comparar_sga_matriz(
    sga_path: str | Path,
    matriz_path: str | Path,
    equivalencias_valores=(),
    equivalencias_cargos=(),
    equivalencias_gerencias=(),
):
    """Compara listados leídos desde archivos."""
    return _comparar_registros(
        _leer_archivo(Path(sga_path)),
        _leer_archivo(Path(matriz_path)),
        equivalencias_valores,
        equivalencias_cargos,
        equivalencias_gerencias,
    )


def analizar_sga_matriz_registros(
    sga_records, matrix_records, equivalencias_valores=(), equivalencias_cargos=(),
    equivalencias_gerencias=(),
):
    """Compara registros (tipo, cargo, gerencia, rol) ya ordenados por columnas."""
    sga_records = [
        (_tipo_visible(tipo), _texto(cargo), _texto(gerencia), _texto(rol))
        for tipo, cargo, gerencia, rol in sga_records if _texto(cargo)
    ]
    matrix_records = [
        (_tipo_visible(tipo), _texto(cargo), _texto(gerencia), _texto(rol))
        for tipo, cargo, gerencia, rol in matrix_records if _texto(cargo)
    ]
    if not sga_records:
        raise ValueError("No hay cargos en la tabla SGA.")
    if not matrix_records:
        raise ValueError("No hay cargos en la tabla de la matriz.")
    return {
        "cambios": _comparar_registros(
            sga_records, matrix_records, equivalencias_valores, equivalencias_cargos,
            equivalencias_gerencias
        ),
        "total_sga": len({_clave(cargo) for _, cargo, _, _ in sga_records}),
        "total_matriz": len({_clave(cargo) for _, cargo, _, _ in matrix_records}),
    }


def analizar_sga_matriz_archivos(
    sga_path: str | Path,
    matriz_path: str | Path,
    equivalencias_valores=(),
    equivalencias_cargos=(),
    equivalencias_gerencias=(),
):
    """Lee dos libros directamente, sin depender del texto del portapapeles."""
    sga_records = _leer_archivo(Path(sga_path))
    matrix_records = _leer_archivo(Path(matriz_path))
    return {
        "cambios": _comparar_registros(
            sga_records, matrix_records, equivalencias_valores, equivalencias_cargos,
            equivalencias_gerencias
        ),
        "total_sga": len({_clave(cargo) for _, cargo, _, _ in sga_records}),
        "total_matriz": len({_clave(cargo) for _, cargo, _, _ in matrix_records}),
    }


def comparar_sga_matriz_pegado(
    sga_text: str,
    matriz_text: str,
    equivalencias_valores=(),
    equivalencias_cargos=(),
    equivalencias_gerencias=(),
):
    """Compara tablas tabuladas copiadas y pegadas desde ambas aplicaciones."""
    return analizar_sga_matriz_pegado(
        sga_text,
        matriz_text,
        equivalencias_valores,
        equivalencias_cargos,
        equivalencias_gerencias,
    )["cambios"]


def analizar_sga_matriz_pegado(
    sga_text: str,
    matriz_text: str,
    equivalencias_valores=(),
    equivalencias_cargos=(),
    equivalencias_gerencias=(),
):
    """Devuelve diferencias y totales de cargos únicos de ambas fuentes."""
    sga_records = _leer_texto_delimitado(sga_text, "el SGA")
    matrix_records = _leer_texto_delimitado(matriz_text, "la matriz")
    return {
        "cambios": _comparar_registros(
            sga_records,
            matrix_records,
            equivalencias_valores,
            equivalencias_cargos,
            equivalencias_gerencias,
        ),
        "total_sga": len({_clave(cargo) for _, cargo, _, _ in sga_records}),
        "total_matriz": len({_clave(cargo) for _, cargo, _, _ in matrix_records}),
    }
