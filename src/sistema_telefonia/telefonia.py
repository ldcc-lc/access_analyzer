"""Genera observaciones de telefonía comparando Dominio con Internos."""
from __future__ import annotations

import csv
import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


class ErrorTelefonia(ValueError):
    """Error de lectura o estructura de los archivos de telefonía."""


# Representa una fila de una fuente de telefonia con nombre, telefono y fila de origen.
@dataclass(frozen=True)
class Registro:
    nombre: str
    telefonos: tuple[str, ...]
    fila: int
    login: str = ""


# Indica las columnas de nombre y telefono que se deben leer.
@dataclass(frozen=True)
class TelefoniaConfig:
    campo_nombre: int
    campo_telefono: int
    campo_login: int | None = None


# Agrupa filas de una persona y consolida sus variantes de nombre y telefonos.
@dataclass
class Grupo:
    clave: str
    nombres: list[str] = field(default_factory=list)
    telefonos: set[str] = field(default_factory=set)
    filas: list[int] = field(default_factory=list)
    registros: int = 0
    logins: set[str] = field(default_factory=set)

    # Devuelve el nombre preferido del grupo para presentarlo en el reporte.
    @property
    def nombre(self) -> str:
        return self.nombres[0] if self.nombres else ""


_INDICADORES_GENERICOS = (
    "agencia", "oficina", "gerencia", "departamento", "unidad", "area ",
    "seguridad", "audext", "auditext", "auditor", "call center", "cpd",
    "deposito", "finanzas", "tesoreria", "jefe agencia", "oficial de credito",
    "operaciones", "operador de monitoreo", "monitoreo", "sala central",
    "sala reuniones", "sala de reuniones", "plataforma",
    "centro de", "servicio", "auditoria externa", "agente ia", "comision",
    "banco mundial", "asfi", "supervision", "talento humano", "linea de vida",
)


def _reparar_mojibake(texto: str) -> str:
    """Repara texto UTF-8 interpretado como Windows-1252 cuando es posible."""
    actual = texto
    for _ in range(2):
        if not any(marca in actual for marca in ("Ã", "Â", "â")):
            break
        try:
            candidato = actual.encode("cp1252").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            break
        marcas = ("Ã", "Â", "â")
        if sum(candidato.count(m) for m in marcas) >= sum(
                actual.count(m) for m in marcas):
            break
        actual = candidato
    return actual.replace("\ufffd", "")


# Normaliza nombres para comparar ignorando acentos, signos y variaciones de texto.
@lru_cache(maxsize=8192)
def normalizar_nombre(nombre: str) -> str:
    nombre = _reparar_mojibake(nombre).strip().casefold()
    nombre = unicodedata.normalize("NFKD", nombre)
    nombre = "".join(c for c in nombre if not unicodedata.combining(c))
    return re.sub(r"[^a-z0-9]+", " ", nombre).strip()


# Lee registros de telefonia, conservando la fila y validando los campos configurados.
def _leer_registros(path: str | Path, campos_esperados: int,
                    columna_nombre: int, columna_telefono: int,
                    columna_login: int | None = None) -> list[Registro]:
    # Lee TXT de telefonía, conserva fila de origen y extrae todos los números del campo.
    archivo = Path(path)
    try:
        raw = archivo.read_bytes()
    except OSError as exc:
        raise ErrorTelefonia(f"No se pudo abrir {archivo}: {exc}") from exc

    texto = None
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            texto = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if texto is None:
        raise ErrorTelefonia(f"No se pudo reconocer la codificación de {archivo.name}.")

    registros = []
    for numero, fila in enumerate(csv.reader(texto.splitlines(), delimiter="|"), 1):
        if not fila or (len(fila) == 1 and not fila[0].strip()):
            continue
        if len(fila) < campos_esperados:
            raise ErrorTelefonia(
                f"{archivo.name}, fila {numero}: se esperaban al menos "
                f"{campos_esperados} campos y llegaron {len(fila)}.")
        nombre = _reparar_mojibake(fila[columna_nombre - 1]).strip()
        if not nombre or normalizar_nombre(nombre) in {"null", "none"}:
            continue
        telefono_texto = _reparar_mojibake(fila[columna_telefono - 1]).strip()
        telefonos = tuple(dict.fromkeys(re.findall(r"\d+", telefono_texto)))
        login = fila[columna_login - 1].strip() if columna_login else ""
        if login.casefold() in {"null", "none", "-"}:
            login = ""
        registros.append(Registro(nombre, telefonos, numero, login))
    if not registros:
        raise ErrorTelefonia(f"{archivo.name}: no se encontraron registros con nombre.")
    return registros


# Agrupa filas con nombres equivalentes y une sus telefonos.
def _agrupar(registros: list[Registro], por_login: bool = False) -> dict[str, Grupo]:
    # Une filas con el mismo nombre normalizado y consolida sus teléfonos.
    grupos: dict[str, Grupo] = {}
    for registro in registros:
        clave_nombre = normalizar_nombre(registro.nombre)
        clave = (f"login:{registro.login.casefold()}" if registro.login else
                 f"sin-login:{registro.fila}") if por_login else clave_nombre
        if not clave:
            continue
        grupo = grupos.setdefault(clave, Grupo(clave))
        if registro.nombre not in grupo.nombres:
            grupo.nombres.append(registro.nombre)
        grupo.telefonos.update(registro.telefonos)
        grupo.filas.append(registro.fila)
        grupo.registros += 1
        if registro.login:
            grupo.logins.add(registro.login.casefold())
    return grupos


# Separa un nombre en palabras normalizadas para buscar candidatos.
def _tokens(nombre: str) -> set[str]:
    return set(normalizar_nombre(nombre).split())


# Reconoce etiquetas de area o titulares genericos que no identifican a una persona.
@lru_cache(maxsize=8192)
def _es_generico(nombre: str) -> bool:
    clave = normalizar_nombre(nombre)
    if not clave:
        return False
    # Comparar frases y palabras completas evita falsos positivos por
    # subcadenas dentro de apellidos como "Salazar" o "Salas".
    tokens = clave.split()
    frases = [indicador.strip().split() for indicador in _INDICADORES_GENERICOS]
    for frase in frases:
        ancho = len(frase)
        if any(tokens[indice:indice + ancho] == frase
               for indice in range(len(tokens) - ancho + 1)):
            return True
    # AUDEXTERNA, AUDITORES y AUDITORIA EXTERNA son variantes de la misma
    # etiqueta institucional; el prefijo solo se aplica a esos términos.
    return any(token.startswith(("audext", "auditext", "auditor"))
               for token in tokens)


# El orden y los separadores no cambian el conjunto de internos.
def _telefonos(telefonos: set[str]) -> str:
    return "-".join(sorted(telefonos, key=lambda numero: (len(numero), numero)))


def _error_de_una_letra(a: str, b: str) -> bool:
    if min(len(a), len(b)) < 4 or abs(len(a) - len(b)) > 1 or a == b:
        return False
    if len(a) == len(b):
        return sum(x != y for x, y in zip(a, b)) == 1
    corto, largo = sorted((a, b), key=len)
    return any(largo[:i] + largo[i + 1:] == corto for i in range(len(largo)))


def _variacion_minima(a: str, b: str) -> bool:
    """Solo una letra distinta en una palabra, sin omitir ni reordenar nombres."""
    ta, tb = normalizar_nombre(a).split(), normalizar_nombre(b).split()
    if len(ta) != len(tb) or len(ta) < 2:
        return False
    diferencias = [(x, y) for x, y in zip(ta, tb) if x != y]
    return len(diferencias) == 1 and _error_de_una_letra(*diferencias[0])


def _nivel_coincidencia_nombre(a: str, b: str) -> int:
    """Prioriza el nombre completo, todas las palabras del parcial y un typo leve.

    Compartir solo algunos nombres o apellidos no identifica a la misma persona.
    Se admite como máximo una palabra con una letra distinta; las demás palabras
    del nombre más corto deben estar presentes, sin reutilizar ninguna.
    """
    ca, cb = normalizar_nombre(a), normalizar_nombre(b)
    if not ca or not cb:
        return 0
    if ca == cb:
        return 3
    corto, largo = sorted((ca.split(), cb.split()), key=len)
    if len(corto) < 2:
        return 0
    palabras_corto, palabras_largo = Counter(corto), Counter(largo)
    faltantes = list((palabras_corto - palabras_largo).elements())
    if not faltantes:
        return 2
    restantes = (palabras_largo - palabras_corto).elements()
    if len(faltantes) == 1 and any(
            _error_de_una_letra(faltantes[0], palabra) for palabra in restantes):
        return 1
    return 0


def _mapa_telefonos(grupos: dict[str, Grupo]) -> dict[str, list[Grupo]]:
    mapa: dict[str, list[Grupo]] = defaultdict(list)
    for grupo in grupos.values():
        for telefono in grupo.telefonos:
            mapa[telefono].append(grupo)
    return mapa


CAMPOS_RESULTADO = (
    ("categoria", "Categoría"),
    ("nombre_dominio", "Nombre (Dominio)"),
    ("login_dominio", "Login (Dominio)"),
    ("telefono_dominio", "Teléfono (Dominio)"),
    ("nombre_isabel", "Nombre (Internos)"),
    ("telefono_isabel", "Teléfono (Internos)"),
    ("detalle", "Detalle / motivo"),
    ("filas_dominio", "Filas de Dominio"),
    ("filas_internos", "Filas de Internos"),
)
COLORES_CATEGORIA = {
    "Añadir a Dominio": "D9EAD3",
    "Actualizar teléfono en Dominio": "FCE4D6",
    "Añadir a Internos": "DDEBF7",
    "Posible usuario baja": "F4CCCC",
    "Revisión manual": "FFF0C2",
    "Nombre genérico": "E4DFEC",
    "Falso positivo": "DDEBF7",
}
CATEGORIAS_SOLO_REPORTE = frozenset({
    "Posible usuario baja", "Nombre genérico", "Falso positivo",
})
COLOR_TELEFONO_FALTANTE = "FFD966"


def _fila(categoria: str, dominios: list[Grupo], interno: Grupo | None,
          detalle: str) -> dict[str, str | bool]:
    # Las alternativas ambiguas conservan cada nombre junto a su login en el detalle.
    return {
        "categoria": categoria,
        "nombre_dominio": " | ".join(" / ".join(g.nombres) for g in dominios),
        "login_dominio": " | ".join(", ".join(sorted(g.logins)) or "Sin login" for g in dominios),
        "telefono_dominio": " | ".join(_telefonos(g.telefonos) or "Sin teléfono" for g in dominios),
        "nombre_isabel": " / ".join(interno.nombres) if interno else "",
        "telefono_isabel": _telefonos(interno.telefonos) if interno else "",
        "detalle": detalle,
        "filas_dominio": ", ".join(str(f) for g in dominios for f in g.filas),
        "filas_internos": ", ".join(map(str, interno.filas)) if interno else "",
        "resaltar_telefono_dominio": bool(interno and any(
            g.telefonos != interno.telefonos for g in dominios)),
    }


def _analizar(dominio_registros: list[Registro], internos_registros: list[Registro]):
    dominio = _agrupar(dominio_registros, por_login=True)
    internos = _agrupar(internos_registros)
    mapa_dom, mapa_int = _mapa_telefonos(dominio), _mapa_telefonos(internos)
    exactos: dict[str, list[Grupo]] = defaultdict(list)
    for grupo in dominio.values():
        for nombre in {normalizar_nombre(n) for n in grupo.nombres}:
            exactos[nombre].append(grupo)
    candidatos: dict[str, list[Grupo]] = {}
    confirmadas: dict[str, list[Grupo]] = {}
    vinculados: dict[str, set[str]] = defaultdict(set)
    for clave, interno in internos.items():
        # Nombre completo y todos los teléfonos iguales confirman la coincidencia
        # antes de evaluar homónimos, logins incompletos o números compartidos.
        confirmadas[clave] = [g for g in exactos.get(clave, [])
                              if interno.telefonos and g.telefonos == interno.telefonos]
        posibles = confirmadas[clave] or exactos.get(clave, [])
        if _es_generico(interno.nombre) and not confirmadas[clave]:
            continue
        if not posibles:
            puntuados = [
                (max(_nivel_coincidencia_nombre(interno.nombre, nombre)
                     for nombre in g.nombres), g)
                for g in dominio.values() if not _es_generico(g.nombre)
            ]
            mejor_nivel = max((nivel for nivel, _ in puntuados), default=0)
            posibles = [g for nivel, g in puntuados if nivel == mejor_nivel and nivel > 0]
        candidatos[clave] = posibles
        for g in posibles:
            vinculados[g.clave].add(clave)

    def conflictos(telefonos, permitidos_dom, permitidos_int):
        motivos = []
        for telefono in sorted(telefonos):
            otros_dom = [g for g in mapa_dom.get(telefono, []) if g.clave not in permitidos_dom]
            otros_int = [g for g in mapa_int.get(telefono, []) if g.clave not in permitidos_int]
            if otros_dom:
                titulares = "; ".join(f"{g.nombre} ({', '.join(sorted(g.logins)) or 'sin login'})" for g in otros_dom)
                motivos.append(f"El teléfono {telefono} también figura en Dominio para {titulares}.")
            if otros_int:
                motivos.append(f"El teléfono {telefono} también figura en Internos para "
                               + "; ".join(g.nombre for g in otros_int) + ".")
        return motivos

    resultados = []
    for clave, interno in internos.items():
        if confirmadas[clave]:
            resultados.append(_fila(
                "Coincide", confirmadas[clave], interno,
                "Coincidencia confirmada: nombre completo y conjunto de teléfonos idénticos."))
            continue
        if _es_generico(interno.nombre):
            resultados.append(_fila("Nombre genérico", [], interno,
                "Titular de área, oficina o servicio; confirmar el responsable. "
                + " ".join(conflictos(interno.telefonos, set(), {clave}))))
            continue
        posibles = candidatos[clave]
        motivos = []
        if len(posibles) > 1:
            motivos.append("Hay varias cuentas posibles en Dominio: " + "; ".join(
                f"{g.nombre} ({', '.join(sorted(g.logins)) or 'sin login'})" for g in posibles) + ".")
        for g in posibles:
            if not g.logins:
                motivos.append("El registro de Dominio no tiene login; no se puede confirmar la identidad.")
            if len({normalizar_nombre(n) for n in g.nombres}) > 1:
                motivos.append("Un mismo login tiene distintos nombres en Dominio.")
            if len(vinculados[g.clave]) > 1:
                motivos.append("Varios nombres de Internos podrían corresponder a esta cuenta: "
                               + "; ".join(internos[k].nombre for k in sorted(vinculados[g.clave])) + ".")
        telefonos_dom = set().union(*(g.telefonos for g in posibles))
        motivos.extend(conflictos(interno.telefonos | telefonos_dom,
                                  {g.clave for g in posibles}, {clave}))
        if motivos:
            categoria, detalle = "Revisión manual", " ".join(dict.fromkeys(motivos))
        elif not posibles:
            if len(_tokens(interno.nombre)) < 2:
                categoria, detalle = "Revisión manual", "Nombre incompleto sin coincidencia en Dominio."
            else:
                categoria, detalle = "Posible usuario baja", (
                    "No se encontró el nombre ni un candidato similar en Dominio. "
                    "Confirmar la identidad y la baja antes de retirar el interno; "
                    "la ausencia actual no demuestra una baja histórica.")
        else:
            exacta = clave in exactos
            if not exacta:
                if interno.telefonos and interno.telefonos == telefonos_dom:
                    categoria, detalle = "Falso positivo", (
                        "El nombre coincide parcialmente y el conjunto de teléfonos es idéntico "
                        "en ambas fuentes. Candidato único sin conflictos de identidad o titularidad.")
                elif (not telefonos_dom and interno.telefonos
                        and _variacion_minima(interno.nombre, posibles[0].nombre)):
                    categoria, detalle = "Añadir a Dominio", (
                        "Candidato único con una letra diferente en el nombre y teléfono vacío en Dominio. "
                        "Verificar la escritura del nombre antes de añadir: " + _telefonos(interno.telefonos) + ".")
                else:
                    categoria, detalle = "Revisión manual", (
                        "El nombre es parcial, está reordenado o es aproximado. "
                        "Confirmar la identidad y revisar los teléfonos.")
            elif not interno.telefonos and not telefonos_dom:
                categoria, detalle = "Sin teléfono", "La persona no tiene teléfono en ninguna fuente."
            elif not interno.telefonos:
                categoria, detalle = "Añadir a Internos", "Internos no tiene teléfono; confirmar el número registrado en Dominio."
            elif not telefonos_dom:
                categoria, detalle = "Añadir a Dominio", "Nombre completo coincidente. Añadir: " + _telefonos(interno.telefonos) + "."
            else:
                categoria = "Actualizar teléfono en Dominio"
                partes = []
                if interno.telefonos - telefonos_dom:
                    partes.append("Faltan en Dominio: " + _telefonos(interno.telefonos - telefonos_dom) + ".")
                if telefonos_dom - interno.telefonos:
                    partes.append("Solo en Dominio: " + _telefonos(telefonos_dom - interno.telefonos) + "; confirmar su retiro.")
                detalle = " ".join(partes)
        resultados.append(_fila(categoria, posibles, interno, detalle))

    for g in dominio.values():
        if g.clave in vinculados:
            continue
        motivos = conflictos(g.telefonos, {g.clave}, set())
        if not g.logins or len({normalizar_nombre(n) for n in g.nombres}) > 1:
            motivos.append("Identidad de Dominio sin login o con distintos nombres para un mismo login.")
        if any(len(exactos[normalizar_nombre(n)]) > 1 for n in g.nombres):
            motivos.append("El mismo nombre está asociado a distintos logins en Dominio.")
        if _es_generico(g.nombre):
            categoria, detalle = "Nombre genérico", "Cuenta de área o servicio en Dominio. " + " ".join(motivos)
        elif motivos:
            categoria, detalle = "Revisión manual", " ".join(motivos)
        elif g.telefonos:
            categoria, detalle = "Añadir a Internos", "Cuenta sin nombre coincidente en Internos; confirmar el alta del teléfono."
        else:
            categoria, detalle = "Sin teléfono", "Cuenta sin teléfono en Dominio y sin registro coincidente en Internos."
        resultados.append(_fila(categoria, [g], None, detalle))

    # Los casos sin teléfono no forman parte de ninguna vista ni hoja del reporte.
    resultados = [r for r in resultados if r["categoria"] != "Sin teléfono"]
    resumen = {
        "observaciones": sum(r["categoria"] != "Coincide" for r in resultados),
        "observaciones_tabla": sum(
            r["categoria"] != "Coincide" and r["categoria"] not in CATEGORIAS_SOLO_REPORTE
            for r in resultados),
        "solo_reporte": sum(r["categoria"] in CATEGORIAS_SOLO_REPORTE for r in resultados),
        "coincidencias": sum(r["categoria"] == "Coincide" for r in resultados),
        "ambiguas": sum(r["categoria"] == "Revisión manual" for r in resultados),
        "nombres_duplicados": sum(g.registros > 1 for g in internos.values()),
        "total_dominio": len(dominio), "total_internos": len(internos),
        "registros_dominio": len(dominio_registros), "registros_internos": len(internos_registros),
        "categorias": dict(Counter(r["categoria"] for r in resultados)),
    }
    return resumen, resultados


def analizar_telefonia(dominio_path: str | Path, internos_path: str | Path,
                       config_dominio: TelefoniaConfig = TelefoniaConfig(1, 11, 13),
                       config_isabel: TelefoniaConfig = TelefoniaConfig(1, 2)) -> dict:
    """Devuelve la revisión sin crear archivos ni modificar las fuentes."""
    registros = []
    for path, config in ((dominio_path, config_dominio), (internos_path, config_isabel)):
        posiciones = [config.campo_nombre, config.campo_telefono]
        if config.campo_login is not None:
            posiciones.append(config.campo_login)
        if any(not isinstance(p, int) or p < 1 for p in posiciones):
            raise ErrorTelefonia("Las posiciones de los campos deben ser enteros mayores que cero.")
        registros.append(_leer_registros(path, max(posiciones), config.campo_nombre,
                                         config.campo_telefono, config.campo_login))
    resumen, inventario = _analizar(*registros)
    return {"resumen": resumen, "inventario": inventario,
            "observaciones": [r for r in inventario if r["categoria"] != "Coincide"]}


def guardar_reporte_telefonia(analisis: dict, salida: str | Path) -> Path:
    libro = Workbook()
    inventario_fields = [campo for campo, _ in CAMPOS_RESULTADO[:7]]
    campos_internos = ("categoria", "nombre_isabel", "telefono_isabel")
    inventario = list(analisis.get("inventario", ()))
    categoria_generico = "Nombre gen\u00e9rico"

    hojas = (
        ("Inventario completo", inventario, inventario_fields),
        (
            "Usuarios Baja",
            [r for r in inventario if r.get("categoria") == "Posible usuario baja"],
            campos_internos,
        ),
        (
            "Doble Interno",
            [
                r for r in inventario
                if len([t for t in str(r.get("telefono_isabel", "")).split("-") if t]) > 1
            ],
            campos_internos,
        ),
        (
            "Nombre Generico",
            [r for r in inventario if r.get("categoria") == categoria_generico],
            campos_internos,
        ),
    )

    for indice, (titulo, registros, campos) in enumerate(hojas):
        hoja = libro.active if indice == 0 else libro.create_sheet()
        hoja.title = titulo
        etiquetas = dict(CAMPOS_RESULTADO)
        hoja.append([
            etiquetas[campo].replace("Internos", "Isabel")
            if campo in campos_internos else etiquetas[campo]
            for campo in campos
        ])
        for registro in registros:
            hoja.append([registro.get(campo, "") for campo in campos])
            for celda in hoja[hoja.max_row]:
                celda.data_type = "s"
            if "telefono_dominio" in campos and registro.get("resaltar_telefono_dominio"):
                columna = campos.index("telefono_dominio") + 1
                hoja.cell(hoja.max_row, columna).fill = PatternFill(
                    "solid", fgColor=COLOR_TELEFONO_FALTANTE
                )
        if not registros:
            hoja.append(["Sin registros"])
        _formatear_hoja(hoja)

    destino = Path(salida)
    destino.parent.mkdir(parents=True, exist_ok=True)
    libro.save(destino)
    libro.close()
    return destino


def generar_reporte_telefonia(dominio_path: str | Path, internos_path: str | Path,
                              salida: str | Path,
                              config_dominio: TelefoniaConfig = TelefoniaConfig(1, 11, 13),
                              config_isabel: TelefoniaConfig = TelefoniaConfig(1, 2)
                              ) -> tuple[Path, dict]:
    analisis = analizar_telefonia(dominio_path, internos_path, config_dominio, config_isabel)
    return guardar_reporte_telefonia(analisis, salida), analisis["resumen"]


def _formatear_hoja(hoja):
    hoja.freeze_panes = "A2"
    hoja.auto_filter.ref = hoja.dimensions
    for indice, ancho in enumerate((30, 40, 20, 24, 40, 24, 90, 18, 18), 1):
        hoja.column_dimensions[get_column_letter(indice)].width = ancho
    for celda in hoja[1]:
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor="244062")
    for fila in hoja.iter_rows(min_row=2):
        for celda in fila:
            celda.alignment = Alignment(vertical="top", wrap_text=True)
        color = COLORES_CATEGORIA.get(fila[0].value)
        if color:
            fila[0].fill = PatternFill("solid", fgColor=color)
