# -*- coding: utf-8 -*-
"""
====================================================================
 DESCARGA AUTOMÁTICA DE FACTURAS DE COMPRA DESDE EL CORREO  -  v2
====================================================================
Qué hace:
  1. Te pregunta de QUÉ MES quieres consultar (ej. 2026-11, 11 o "noviembre")
     y abre solo el Excel de ese mes:  AÑO 2026\\11. NOVIEMBRE.xlsx
  2. Saca del Excel las facturas pendientes (salta las ya resueltas).
  3. Se conecta a tu correo de Gmail (IMAP, en modo SOLO LECTURA:
     no marca correos como leídos).
  4. Busca los correos cuyo ASUNTO tenga el número de alguna factura.
  5. Descarga los adjuntos (XML, PDF y descomprime los ZIP).
  6. Muestra un resumen y guarda un REPORTE en Excel y un LOG en
     <CARPETA_DESTINO>\\_REPORTES

Uso normal: doble clic (o  python descargar_facturas_v2.py ) y responder.
Uso automático (Programador de tareas de Windows), sin preguntas:
    descargar_facturas_v2.exe --auto                 -> mes actual
    descargar_facturas_v2.exe --auto --mes 2026-11   -> mes indicado
    descargar_facturas_v2.exe --auto --dias 15       -> últimos 15 días de correo

Cambios frente a la v1:
  - Elige el Excel según el MES que escribas (antes: siempre el mes actual).
  - Búsqueda del número exacta: 'ABC1055' ya no coincide con 'ABC10559'.
  - Facturas con el mismo número de proveedores distintos ya no se confunden.
  - Si un correo coincide con varias facturas y el NIT no desempata, no
    adivina: lo guarda en _REVISAR_AMBIGUAS y te avisa.
  - Un adjunto dañado o un correo raro ya no detiene todo el proceso.
  - Si se cae la conexión, reconecta y sigue (hasta 3 intentos).
  - Descargas incompletas se reintentan en la siguiente ejecución.
  - ZIP: extracción segura, ZIP dentro de ZIP, sin pisar archivos repetidos.
  - Correo en modo solo lectura (no marca nada como leído).
  - Lee los asuntos por lotes: mucho más rápido con muchos correos.
  - Valida fechas y opciones; mensajes claros si falla la clave o la red.
  - Reporte en Excel + archivo de log de cada ejecución.

Requisitos (una sola vez):
    pip install openpyxl
====================================================================
"""

import argparse
import email
import getpass
import imaplib
import logging
import os
import re
import shutil
import sys
import time
import zipfile
import zlib
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from email.header import decode_header
from email.message import Message
from typing import Callable, Iterator

import openpyxl
from openpyxl.utils import column_index_from_string

import configuracion

VERSION = "2.2"

# =====================================================================
#  CONFIGURACIÓN DE FÁBRICA
# =====================================================================
#  OJO: desde la v2.1 la configuración se cambia en  config_facturas.ini
#  (junto al .exe), con el Bloc de notas, SIN volver a generar el .exe.
#  Lo que está en el .ini MANDA sobre estos valores. Estos solo se usan para
#  crear el .ini la primera vez, o si le falta alguna línea.
# =====================================================================

# --- Correo (Gmail) ---
IMAP_HOST = "imap.gmail.com"       # servidor IMAP de Gmail
IMAP_PORT = 993                    # puerto seguro (SSL), no cambiar salvo que te lo indiquen
EMAIL_USUARIO = "tu-correo@ejemplo.com"   # se cambia en config_facturas.ini

# Contraseña de aplicación de Gmail (16 letras). Va en config_facturas.ini, no aquí.
# Si está vacía, el script te la pide al ejecutar.
EMAIL_PASSWORD = ""

# --- Excel de la DIAN ---
# El Excel se busca según el MES que elijas:  <CARPETA_EXCELES>\AÑO 2026\11. NOVIEMBRE.xlsx
# Si no eliges mes (Enter), usa el del mes actual; si aún no existe, el del mes anterior.
CARPETA_EXCELES = os.path.join(configuracion.carpeta_del_programa(), "datos-ejemplo")
# Para forzar un Excel puntual, pon aquí la ruta completa entre comillas; None = automático.
RUTA_EXCEL = None
NOMBRE_HOJA = None          # None = primera hoja; o pon el nombre exacto: "Recibidos"
COLUMNA_CONSECUTIVO = "E"   # columna del número / folio (ej. 10559)
COLUMNA_PREFIJO = "F"       # columna del prefijo (ej. ABC). Pon  None  si NO tienes prefijo aparte.
PREFIJO_PRIMERO = True      # True -> "ABC10559"  |  False -> "10559ABC"
COLUMNA_NIT = "L"           # columna del NIT del proveedor (para desempatar). None para desactivar.
COLUMNA_PROVEEDOR = "M"     # columna con el NOMBRE del proveedor (Nombre Emisor).
                            #     Si la dejas en None, cada factura va a una carpeta con su número.
FILA_INICIO = 2             # primera fila con datos (2 si la fila 1 son encabezados)

# Omitir facturas YA RESUELTAS:
# si CUALQUIERA de estas columnas tiene algo escrito, la factura se salta.
# (col A = fecha de causación / "IMPRESA" / "cruza con..." ; col B = consecutivo de Siigo)
COLUMNAS_YA_RESUELTA = ["A", "B"]   # lista de columnas marcadoras. Deja []  para desactivar.

# --- Descarga ---
CARPETA_DESTINO = os.path.join(configuracion.carpeta_del_programa(), "Facturas descargadas")

# Rango de correos POR DEFECTO (se usa en modo --auto o si PREGUNTAR_FECHAS = False):
#   "mes_excel"  -> correos del mes elegido + MARGEN_DIAS del mes siguiente (recomendado)
#   "dias"       -> los últimos DIAS_ATRAS días
#   "mes_actual" -> desde el día 1 del mes en curso
MODO_FECHA = "mes_excel"
DIAS_ATRAS = 7              # cuántos días atrás revisar en el modo "dias"
DIAS_ATRAS_SUGERIDO = 7     # valor que se sugiere en la pregunta interactiva
MARGEN_DIAS = 10            # días del mes siguiente que también se revisan (facturas
                            # de fin de mes que llegan al correo unos días después)

PREGUNTAR_FECHAS = True     # True = te pregunta al arrancar. False = usa MODO_FECHA sin preguntar.

DESCOMPRIMIR_ZIP = True     # True = extrae el contenido de los .zip
CARPETA_CORREO = "INBOX"    # bandeja a revisar (normalmente INBOX)

# =====================================================================
#  FIN DE LA CONFIGURACIÓN  --  de aquí para abajo no necesitas tocar
# =====================================================================

CARPETA_REPORTES = os.path.join(CARPETA_DESTINO, "_REPORTES")
CARPETA_AMBIGUAS = os.path.join(CARPETA_DESTINO, "_REVISAR_AMBIGUAS")
MARCA_COMPLETA = ".descarga_completa"   # archivo oculto que indica "factura ya bajada entera"
MARCA_INCOMPLETA = ".descarga_incompleta"   # archivo oculto: "hubo problemas, reintentar"
MAX_ARCHIVOS_ZIP = 200                  # un ZIP de factura trae 2-5 archivos
MAX_BYTES_ZIP = 500_000_000             # 500 MB descomprimido: más que eso no es una factura
MIN_LARGO_FACTURA = 3                   # números más cortos se consideran basura
TAMANO_LOTE_ASUNTOS = 300               # asuntos que se piden al servidor de una vez
REINTENTOS_CONEXION = 3
ESPERA_REINTENTO_SEG = 5
TIMEOUT_CONEXION_SEG = 60
MAX_PROFUNDIDAD_ZIP = 2                 # ZIP dentro de ZIP dentro de ZIP

_MESES_IMAP = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
               "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
_MESES_ES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO",
             "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]

log = logging.getLogger("facturas")


class ErrorCorreo(Exception):
    """Problema con el servidor de correo que impide seguir."""


class ErrorExcel(Exception):
    """No se encontró o no se pudo leer el Excel."""


# ---------------------------------------------------------------------
#  Datos
# ---------------------------------------------------------------------

@dataclass(frozen=True)
class Factura:
    fila: int           # fila del Excel (identificador único)
    original: str       # número tal como se arma del Excel (ej. ABC10559)
    num_norm: str       # número normalizado para comparar
    nit_norm: str
    proveedor: str


@dataclass(frozen=True)
class LecturaExcel:
    facturas: tuple[Factura, ...]
    omitidas: int       # ya resueltas (columnas A/B con algo)
    descartadas: int    # número demasiado corto
    duplicadas: int     # misma factura repetida en el Excel


@dataclass(frozen=True)
class RangoCorreos:
    desde: date
    hasta_exclusivo: date | None
    descripcion: str

    def criterio_imap(self) -> str:
        if self.hasta_exclusivo is None:
            return f'(SINCE "{fmt_imap(self.desde)}")'
        return f'(SINCE "{fmt_imap(self.desde)}" BEFORE "{fmt_imap(self.hasta_exclusivo)}")'


@dataclass
class Resultado:
    descargadas: dict[int, str] = field(default_factory=dict)   # fila -> carpeta
    ya_estaban: dict[int, str] = field(default_factory=dict)    # fila -> carpeta
    con_error: dict[int, str] = field(default_factory=dict)     # fila -> detalle
    ambiguas: list[dict] = field(default_factory=list)
    interrumpido: str = ""                                      # motivo si se cortó


# ---------------------------------------------------------------------
#  Utilidades de texto
# ---------------------------------------------------------------------

def normalizar(texto: object) -> str:
    """Quita espacios, guiones y símbolos, y pasa a MAYÚSCULAS.
    Así 'P5-2607021', 'P5 2607021' y 'p52607021' se comparan igual."""
    if texto is None:
        return ""
    return re.sub(r"[^A-Za-z0-9]", "", str(texto)).upper()


def texto_celda(valor: object) -> str:
    """Convierte una celda a texto. 10559.0 (número de Excel) -> '10559'."""
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    return str(valor).strip()


def decodificar_texto(raw: str | None) -> str:
    """Convierte un asunto o nombre de archivo codificado (=?utf-8?...?=) a texto.
    Si el correo declara una codificación desconocida, usa UTF-8 sin fallar."""
    salida = []
    for texto, enc in decode_header(raw or ""):
        if isinstance(texto, bytes):
            try:
                salida.append(texto.decode(enc or "utf-8", errors="replace"))
            except LookupError:
                salida.append(texto.decode("utf-8", errors="replace"))
        else:
            salida.append(texto)
    return "".join(salida)


def extraer_asunto(cabecera: bytes) -> str:
    """Saca el asunto de la cabecera cruda, uniendo asuntos partidos en varios renglones."""
    texto = cabecera.decode("utf-8", errors="replace")
    texto = re.sub(r"\r?\n[ \t]+", " ", texto)
    m = re.search(r"^Subject:[ \t]*(.*)$", texto, re.IGNORECASE | re.MULTILINE)
    return decodificar_texto(m.group(1).strip()) if m else ""


_NOMBRES_RESERVADOS_WINDOWS = {"CON", "PRN", "AUX", "NUL",
                                *(f"COM{i}" for i in range(1, 10)),
                                *(f"LPT{i}" for i in range(1, 10))}


def _evitar_reservado(nombre: str) -> str:
    """'CON.xml' o 'NUL' son nombres prohibidos en Windows: se les antepone '_'."""
    if nombre.split(".")[0].strip().upper() in _NOMBRES_RESERVADOS_WINDOWS:
        return "_" + nombre
    return nombre


def nombre_seguro(nombre: str | None) -> str:
    """Nombre de archivo válido en Windows (sin saltos de línea ni caracteres prohibidos)."""
    limpio = re.sub(r"[\x00-\x1f\x7f]+", " ", nombre or "")
    limpio = re.sub(r'[<>:"/\\|?*]', "_", limpio)
    limpio = re.sub(r" {2,}", " ", limpio).strip().rstrip(".")
    return _evitar_reservado(limpio) if limpio else "adjunto"


def carpeta_segura(nombre: object) -> str:
    """Nombre de carpeta válido en Windows."""
    limpio = re.sub(r"[\x00-\x1f\x7f]+", " ", str(nombre or ""))
    limpio = re.sub(r'[<>:"/\\|?*]', "_", limpio).strip().rstrip(".")
    return _evitar_reservado(limpio) if limpio else "SIN_NOMBRE"


# ---------------------------------------------------------------------
#  Comparación número / NIT contra el asunto
# ---------------------------------------------------------------------

_SEPARADOR = r"[\s\-_./]?"


def patron_numero(num_norm: str) -> re.Pattern:
    """Patrón que encuentra el número COMPLETO en el asunto (no como pedazo de otro).
    Tolera UN separador solo donde cambia de letras a números: 'ABC10559' encuentra
    'ABC-10559' o 'ABC 10559', pero NO 'ABC105591', 'XABC10559' ni '999.999.001'
    para la factura 999001."""
    cuerpo = ""
    for i, c in enumerate(num_norm):
        if i and c.isdigit() != num_norm[i - 1].isdigit():
            cuerpo += _SEPARADOR
        cuerpo += re.escape(c)
    antes = r"(?<!\d)" if num_norm[0].isdigit() else r"(?<![A-Za-z0-9])"
    despues = r"(?!\d)" if num_norm[-1].isdigit() else r"(?![A-Za-z0-9])"
    return re.compile(antes + cuerpo + despues, re.IGNORECASE)


def campos_asunto(asunto: str) -> set[str]:
    """Los correos de factura electrónica suelen venir como 'NIT;Empresa;Número;01;...'.
    Devuelve cada campo normalizado para comparar de forma exacta."""
    if ";" not in asunto:
        return set()
    return {normalizar(c) for c in asunto.split(";") if c.strip()}


def nit_en_asunto(nit_norm: str, asunto: str) -> bool:
    """¿El NIT aparece completo en el asunto? Tolera puntos, espacios y que el Excel
    traiga el dígito de verificación y el correo no."""
    if not nit_norm:
        return False
    variantes = [nit_norm]
    if len(nit_norm) >= 10:   # NIT de 9 dígitos + dígito de verificación
        variantes.append(nit_norm[:-1])
    textos = (re.sub(r"[.\s]", "", asunto), re.sub(r"[.\s\-]", "", asunto))
    return any(re.search(rf"(?<!\d){re.escape(v)}(?!\d)", t)
               for v in variantes for t in textos)


def buscar_candidatos(asunto: str, facturas: tuple[Factura, ...],
                      patrones: dict[int, re.Pattern]) -> list[Factura]:
    """Facturas cuyo número aparece en el asunto. Primero busca coincidencia EXACTA
    en un campo separado por ';'; si no hay, busca el número completo en el texto."""
    campos = campos_asunto(asunto)
    if campos:
        exactas = [f for f in facturas if f.num_norm in campos]
        if exactas:
            return exactas
    return [f for f in facturas if patrones[f.fila].search(asunto)]


def nit_contradice(factura: Factura, asunto: str) -> bool:
    """True si el asunto viene con formato de factura electrónica ('NIT;Empresa;Número;...'),
    la factura tiene NIT en el Excel y ese NIT NO aparece: probablemente es de OTRO
    proveedor con el mismo número de factura."""
    return bool(factura.nit_norm) and bool(campos_asunto(asunto)) \
        and not nit_en_asunto(factura.nit_norm, asunto)


def elegir_factura(candidatos: list[Factura], asunto: str) -> tuple[Factura | None, list[Factura]]:
    """Devuelve (factura_elegida, []) o (None, posibles) si no se puede decidir."""
    if len(candidatos) == 1:
        if nit_contradice(candidatos[0], asunto):
            return None, candidatos
        return candidatos[0], []
    con_nit = [f for f in candidatos if nit_en_asunto(f.nit_norm, asunto)]
    if len(con_nit) == 1:
        return con_nit[0], []
    return None, (con_nit or candidatos)


# ---------------------------------------------------------------------
#  Fechas y meses
# ---------------------------------------------------------------------

def fmt_imap(fecha: date) -> str:
    """Fecha en el formato que entiende IMAP: 31-Jul-2026."""
    return f"{fecha.day:02d}-{_MESES_IMAP[fecha.month - 1]}-{fecha.year}"


def fmt_humano(fecha: date) -> str:
    return fecha.strftime("%d/%m/%Y")


def primer_dia_mes_siguiente(anio: int, mes: int) -> date:
    return date(anio + 1, 1, 1) if mes == 12 else date(anio, mes + 1, 1)


def parsear_mes(texto: str, hoy: date) -> tuple[int, int] | None:
    """Entiende '2026-11', '2026/11', '11' o 'noviembre'.
    Con solo el mes, toma el año actual (o el pasado si ese mes aún no llega)."""
    txt = texto.strip()
    m = re.fullmatch(r"(\d{4})\s*[-/.]\s*(\d{1,2})", txt)
    if m:
        anio, mes = int(m.group(1)), int(m.group(2))
    else:
        if re.fullmatch(r"\d{1,2}", txt):
            mes = int(txt)
        elif normalizar(txt) in _MESES_ES:
            mes = _MESES_ES.index(normalizar(txt)) + 1
        else:
            return None
        if not 1 <= mes <= 12:
            return None
        anio = hoy.year if mes <= hoy.month else hoy.year - 1
    if not 1 <= mes <= 12:
        return None
    return anio, mes


def rango_mes_excel(anio: int, mes: int, hoy: date, margen: int | None = None) -> RangoCorreos:
    """Correos del mes elegido + 'margen' días del mes siguiente (sin pasar de hoy)."""
    margen = MARGEN_DIAS if margen is None else margen
    desde = date(anio, mes, 1)
    if desde > hoy:
        raise ValueError(f"El mes {anio}-{mes:02d} todavía no ha llegado.")
    hasta_exc = min(primer_dia_mes_siguiente(anio, mes) + timedelta(days=margen),
                    hoy + timedelta(days=1))
    desc = (f"del {fmt_humano(desde)} al {fmt_humano(hasta_exc - timedelta(days=1))} "
            f"(mes {anio}-{mes:02d} + {margen} días de margen)")
    return RangoCorreos(desde, hasta_exc, desc)


def rango_ultimos_dias(dias: int, hoy: date) -> RangoCorreos:
    if dias < 1:
        raise ValueError("El número de días debe ser 1 o más.")
    desde = hoy - timedelta(days=dias)
    return RangoCorreos(desde, None, f"últimos {dias} días (desde {fmt_humano(desde)})")


def rango_exacto(desde: date, hasta: date) -> RangoCorreos:
    if hasta < desde:
        raise ValueError("La fecha 'hasta' es anterior a 'desde'.")
    return RangoCorreos(desde, hasta + timedelta(days=1),
                        f"del {fmt_humano(desde)} al {fmt_humano(hasta)}")


def rango_por_configuracion(anio: int, mes: int, hoy: date, dias: int | None) -> RangoCorreos:
    """Rango usado sin preguntar (modo --auto o PREGUNTAR_FECHAS = False)."""
    if dias is not None:
        return rango_ultimos_dias(dias, hoy)
    if MODO_FECHA == "dias":
        return rango_ultimos_dias(DIAS_ATRAS, hoy)
    if MODO_FECHA == "mes_actual":
        desde = hoy.replace(day=1)
        return RangoCorreos(desde, None, f"mes actual (desde {fmt_humano(desde)})")
    return rango_mes_excel(anio, mes, hoy)


# ---------------------------------------------------------------------
#  Ubicar el Excel del mes
# ---------------------------------------------------------------------

def carpeta_anio(anio: int, base: str | None = None) -> str:
    return os.path.join(base or CARPETA_EXCELES, f"AÑO {anio}")


def buscar_excel_del_mes(anio: int, mes: int, base: str | None = None) -> str | None:
    """Busca '<mes>. <NOMBRE>.xlsx' en 'AÑO <anio>'. Tolera espacios ('7.JULIO.xlsx')
    y mayúsculas/minúsculas. Ignora los temporales de Excel abiertos ('~$...')."""
    carpeta = carpeta_anio(anio, base)
    if not os.path.isdir(carpeta):
        return None
    patron = re.compile(rf"^0?{mes}\s*\.\s*{_MESES_ES[mes - 1]}\s*\.xlsx$", re.IGNORECASE)
    for archivo in sorted(os.listdir(carpeta)):
        if patron.match(archivo):
            return os.path.join(carpeta, archivo)
    return None


def excels_disponibles(anio: int, base: str | None = None) -> list[str]:
    carpeta = carpeta_anio(anio, base)
    if not os.path.isdir(carpeta):
        return []
    return sorted(a for a in os.listdir(carpeta)
                  if a.lower().endswith(".xlsx") and not a.startswith("~$"))


def resolver_excel(mes_elegido: tuple[int, int] | None, hoy: date,
                   base: str | None = None) -> tuple[str, int, int]:
    """Devuelve (ruta, año, mes) del Excel a usar.
    - Con mes elegido: ese Excel exacto (si no existe, error explicando qué hay).
    - Sin mes (Enter): el del mes actual, o si aún no existe, el del mes anterior."""
    if mes_elegido:
        anio, mes = mes_elegido
        if RUTA_EXCEL:
            return RUTA_EXCEL, anio, mes
        ruta = buscar_excel_del_mes(anio, mes, base)
        if ruta:
            return ruta, anio, mes
        disponibles = excels_disponibles(anio, base)
        lista = ", ".join(disponibles) if disponibles else "(ninguno / carpeta no encontrada)"
        raise ErrorExcel(
            f"No encuentro el Excel de {_MESES_ES[mes - 1]} {anio} en {carpeta_anio(anio, base)}.\n"
            f"    Debería llamarse '{mes}. {_MESES_ES[mes - 1]}.xlsx'. Archivos que sí hay: {lista}\n"
            f"    (Revisa también que la unidad Z: esté conectada.)")

    if RUTA_EXCEL:
        return RUTA_EXCEL, hoy.year, hoy.month
    ruta = buscar_excel_del_mes(hoy.year, hoy.month, base)
    if ruta:
        return ruta, hoy.year, hoy.month
    anterior = hoy.replace(day=1) - timedelta(days=1)
    ruta = buscar_excel_del_mes(anterior.year, anterior.month, base)
    if ruta:
        log.info("(!) Todavía no existe el Excel de %s; uso el de %s.",
                 _MESES_ES[hoy.month - 1], _MESES_ES[anterior.month - 1])
        return ruta, anterior.year, anterior.month
    raise ErrorExcel(
        f"No encuentro el Excel de {_MESES_ES[hoy.month - 1]} {hoy.year} ni el del mes anterior "
        f"en {carpeta_anio(hoy.year, base)}. Revisa que la unidad Z: esté conectada.")


# ---------------------------------------------------------------------
#  Leer el Excel
# ---------------------------------------------------------------------

def _indice(columna: str | None) -> int | None:
    """'E' -> 4 (posición dentro de la fila leída)."""
    return column_index_from_string(columna) - 1 if columna else None


def armar_numero(prefijo: str, consecutivo: str) -> str:
    """Une prefijo + consecutivo. Si el folio YA trae el prefijo, no lo repite."""
    if not prefijo:
        return consecutivo
    if re.search(r"[A-Za-z]", prefijo) and normalizar(consecutivo).startswith(normalizar(prefijo)):
        return consecutivo
    return f"{prefijo}{consecutivo}" if PREFIJO_PRIMERO else f"{consecutivo}{prefijo}"


def leer_facturas(ruta: str) -> LecturaExcel:
    """Lee las facturas PENDIENTES del Excel (salta las ya resueltas)."""
    if not os.path.exists(ruta):
        raise ErrorExcel(f"No encuentro el Excel en: {ruta}")
    try:
        wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    except PermissionError as e:
        raise ErrorExcel(f"No pude abrir el Excel (¿está bloqueado?): {ruta} ({e})") from e
    try:
        if NOMBRE_HOJA and NOMBRE_HOJA not in wb.sheetnames:
            raise ErrorExcel(f"El Excel no tiene la hoja '{NOMBRE_HOJA}'. Hojas: {wb.sheetnames}")
        ws = wb[NOMBRE_HOJA] if NOMBRE_HOJA else wb.worksheets[0]
        return _procesar_filas(ws.iter_rows(min_row=FILA_INICIO, values_only=True))
    finally:
        wb.close()


def _procesar_filas(filas: Iterator[tuple]) -> LecturaExcel:
    i_cons, i_pref = _indice(COLUMNA_CONSECUTIVO), _indice(COLUMNA_PREFIJO)
    i_nit, i_prov = _indice(COLUMNA_NIT), _indice(COLUMNA_PROVEEDOR)
    i_resueltas = [_indice(c) for c in COLUMNAS_YA_RESUELTA]

    def celda(valores: tuple, i: int | None) -> str:
        return texto_celda(valores[i]) if i is not None and i < len(valores) else ""

    facturas: list[Factura] = []
    vistas: set[tuple[str, str]] = set()
    omitidas = descartadas = duplicadas = 0
    for n_fila, valores in enumerate(filas, start=FILA_INICIO):
        consecutivo = celda(valores, i_cons)
        if not consecutivo:
            continue
        if any(celda(valores, i) for i in i_resueltas):
            omitidas += 1
            continue
        original = armar_numero(celda(valores, i_pref), consecutivo)
        num_norm = normalizar(original)
        if len(num_norm) < MIN_LARGO_FACTURA:
            descartadas += 1
            continue
        nit_norm = normalizar(celda(valores, i_nit))
        if (num_norm, nit_norm) in vistas:
            duplicadas += 1
            continue
        vistas.add((num_norm, nit_norm))
        facturas.append(Factura(n_fila, original, num_norm, nit_norm, celda(valores, i_prov)))
    return LecturaExcel(tuple(facturas), omitidas, descartadas, duplicadas)


# ---------------------------------------------------------------------
#  Guardar adjuntos
# ---------------------------------------------------------------------

def nombre_unico(nombre: str, usados: set[str]) -> str:
    """Si en ESTA descarga ya se usó el nombre, agrega ' (2)', ' (3)'... (no pisa archivos)."""
    base, ext = os.path.splitext(nombre)
    candidato, n = nombre, 2
    while candidato.lower() in usados:
        candidato = f"{base} ({n}){ext}"
        n += 1
    usados.add(candidato.lower())
    return candidato


def extraer_zip_seguro(ruta_zip: str, carpeta: str, usados: set[str],
                       profundidad: int = 0) -> tuple[list[str], list[str]]:
    """Extrae el ZIP dentro de 'carpeta' SIN subcarpetas (imposible escribir fuera).
    Si adentro hay otro ZIP, también lo abre. Devuelve (archivos, problemas)."""
    archivos: list[str] = []
    problemas: list[str] = []
    nombre_zip = os.path.basename(ruta_zip)
    try:
        with zipfile.ZipFile(ruta_zip) as z:
            entradas = [i for i in z.infolist() if not i.is_dir()]
            tamano_total = sum(i.file_size for i in entradas)
            if len(entradas) > MAX_ARCHIVOS_ZIP or tamano_total > MAX_BYTES_ZIP:
                return [], [f"{nombre_zip} es sospechosamente grande "
                            f"({len(entradas)} archivos, {tamano_total // 1_000_000} MB): no se abrió"]
            for info in entradas:
                nombre = nombre_seguro(os.path.basename(info.filename.replace("\\", "/")))
                destino = os.path.join(carpeta, nombre_unico(nombre, usados))
                with z.open(info) as origen, open(destino, "wb") as salida:
                    shutil.copyfileobj(origen, salida)
                archivos.append(destino)
                if destino.lower().endswith(".zip") and profundidad < MAX_PROFUNDIDAD_ZIP:
                    sub_arch, sub_prob = extraer_zip_seguro(destino, carpeta, usados, profundidad + 1)
                    archivos += sub_arch
                    problemas += sub_prob
    except (zipfile.BadZipFile, RuntimeError, NotImplementedError, OSError,
            zlib.error, EOFError) as e:
        problemas.append(f"no pude descomprimir {nombre_zip} ({e})")
    return archivos, problemas


def guardar_adjuntos(mensaje: Message, carpeta: str) -> tuple[list[str], list[str]]:
    """Guarda todos los adjuntos del mensaje. Devuelve (archivos, problemas)."""
    os.makedirs(carpeta, exist_ok=True)
    usados: set[str] = set()
    archivos: list[str] = []
    problemas: list[str] = []
    for parte in mensaje.walk():
        if parte.get_content_maintype() == "multipart":
            continue
        nombre_crudo = parte.get_filename()
        if not nombre_crudo:
            continue
        nombre = nombre_unico(nombre_seguro(decodificar_texto(nombre_crudo)), usados)
        contenido = parte.get_payload(decode=True)
        if not contenido:
            problemas.append(f"adjunto vacío o dañado: {nombre}")
            continue
        ruta = os.path.join(carpeta, nombre)
        with open(ruta, "wb") as f:
            f.write(contenido)
        archivos.append(ruta)
        if DESCOMPRIMIR_ZIP and nombre.lower().endswith(".zip"):
            extraidos, prob = extraer_zip_seguro(ruta, carpeta, usados)
            archivos += extraidos
            problemas += prob
    return archivos, problemas


def descarga_completa(carpeta: str) -> bool:
    """¿Ya se bajó entera?
    - Con marca de INCOMPLETA (la última vez hubo problemas): no, se reintenta.
    - Con marca de completada: sí.
    - Sin marcas (carpetas bajadas con la v1): sí, si ya contiene el XML."""
    if not os.path.isdir(carpeta):
        return False
    if os.path.exists(os.path.join(carpeta, MARCA_INCOMPLETA)):
        return False
    if os.path.exists(os.path.join(carpeta, MARCA_COMPLETA)):
        return True
    return any(a.lower().endswith(".xml") for a in os.listdir(carpeta))


def _escribir_marca(carpeta: str, nombre: str, texto: str) -> None:
    ruta = os.path.join(carpeta, nombre)
    if os.path.exists(ruta):
        os.remove(ruta)   # Windows no deja sobrescribir un archivo oculto
    with open(ruta, "w", encoding="utf-8") as f:
        f.write(texto)
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.kernel32.SetFileAttributesW(ruta, 0x02)   # oculto
        except (OSError, AttributeError):
            pass   # si no se puede ocultar, no pasa nada


def marcar_completa(carpeta: str) -> None:
    incompleta = os.path.join(carpeta, MARCA_INCOMPLETA)
    if os.path.exists(incompleta):
        os.remove(incompleta)
    _escribir_marca(carpeta, MARCA_COMPLETA,
                    f"Descargada {datetime.now():%Y-%m-%d %H:%M} con v{VERSION}\n")


def marcar_incompleta(carpeta: str, motivo: str) -> None:
    """Deja constancia de que hubo problemas, para que la próxima vez se reintente."""
    try:
        os.makedirs(carpeta, exist_ok=True)
        _escribir_marca(carpeta, MARCA_INCOMPLETA,
                        f"{datetime.now():%Y-%m-%d %H:%M} con v{VERSION}: {motivo}\n")
    except OSError as e:
        log.warning("  [!] No pude marcar %s como incompleta (%s).", carpeta, e)


def carpeta_de(factura: Factura) -> str:
    """<destino>\\<proveedor>\\<número de factura>"""
    proveedor = carpeta_segura(factura.proveedor or factura.original)
    return os.path.join(CARPETA_DESTINO, proveedor, carpeta_segura(factura.original))


# ---------------------------------------------------------------------
#  Correo
# ---------------------------------------------------------------------

def _pares_uid_cabecera(datos: list) -> Iterator[tuple[bytes, bytes]]:
    """Recorre la respuesta de un UID FETCH. El 'UID n' suele venir antes del contenido
    ('1 (UID 10 BODY[...] {20}'), pero algunos servidores lo mandan después
    (en el renglón ' UID 10)'): se aceptan ambos."""
    for i, item in enumerate(datos):
        if not isinstance(item, tuple):
            continue
        m = re.search(rb"\bUID (\d+)", item[0])
        if not m and i + 1 < len(datos) and isinstance(datos[i + 1], bytes):
            m = re.search(rb"\bUID (\d+)", datos[i + 1])
        if m:
            yield m.group(1), item[1]


SERVIDOR_GMAIL = "imap.gmail.com"
AYUDA_CLAVE_GMAIL = (
    "\n  Gmail no acepta aquí la contraseña normal: necesita una 'contraseña de aplicación' de 16 letras."
    "\n  Créala en https://myaccount.google.com/apppasswords y ponla en 'email_password' de "
    f"{configuracion.NOMBRE_ARCHIVO}."
    "\n  Si cambiaste la contraseña de la cuenta de Google, la anterior dejó de servir: crea otra.")


def es_gmail(host: str) -> bool:
    return host.strip().lower() == SERVIDOR_GMAIL


def preparar_clave(host: str, clave: str) -> str:
    """Google muestra la contraseña de aplicación en grupos ('abcd efgh ijkl mnop') y al
    copiarla pueden venir espacios especiales que hacen fallar el inicio de sesión."""
    return "".join(clave.split()) if es_gmail(host) else clave


class ConexionCorreo:
    """Conexión IMAP en SOLO LECTURA, con reconexión automática si se cae."""

    def __init__(self, host: str, puerto: int, usuario: str, clave: str, buzon: str):
        self._datos = (host, puerto, usuario, preparar_clave(host, clave), buzon)
        self._imap: imaplib.IMAP4_SSL | None = None
        self.sin_leer = 0   # correos cuyo asunto el servidor no entregó

    def conectar(self) -> None:
        host, puerto, usuario, clave, buzon = self._datos
        try:
            self._imap = imaplib.IMAP4_SSL(host, puerto, timeout=TIMEOUT_CONEXION_SEG)
        except OSError as e:
            raise ErrorCorreo(f"No pude conectar con {host}. Revisa el internet. ({e})") from e
        try:
            self._imap.login(usuario, clave)
            estado, _ = self._imap.select(buzon, readonly=True)
        except (imaplib.IMAP4.abort, OSError) as e:   # 'abort' va antes: es un tipo de 'error'
            raise ErrorCorreo(f"Se cortó la conexión con {host} al iniciar sesión. ({e})") from e
        except imaplib.IMAP4.error as e:
            ayuda = AYUDA_CLAVE_GMAIL if es_gmail(host) else ""
            raise ErrorCorreo(
                f"El correo rechazó el usuario o la contraseña de {usuario}. ({e}){ayuda}") from e
        if estado != "OK":
            raise ErrorCorreo(f"No existe la carpeta de correo '{buzon}'.")

    def cerrar(self) -> None:
        if self._imap is None:
            return
        try:
            self._imap.logout()
        except (imaplib.IMAP4.error, OSError):
            pass   # ya estaba cerrada; no hay nada más que hacer
        self._imap = None

    def _con_reintento(self, operacion: Callable[[imaplib.IMAP4_SSL], tuple]) -> tuple:
        ultimo_error: Exception | None = None
        for intento in range(1, REINTENTOS_CONEXION + 1):
            try:
                if self._imap is None:      # la reconexión anterior falló: probar de nuevo
                    self.conectar()
                return operacion(self._imap)
            except (imaplib.IMAP4.abort, OSError, ErrorCorreo) as e:
                ultimo_error = e
                if intento == REINTENTOS_CONEXION:
                    break
                log.warning("  [!] Se perdió la conexión (%s). Reintentando %d/%d...",
                            e, intento, REINTENTOS_CONEXION - 1)
                self.cerrar()
                time.sleep(ESPERA_REINTENTO_SEG * intento)
            except imaplib.IMAP4.error as e:   # el servidor rechazó la orden: reintentar no sirve
                raise ErrorCorreo(f"El servidor de correo respondió con un error ({e}).") from e
        raise ErrorCorreo(
            f"Se perdió la conexión con el correo y no se pudo recuperar ({ultimo_error}).")

    def buscar(self, criterio: str) -> list[bytes]:
        estado, datos = self._con_reintento(lambda m: m.uid("SEARCH", None, criterio))
        if estado != "OK":
            raise ErrorCorreo(f"El servidor rechazó la búsqueda {criterio}: {datos}")
        return datos[0].split() if datos and datos[0] else []

    def asuntos(self, uids: list[bytes]) -> Iterator[tuple[bytes, str]]:
        """Devuelve (uid, asunto) pidiendo los asuntos en lotes (mucho más rápido).
        Los correos cuyo asunto no se pudo leer se cuentan en 'self.sin_leer'."""
        for i in range(0, len(uids), TAMANO_LOTE_ASUNTOS):
            lote_uids = uids[i:i + TAMANO_LOTE_ASUNTOS]
            lote = b",".join(lote_uids)
            estado, datos = self._con_reintento(
                lambda m, lote=lote: m.uid("FETCH", lote, "(BODY.PEEK[HEADER.FIELDS (SUBJECT)])"))
            if estado != "OK":
                log.warning("  [!] El servidor no devolvió un lote de asuntos (%s).", estado)
                self.sin_leer += len(lote_uids)
                continue
            leidos = 0
            for uid, cabecera in _pares_uid_cabecera(datos):
                leidos += 1
                yield uid, extraer_asunto(cabecera)
            if leidos < len(lote_uids):
                self.sin_leer += len(lote_uids) - leidos

    def mensaje(self, uid: bytes) -> Message:
        """Baja el correo completo SIN marcarlo como leído."""
        estado, datos = self._con_reintento(lambda m: m.uid("FETCH", uid, "(BODY.PEEK[])"))
        if estado != "OK" or not datos or not isinstance(datos[0], tuple):
            raise ValueError(f"el servidor no entregó el correo (UID {uid.decode()})")
        return email.message_from_bytes(datos[0][1])


# ---------------------------------------------------------------------
#  Proceso principal de correos
# ---------------------------------------------------------------------

def procesar_correos(conexion: ConexionCorreo, uids: list[bytes],
                     facturas: tuple[Factura, ...], resultado: Resultado) -> None:
    """Recorre los correos y descarga lo que coincide. Llena 'resultado' sobre la marcha,
    para que si algo corta el proceso, el resumen muestre lo que alcanzó a hacer."""
    patrones = {f.fila: patron_numero(f.num_norm) for f in facturas}
    for uid, asunto in conexion.asuntos(uids):
        candidatos = buscar_candidatos(asunto, facturas, patrones)
        if not candidatos:
            continue
        elegida, posibles = elegir_factura(candidatos, asunto)
        if elegida is None:
            _guardar_ambigua(conexion, uid, asunto, posibles, resultado)
        else:
            _guardar_factura(conexion, uid, elegida, resultado)


def _guardar_factura(conexion: ConexionCorreo, uid: bytes, factura: Factura,
                     resultado: Resultado) -> None:
    carpeta = carpeta_de(factura)
    etiqueta = f"{os.path.basename(os.path.dirname(carpeta))} / {factura.original}"
    if descarga_completa(carpeta):
        if factura.fila not in resultado.descargadas:
            resultado.ya_estaban[factura.fila] = carpeta
        return
    try:
        archivos, problemas = guardar_adjuntos(conexion.mensaje(uid), carpeta)
    except ErrorCorreo:
        raise   # la conexión no se recuperó: se corta y se muestra el resumen parcial
    except Exception as e:   # un correo raro no debe detener el resto
        log.warning("  [!] %s: no se pudo guardar (%s)", etiqueta, e)
        resultado.con_error[factura.fila] = f"no se pudo guardar: {e}"
        if os.path.isdir(carpeta):
            marcar_incompleta(carpeta, str(e))
        return
    if problemas:
        detalle = "; ".join(problemas)
        log.warning("  [!] %s: %d archivo(s), pero con problemas: %s", etiqueta, len(archivos), detalle)
        resultado.con_error[factura.fila] = detalle
        marcar_incompleta(carpeta, detalle)
    elif not archivos:
        log.warning("  [!] %s: el correo no trae adjuntos.", etiqueta)
        resultado.con_error.setdefault(factura.fila, "el correo coincide pero no trae adjuntos")
    else:
        marcar_completa(carpeta)
        resultado.descargadas[factura.fila] = carpeta
        resultado.con_error.pop(factura.fila, None)
        log.info("  [OK] %s  ->  %d archivo(s)", etiqueta, len(archivos))


def _guardar_ambigua(conexion: ConexionCorreo, uid: bytes, asunto: str,
                     posibles: list[Factura], resultado: Resultado) -> None:
    numero = carpeta_segura(posibles[0].original)
    carpeta = os.path.join(CARPETA_AMBIGUAS, f"{numero}_correo{uid.decode()}")
    nombres = ", ".join(f"{f.original} ({f.proveedor or 'sin proveedor'})" for f in posibles)
    resultado.ambiguas.append({"uid": uid.decode(), "asunto": asunto, "posibles": nombres,
                               "carpeta": carpeta, "filas": [f.fila for f in posibles]})
    if descarga_completa(carpeta):
        return
    try:
        archivos, problemas = guardar_adjuntos(conexion.mensaje(uid), carpeta)
    except ErrorCorreo:
        raise
    except Exception as e:   # se reporta en el resumen como ambigua igualmente
        log.warning("  [?] Correo ambiguo (%s) no se pudo guardar: %s", nombres, e)
        if os.path.isdir(carpeta):
            marcar_incompleta(carpeta, str(e))
        return
    if problemas:
        marcar_incompleta(carpeta, "; ".join(problemas))
    elif archivos:
        marcar_completa(carpeta)
    log.warning("  [?] AMBIGUO: el asunto coincide con %s. Guardado en _REVISAR_AMBIGUAS.", nombres)


# ---------------------------------------------------------------------
#  Resumen y reporte
# ---------------------------------------------------------------------

def estados_por_factura(facturas: tuple[Factura, ...], r: Resultado) -> list[tuple[str, Factura, str]]:
    """(estado, factura, detalle) para cada factura buscada."""
    filas_ambiguas = {fila for a in r.ambiguas for fila in a["filas"]}
    salida = []
    for f in facturas:
        if f.fila in r.descargadas:
            salida.append(("DESCARGADA", f, r.descargadas[f.fila]))
        elif f.fila in r.ya_estaban:
            salida.append(("YA ESTABA", f, r.ya_estaban[f.fila]))
        elif f.fila in r.con_error:
            salida.append(("CON ERROR", f, r.con_error[f.fila]))
        elif f.fila in filas_ambiguas:
            salida.append(("AMBIGUA", f, "revisar en _REVISAR_AMBIGUAS"))
        else:
            salida.append(("NO ENCONTRADA", f, ""))
    return salida


def mostrar_resumen(estados: list[tuple[str, Factura, str]], r: Resultado) -> None:
    def de(estado: str) -> list[tuple[str, Factura, str]]:
        return [e for e in estados if e[0] == estado]

    log.info("\n" + "=" * 60 + "\n RESUMEN\n" + "=" * 60)
    if r.interrumpido:
        log.error("(!) EL PROCESO SE INTERRUMPIÓ: %s\n    Lo de abajo es lo que alcanzó a hacer.",
                  r.interrumpido)
    log.info("Descargadas ahora:              %d", len(de("DESCARGADA")))
    log.info("Ya estaban descargadas:         %d", len(de("YA ESTABA")))
    for titulo, estado in (("CON ERROR (revísalas a mano en el correo)", "CON ERROR"),
                           ("AMBIGUAS (revisa la carpeta _REVISAR_AMBIGUAS)", "AMBIGUA"),
                           ("NO encontradas en el correo", "NO ENCONTRADA")):
        lista = de(estado)
        if lista:
            log.info("%s: %d", titulo, len(lista))
            for _, f, detalle in lista:
                extra = f"  -> {detalle}" if detalle and estado == "CON ERROR" else ""
                log.info("   - %s  (%s)%s", f.original, f.proveedor or "sin proveedor", extra)
    if not de("NO ENCONTRADA") and not de("CON ERROR") and not de("AMBIGUA"):
        log.info("¡Se encontraron todas!")
    log.info("\nArchivos guardados en: %s", CARPETA_DESTINO)


def guardar_reporte(estados: list[tuple[str, Factura, str]], r: Resultado,
                    datos_ejecucion: list[tuple[str, str]]) -> str | None:
    """Crea un Excel con el resultado de la ejecución. Devuelve la ruta o None."""
    ruta = os.path.join(CARPETA_REPORTES, f"reporte_{datetime.now():%Y-%m-%d_%H%M%S}.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Facturas"
    ws.append(["Estado", "Factura", "Proveedor", "NIT", "Fila Excel", "Carpeta / detalle"])
    for estado, f, detalle in estados:
        ws.append([estado, f.original, f.proveedor, f.nit_norm, f.fila, detalle])
    ws_amb = wb.create_sheet("Ambiguas")
    ws_amb.append(["Asunto del correo", "Posibles facturas", "Carpeta"])
    for a in r.ambiguas:
        ws_amb.append([a["asunto"], a["posibles"], a["carpeta"]])
    ws_dat = wb.create_sheet("Ejecución")
    for fila in datos_ejecucion:
        ws_dat.append(list(fila))
    for hoja in wb.worksheets:
        hoja.freeze_panes = "A2"
        for col in hoja.columns:
            ancho = max(len(str(c.value or "")) for c in col)
            hoja.column_dimensions[col[0].column_letter].width = min(max(ancho + 2, 10), 80)
    try:
        os.makedirs(CARPETA_REPORTES, exist_ok=True)
        wb.save(ruta)
    except OSError as e:
        log.warning("(!) No pude guardar el reporte en Excel: %s", e)
        return None
    return ruta


# ---------------------------------------------------------------------
#  Preguntas al usuario
# ---------------------------------------------------------------------

def _pedir_entero(mensaje: str, por_defecto: int, minimo: int = 1) -> int:
    while True:
        txt = input(mensaje).strip()
        if txt == "":
            return por_defecto
        if txt.isdigit() and int(txt) >= minimo:
            return int(txt)
        print(f"    (!) Escribe un número entero mayor o igual a {minimo}.")


def _pedir_fecha(mensaje: str) -> date:
    while True:
        txt = input(mensaje).strip()
        try:
            return datetime.strptime(txt, "%Y-%m-%d").date()
        except ValueError:
            print("    (!) Formato no válido. Usa AAAA-MM-DD, por ejemplo 2026-11-30.")


def elegir_excel_interactivo(hoy: date) -> tuple[str, int, int]:
    """Pregunta el mes y devuelve (ruta, año, mes). Repite si el mes no es válido."""
    print("\n¿De qué MES quieres consultar las facturas?")
    print("   Escribe AAAA-MM (ej. 2026-11), solo el número (11) o el nombre (noviembre).")
    while True:
        txt = input(f"   Mes [Enter = mes actual {hoy.year}-{hoy.month:02d}]: ").strip()
        if not txt:
            return resolver_excel(None, hoy)
        mes = parsear_mes(txt, hoy)
        if mes is None:
            print("    (!) No entendí el mes. Ejemplos válidos: 2026-11, 11, noviembre.")
            continue
        if mes > (hoy.year, hoy.month):
            print("    (!) Ese mes todavía no ha llegado.")
            continue
        try:
            return resolver_excel(mes, hoy)
        except ErrorExcel as e:
            print(f"    (!) {e}")


def elegir_rango_interactivo(anio: int, mes: int, hoy: date) -> RangoCorreos:
    sugerido = rango_mes_excel(anio, mes, hoy)
    print("\n¿Qué correos quieres revisar?")
    print(f"  1) Los del mes elegido + {MARGEN_DIAS} días del siguiente  (recomendado)")
    print(f"       -> {sugerido.descripcion}")
    print("  2) Últimos N días")
    print("  3) Rango de fechas exacto (desde - hasta)")
    while True:
        opcion = input("Elige 1, 2 o 3 [1]: ").strip() or "1"
        if opcion == "1":
            return sugerido
        if opcion == "2":
            n = _pedir_entero(f"¿Cuántos días atrás? [{DIAS_ATRAS_SUGERIDO}]: ", DIAS_ATRAS_SUGERIDO)
            return rango_ultimos_dias(n, hoy)
        if opcion == "3":
            while True:
                desde = _pedir_fecha("Desde (AAAA-MM-DD): ")
                hasta = _pedir_fecha("Hasta (AAAA-MM-DD, incluido): ")
                try:
                    return rango_exacto(desde, hasta)
                except ValueError as e:
                    print(f"    (!) {e}")
        print("    (!) Opción no válida. Escribe 1, 2 o 3.")


# ---------------------------------------------------------------------
#  Arranque
# ---------------------------------------------------------------------

def configurar_log() -> str | None:
    """Mensajes a la pantalla y a un archivo de log en _REPORTES. Devuelve la ruta del log."""
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    log.setLevel(logging.INFO)
    log.handlers.clear()
    pantalla = logging.StreamHandler(sys.stdout)
    pantalla.setFormatter(logging.Formatter("%(message)s"))
    log.addHandler(pantalla)
    try:
        os.makedirs(CARPETA_REPORTES, exist_ok=True)
        ruta = os.path.join(CARPETA_REPORTES, f"log_{datetime.now():%Y-%m-%d_%H%M%S}.txt")
        archivo = logging.FileHandler(ruta, encoding="utf-8")
        archivo.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
        log.addHandler(archivo)
        return ruta
    except OSError as e:
        log.warning("(!) No pude crear el archivo de log (%s). Sigo sin log.", e)
        return None


def parsear_argumentos(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Descarga facturas de compra desde el correo.")
    p.add_argument("--auto", action="store_true",
                   help="No pregunta nada (para el Programador de tareas).")
    p.add_argument("--mes", help="Mes del Excel a consultar: AAAA-MM, MM o nombre.")
    p.add_argument("--dias", type=int, help="Revisar los últimos N días de correo.")
    p.add_argument("--config", help=f"Ruta de otro archivo de configuración "
                                    f"(por defecto {configuracion.NOMBRE_ARCHIVO} junto al programa).")
    return p.parse_args(argv)


def aplicar_configuracion(valores: dict[str, object]) -> None:
    """Pone los valores del .ini en lugar de los de fábrica."""
    global CARPETA_REPORTES, CARPETA_AMBIGUAS
    globals().update(valores)
    CARPETA_REPORTES = os.path.join(CARPETA_DESTINO, "_REPORTES")
    CARPETA_AMBIGUAS = os.path.join(CARPETA_DESTINO, "_REVISAR_AMBIGUAS")


def cargar_configuracion_externa(ruta: str | None = None) -> tuple[str, list[str]]:
    """Lee config_facturas.ini. Si no existe, lo crea con la configuración actual.
    Devuelve (ruta, avisos)."""
    ruta = ruta or configuracion.ruta_por_defecto()
    if not os.path.exists(ruta):
        actuales = {op.clave: globals()[op.clave] for op in configuracion.OPCIONES}
        try:
            configuracion.escribir_plantilla(ruta, actuales)
        except OSError as e:
            return ruta, [f"No pude crear {ruta} ({e}); uso la configuración de fábrica."]
        return ruta, [f"Se creó el archivo de configuración {ruta}. "
                      f"Desde ahora los cambios se hacen ahí, con el Bloc de notas."]
    valores, avisos = configuracion.leer(ruta)
    aplicar_configuracion(valores)
    return ruta, avisos


def preparar(args: argparse.Namespace, hoy: date) -> tuple[str, int, int, RangoCorreos]:
    """Decide Excel y rango de correos, preguntando o no según el modo."""
    interactivo = not args.auto
    if args.mes:
        mes = parsear_mes(args.mes, hoy)
        if mes is None:
            raise ErrorExcel(f"No entendí el mes '{args.mes}'. Usa AAAA-MM, por ejemplo 2026-11.")
        if mes > (hoy.year, hoy.month):
            raise ErrorExcel(f"El mes '{args.mes}' todavía no ha llegado.")
        ruta, anio, m = resolver_excel(mes, hoy)
    elif interactivo:
        ruta, anio, m = elegir_excel_interactivo(hoy)
    else:
        ruta, anio, m = resolver_excel(None, hoy)

    if args.dias is not None or not interactivo or not PREGUNTAR_FECHAS:
        rango = rango_por_configuracion(anio, m, hoy, args.dias)
    else:
        rango = elegir_rango_interactivo(anio, m, hoy)
    return ruta, anio, m, rango


def main(argv: list[str] | None = None) -> int:
    args = parsear_argumentos(argv)
    ruta_config, avisos_config = cargar_configuracion_externa(args.config)
    ruta_log = configurar_log()
    log.info("=" * 60 + f"\n DESCARGA DE FACTURAS DESDE EL CORREO  (v{VERSION})\n" + "=" * 60)
    log.info("Configuración: %s", ruta_config)
    for aviso in avisos_config:
        log.warning("(!) %s", aviso)
    log.info("Facturas se guardan en: %s", CARPETA_DESTINO)
    hoy = date.today()

    ruta_excel, anio, mes, rango = preparar(args, hoy)
    log.info("Excel: %s", ruta_excel)
    lectura = leer_facturas(ruta_excel)
    if lectura.omitidas:
        log.info("Facturas ya resueltas que se omiten: %d", lectura.omitidas)
    if lectura.duplicadas:
        log.info("Filas repetidas en el Excel (se buscan una sola vez): %d", lectura.duplicadas)
    if lectura.descartadas:
        log.warning("(!) Filas con número demasiado corto que NO se buscan: %d", lectura.descartadas)
    if not lectura.facturas:
        log.info("No hay facturas pendientes por buscar.")
        return 0
    log.info("Facturas pendientes a buscar: %d", len(lectura.facturas))

    clave = EMAIL_PASSWORD
    if not clave:
        if args.auto:
            raise ErrorCorreo("En modo --auto la contraseña debe estar en EMAIL_PASSWORD.")
        clave = getpass.getpass("Contraseña del correo: ")

    resultado = Resultado()
    conexion = ConexionCorreo(IMAP_HOST, IMAP_PORT, EMAIL_USUARIO, clave, CARPETA_CORREO)
    log.info("Conectando al correo...")
    try:
        conexion.conectar()
        log.info("Revisando correos: %s", rango.descripcion)
        uids = conexion.buscar(rango.criterio_imap())
        log.info("Correos a revisar: %d", len(uids))
        procesar_correos(conexion, uids, lectura.facturas, resultado)
    except ErrorCorreo as e:
        resultado.interrumpido = str(e)
    finally:
        conexion.cerrar()

    estados = estados_por_factura(lectura.facturas, resultado)
    mostrar_resumen(estados, resultado)
    if conexion.sin_leer:
        log.warning("(!) El servidor no entregó el asunto de %d correo(s): las facturas de esos "
                    "correos pueden aparecer como NO encontradas. Vuelve a ejecutar.", conexion.sin_leer)
    ruta_reporte = guardar_reporte(estados, resultado, [
        ("Fecha de ejecución", f"{datetime.now():%Y-%m-%d %H:%M}"),
        ("Versión", VERSION),
        ("Excel consultado", ruta_excel),
        ("Mes", f"{anio}-{mes:02d}"),
        ("Correos revisados", rango.descripcion),
        ("Interrumpido", resultado.interrumpido or "No"),
        ("Correos sin poder leer el asunto", str(conexion.sin_leer)),
    ])
    if ruta_reporte:
        log.info("Reporte en Excel: %s", ruta_reporte)
    if ruta_log:
        log.info("Log de esta ejecución: %s", ruta_log)
    return 1 if resultado.interrumpido else 0


def _mostrar_error(mensaje: str, con_detalle: bool = False) -> None:
    if not log.handlers:
        print(mensaje)
    elif con_detalle:
        log.exception(mensaje)
    else:
        log.error(mensaje)


if __name__ == "__main__":
    _modo_auto = "--auto" in sys.argv[1:]
    codigo = 1
    try:
        codigo = main()
    except (ErrorExcel, ErrorCorreo) as e:
        _mostrar_error(f"\nERROR: {e}")
    except configuracion.ErrorConfiguracion as e:
        _mostrar_error(f"\nERROR en {configuracion.NOMBRE_ARCHIVO}: {e}")
    except KeyboardInterrupt:
        print("\nCancelado por el usuario.")
    except Exception as e:   # cualquier cosa inesperada: mostrarla en vez de cerrar la ventana
        _mostrar_error(f"\nERROR inesperado: {e}", con_detalle=True)
    # La pausa va siempre (salvo en --auto) para que la ventana del .exe
    # no se cierre antes de que alcances a leer el resumen.
    if not _modo_auto:
        input("\nPresiona Enter para cerrar...")
    sys.exit(codigo)
