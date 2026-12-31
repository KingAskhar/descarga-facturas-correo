# -*- coding: utf-8 -*-
"""
Archivo de configuración externo para descargar_facturas_v2.

El programa lee 'config_facturas.ini', que está en la MISMA carpeta que el .exe
(o que el .py). Así puedes cambiar rutas, columnas o fechas con el Bloc de notas
sin tener que volver a generar el .exe.

Si el archivo no existe, se crea solo la primera vez con los valores de fábrica.
"""

import configparser
import os
import re
import sys
from dataclasses import dataclass

NOMBRE_ARCHIVO = "config_facturas.ini"
MODOS_FECHA = ("mes_excel", "dias", "mes_actual")
_SI = {"si", "sí", "true", "1", "yes", "verdadero"}
_NO = {"no", "false", "0", "falso"}


class ErrorConfiguracion(Exception):
    """El archivo de configuración tiene un valor que no se entiende."""


@dataclass(frozen=True)
class Opcion:
    seccion: str
    clave: str       # nombre de la variable en el script (en MAYÚSCULAS)
    tipo: str        # texto | texto_opcional | texto_libre | entero | si_no |
                     # columna | columna_opcional | lista_columnas | modo_fecha
    ayuda: str
    minimo: int = 0  # solo para enteros


OPCIONES: tuple[Opcion, ...] = (
    Opcion("correo", "IMAP_HOST", "texto", "Servidor IMAP (Gmail: imap.gmail.com)."),
    Opcion("correo", "IMAP_PORT", "entero", "Puerto seguro. Normalmente 993.", 1),
    Opcion("correo", "EMAIL_USUARIO", "texto", "Tu correo."),
    Opcion("correo", "EMAIL_PASSWORD", "texto_libre",
           "Contraseña de aplicación de Gmail (16 letras). Si la dejas vacía, el programa te la pide al arrancar."),
    Opcion("correo", "CARPETA_CORREO", "texto", "Bandeja a revisar (normalmente INBOX)."),

    Opcion("excel", "CARPETA_EXCELES", "texto",
           "Carpeta que contiene las carpetas 'AÑO 2026', 'AÑO 2027'..."),
    Opcion("excel", "RUTA_EXCEL", "texto_opcional",
           "Déjalo VACÍO para elegir el Excel por mes. Pon una ruta completa solo para forzar un Excel."),
    Opcion("excel", "NOMBRE_HOJA", "texto_opcional", "Vacío = primera hoja. O el nombre exacto de la hoja."),
    Opcion("excel", "COLUMNA_CONSECUTIVO", "columna", "Columna del número / folio (ej. E)."),
    Opcion("excel", "COLUMNA_PREFIJO", "columna_opcional", "Columna del prefijo (ej. F). Vacío si no hay."),
    Opcion("excel", "PREFIJO_PRIMERO", "si_no", "si -> ABC10559   |   no -> 10559ABC"),
    Opcion("excel", "COLUMNA_NIT", "columna_opcional", "Columna del NIT del proveedor (ej. L). Vacío = no usar."),
    Opcion("excel", "COLUMNA_PROVEEDOR", "columna_opcional",
           "Columna del nombre del proveedor (ej. M). Vacío = carpeta con el número de factura."),
    Opcion("excel", "FILA_INICIO", "entero", "Primera fila con datos (2 si la fila 1 son encabezados).", 1),
    Opcion("excel", "COLUMNAS_YA_RESUELTA", "lista_columnas",
           "Si alguna de estas columnas tiene algo escrito, la factura se salta (ej. A, B). Vacío = ninguna."),

    Opcion("descarga", "CARPETA_DESTINO", "texto", "Carpeta donde se guardan las facturas descargadas."),
    Opcion("descarga", "DESCOMPRIMIR_ZIP", "si_no", "si = extrae el contenido de los .zip"),

    Opcion("fechas", "PREGUNTAR_FECHAS", "si_no", "si = pregunta qué correos revisar al arrancar."),
    Opcion("fechas", "MODO_FECHA", "modo_fecha",
           "Cuando no pregunta (o en --auto): mes_excel | dias | mes_actual"),
    Opcion("fechas", "MARGEN_DIAS", "entero",
           "Días del mes siguiente que también se revisan (facturas de fin de mes que llegan tarde).", 0),
    Opcion("fechas", "DIAS_ATRAS", "entero", "Días hacia atrás en el modo 'dias'.", 1),
    Opcion("fechas", "DIAS_ATRAS_SUGERIDO", "entero", "Valor sugerido en la pregunta 'Últimos N días'.", 1),
)


def carpeta_del_programa() -> str:
    """Carpeta del .exe (si está empaquetado) o del .py."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def ruta_por_defecto() -> str:
    return os.path.join(carpeta_del_programa(), NOMBRE_ARCHIVO)


# ---------------------------------------------------------------------
#  Conversión texto <-> valor
# ---------------------------------------------------------------------

def a_texto(op: Opcion, valor: object) -> str:
    if valor is None:
        return ""
    if op.tipo == "si_no":
        return "si" if valor else "no"
    if op.tipo == "lista_columnas":
        return ", ".join(valor)
    return str(valor)


def _columna(op: Opcion, texto: str) -> str:
    if not re.fullmatch(r"[A-Za-z]{1,3}", texto):
        raise ErrorConfiguracion(f"[{op.seccion}] {op.clave.lower()} = '{texto}': debe ser una letra de "
                                 f"columna, por ejemplo E.")
    return texto.upper()


def desde_texto(op: Opcion, texto: str) -> object:
    """Convierte el texto del .ini al valor que usa el programa. Falla con un mensaje claro."""
    t = texto.strip()
    nombre = f"[{op.seccion}] {op.clave.lower()}"
    if op.tipo == "texto":
        if not t:
            raise ErrorConfiguracion(f"{nombre} no puede quedar vacío.")
        return t
    if op.tipo == "texto_libre":
        return t
    if op.tipo == "texto_opcional":
        return t or None
    if op.tipo == "entero":
        if not re.fullmatch(r"\d+", t) or int(t) < op.minimo:
            raise ErrorConfiguracion(f"{nombre} = '{t}': debe ser un número entero mayor o igual a {op.minimo}.")
        return int(t)
    if op.tipo == "si_no":
        if t.lower() in _SI:
            return True
        if t.lower() in _NO:
            return False
        raise ErrorConfiguracion(f"{nombre} = '{t}': escribe si o no.")
    if op.tipo == "columna":
        return _columna(op, t)
    if op.tipo == "columna_opcional":
        return _columna(op, t) if t else None
    if op.tipo == "lista_columnas":
        return [_columna(op, c.strip()) for c in t.split(",") if c.strip()]
    if op.tipo == "modo_fecha":
        if t.lower() not in MODOS_FECHA:
            raise ErrorConfiguracion(f"{nombre} = '{t}': debe ser {', '.join(MODOS_FECHA)}.")
        return t.lower()
    raise ErrorConfiguracion(f"Tipo de opción desconocido: {op.tipo}")


# ---------------------------------------------------------------------
#  Crear y leer el archivo
# ---------------------------------------------------------------------

_ENCABEZADO = """\
; =====================================================================
;  CONFIGURACIÓN DE descargar_facturas_v2
; =====================================================================
;  Edita este archivo con el Bloc de notas y guarda. NO hace falta volver
;  a generar el .exe: el programa lo lee cada vez que arranca.
;
;  - Las líneas que empiezan con ; son comentarios.
;  - Las rutas se escriben tal cual, sin comillas:
;        carpeta_destino = C:\\Facturas\\Facturas descargadas
;  - Si borras una línea, se usa el valor de fábrica.
;  - Si este archivo se borra, el programa crea uno nuevo al arrancar.
; =====================================================================
"""


def texto_plantilla(valores: dict[str, object]) -> str:
    """Contenido del .ini con los valores dados y una explicación de cada opción."""
    partes = [_ENCABEZADO]
    seccion_actual = None
    for op in OPCIONES:
        if op.seccion != seccion_actual:
            partes.append(f"\n[{op.seccion}]\n")
            seccion_actual = op.seccion
        partes.append(f"; {op.ayuda}\n{op.clave.lower()} = {a_texto(op, valores.get(op.clave))}\n")
    return "".join(partes)


def escribir_plantilla(ruta: str, valores: dict[str, object]) -> None:
    with open(ruta, "w", encoding="utf-8") as f:
        f.write(texto_plantilla(valores))


def _leer_parser(ruta: str) -> configparser.ConfigParser:
    """Lee el .ini aceptando UTF-8 (con o sin BOM) o ANSI, según cómo lo guarde el Bloc de notas."""
    for codificacion in ("utf-8-sig", "cp1252"):
        cp = configparser.ConfigParser(interpolation=None, comment_prefixes=(";", "#"),
                                       inline_comment_prefixes=None)
        try:
            with open(ruta, encoding=codificacion) as f:
                cp.read_file(f)
            return cp
        except UnicodeDecodeError:
            continue
        except configparser.Error as e:
            raise ErrorConfiguracion(f"El archivo {ruta} tiene un error de formato: {e}") from e
    raise ErrorConfiguracion(f"No pude leer {ruta}: guárdalo como UTF-8 desde el Bloc de notas.")


def leer(ruta: str) -> tuple[dict[str, object], list[str]]:
    """Devuelve ({VARIABLE: valor}, avisos). Las opciones que falten no se devuelven
    (se queda el valor de fábrica) y se avisa."""
    cp = _leer_parser(ruta)
    valores: dict[str, object] = {}
    avisos: list[str] = []
    for op in OPCIONES:
        clave = op.clave.lower()
        if cp.has_option(op.seccion, clave):
            valores[op.clave] = desde_texto(op, cp.get(op.seccion, clave))
        else:
            avisos.append(f"Falta '{clave}' en [{op.seccion}] de {NOMBRE_ARCHIVO}: uso el valor de fábrica.")
    conocidas = {(op.seccion, op.clave.lower()) for op in OPCIONES}
    for seccion in cp.sections():
        for clave in cp[seccion]:
            if (seccion, clave) not in conocidas:
                avisos.append(f"Opción desconocida '{clave}' en [{seccion}] de {NOMBRE_ARCHIVO}: se ignora.")
    return valores, avisos
