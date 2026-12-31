# -*- coding: utf-8 -*-
"""Pruebas del archivo de configuración externo (config_facturas.ini)."""

import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import configuracion as cfg  # noqa: E402
import descargar_facturas_v2 as v2  # noqa: E402


def _valores_fabrica():
    return {op.clave: getattr(v2, op.clave) for op in cfg.OPCIONES}


@pytest.fixture
def restaurar_v2():
    """Deja los valores del script como estaban después de cada prueba."""
    antes = {op.clave: getattr(v2, op.clave) for op in cfg.OPCIONES}
    antes.update(CARPETA_REPORTES=v2.CARPETA_REPORTES, CARPETA_AMBIGUAS=v2.CARPETA_AMBIGUAS)
    yield
    for k, val in antes.items():
        setattr(v2, k, val)


def test_plantilla_ida_y_vuelta(tmp_path):
    ruta = tmp_path / "c.ini"
    cfg.escribir_plantilla(str(ruta), _valores_fabrica())
    valores, avisos = cfg.leer(str(ruta))
    assert avisos == []
    assert valores == _valores_fabrica()


def test_crea_ini_si_no_existe_y_luego_lo_usa(tmp_path, restaurar_v2):
    ruta = tmp_path / "config_facturas.ini"
    _, avisos = v2.cargar_configuracion_externa(str(ruta))
    assert ruta.exists() and "Se creó" in avisos[0]
    texto = ruta.read_text(encoding="utf-8")
    nueva = tmp_path / "Otra carpeta"
    texto = texto.replace(f"carpeta_destino = {v2.CARPETA_DESTINO}", f"carpeta_destino = {nueva}")
    texto = texto.replace("margen_dias = 10", "margen_dias = 3")
    ruta.write_text(texto, encoding="utf-8")
    _, avisos = v2.cargar_configuracion_externa(str(ruta))
    assert avisos == []
    assert v2.CARPETA_DESTINO == str(nueva)
    assert v2.CARPETA_REPORTES == os.path.join(str(nueva), "_REPORTES")
    assert v2.MARGEN_DIAS == 3


def test_ruta_excel_vacia_y_columnas(tmp_path):
    ruta = tmp_path / "c.ini"
    ruta.write_text("[excel]\nruta_excel =\ncolumna_prefijo =\ncolumnas_ya_resuelta = a, b\n"
                    "[fechas]\npreguntar_fechas = No\n", encoding="utf-8")
    valores, avisos = cfg.leer(str(ruta))
    assert valores["RUTA_EXCEL"] is None and valores["COLUMNA_PREFIJO"] is None
    assert valores["COLUMNAS_YA_RESUELTA"] == ["A", "B"]
    assert valores["PREGUNTAR_FECHAS"] is False
    assert any("Falta 'carpeta_destino'" in a for a in avisos)


def test_bloc_de_notas_con_bom_y_ansi(tmp_path):
    ruta = tmp_path / "c.ini"
    ruta.write_bytes("\ufeff[descarga]\ncarpeta_destino = C:\\Año\\Facturas\n".encode("utf-8"))
    assert cfg.leer(str(ruta))[0]["CARPETA_DESTINO"] == "C:\\Año\\Facturas"
    ruta.write_bytes("[descarga]\ncarpeta_destino = C:\\Año\\Facturas\n".encode("cp1252"))
    assert cfg.leer(str(ruta))[0]["CARPETA_DESTINO"] == "C:\\Año\\Facturas"


def test_contrasena_con_simbolos_no_se_corta(tmp_path):
    ruta = tmp_path / "c.ini"
    ruta.write_text("[correo]\nemail_password = ejemplo#1;%x*\n", encoding="utf-8")
    assert cfg.leer(str(ruta))[0]["EMAIL_PASSWORD"] == "ejemplo#1;%x*"


@pytest.mark.parametrize("linea,mensaje", [
    ("[excel]\ncolumna_consecutivo = 5\n", "letra de columna"),
    ("[excel]\nfila_inicio = cero\n", "número entero"),
    ("[fechas]\npreguntar_fechas = quizas\n", "si o no"),
    ("[fechas]\nmodo_fecha = semanal\n", "mes_excel"),
    ("[descarga]\ncarpeta_destino =\n", "no puede quedar vacío"),
    ("sin seccion = 1\n", "error de formato"),
])
def test_errores_claros(tmp_path, linea, mensaje):
    ruta = tmp_path / "c.ini"
    ruta.write_text(linea, encoding="utf-8")
    with pytest.raises(cfg.ErrorConfiguracion, match=mensaje):
        cfg.leer(str(ruta))


def test_opcion_desconocida_avisa(tmp_path):
    ruta = tmp_path / "c.ini"
    ruta.write_text("[descarga]\ncarpeta_destno = X\n", encoding="utf-8")
    assert any("desconocida 'carpeta_destno'" in a for a in cfg.leer(str(ruta))[1])


def test_carpeta_exceles_se_lee_al_momento(tmp_path, restaurar_v2):
    (tmp_path / "AÑO 2026").mkdir()
    (tmp_path / "AÑO 2026" / "11. NOVIEMBRE.xlsx").write_bytes(b"")
    v2.aplicar_configuracion({"CARPETA_EXCELES": str(tmp_path)})
    from datetime import date
    assert v2.resolver_excel((2026, 11), date(2026, 12, 7))[0].startswith(str(tmp_path))


def test_valores_de_fabrica_usan_gmail_sin_contrasena_guardada():
    assert (v2.IMAP_HOST, v2.IMAP_PORT) == ("imap.gmail.com", 993)
    assert not v2.EMAIL_PASSWORD   # assert sin comparar: si falla no muestra la clave
