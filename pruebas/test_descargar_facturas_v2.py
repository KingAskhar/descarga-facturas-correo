# -*- coding: utf-8 -*-
"""Pruebas automáticas de descargar_facturas_v2.py.
Ejecutar desde la carpeta del proyecto:   python -m pytest pruebas -q
No se conectan al correo real ni tocan el Excel real: usan datos inventados."""

import io
import os
import sys
import zipfile
from datetime import date
from email.message import EmailMessage

import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import descargar_facturas_v2 as v2  # noqa: E402

HOY = date(2026, 12, 7)


def factura(fila, original, nit="", proveedor="PROV"):
    return v2.Factura(fila, original, v2.normalizar(original), v2.normalizar(nit), proveedor)


def candidatos(asunto, facturas):
    facturas = tuple(facturas)
    patrones = {f.fila: v2.patron_numero(f.num_norm) for f in facturas}
    return v2.buscar_candidatos(asunto, facturas, patrones)


# ---------------------------------------------------------------- número

class TestBusquedaNumero:
    def test_no_confunde_numero_mas_largo(self):
        assert candidatos("Factura ABC10559 de ACME", [factura(2, "ABC1055")]) == []

    def test_encuentra_numero_exacto(self):
        f = factura(2, "ABC10559")
        assert candidatos("Factura ABC10559 de ACME", [f]) == [f]

    def test_tolera_guion_y_espacio(self):
        f = factura(2, "ABC10559")
        assert candidatos("Factura ABC-10559", [f]) == [f]
        assert candidatos("Factura ABC 10559", [f]) == [f]

    def test_numero_sin_prefijo_no_coincide_con_pedazo_de_nit(self):
        assert candidatos("999999781;ACME SAS;FE1;01", [factura(2, "99978")]) == []

    def test_numero_sin_prefijo_si_encuentra_con_prefijo_en_asunto(self):
        f = factura(2, "10559")
        assert candidatos("Factura FE10559", [f]) == [f]

    def test_campo_exacto_separado_por_punto_y_coma(self):
        f1, f2 = factura(2, "FE100"), factura(3, "FE1001")
        assert candidatos("999999001;ACME SAS;FE1001;01;ACME", [f1, f2]) == [f2]

    def test_minusculas(self):
        f = factura(2, "ABC10559")
        assert candidatos("factura abc10559", [f]) == [f]


# ---------------------------------------------------------------- NIT / ambiguas

class TestNitYAmbiguas:
    def test_nit_con_puntos_y_digito_verificacion(self):
        assert v2.nit_en_asunto("9999990011", "NIT 999.999.001-1 ACME")
        assert v2.nit_en_asunto("9999990011", "999999001;ACME")
        assert v2.nit_en_asunto("999999001", "999999001-7;ACME")

    def test_nit_no_coincide_con_pedazo(self):
        assert not v2.nit_en_asunto("999999001", "19999990010;ACME")

    def test_nit_vacio_no_desempata(self):
        assert not v2.nit_en_asunto("", "999999001")

    def test_desempata_por_nit(self):
        a = factura(2, "FE100", nit="999999001", proveedor="A")
        b = factura(3, "FE100", nit="999999002", proveedor="B")
        elegida, posibles = v2.elegir_factura([a, b], "999999002;B SAS;FE100;01")
        assert elegida == b and posibles == []

    def test_ambigua_si_nit_no_desempata(self):
        a = factura(2, "FE100", nit="999999001")
        b = factura(3, "FE100", nit="999999002")
        elegida, posibles = v2.elegir_factura([a, b], "Factura FE100")
        assert elegida is None and posibles == [a, b]


# ---------------------------------------------------------------- meses

class TestMeses:
    @pytest.mark.parametrize("texto,esperado", [
        ("2026-11", (2026, 11)), ("2026/1", (2026, 1)), ("11", (2026, 11)),
        ("noviembre", (2026, 11)), ("Noviembre", (2026, 11)), ("12", (2026, 12)),
        ("2025-12", (2025, 12)),
    ])
    def test_parsear_mes_valido(self, texto, esperado):
        assert v2.parsear_mes(texto, HOY) == esperado

    def test_mes_solo_numero_futuro_es_del_anio_pasado(self):
        assert v2.parsear_mes("3", date(2026, 2, 10)) == (2025, 3)

    @pytest.mark.parametrize("texto", ["", "13", "2026-13", "nov", "abc", "2026-00"])
    def test_parsear_mes_invalido(self, texto):
        assert v2.parsear_mes(texto, HOY) is None

    def test_rango_mes_con_margen_no_pasa_de_hoy(self):
        r = v2.rango_mes_excel(2026, 11, HOY, margen=10)
        assert r.desde == date(2026, 11, 1)
        assert r.hasta_exclusivo == date(2026, 12, 8)     # hoy incluido
        assert r.criterio_imap() == '(SINCE "01-Nov-2026" BEFORE "08-Dec-2026")'

    def test_rango_mes_pasado_con_margen(self):
        r = v2.rango_mes_excel(2026, 9, HOY, margen=10)
        assert r.hasta_exclusivo == date(2026, 10, 11)

    def test_rango_diciembre_pasa_a_enero(self):
        r = v2.rango_mes_excel(2025, 12, HOY, margen=5)
        assert r.hasta_exclusivo == date(2026, 1, 6)

    def test_rango_exacto_invalido(self):
        with pytest.raises(ValueError):
            v2.rango_exacto(date(2026, 11, 30), date(2026, 11, 1))

    def test_ultimos_dias_cero(self):
        with pytest.raises(ValueError):
            v2.rango_ultimos_dias(0, HOY)


# ---------------------------------------------------------------- Excel del mes

@pytest.fixture
def carpeta_excels(tmp_path):
    anio = tmp_path / "AÑO 2026"
    anio.mkdir()
    for nombre in ["10. OCTUBRE.xlsx", "11. NOVIEMBRE.xlsx", "7.JULIO.xlsx", "~$11. NOVIEMBRE.xlsx"]:
        (anio / nombre).write_bytes(b"")
    return str(tmp_path)


class TestExcelDelMes:
    def test_elige_el_mes_pedido(self, carpeta_excels):
        ruta, anio, mes = v2.resolver_excel((2026, 10), HOY, carpeta_excels)
        assert ruta.endswith("10. OCTUBRE.xlsx") and (anio, mes) == (2026, 10)

    def test_tolera_sin_espacio(self, carpeta_excels):
        ruta, _, _ = v2.resolver_excel((2026, 7), HOY, carpeta_excels)
        assert ruta.endswith("7.JULIO.xlsx")

    def test_ignora_temporal_de_excel(self, carpeta_excels):
        ruta, _, _ = v2.resolver_excel((2026, 11), HOY, carpeta_excels)
        assert os.path.basename(ruta) == "11. NOVIEMBRE.xlsx"

    def test_sin_mes_usa_anterior_si_no_existe_el_actual(self, carpeta_excels):
        ruta, anio, mes = v2.resolver_excel(None, HOY, carpeta_excels)   # dic. no existe
        assert (anio, mes) == (2026, 11) and ruta.endswith("11. NOVIEMBRE.xlsx")

    def test_mes_inexistente_explica_que_hay(self, carpeta_excels):
        with pytest.raises(v2.ErrorExcel, match="10. OCTUBRE.xlsx"):
            v2.resolver_excel((2026, 3), HOY, carpeta_excels)


# ---------------------------------------------------------------- lectura del Excel

def _crear_excel(ruta, filas):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["FECHA", "DOCUMENTO", "Tipo", "CUFE", "Folio", "Prefijo", "G", "H", "I", "J", "K",
               "NIT Emisor", "Nombre Emisor"])
    for a, b, folio, pref, nit, nombre in filas:
        ws.append([a, b, None, None, folio, pref, None, None, None, None, None, nit, nombre])
    wb.save(ruta)


class TestLeerExcel:
    def test_lectura_completa(self, tmp_path):
        ruta = str(tmp_path / "x.xlsx")
        _crear_excel(ruta, [
            (None, None, "10559", "ABC", "999999001", "ACME"),        # pendiente
            ("IMPRESA", None, "1", "FE", "1", "YA"),                   # resuelta
            (None, "SIIGO-5", "2", "FE", "2", "YA"),                   # resuelta
            (None, None, 10560.0, "ABC", "999999001", "ACME"),         # número como float
            (None, None, "10559", "ABC", "999999001", "ACME"),         # repetida
            (None, None, "ABC300", "ABC", "800", "B"),                 # folio ya con prefijo
            (None, None, "7", None, "800", "C"),                       # muy corta
            (None, None, None, "ABC", "800", "VACIA"),                 # sin número
        ])
        r = v2.leer_facturas(ruta)
        assert [f.original for f in r.facturas] == ["ABC10559", "ABC10560", "ABC300"]
        assert (r.omitidas, r.duplicadas, r.descartadas) == (2, 1, 1)
        assert r.facturas[0].fila == 2

    def test_excel_inexistente(self, tmp_path):
        with pytest.raises(v2.ErrorExcel):
            v2.leer_facturas(str(tmp_path / "no.xlsx"))


# ---------------------------------------------------------------- adjuntos y ZIP

def _zip_bytes(archivos):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for nombre, contenido in archivos.items():
            z.writestr(nombre, contenido)
    return buf.getvalue()


def _correo(adjuntos):
    msg = EmailMessage()
    msg["Subject"] = "Factura"
    msg.set_content("cuerpo")
    for nombre, contenido in adjuntos:
        msg.add_attachment(contenido, maintype="application", subtype="octet-stream", filename=nombre)
    return msg


class TestAdjuntos:
    def test_zip_slip_no_escribe_fuera(self, tmp_path):
        destino = tmp_path / "factura"
        zip_malo = _zip_bytes({"../../malo.txt": b"x", "factura.xml": b"<x/>"})
        archivos, problemas = v2.guardar_adjuntos(_correo([("f.zip", zip_malo)]), str(destino))
        assert not (tmp_path / "malo.txt").exists()
        assert (destino / "malo.txt").exists() and (destino / "factura.xml").exists()
        assert problemas == []

    def test_zip_dentro_de_zip(self, tmp_path):
        interno = _zip_bytes({"factura.xml": b"<x/>", "factura.pdf": b"%PDF"})
        externo = _zip_bytes({"interno.zip": interno})
        v2.guardar_adjuntos(_correo([("f.zip", externo)]), str(tmp_path))
        assert (tmp_path / "factura.xml").exists() and (tmp_path / "factura.pdf").exists()

    def test_no_pisa_nombres_repetidos(self, tmp_path):
        z = _zip_bytes({"factura.pdf": b"del zip"})
        v2.guardar_adjuntos(_correo([("factura.pdf", b"adjunto"), ("f.zip", z)]), str(tmp_path))
        assert (tmp_path / "factura.pdf").read_bytes() == b"adjunto"
        assert (tmp_path / "factura (2).pdf").read_bytes() == b"del zip"

    def test_zip_danado_se_reporta(self, tmp_path):
        archivos, problemas = v2.guardar_adjuntos(_correo([("f.zip", b"no es zip")]), str(tmp_path))
        assert len(archivos) == 1 and "no pude descomprimir" in problemas[0]

    def test_adjunto_vacio_no_detiene(self, tmp_path):
        archivos, problemas = v2.guardar_adjuntos(
            _correo([("vacio.xml", b""), ("ok.pdf", b"%PDF")]), str(tmp_path))
        assert [os.path.basename(a) for a in archivos] == ["ok.pdf"]
        assert "vacío" in problemas[0]

    def test_descarga_completa(self, tmp_path):
        assert not v2.descarga_completa(str(tmp_path / "no"))
        (tmp_path / "f.pdf").write_bytes(b"x")
        assert not v2.descarga_completa(str(tmp_path))          # solo PDF: incompleta
        v2.marcar_completa(str(tmp_path))
        assert v2.descarga_completa(str(tmp_path))

    def test_carpeta_v1_con_xml_cuenta_como_completa(self, tmp_path):
        (tmp_path / "f.xml").write_bytes(b"<x/>")
        assert v2.descarga_completa(str(tmp_path))


# ---------------------------------------------------------------- texto

class TestTexto:
    def test_asunto_partido_y_codificado(self):
        cab = b"Subject: =?utf-8?B?RmFjdHVyYSDDsQ==?=\r\n =?utf-8?Q?ABC10559?=\r\n\r\n"
        assert v2.extraer_asunto(cab) == "Factura ñABC10559"

    def test_codificacion_desconocida_no_falla(self):
        assert v2.decodificar_texto("=?unknown-8bit?Q?Factura_FE1?=") == "Factura FE1"

    def test_nombre_seguro(self):
        assert v2.nombre_seguro("FACTURA\r\n FE1:2.zip") == "FACTURA FE1_2.zip"
        assert v2.carpeta_segura("ACME S.A.S.") == "ACME S.A.S"

    def test_texto_celda(self):
        assert v2.texto_celda(10559.0) == "10559"
        assert v2.texto_celda(" ABC ") == "ABC"


# ---------------------------------------------------------------- flujo completo con correo falso

class ConexionFalsa:
    def __init__(self, correos):
        self.correos = correos   # uid -> (asunto, EmailMessage | Exception)

    def asuntos(self, uids):
        for uid in uids:
            yield uid, self.correos[uid][0]

    def mensaje(self, uid):
        contenido = self.correos[uid][1]
        if isinstance(contenido, Exception):
            raise contenido
        return contenido


class TestFlujo:
    def test_flujo_completo(self, tmp_path, monkeypatch):
        monkeypatch.setattr(v2, "CARPETA_DESTINO", str(tmp_path))
        monkeypatch.setattr(v2, "CARPETA_AMBIGUAS", str(tmp_path / "_REVISAR_AMBIGUAS"))
        facturas = (
            factura(2, "ABC100", "999999003", "ACME"),
            factura(3, "FE5", "999999004", "PROV A"),
            factura(4, "FE5", "999999005", "PROV B"),
            factura(5, "XX9", "1", "ROTA"),
            factura(6, "NOESTA1", "1", "NADIE"),
        )
        zip_ok = _zip_bytes({"ABC100.xml": b"<x/>", "ABC100.pdf": b"%PDF"})
        conexion = ConexionFalsa({
            b"1": ("999999003;ACME;ABC100;01", _correo([("ABC100.zip", zip_ok)])),
            b"2": ("Factura FE5 sin nit", _correo([("fe5.pdf", b"%PDF")])),
            b"3": ("Factura XX9", ValueError("correo raro")),
            b"4": ("Factura ABC1000 de otro", _correo([("otro.pdf", b"%PDF")])),
        })
        r = v2.Resultado()
        v2.procesar_correos(conexion, [b"1", b"2", b"3", b"4"], facturas, r)
        estados = {f.fila: e for e, f, _ in v2.estados_por_factura(facturas, r)}
        assert estados == {2: "DESCARGADA", 3: "AMBIGUA", 4: "AMBIGUA",
                           5: "CON ERROR", 6: "NO ENCONTRADA"}
        assert (tmp_path / "ACME" / "ABC100" / "ABC100.xml").exists()

        # Segunda ejecución: lo ya bajado no se vuelve a descargar
        r2 = v2.Resultado()
        v2.procesar_correos(conexion, [b"1"], facturas, r2)
        assert 2 in r2.ya_estaban and not r2.descargadas

    def test_conexion_perdida_conserva_lo_avanzado(self, tmp_path, monkeypatch):
        monkeypatch.setattr(v2, "CARPETA_DESTINO", str(tmp_path))
        facturas = (factura(2, "FE10"), factura(3, "FE20"))
        conexion = ConexionFalsa({
            b"1": ("Factura FE10", _correo([("a.xml", b"<x/>")])),
            b"2": ("Factura FE20", v2.ErrorCorreo("se cayó")),
        })
        r = v2.Resultado()
        with pytest.raises(v2.ErrorCorreo):
            v2.procesar_correos(conexion, [b"1", b"2"], facturas, r)
        assert 2 in r.descargadas

    def test_reporte_excel(self, tmp_path, monkeypatch):
        monkeypatch.setattr(v2, "CARPETA_REPORTES", str(tmp_path))
        f = factura(2, "FE10")
        r = v2.Resultado(descargadas={2: "c:/x"})
        ruta = v2.guardar_reporte(v2.estados_por_factura((f,), r), r, [("Versión", "2.0")])
        wb = openpyxl.load_workbook(ruta)
        assert wb["Facturas"]["A2"].value == "DESCARGADA"
        assert wb.sheetnames == ["Facturas", "Ambiguas", "Ejecución"]


# ---------------------------------------------------------------- conexión IMAP (servidor simulado)

import imaplib  # noqa: E402


class ImapFalso:
    def __init__(self, fallar_veces=0):
        self.fallar_veces = fallar_veces

    def uid(self, comando, *args):
        if self.fallar_veces:
            self.fallar_veces -= 1
            raise imaplib.IMAP4.abort("socket cerrado")
        if comando == "SEARCH":
            return "OK", [b"10 11 12"]
        if comando == "FETCH" and "HEADER" in args[1]:
            return "OK", [
                (b"1 (UID 10 BODY[HEADER.FIELDS (SUBJECT)] {20}", b"Subject: Factura FE1\r\n\r\n"), b")",
                (b"2 (UID 11 BODY[HEADER.FIELDS (SUBJECT)] {20}", b"Subject: =?utf-8?Q?Fact=C3=BAra?=\r\n\r\n"),
                b")",
            ]
        if comando == "FETCH":
            return "OK", [(b"1 (UID 10 BODY[] {10}", _correo([("a.pdf", b"%PDF")]).as_bytes()), b")"]
        return "NO", [None]

    def logout(self):
        pass


@pytest.fixture
def conexion_falsa(monkeypatch):
    monkeypatch.setattr(v2, "ESPERA_REINTENTO_SEG", 0)
    c = v2.ConexionCorreo("h", 1, "u", "p", "INBOX")
    c._imap = ImapFalso()
    monkeypatch.setattr(c, "conectar", lambda: setattr(c, "_imap", ImapFalso()))
    return c


class TestConexion:
    def test_buscar_y_asuntos_por_lote(self, conexion_falsa):
        assert conexion_falsa.buscar("ALL") == [b"10", b"11", b"12"]
        assert list(conexion_falsa.asuntos([b"10", b"11"])) == [(b"10", "Factura FE1"), (b"11", "Factúra")]

    def test_mensaje(self, conexion_falsa):
        msg = conexion_falsa.mensaje(b"10")
        assert [p.get_filename() for p in msg.walk() if p.get_filename()] == ["a.pdf"]

    def test_reconecta_si_se_cae(self, conexion_falsa):
        conexion_falsa._imap = ImapFalso(fallar_veces=1)
        assert conexion_falsa.buscar("ALL") == [b"10", b"11", b"12"]

    def test_se_rinde_despues_de_varios_intentos(self, conexion_falsa, monkeypatch):
        monkeypatch.setattr(conexion_falsa, "conectar",
                            lambda: setattr(conexion_falsa, "_imap", ImapFalso(fallar_veces=99)))
        conexion_falsa._imap = ImapFalso(fallar_veces=99)
        with pytest.raises(v2.ErrorCorreo):
            conexion_falsa.buscar("ALL")

    def test_login_fallido_mensaje_claro(self, monkeypatch):
        class ImapLoginMalo(ImapFalso):
            def __init__(self, *a, **k):
                super().__init__()

            def login(self, u, p):
                raise imaplib.IMAP4.error("AUTHENTICATIONFAILED")
        monkeypatch.setattr(v2.imaplib, "IMAP4_SSL", ImapLoginMalo)
        with pytest.raises(v2.ErrorCorreo, match="contraseña"):
            v2.ConexionCorreo("h", 1, "u", "p", "INBOX").conectar()

    @pytest.mark.parametrize("host,clave,esperada", [
        ("imap.gmail.com", "abcd efgh ijkl mnop", "abcdefghijklmnop"),
        ("IMAP.GMAIL.COM", "abcd\u00a0efgh\u00a0ijkl\u00a0mnop ", "abcdefghijklmnop"),
        ("imap.hostinger.com", "con espacio 1", "con espacio 1"),
    ])
    def test_clave_de_gmail_se_envia_sin_espacios(self, monkeypatch, host, clave, esperada):
        enviadas = []

        class ImapQueAnota(ImapFalso):
            def __init__(self, *a, **k):
                super().__init__()

            def login(self, u, p):
                enviadas.append(p)

            def select(self, buzon, readonly):
                assert readonly is True
                return "OK", [b"1"]
        monkeypatch.setattr(v2.imaplib, "IMAP4_SSL", ImapQueAnota)
        v2.ConexionCorreo(host, 993, "u", clave, "INBOX").conectar()
        assert enviadas == [esperada]

    @pytest.mark.parametrize("host,con_ayuda", [("imap.gmail.com", True), ("imap.hostinger.com", False)])
    def test_rechazo_de_gmail_explica_contrasena_de_aplicacion(self, monkeypatch, host, con_ayuda):
        class ImapLoginMalo(ImapFalso):
            def __init__(self, *a, **k):
                super().__init__()

            def login(self, u, p):
                raise imaplib.IMAP4.error("AUTHENTICATIONFAILED")
        monkeypatch.setattr(v2.imaplib, "IMAP4_SSL", ImapLoginMalo)
        with pytest.raises(v2.ErrorCorreo) as e:
            v2.ConexionCorreo(host, 993, "u", "secreta", "INBOX").conectar()
        assert ("contraseña de aplicación" in str(e.value)) is con_ayuda
        assert "secreta" not in str(e.value)


# ---------------------------------------------------------------- preguntas en pantalla

def _respuestas(monkeypatch, *textos):
    it = iter(textos)
    monkeypatch.setattr("builtins.input", lambda _="": next(it))


class TestInteractivo:
    def test_elegir_excel_reintenta_hasta_valido(self, monkeypatch, carpeta_excels):
        monkeypatch.setattr(v2, "CARPETA_EXCELES", carpeta_excels)
        monkeypatch.setattr(v2, "resolver_excel",
                            lambda mes, hoy, base=carpeta_excels: v2._resolver_original(mes, hoy, base))
        _respuestas(monkeypatch, "xyz", "2027-01", "2026-03", "octubre")
        ruta, anio, mes = v2.elegir_excel_interactivo(HOY)
        assert (anio, mes) == (2026, 10)

    def test_elegir_rango_opciones(self, monkeypatch):
        _respuestas(monkeypatch, "")
        assert v2.elegir_rango_interactivo(2026, 11, HOY).desde == date(2026, 11, 1)
        _respuestas(monkeypatch, "9", "2", "-3", "15")
        assert v2.elegir_rango_interactivo(2026, 11, HOY).desde == date(2026, 11, 22)
        _respuestas(monkeypatch, "3", "2026-11-30", "2026-11-01", "mal", "2026-11-01", "2026-11-30")
        r = v2.elegir_rango_interactivo(2026, 11, HOY)
        assert (r.desde, r.hasta_exclusivo) == (date(2026, 11, 1), date(2026, 12, 1))

    def test_preparar_modo_auto(self, monkeypatch, carpeta_excels):
        monkeypatch.setattr(v2, "resolver_excel",
                            lambda mes, hoy, base=carpeta_excels: v2._resolver_original(mes, hoy, base))
        args = v2.parsear_argumentos(["--auto", "--mes", "2026-10"])
        ruta, anio, mes, rango = v2.preparar(args, HOY)
        assert ruta.endswith("10. OCTUBRE.xlsx") and rango.desde == date(2026, 10, 1)
        args = v2.parsear_argumentos(["--auto", "--dias", "3"])
        assert v2.preparar(args, HOY)[3].desde == date(2026, 12, 4)
        with pytest.raises(v2.ErrorExcel):
            v2.preparar(v2.parsear_argumentos(["--auto", "--mes", "zzz"]), HOY)


v2._resolver_original = v2.resolver_excel


# ---------------------------------------------------------------- main completo (correo simulado)

class TestMain:
    def test_main_de_punta_a_punta(self, tmp_path, monkeypatch, carpeta_excels):
        destino = tmp_path / "destino"
        excel = os.path.join(carpeta_excels, "AÑO 2026", "11. NOVIEMBRE.xlsx")
        _crear_excel(excel, [(None, None, "1", "FE", "999999003", "ACME")])
        monkeypatch.setattr(v2, "CARPETA_EXCELES", carpeta_excels)
        monkeypatch.setattr(v2, "resolver_excel",
                            lambda mes, hoy, base=carpeta_excels: v2._resolver_original(mes, hoy, base))
        for nombre, valor in [("CARPETA_DESTINO", destino), ("CARPETA_REPORTES", destino / "_REPORTES"),
                              ("CARPETA_AMBIGUAS", destino / "_AMB")]:
            monkeypatch.setattr(v2, nombre, str(valor))
        monkeypatch.setattr(v2, "EMAIL_PASSWORD", "clave-de-prueba")
        monkeypatch.setattr(v2.ConexionCorreo, "conectar", lambda self: setattr(self, "_imap", ImapFalso()))
        codigo = v2.main(["--auto", "--mes", "2026-11", "--config", str(tmp_path / "cfg.ini")])
        assert codigo == 0
        assert (destino / "ACME" / "FE1" / "a.pdf").exists()
        assert any(n.startswith("reporte_") for n in os.listdir(destino / "_REPORTES"))
        v2.log.handlers.clear()


def test_reconexion_fallida_sigue_intentando(conexion_falsa, monkeypatch):
    intentos = {"n": 0}

    def conectar_inestable():
        intentos["n"] += 1
        if intentos["n"] == 1:
            raise v2.ErrorCorreo("sin internet todavía")
        conexion_falsa._imap = ImapFalso()

    monkeypatch.setattr(conexion_falsa, "conectar", conectar_inestable)
    conexion_falsa._imap = ImapFalso(fallar_veces=1)
    assert conexion_falsa.buscar("ALL") == [b"10", b"11", b"12"]
    assert intentos["n"] == 2


# ---------------------------------------------------------------- correcciones de la revisión

class TestCorreccionesRevision:
    def test_numero_puramente_numerico_no_coincide_con_nit_con_puntos(self):
        assert candidatos("Factura de 999.999.001", [factura(2, "123456")]) == []

    def test_fecha_no_coincide_con_numero(self):
        assert candidatos("Envío 2026-11-05", [factura(2, "20261105")]) == []

    def test_unico_candidato_con_nit_distinto_va_a_ambiguas(self):
        f = factura(2, "FE100", nit="999999001")
        assert v2.elegir_factura([f], "999999002;OTRO SAS;FE100;01") == (None, [f])

    def test_unico_candidato_sin_formato_punto_y_coma_se_acepta(self):
        f = factura(2, "FE100", nit="999999001")
        assert v2.elegir_factura([f], "Factura FE100 de OTRO") == (f, [])

    def test_xml_guardado_pero_zip_danado_se_reintenta(self, tmp_path, monkeypatch):
        monkeypatch.setattr(v2, "CARPETA_DESTINO", str(tmp_path))
        f = factura(2, "FE10")
        malo = ConexionFalsa({b"1": ("Factura FE10", _correo([("a.xml", b"<x/>"), ("b.zip", b"roto")]))})
        r = v2.Resultado()
        v2.procesar_correos(malo, [b"1"], (f,), r)
        assert 2 in r.con_error
        carpeta = v2.carpeta_de(f)
        assert not v2.descarga_completa(carpeta)            # sigue pendiente pese al XML
        bueno = ConexionFalsa({b"1": ("Factura FE10", _correo([("a.xml", b"<x/>")]))})
        r2 = v2.Resultado()
        v2.procesar_correos(bueno, [b"1"], (f,), r2)
        assert 2 in r2.descargadas and v2.descarga_completa(carpeta)

    def test_marca_incompleta_se_puede_reescribir(self, tmp_path):
        v2.marcar_incompleta(str(tmp_path), "uno")
        v2.marcar_incompleta(str(tmp_path), "dos")          # archivo oculto: no debe fallar
        v2.marcar_completa(str(tmp_path))
        assert v2.descarga_completa(str(tmp_path))

    def test_zip_demasiado_grande_no_se_abre(self, tmp_path, monkeypatch):
        monkeypatch.setattr(v2, "MAX_BYTES_ZIP", 10)
        archivos, problemas = v2.guardar_adjuntos(
            _correo([("f.zip", _zip_bytes({"grande.xml": b"x" * 100}))]), str(tmp_path))
        assert "sospechosamente grande" in problemas[0]
        assert not (tmp_path / "grande.xml").exists()

    def test_nombres_reservados_windows(self):
        assert v2.nombre_seguro("CON.xml") == "_CON.xml"
        assert v2.carpeta_segura("nul") == "_nul"
        assert v2.nombre_seguro("CONTROL.xml") == "CONTROL.xml"

    def test_uid_despues_del_contenido(self):
        datos = [(b"1 (BODY[HEADER.FIELDS (SUBJECT)] {20}", b"Subject: X\r\n\r\n"), b" UID 55)"]
        assert list(v2._pares_uid_cabecera(datos)) == [(b"55", b"Subject: X\r\n\r\n")]

    def test_lote_fallido_se_cuenta(self, conexion_falsa):
        class ImapLoteMalo(ImapFalso):
            def uid(self, comando, *args):
                return ("NO", [None]) if comando == "FETCH" else super().uid(comando, *args)
        conexion_falsa._imap = ImapLoteMalo()
        assert list(conexion_falsa.asuntos([b"1", b"2"])) == []
        assert conexion_falsa.sin_leer == 2

    def test_error_del_servidor_se_convierte_en_error_correo(self, conexion_falsa):
        class ImapBad(ImapFalso):
            def uid(self, comando, *args):
                raise imaplib.IMAP4.error("BAD")
        conexion_falsa._imap = ImapBad()
        with pytest.raises(v2.ErrorCorreo, match="respondió con un error"):
            conexion_falsa.buscar("ALL")

    def test_mes_futuro_rechazado(self):
        with pytest.raises(ValueError):
            v2.rango_mes_excel(2027, 1, HOY)
        with pytest.raises(v2.ErrorExcel, match="no ha llegado"):
            v2.preparar(v2.parsear_argumentos(["--auto", "--mes", "2027-01"]), HOY)
