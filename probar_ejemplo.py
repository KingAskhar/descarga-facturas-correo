# -*- coding: utf-8 -*-
"""
Prueba el programa completo SIN correo ni contraseña.

Usa los correos inventados de  datos-ejemplo/correos  en lugar de un buzón real
y guarda lo descargado en  resultado-ejemplo.   Uso:  py probar_ejemplo.py
"""

import email
import email.policy
import email.utils
import os
import re
import sys
from email.message import Message
from typing import Iterator

import descargar_facturas_v2 as programa

AQUI = os.path.dirname(os.path.abspath(__file__))
CARPETA_CORREOS = os.path.join(AQUI, "datos-ejemplo", "correos")
CARPETA_RESULTADO = os.path.join(AQUI, "resultado-ejemplo")
MES_EJEMPLO = "2026-11"


class CorreoDeEjemplo:
    """Hace el papel del buzón: lee archivos .eml en vez de conectarse a internet."""

    def __init__(self, *_datos_de_conexion: object):
        self.sin_leer = 0
        self._mensajes: dict[bytes, Message] = {}

    def conectar(self) -> None:
        for n, nombre in enumerate(sorted(os.listdir(CARPETA_CORREOS)), start=1):
            with open(os.path.join(CARPETA_CORREOS, nombre), "rb") as f:
                self._mensajes[str(n).encode()] = email.message_from_binary_file(f)

    def cerrar(self) -> None:
        self._mensajes = {}

    def buscar(self, criterio: str) -> list[bytes]:
        """Entiende el mismo filtro de fechas que se le manda al servidor real."""
        fechas = dict(re.findall(r'(SINCE|BEFORE) "([^"]+)"', criterio))

        def dia(texto: str):
            return email.utils.parsedate_to_datetime(f"{texto.replace('-', ' ')} 00:00:00 +0000").date()

        def cumple(mensaje: Message) -> bool:
            recibido = email.utils.parsedate_to_datetime(mensaje["Date"]).date()
            return (("SINCE" not in fechas or recibido >= dia(fechas["SINCE"]))
                    and ("BEFORE" not in fechas or recibido < dia(fechas["BEFORE"])))
        return [uid for uid, m in self._mensajes.items() if cumple(m)]

    def asuntos(self, uids: list[bytes]) -> Iterator[tuple[bytes, str]]:
        for uid in uids:
            yield uid, programa.decodificar_texto(self._mensajes[uid]["Subject"])

    def mensaje(self, uid: bytes) -> Message:
        return self._mensajes[uid]


def configuracion_de_ejemplo(_ruta: str | None = None) -> tuple[str, list[str]]:
    programa.aplicar_configuracion({
        "CARPETA_EXCELES": os.path.join(AQUI, "datos-ejemplo"),
        "CARPETA_DESTINO": CARPETA_RESULTADO,
        "EMAIL_PASSWORD": "ejemplo",
    })
    return "(datos de ejemplo)", []


def main() -> int:
    programa.cargar_configuracion_externa = configuracion_de_ejemplo
    programa.ConexionCorreo = CorreoDeEjemplo
    return programa.main(["--auto", "--mes", MES_EJEMPLO])


if __name__ == "__main__":
    sys.exit(main())
