**Español** | [English](README.en.md)

# Descarga de facturas desde el correo

Programa para Windows que lee en un Excel qué facturas de compra faltan, las busca en el correo y guarda sus archivos (PDF, XML y ZIP) ordenados por proveedor. Está pensado para personas del área contable; no hace falta saber programar.

**Versión actual:** v2.2 · [Descargar](descargas/descargar-facturas-v2.2.zip) · [Manual paso a paso](MANUAL.md) · [Lista de cambios](CHANGELOG.md)

## Qué problema soluciona

Cada mes se descarga de la DIAN un Excel con las facturas electrónicas recibidas. Para revisar o registrar cada una hay que buscar su correo, bajar el adjunto, descomprimirlo y guardarlo en una carpeta. Hacerlo a mano, factura por factura, es lento y es fácil saltarse alguna o confundir dos proveedores que usan el mismo número.

## En qué aporta

- Busca de una sola vez todas las facturas pendientes del mes.
- Guarda cada factura en su carpeta: `proveedor \ número de factura`, con el ZIP ya descomprimido.
- Compara el número completo y usa el NIT para distinguir facturas con el mismo número. Si no puede decidir, no adivina: las deja aparte para que las revises.
- Entrega un reporte en Excel con lo descargado, lo que no se encontró y lo que tuvo errores.
- Solo lee el correo: no borra mensajes ni los marca como leídos.
- No repite lo que ya descargó y vuelve a intentar lo que quedó incompleto.

## Historias de usuario

| Como… | quiero… | para… |
|---|---|---|
| auxiliar contable | descargar juntas las facturas pendientes de un mes | no buscarlas una por una en el correo |
| auxiliar contable | saber qué facturas no llegaron al correo | pedírselas al proveedor |
| auxiliar contable | que se omitan las facturas que ya registré | trabajar solo con lo pendiente |
| auxiliar contable | que me avise cuando dos proveedores tienen el mismo número | no guardar una factura en la carpeta equivocada |

## Qué necesitas para usarlo

| Requisito | Versión | Para qué |
|---|---|---|
| Windows | Probado en Windows 11 | Ejecutar el programa |
| Correo con acceso IMAP | Probado con Gmail (cuenta de empresa) y Hostinger | Buscar los mensajes |
| Contraseña de aplicación | Solo si usas Gmail | Permitir que el programa entre al correo |
| Excel de facturas recibidas | `.xlsx` | Saber qué facturas buscar |
| Python | Probado con 3.14 | Solo si quieres usar o modificar el código |

## Instalación

1. Descarga [descargar-facturas-v2.2.zip](descargas/descargar-facturas-v2.2.zip) y extrae todo su contenido en una carpeta.
2. Abre `descargar_facturas_v2.exe` una vez para que cree el archivo `config_facturas.ini`.
3. Escribe en ese archivo tu correo, tu contraseña y la carpeta de tus Excel.

El detalle está en el [manual](MANUAL.md).

## Uso rápido

1. Abre `descargar_facturas_v2.exe`.
2. Escribe el mes, por ejemplo `2026-11`, y elige qué correos revisar.
3. Mira el resumen y abre la carpeta `Facturas descargadas`.

Sin preguntas, por ejemplo desde el Programador de tareas de Windows:

```
descargar_facturas_v2.exe --auto
descargar_facturas_v2.exe --auto --mes 2026-11
descargar_facturas_v2.exe --auto --dias 15
```

Para usar otra cuenta de correo, agrega `--config` y la ruta de otro archivo de configuración.

## Resultado con los datos de ejemplo

```
  [OK] Proveedor Ejemplo 1 SAS / FE1001  ->  3 archivo(s)
  [OK] Proveedor Ejemplo 2 SAS / FV2001  ->  1 archivo(s)
  [OK] Proveedor Ejemplo 3 SAS / SETT500  ->  3 archivo(s)
  [?] AMBIGUO: el asunto coincide con FE770 (Proveedor Ejemplo 5 SAS), FE770 (Proveedor Ejemplo 6 SAS). Guardado en _REVISAR_AMBIGUAS.
  [!] Proveedor Ejemplo 8 SAS / FE1009: 1 archivo(s), pero con problemas: no pude descomprimir FE1009.zip (File is not a zip file)
```

## Límites que conviene conocer

- Encuentra la factura solo si su número aparece en el **asunto** del correo.
- Revisa una sola carpeta del correo. En Gmail, `[Gmail]/Todos` abarca todo menos Spam y Papelera. Ese nombre corresponde a una cuenta en español.
- El Excel debe estar en una carpeta `AÑO 2026` y llamarse como `11. NOVIEMBRE.xlsx`, o indicarse en `ruta_excel`.

## Cómo está hecho

- **Lenguaje:** Python 3.14
- **Librerías:** openpyxl 3.1.5, para leer y crear archivos de Excel. Para desarrollo: pytest 9.2.0 (pruebas) y PyInstaller 6.22.3 (crear el `.exe`).
- **Entorno:** consola de Windows

| Carpeta o archivo | Qué contiene |
|---|---|
| `descargar_facturas_v2.py` | Programa principal |
| `configuracion.py` | Lectura y creación de `config_facturas.ini` |
| `config_facturas.ejemplo.ini` | Modelo de configuración, sin contraseña |
| `probar_ejemplo.py` | Prueba completa con correos inventados, sin internet |
| `datos-ejemplo/` | Excel y correos inventados |
| `descargas/` | Programa listo para usar |
| `pruebas/` | Pruebas automáticas |

Para trabajar con el código:

```
py -m pip install -r requirements-dev.txt
py probar_ejemplo.py
py -m pytest
py -m PyInstaller --onefile --console --name descargar_facturas_v2 descargar_facturas_v2.py
```

## Datos de ejemplo

Todos los datos de este repositorio son inventados y solo sirven para probar.
