# Lista de cambios

La versión más reciente va arriba.

## v2.2 - 2026-12-28

Primera versión publicada en GitHub (el 2026-12-31).

### Nuevo
- Viene preparado para Gmail.
- Prueba completa con correos inventados, sin internet ni contraseña (`probar_ejemplo.py`).

### Mejorado
- La contraseña de aplicación de Gmail se puede pegar con espacios, tal como la muestra Google.
- Si Gmail rechaza la contraseña, el mensaje explica qué hacer.
- La contraseña ya no está escrita dentro del programa: va en `config_facturas.ini` o se pide al arrancar.

## v2.1 - 2026-12-15

### Nuevo
- Archivo `config_facturas.ini`: las rutas, columnas y fechas se cambian con el Bloc de notas, sin volver a crear el `.exe`.

## v2.0

### Nuevo
- Se puede elegir el mes; antes siempre usaba el actual.
- Reporte en Excel y registro de cada ejecución.
- Carpeta `_REVISAR_AMBIGUAS` para los correos que coinciden con varias facturas.

### Mejorado
- Lee los asuntos por grupos, más rápido cuando hay muchos correos.
- Abre el correo en modo de solo lectura.
- Si se cae la conexión, vuelve a conectarse y sigue.

### Corregido
- Un número corto ya no coincide con otro más largo que lo contiene.
- Dos proveedores con el mismo número de factura ya no se confunden.
- Un adjunto dañado ya no detiene todo el proceso.
