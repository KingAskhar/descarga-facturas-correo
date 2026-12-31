**Español** | [English](MANUAL.en.md)

# Manual de Descarga de facturas desde el correo

Este manual te lleva desde la descarga hasta usar el programa. No necesitas saber programar.

## 1. Antes de empezar

- [ ] Un computador con Windows.
- [ ] Un correo donde lleguen las facturas, por ejemplo Gmail.
- [ ] El Excel de facturas recibidas que se descarga de la DIAN. Para la primera prueba no hace falta: viene uno de ejemplo.

## 2. Descargar

1. Abre la carpeta `descargas` y haz clic en `descargar-facturas-v2.2.zip`.
2. Pulsa el botón de descarga (una flecha hacia abajo).
3. En tu computador, haz clic derecho sobre el archivo y elige **Extraer todo**. **Debes ver:** una carpeta con `descargar_facturas_v2.exe` y `datos-ejemplo`.

Déjala en un lugar fijo, por ejemplo `Documentos`. El programa guarda ahí su configuración.

## 3. Instalar o preparar

### 3.1 Crear el archivo de configuración

1. Haz doble clic en `descargar_facturas_v2.exe`. Si aparece un aviso azul que dice que Windows protegió tu PC, pulsa **Más información** y luego **Ejecutar de todas formas**. Sale porque el programa no tiene una firma comercial.
2. **Debes ver:** una ventana negra que pregunta de qué mes quieres consultar las facturas.
3. Cierra esa ventana. **Debes ver:** un archivo nuevo llamado `config_facturas.ini`.

### 3.2 Obtener la contraseña de aplicación (solo Gmail)

Gmail no acepta tu contraseña normal en programas como este. Pide una especial de 16 letras.

1. Entra a tu cuenta de Google y activa la **verificación en 2 pasos**, en la sección de seguridad.
2. Abre https://myaccount.google.com/apppasswords.
3. Escribe un nombre, por ejemplo `Descarga facturas`, y pulsa **Crear**. **Debes ver:** una contraseña de 16 letras.
4. Cópiala antes de cerrar esa ventana.

### 3.3 Escribir tus datos

1. Abre `config_facturas.ini` con el Bloc de notas.
2. En `email_usuario =` escribe tu correo.
3. En `email_password =` pega la contraseña. Los espacios no importan en Gmail. Si la dejas vacía, el programa la pide cada vez y no se ve mientras la escribes.
4. Si no usas Gmail, cambia `imap_host =` por el servidor de tu correo. Por ejemplo, el de Hostinger es `imap.hostinger.com`.
5. Guarda el archivo y ciérralo.

> El archivo queda con tu contraseña escrita. No lo compartas ni lo subas a internet.

## 4. Probar con los datos de ejemplo

El Excel de ejemplo trae una factura inventada con el número `FV2001`. Vas a enviarte un correo que haga de factura.

1. Envíate un correo a ti mismo con el asunto `Factura FV2001` y cualquier PDF adjunto.
2. Espera a que llegue a tu bandeja de entrada.
3. Abre `descargar_facturas_v2.exe`.
4. Cuando pregunte el mes, escribe `2026-11` y pulsa Enter.
5. Cuando pregunte qué correos revisar, escribe `2` y pulsa Enter.
6. Cuando pregunte cuántos días, escribe `1` y pulsa Enter. **Debes ver:** `[OK] Proveedor Ejemplo 2 SAS / FV2001  ->  1 archivo(s)`.
7. Abre la carpeta `Facturas descargadas`. **Debes ver:** tu PDF en `Proveedor Ejemplo 2 SAS \ FV2001`.

Las demás facturas del ejemplo saldrán como no encontradas. Es normal, porque no existen.

**Si tienes Python**, puedes probar todos los casos sin correo ni contraseña. Descarga el proyecto completo, abre la consola en su carpeta y escribe `py -m pip install -r requirements.txt` y después `py probar_ejemplo.py`. **Debes ver:** 3 descargadas, 1 con error, 2 ambiguas y 2 no encontradas.

## 5. Usarlo con tus datos

### 5.1 Preparar el Excel

1. Crea una carpeta para tus Excel, por ejemplo `C:\Facturas\Excel DIAN`.
2. Dentro, crea una carpeta por año con este nombre: `AÑO 2026`.
3. Guarda ahí el Excel de cada mes con su número y su nombre: `11. NOVIEMBRE.xlsx`.
4. En `config_facturas.ini`, escribe la carpeta del paso 1 en `carpeta_exceles =`.

El programa usa estas columnas. Si las tuyas son otras, cambia la letra en `config_facturas.ini`.

| Columna | Qué contiene | Línea en la configuración |
|---|---|---|
| A y B | Marca de factura ya registrada. Si alguna tiene algo escrito, la factura se omite | `columnas_ya_resuelta` |
| E | Número de la factura (folio) | `columna_consecutivo` |
| F | Prefijo | `columna_prefijo` |
| L | NIT del proveedor | `columna_nit` |
| M | Nombre del proveedor | `columna_proveedor` |

El Excel de la DIAN no trae las columnas A y B: se agregan a mano al comienzo. Si no las usas, deja `columnas_ya_resuelta =` vacía y corrige las demás letras.

### 5.2 Descargar las facturas

1. Abre `descargar_facturas_v2.exe`.
2. Escribe el mes, por ejemplo `2026-11`, y pulsa Enter.
3. Elige qué correos revisar. La opción 1 es la recomendada: el mes elegido y 10 días del siguiente.
4. Espera el resumen. **Debes ver:** cuántas se descargaron y la lista de las que faltan.
5. Abre `Facturas descargadas`. Cada factura está en la carpeta de su proveedor.

### 5.3 Entender el reporte

En `Facturas descargadas \ _REPORTES` queda un Excel por cada ejecución.

| Estado | Qué significa | Qué hacer |
|---|---|---|
| DESCARGADA | Se bajó ahora | Nada |
| YA ESTABA | Se había bajado antes | Nada |
| NO ENCONTRADA | Ningún correo tiene ese número en el asunto | Buscarla a mano o pedirla al proveedor |
| AMBIGUA | El correo coincide, pero no es seguro de qué proveedor es | Revisar la carpeta `_REVISAR_AMBIGUAS` |
| CON ERROR | El adjunto está dañado o el correo no trae archivos | Abrir el correo y bajarla a mano |

## 6. Problemas frecuentes

| Lo que ves | Por qué pasa | Qué hacer |
|---|---|---|
| `El correo rechazó el usuario o la contraseña` | La contraseña está mal escrita, la cambiaron o en Gmail pusiste la normal | Revisa el correo y la contraseña. En Gmail usa la de aplicación (paso 3.2) |
| No aparece la opción de crear contraseñas de aplicación | Falta la verificación en 2 pasos, o el administrador de tu empresa no la permite | Actívala o pídele ayuda al administrador |
| `No encuentro el Excel de …` | La carpeta o el nombre del archivo no coinciden, o la unidad de red no está conectada | Revisa `carpeta_exceles` y los nombres del paso 5.1 |
| `No pude abrir el Excel (¿está bloqueado?)` | Otra persona o programa lo tiene bloqueado | Ciérralo e intenta de nuevo |
| `No existe la carpeta de correo` | El nombre en `carpeta_correo` no es el de tu cuenta | Escribe `INBOX`, que es la bandeja de entrada |
| Muchas salen como NO ENCONTRADA | Los correos están en otra carpeta o el asunto no trae el número | En Gmail en español, prueba `carpeta_correo = [Gmail]/Todos`. Revisa también el Spam |
| `Ese mes todavía no ha llegado` | Escribiste un mes futuro | Escribe el mes actual o uno anterior |

## 7. Palabras que conviene conocer

- **IMAP:** la forma en que un programa lee un buzón de correo.
- **Contraseña de aplicación:** clave especial de Google para un solo programa. Se puede anular sin cambiar la de tu cuenta.
- **Prefijo:** las letras que van antes del número de una factura, como `FE` en `FE1001`.
- **XML:** el archivo de la factura electrónica que leen los programas contables.
- **ZIP:** un archivo que guarda varios archivos comprimidos.
