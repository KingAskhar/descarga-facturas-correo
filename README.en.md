[Español](README.md) | **English**

# Invoice downloader from email

A Windows program that reads an Excel file to see which purchase invoices are missing, looks for them in your mailbox and saves their files (PDF, XML and ZIP) sorted by supplier. It is meant for accounting staff; no programming knowledge is needed. The program itself is in Spanish.

**Current version:** v2.2 · [Download](descargas/descargar-facturas-v2.2.zip) · [Step-by-step manual](MANUAL.en.md) · [Change log (Spanish)](CHANGELOG.md)

## What problem it solves

Every month, an Excel file with the electronic invoices received is downloaded from DIAN, the Colombian tax authority. To review or record each one, you have to find its email, download the attachment, unzip it and save it in a folder. Doing this by hand, invoice by invoice, is slow, and it is easy to miss one or to mix up two suppliers that use the same number.

## How it helps

- Looks for all the pending invoices of the month in one go.
- Saves each invoice in its own folder: `supplier \ invoice number`, with the ZIP already extracted.
- Compares the full number and uses the tax ID (NIT) to tell apart invoices with the same number. If it cannot decide, it does not guess: it sets them aside for you to review.
- Produces an Excel report with what was downloaded, what was not found and what had errors.
- Only reads the mailbox: it does not delete messages or mark them as read.
- Does not repeat what it already downloaded and retries what was left incomplete.

## User stories

| As… | I want… | so that… |
|---|---|---|
| an accounting assistant | to download all the pending invoices of a month together | I do not search for them one by one |
| an accounting assistant | to know which invoices never arrived by email | I can ask the supplier for them |
| an accounting assistant | invoices I already recorded to be skipped | I work only on what is pending |
| an accounting assistant | to be warned when two suppliers share a number | no invoice is saved in the wrong folder |

## What you need

| Requirement | Version | What for |
|---|---|---|
| Windows | Tested on Windows 11 | Running the program |
| Mailbox with IMAP access | Tested with Gmail (business account) and Hostinger | Searching the messages |
| App password | Only for Gmail | Letting the program into the mailbox |
| Excel file of received invoices | `.xlsx` | Knowing which invoices to look for |
| Python | Tested with 3.14 | Only to use or change the code |

## Installation

1. Download [descargar-facturas-v2.2.zip](descargas/descargar-facturas-v2.2.zip) and extract everything into a folder.
2. Open `descargar_facturas_v2.exe` once so that it creates the file `config_facturas.ini`.
3. Write your email address, your password and the folder of your Excel files in that file.

The details are in the [manual](MANUAL.en.md).

## Quick use

1. Open `descargar_facturas_v2.exe`.
2. Type the month, for example `2026-11`, and choose which emails to check.
3. Read the summary and open the folder `Facturas descargadas`.

Without questions, for example from the Windows Task Scheduler:

```
descargar_facturas_v2.exe --auto
descargar_facturas_v2.exe --auto --mes 2026-11
descargar_facturas_v2.exe --auto --dias 15
```

To use another mailbox, add `--config` and the path of another settings file.

## Result with the sample data

```
  [OK] Proveedor Ejemplo 1 SAS / FE1001  ->  3 archivo(s)
  [OK] Proveedor Ejemplo 2 SAS / FV2001  ->  1 archivo(s)
  [OK] Proveedor Ejemplo 3 SAS / SETT500  ->  3 archivo(s)
  [?] AMBIGUO: el asunto coincide con FE770 (Proveedor Ejemplo 5 SAS), FE770 (Proveedor Ejemplo 6 SAS). Guardado en _REVISAR_AMBIGUAS.
  [!] Proveedor Ejemplo 8 SAS / FE1009: 1 archivo(s), pero con problemas: no pude descomprimir FE1009.zip (File is not a zip file)
```

## Limits worth knowing

- It finds an invoice only if its number appears in the email **subject**.
- It checks a single mail folder. In Gmail, `[Gmail]/Todos` covers everything except Spam and Trash. That name belongs to an account in Spanish.
- The Excel file must be in a folder named `AÑO 2026` and be called like `11. NOVIEMBRE.xlsx`, or be set in `ruta_excel`.

## How it is built

- **Language:** Python 3.14
- **Libraries:** openpyxl 3.1.5, to read and create Excel files. For development: pytest 9.2.0 (tests) and PyInstaller 6.22.3 (building the `.exe`).
- **Environment:** Windows console

| Folder or file | What it contains |
|---|---|
| `descargar_facturas_v2.py` | Main program |
| `configuracion.py` | Reads and creates `config_facturas.ini` |
| `config_facturas.ejemplo.ini` | Settings template, without a password |
| `probar_ejemplo.py` | Full test with invented emails, no internet |
| `datos-ejemplo/` | Invented Excel file and emails |
| `descargas/` | Ready-to-use program |
| `pruebas/` | Automated tests |

To work with the code:

```
py -m pip install -r requirements-dev.txt
py probar_ejemplo.py
py -m pytest
py -m PyInstaller --onefile --console --name descargar_facturas_v2 descargar_facturas_v2.py
```

## Sample data

All the data in this repository is invented and is only for testing.
