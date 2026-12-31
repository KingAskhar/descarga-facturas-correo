[Español](MANUAL.md) | **English**

# Manual for the invoice downloader

This manual takes you from the download to using the program. You do not need to know how to program. The program shows its messages in Spanish; they are quoted here exactly as you will see them.

## 1. Before you start

- [ ] A Windows computer.
- [ ] A mailbox that receives the invoices, for example Gmail.
- [ ] The Excel file of received invoices downloaded from DIAN. You do not need it for the first test: a sample is included.

## 2. Download

1. Open the folder `descargas` and click `descargar-facturas-v2.2.zip`.
2. Press the download button (an arrow pointing down).
3. On your computer, right-click the file and choose **Extract All**. **You should see:** a folder with `descargar_facturas_v2.exe` and `datos-ejemplo`.

Keep it in a fixed place, for example `Documents`. The program saves its settings there.

## 3. Install or prepare

### 3.1 Create the settings file

1. Double-click `descargar_facturas_v2.exe`. If a blue notice says that Windows protected your PC, press **More info** and then **Run anyway**. It appears because the program has no commercial signature.
2. **You should see:** a black window asking which month you want to check.
3. Close that window. **You should see:** a new file called `config_facturas.ini`.

### 3.2 Get the app password (Gmail only)

Gmail does not accept your normal password in programs like this one. It asks for a special 16-letter one.

1. Go to your Google account and turn on **2-Step Verification**, in the security section.
2. Open https://myaccount.google.com/apppasswords.
3. Type a name, for example `Invoice download`, and press **Create**. **You should see:** a 16-letter password.
4. Copy it before closing that window.

### 3.3 Enter your details

1. Open `config_facturas.ini` with Notepad.
2. In `email_usuario =` write your email address.
3. In `email_password =` paste the password. Spaces do not matter for Gmail. If you leave it empty, the program asks for it every time and it is not shown while you type.
4. If you do not use Gmail, change `imap_host =` to your mail server. For example, Hostinger's is `imap.hostinger.com`.
5. Save the file and close it.

> The file keeps your password in plain text. Do not share it or upload it to the internet.

## 4. Test with the sample data

The sample Excel file has an invented invoice with the number `FV2001`. You will send yourself an email that plays the part of an invoice.

1. Send yourself an email with the subject `Factura FV2001` and any PDF attached.
2. Wait until it reaches your inbox.
3. Open `descargar_facturas_v2.exe`.
4. When it asks for the month, type `2026-11` and press Enter.
5. When it asks which emails to check, type `2` and press Enter.
6. When it asks how many days, type `1` and press Enter. **You should see:** `[OK] Proveedor Ejemplo 2 SAS / FV2001  ->  1 archivo(s)`.
7. Open the folder `Facturas descargadas`. **You should see:** your PDF in `Proveedor Ejemplo 2 SAS \ FV2001`.

The other sample invoices will be listed as not found. That is normal, because they do not exist.

**If you have Python**, you can test every case without a mailbox or password. Download the whole project, open the console in its folder and type `py -m pip install -r requirements.txt` and then `py probar_ejemplo.py`. **You should see:** 3 downloaded, 1 with an error, 2 ambiguous and 2 not found.

## 5. Use it with your data

### 5.1 Prepare the Excel file

1. Create a folder for your Excel files, for example `C:\Facturas\Excel DIAN`.
2. Inside it, create one folder per year with this name: `AÑO 2026`.
3. Save each month's Excel file there with its number and its name in Spanish: `11. NOVIEMBRE.xlsx`.
4. In `config_facturas.ini`, write the folder from step 1 in `carpeta_exceles =`.

The program uses these columns. If yours are different, change the letter in `config_facturas.ini`.

| Column | What it contains | Line in the settings |
|---|---|---|
| A and B | Mark for invoices already recorded. If either has something written, the invoice is skipped | `columnas_ya_resuelta` |
| E | Invoice number (folio) | `columna_consecutivo` |
| F | Prefix | `columna_prefijo` |
| L | Supplier tax ID (NIT) | `columna_nit` |
| M | Supplier name | `columna_proveedor` |

The DIAN Excel file does not include columns A and B: they are added by hand at the beginning. If you do not use them, leave `columnas_ya_resuelta =` empty and correct the other letters.

### 5.2 Download the invoices

1. Open `descargar_facturas_v2.exe`.
2. Type the month, for example `2026-11`, and press Enter.
3. Choose which emails to check. Option 1 is recommended: the chosen month and 10 days of the next one.
4. Wait for the summary. **You should see:** how many were downloaded and the list of the missing ones.
5. Open `Facturas descargadas`. Each invoice is in its supplier's folder.

### 5.3 Understand the report

Each run leaves an Excel file in `Facturas descargadas \ _REPORTES`.

| Status | What it means | What to do |
|---|---|---|
| DESCARGADA | Downloaded now | Nothing |
| YA ESTABA | Downloaded before | Nothing |
| NO ENCONTRADA | No email has that number in its subject | Look for it by hand or ask the supplier |
| AMBIGUA | The email matches, but it is not certain which supplier it belongs to | Check the folder `_REVISAR_AMBIGUAS` |
| CON ERROR | The attachment is damaged or the email has no files | Open the email and download it by hand |

## 6. Common problems

| What you see | Why it happens | What to do |
|---|---|---|
| `El correo rechazó el usuario o la contraseña` | The password is mistyped, was changed, or you used the normal one in Gmail | Check the address and password. In Gmail use the app password (step 3.2) |
| The option to create app passwords does not appear | 2-Step Verification is off, or your company administrator does not allow it | Turn it on or ask the administrator for help |
| `No encuentro el Excel de …` | The folder or file name does not match, or the network drive is not connected | Check `carpeta_exceles` and the names in step 5.1 |
| `No pude abrir el Excel (¿está bloqueado?)` | Another person or program has it locked | Close it and try again |
| `No existe la carpeta de correo` | The name in `carpeta_correo` is not the one in your account | Write `INBOX`, which is the inbox |
| Many are listed as NO ENCONTRADA | The emails are in another folder or the subject does not include the number | In Gmail in Spanish, try `carpeta_correo = [Gmail]/Todos`. Check Spam too |
| `Ese mes todavía no ha llegado` | You typed a future month | Type the current month or an earlier one |

## 7. Words worth knowing

- **IMAP:** the way a program reads a mailbox.
- **App password:** a special Google password for a single program. It can be cancelled without changing your account password.
- **Prefix:** the letters before an invoice number, like `FE` in `FE1001`.
- **XML:** the electronic invoice file that accounting programs read.
- **ZIP:** a file that holds several compressed files.
