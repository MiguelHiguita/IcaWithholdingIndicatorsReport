# IcaWithholdingIndicatorsReport

Validates that municipal industry and commerce tax (ICA) withholdings posted in SAP use the right rate and reconcile with the ledger, and emails the result workbook.

## What it does

- Exports the withholding report (`S_P00_07000134`) and the ledger line items of the withholding accounts (`FAGLL03H`) from SAP.
- Looks up each withholding indicator in a rate master, recomputes the per-thousand rate and reports the difference.
- Reconciles the withheld amounts by ledger account against the accounting balance.
- Writes a result workbook and emails it to the reviewer.

## How it works

- SAP GUI Scripting through `win32com` with saved variants and Excel export.
- pandas to clean the exports, merge them with the rate master and build the pivot reconciliation; openpyxl to format the output as tables.
- Outlook COM automation to send the result.
- Stages can be toggled by constants or command line flags; a lock file coordinates SAP and Outlook usage between bots.

## Tech stack

Python, pandas, openpyxl, pywin32 (SAP GUI Scripting, Outlook COM), psutil, tkinter/tkcalendar, python-dotenv

## Project structure

```
src/
  main.py                   Main flow: download, format, cross, send
mapping/                    Rate master workbook (not versioned)
input/ output/ logs/        Created at runtime (not versioned)
```

## Setup

Windows with SAP GUI (scripting enabled) and Outlook is required.

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
```

Edit `.env` with your own values. SAP credentials are read from `SAP_USER` and `SAP_PASSWORD`.

Create this local file (it is ignored by git):

- `mapping/<any name>.xlsx` with the columns `CODIGO`, `Tarifa x mil`, `MUNICIPIO` and `Cuenta Contable`. The latest file in the folder is used.

## Usage

```
python src/main.py
python src/main.py --no-enviar-correo --no-ingresar-fecha
```

The flags `--ingresar-fecha`, `--descargar-s-p00`, `--descargar-fagll`, `--generar-informe-final`, `--enviar-correo`, `--fecha-inicial` and `--fecha-final` override the constants at the top of `src/main.py`. Mail recipients in the code are placeholders; set your own before enabling mail sending.

## Note

This is a sanitized portfolio version of an internal automation I built at work. Company names, endpoints, credentials and data were replaced with placeholders, so it will not run against the original systems as-is.

## Author

Miguel Angel Gonzalez Higuita
