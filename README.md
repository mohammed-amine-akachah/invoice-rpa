# Invoice RPA

Python bot that reads invoices, flags amounts above 1,000 MAD, builds an Excel report, sorts files, emails alerts and logs every operation.

## Requirements

Python 3 and a Gmail account with an app password.

```powershell
py -m venv .venv
.venv\Scripts\Activate.ps1
py -m pip install -r requirements.txt
```

## Input

One `.txt` file per invoice in `Factures/`:

```
Numero: F001
Fournisseur: ABC
Date: 01/10/26
Montant: 500 MAD
```

## Run

```powershell
$env:SMTP_USER = "bot@example.com"
$env:SMTP_PASSWORD = Read-Host "App password"
$env:MANAGER_EMAIL = "manager@example.com"
py main.py
```

## Output

- `rapport_factures.xlsx`
- `Factures/Traitees/` and `Factures/A_controler/`
- `log.txt`

## Tests

```powershell
py -m pytest
```
## License

MIT, see [LICENSE](LICENSE).
