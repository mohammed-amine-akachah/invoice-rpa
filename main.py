import re
from pathlib import Path

import pandas as pd

INVOICES_DIR = Path("Factures")
THRESHOLD = 1000
FIELDS = {
    "N°": "Numero",
    "Fournisseur": "Fournisseur",
    "Date": "Date",
    "Montant": "Montant",
}


def detect_invoices(folder):
    return sorted(folder.glob("*.txt"))


def extract_invoice(path):
    text = path.read_text(encoding="utf-8-sig")
    data = {}
    for column, label in FIELDS.items():
        match = re.search(rf"^{label}:[ \t]*(.+)$", text, re.MULTILINE)
        data[column] = match.group(1).strip() if match else None
    data["Montant"] = float(data["Montant"].replace("MAD", "").strip())
    return data


def load_invoices(folder):
    return pd.DataFrame([extract_invoice(p) for p in detect_invoices(folder)])


def decide_status(amount):
    return "Normal" if amount <= THRESHOLD else "À contrôler"


if __name__ == "__main__":
    invoices = load_invoices(INVOICES_DIR)
    invoices["Statut"] = invoices["Montant"].apply(decide_status)
    print(invoices)