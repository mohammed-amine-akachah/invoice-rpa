import os
import re
import shutil
import smtplib
from email.message import EmailMessage
from pathlib import Path

import pandas as pd

INVOICES_DIR = Path("Factures")
REPORT_PATH = Path("rapport_factures.xlsx")
THRESHOLD = 1000
FIELDS = {
    "N°": "Numero",
    "Fournisseur": "Fournisseur",
    "Date": "Date",
    "Montant": "Montant",
}
STATUS_DIRS = {"Normal": "Traitees", "À contrôler": "A_controler"}


def detect_invoices(folder):
    return sorted(folder.glob("*.txt"))


def extract_invoice(path):
    text = path.read_text(encoding="utf-8-sig")
    data = {}
    for column, label in FIELDS.items():
        match = re.search(rf"^{label}:[ \t]*(.+)$", text, re.MULTILINE)
        data[column] = match.group(1).strip() if match else None
    data["Montant"] = float(data["Montant"].replace("MAD", "").strip())
    data["Fichier"] = path
    return data


def load_invoices(folder):
    return pd.DataFrame([extract_invoice(p) for p in detect_invoices(folder)])


def decide_status(amount):
    return "Normal" if amount <= THRESHOLD else "À contrôler"


def generate_report(invoices, path):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        table = invoices.drop(columns="Fichier")
        table.to_excel(writer, index=False, sheet_name="Factures")
        sheet = writer.sheets["Factures"]
        for cell in sheet["D"][1:]:
            cell.number_format = '#,##0.00 "MAD"'
        for letter in "ABCDE":
            sheet.column_dimensions[letter].width = 18


def classify_invoices(invoices, folder):
    for name in STATUS_DIRS.values():
        (folder / name).mkdir(exist_ok=True)
    for source, status in zip(invoices["Fichier"], invoices["Statut"]):
        shutil.copy2(source, folder / STATUS_DIRS[status] / source.name)


def build_message(invoice, sender, recipient):
    message = EmailMessage()
    message["Subject"] = f"Facture à contrôler : {invoice['N°']}"
    message["From"] = sender
    message["To"] = recipient
    message.set_content(
        f"Numéro : {invoice['N°']}\n"
        f"Fournisseur : {invoice['Fournisseur']}\n"
        f"Montant : {invoice['Montant']:.2f} MAD\n"
    )
    return message


def send_notifications(invoices):
    flagged = invoices[invoices["Statut"] == "À contrôler"]
    if flagged.empty:
        return
    user = os.environ["SMTP_USER"]
    password = os.environ["SMTP_PASSWORD"]
    recipient = os.environ["MANAGER_EMAIL"]
    with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as server:
        server.login(user, password)
        for _, invoice in flagged.iterrows():
            server.send_message(build_message(invoice, user, recipient))
            print(f"E-mail envoyé : {invoice['N°']}")


if __name__ == "__main__":
    invoices = load_invoices(INVOICES_DIR)
    invoices["Statut"] = invoices["Montant"].apply(decide_status)
    generate_report(invoices, REPORT_PATH)
    classify_invoices(invoices, INVOICES_DIR)
    send_notifications(invoices)
    print(invoices.drop(columns="Fichier"))