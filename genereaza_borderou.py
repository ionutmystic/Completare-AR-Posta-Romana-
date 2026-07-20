"""
Genereaza automat "Borderoul pentru trimiteri de recomandate prezentate in serie"
(fisierul cerut la ghiseul postei cand depui mai multe AR-uri deodata),
pornind de la acelasi fisier date_AR.xlsx folosit si pentru completarea AR-urilor.

FOLOSIRE:
Se ruleaza automat din COMPLETEAZA_AR.bat / completeaza_AR.py -- nu trebuie
rulat separat. Fisierul rezultat: "Borderou_de_depunere.xlsx"

Foloseste ca sablon fisierul "Borderou_model.xlsx" (formatul oficial Posta
Romana), pastrand exact formatarea, si il completeaza cu destinatarii din
foaia "Destinatari" si cu expeditorul din foaia "Expeditor (fix)".

Daca sunt mai mult de 15 destinatari (cate incap pe o pagina de borderou),
se genereaza automat mai multe foi ("Borderou 1", "Borderou 2", ...).
"""

import copy

from openpyxl import load_workbook

import cai

BORDEROU_MODEL = cai.cale_resursa("Borderou_model.xlsx")
BORDEROU_IESIRE = cai.cale_program("Borderou_de_depunere.xlsx")
CAPACITATE_PE_PAGINA = 15  # cate randuri de destinatari incap pe o pagina de borderou
PRIMUL_RAND_DATE = 5       # randul din sablon unde incepe primul destinatar


def construieste_destinatie(dest):
    localitate = str(dest.get("Localitate") or dest.get("Comuna") or "").strip()
    comuna = str(dest.get("Comuna") or "").strip()
    strada = str(dest.get("Strada") or "").strip()
    numar = str(dest.get("Numar") or "").strip()
    bloc = str(dest.get("Bloc") or "").strip()
    etaj = str(dest.get("Etaj") or "").strip()
    scara = str(dest.get("Scara") or "").strip()
    ap = str(dest.get("Ap") or "").strip()
    judet_sector = str(dest.get("Judet/Sector") or "").strip()

    parts = []
    if localitate:
        parts.append(localitate.upper())

    strada_bits = []
    if strada:
        strada_bits.append(strada.upper())
    if numar:
        strada_bits.append(f"NR. {numar}")
    if bloc:
        strada_bits.append(f"BL. {bloc}")
    if etaj:
        strada_bits.append(f"ET. {etaj}")
    if scara:
        strada_bits.append(f"SC. {scara}")
    if ap:
        strada_bits.append(f"AP. {ap}")
    if strada_bits:
        parts.append(", ".join(strada_bits))

    if comuna and comuna.lower() != localitate.lower():
        parts.append(f"COM. {comuna.upper()}")

    if judet_sector:
        if judet_sector.lower().startswith("sector"):
            parts.append(judet_sector.upper())
        else:
            parts.append(f"JUD. {judet_sector.upper()}")

    return ", ".join(parts)


def construieste_beneficiar(expeditor):
    nume = str(expeditor.get("Nume Prenume") or "").strip()
    destinatie = construieste_destinatie(expeditor)
    return f"Beneficiar {nume.upper()}\nAdresa: {destinatie.title()}"


def citeste_foaie(foaie):
    header = [c.value for c in foaie[1]]
    randuri = []
    for row in foaie.iter_rows(min_row=2, values_only=True):
        if row and any(v not in (None, "") for v in row):
            randuri.append({header[i]: (row[i] if row[i] is not None else "") for i in range(len(header))})
    return randuri


def genereaza_borderou(expeditor, destinatari):
    wb = load_workbook(BORDEROU_MODEL)
    sablon = wb["Table 1"]
    sablon.title = "Borderou 1"

    grupuri = [
        destinatari[i:i + CAPACITATE_PE_PAGINA]
        for i in range(0, len(destinatari), CAPACITATE_PE_PAGINA)
    ] or [[]]

    beneficiar_text = construieste_beneficiar(expeditor)

    for idx, grup in enumerate(grupuri):
        if idx == 0:
            ws = sablon
        else:
            ws = wb.copy_worksheet(sablon)
            ws.title = f"Borderou {idx + 1}"

        ws["A1"] = beneficiar_text

        for r in range(PRIMUL_RAND_DATE, PRIMUL_RAND_DATE + CAPACITATE_PE_PAGINA):
            pos = r - PRIMUL_RAND_DATE
            if pos < len(grup):
                dest = grup[pos]
                ws.cell(row=r, column=1).value = pos + 1  # A: Nr. crt.
                ws.cell(row=r, column=2).value = str(dest.get("Nume Prenume", "")).upper()  # B
                ws.cell(row=r, column=3).value = construieste_destinatie(dest)  # C (merge C:D)
                ws.cell(row=r, column=5).value = "AR"  # E: Servicii suplimentare
            else:
                ws.cell(row=r, column=1).value = None
                ws.cell(row=r, column=2).value = None
                ws.cell(row=r, column=3).value = None
                ws.cell(row=r, column=5).value = None

    wb.save(BORDEROU_IESIRE)


if __name__ == "__main__":
    wb = load_workbook(cai.cale_program("date_AR.xlsx"), data_only=True)
    expeditor = citeste_foaie(wb["Expeditor (fix)"])[0]
    destinatari = citeste_foaie(wb["Destinatari"])
    genereaza_borderou(expeditor, destinatari)
    print(f"Gata! Borderou generat: {BORDEROU_IESIRE}")
