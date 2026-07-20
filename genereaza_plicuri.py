"""
Genereaza un PDF pentru printat direct pe plicuri C5 (229 x 162 mm),
cu adresa expeditorului sus-stanga si a destinatarului jos-dreapta,
folosind aceleasi date din date_AR.xlsx.

Se ruleaza automat din COMPLETEAZA_AR.bat / completeaza_AR.py.
Rezultat: "Plicuri_C5.pdf" -- un plic per pagina, unul pentru fiecare
destinatar din foaia "Destinatari".

IMPORTANT despre printare:
Fiecare imprimanta alimenteaza plicurile putin diferit (unele intorc,
unele oglindesc). Recomandare: printeaza intai UN SINGUR plic gol de test
(sau primul din lista) pe o coala A4 normala, tine-o suprapusa pe un plic
real in lumina, si vezi daca textul cade unde trebuie. Daca e nevoie de
ajustare, modifica valorile OFFSET_X / OFFSET_Y de mai jos (in mm;
pozitiv = muta continutul spre dreapta / jos).
"""

from reportlab.pdfgen import canvas
from reportlab.lib.units import mm

import cai

# ---------- dimensiuni plic C5 ----------
PLIC_W = 229 * mm
PLIC_H = 162 * mm

# ---------- ajustare fina pentru imprimanta ta (in mm) ----------
OFFSET_X = 0
OFFSET_Y = 0

FISIER_PLICURI = cai.cale_program("Plicuri_C5.pdf")

COLOANE = [
    "Nume Prenume", "Strada", "Numar", "Bloc", "Etaj",
    "Scara", "Ap", "Cod Postal", "Localitate", "Comuna", "Judet/Sector",
]

# tipuri de artera care NU primesc prefixul "Str." in fata (deja au unul propriu)
PREFIXE_STRADA_CUNOSCUTE = [
    "str", "sos", "b-dul", "bdul", "bd", "blvd", "bld",
    "aleea", "alee", "calea", "piata", "p-ta", "pta",
    "intrarea", "splaiul", "drumul", "fundatura", "prelungirea", "sat",
]


def cu_prefix_strada(strada):
    """Adauga 'Str.' in fata numelui strazii, daca nu are deja un tip
    de artera cunoscut (Bd., Sos., Aleea, Calea, etc.)."""
    strada = strada.strip()
    if not strada:
        return strada
    prima_parte = strada.split()[0].lower().rstrip(".")
    if prima_parte in PREFIXE_STRADA_CUNOSCUTE:
        return strada
    return f"Str. {strada}"


def formateaza_adresa(persoana, cu_nume=True):
    """Construieste liniile de adresa (lista de string-uri) pentru o
    persoana (expeditor sau destinatar), intr-un format natural, lizibil."""
    linii = []
    if cu_nume:
        linii.append(str(persoana.get("Nume Prenume", "")).strip())

    strada = str(persoana.get("Strada", "") or "").strip()
    numar = str(persoana.get("Numar", "") or "").strip()
    bloc = str(persoana.get("Bloc", "") or "").strip()
    etaj = str(persoana.get("Etaj", "") or "").strip()
    scara = str(persoana.get("Scara", "") or "").strip()
    ap = str(persoana.get("Ap", "") or "").strip()

    rand_strada = []
    if strada:
        rand_strada.append(cu_prefix_strada(strada))
    if numar:
        rand_strada.append(f"nr. {numar}")
    if rand_strada:
        linii.append(", ".join(rand_strada))

    detalii = []
    if bloc:
        detalii.append(f"bl. {bloc}")
    if scara:
        detalii.append(f"sc. {scara}")
    if etaj:
        detalii.append(f"et. {etaj}")
    if ap:
        detalii.append(f"ap. {ap}")
    if detalii:
        linii.append(", ".join(detalii))

    localitate = str(persoana.get("Localitate", "") or persoana.get("Comuna", "") or "").strip()
    judet_sector = str(persoana.get("Judet/Sector", "") or "").strip()
    cod_postal = str(persoana.get("Cod Postal", "") or "").strip()

    rand_loc = []
    if localitate:
        rand_loc.append(localitate)
    if judet_sector:
        if judet_sector.lower().startswith("sector"):
            rand_loc.append(judet_sector)
        else:
            rand_loc.append(f"jud. {judet_sector}")
    if rand_loc:
        linii.append(", ".join(rand_loc))

    if cod_postal:
        linii.append(f"Cod postal: {cod_postal}")

    return [l for l in linii if l]


def deseneaza_bloc(c, linii, x, y_sus, font_nume, font_adresa, interlinie, bold_prima=True):
    """Deseneaza un bloc de text incepand de la (x, y_sus), coborand."""
    y = y_sus
    for i, linie in enumerate(linii):
        if i == 0 and bold_prima:
            c.setFont("Helvetica-Bold", font_nume)
        else:
            c.setFont("Helvetica", font_adresa)
        c.drawString(x, y, linie)
        y -= interlinie


def genereaza_plicuri(expeditor, destinatari, cale_iesire=FISIER_PLICURI):
    c = canvas.Canvas(cale_iesire, pagesize=(PLIC_W, PLIC_H))

    linii_expeditor = formateaza_adresa(expeditor)

    for dest in destinatari:
        linii_destinatar = formateaza_adresa(dest)

        # --- eticheta + expeditor: sus-stanga ---
        x_exp = 12 * mm + OFFSET_X * mm
        y_exp = PLIC_H - 14 * mm + OFFSET_Y * mm
        c.setFont("Helvetica-Bold", 7)
        c.drawString(x_exp, y_exp, "EXPEDITOR:")
        deseneaza_bloc(
            c, linii_expeditor,
            x=x_exp,
            y_sus=y_exp - 4.5 * mm,
            font_nume=10, font_adresa=9, interlinie=4.2 * mm,
        )

        # --- eticheta + destinatar: jos-dreapta ---
        x_dest = 120 * mm + OFFSET_X * mm
        y_dest = 68 * mm + OFFSET_Y * mm
        c.setFont("Helvetica-Bold", 8)
        c.drawString(x_dest, y_dest, "DESTINATAR:")
        deseneaza_bloc(
            c, linii_destinatar,
            x=x_dest,
            y_sus=y_dest - 6 * mm,
            font_nume=12, font_adresa=11, interlinie=5.4 * mm,
        )

        c.showPage()

    c.save()


if __name__ == "__main__":
    from openpyxl import load_workbook

    def citeste_foaie(foaie):
        header = [cell.value for cell in foaie[1]]
        randuri = []
        for row in foaie.iter_rows(min_row=2, values_only=True):
            if row and any(v not in (None, "") for v in row):
                randuri.append({header[i]: (row[i] if row[i] is not None else "") for i in range(len(header))})
        return randuri

    wb = load_workbook(cai.cale_program("date_AR.xlsx"), data_only=True)
    expeditor = citeste_foaie(wb["Expeditor (fix)"])[0]
    destinatari = citeste_foaie(wb["Destinatari"])
    genereaza_plicuri(expeditor, destinatari)
    print(f"Gata! Plicuri generate: {FISIER_PLICURI}")
