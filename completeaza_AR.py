"""
Completeaza automat formularul "Confirmare de Primire (A.R.)" al Postei Romane,
folosind datele dintr-un fisier Excel.

FOLOSIRE:
1. Pune in acelasi folder:
   - completeaza_AR.py       (acest script)
   - AR_model.pdf            (formularul original, needitat)
   - date_AR.xlsx            (fisierul excel cu datele - vezi modelul primit)
2. Instaleaza o singura data librariile necesare (deschide un Terminal/CMD in acest folder):
       pip install pypdf openpyxl reportlab
3. Ruleaza scriptul:
       python completeaza_AR.py
4. Rezultate:
   - folderul "PDF-uri completate"  -> cate un PDF per destinatar (un formular/pagina)
   - fisierul "AR_de_printat.pdf"   -> toate formularele asezate cate NR_PE_PAGINA
                                       pe o foaie A4, cu linii punctate de taiere,
                                       gata de printat (economie de hartie)

Fisierul excel trebuie sa aiba doua foi (sheet-uri):
  - "Expeditor (fix)"  -> un singur rand cu datele expeditorului (tu)
  - "Destinatari"      -> cate un rand pentru fiecare persoana careia ii trimiti

Coloanele (identice in ambele foi):
  Nume Prenume | Strada | Numar | Bloc | Etaj | Scara | Ap | Cod Postal | Localitate | Comuna | Judet/Sector
"""

import io
import os
import re
import sys

from openpyxl import load_workbook
from pypdf import PdfReader, PdfWriter, Transformation
from pypdf.generic import NameObject
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4

import genereaza_borderou
import genereaza_plicuri
import cai

# ---------- setari (schimba doar daca redenumesti fisierele) ----------
PDF_MODEL = cai.cale_resursa("AR_model.pdf")
EXCEL_FILE = cai.cale_program("date_AR.xlsx")
FOAIE_EXPEDITOR = "Expeditor (fix)"
FOAIE_DESTINATARI = "Destinatari"
FOLDER_IESIRE = cai.cale_program("PDF-uri completate")
FISIER_PRINT = cai.cale_program("AR_de_printat.pdf")

# cate formulare pe o pagina A4 la fisierul de printat: 2 (marime completa,
# recomandat) sau 3 (usor micsorate, ca sa incapa toate 3)
NR_PE_PAGINA = 2

COLOANE = [
    "Nume Prenume", "Strada", "Numar", "Bloc", "Etaj",
    "Scara", "Ap", "Cod Postal", "Localitate", "Comuna", "Judet/Sector",
]


def citeste_prima_linie_date(foaie):
    """Citeste headerul si primul rand cu date de pe o foaie excel, ca dict."""
    header = [c.value for c in foaie[1]]
    for row in foaie.iter_rows(min_row=2, values_only=True):
        if row and any(v not in (None, "") for v in row):
            return {header[i]: (row[i] if row[i] is not None else "") for i in range(len(header))}
    return None


def citeste_toate_datele(foaie):
    """Citeste headerul si toate randurile cu date de pe o foaie excel."""
    header = [c.value for c in foaie[1]]
    randuri = []
    for row in foaie.iter_rows(min_row=2, values_only=True):
        if row and any(v not in (None, "") for v in row):
            randuri.append({header[i]: (row[i] if row[i] is not None else "") for i in range(len(header))})
    return randuri


def nume_fisier_sigur(text):
    text = str(text).strip() or "destinatar"
    text = re.sub(r"[^\w\s-]", "", text, flags=re.UNICODE)
    text = re.sub(r"\s+", "_", text)
    return text[:60]


def completeaza_pdf(model_path, iesire_path, valori):
    reader = PdfReader(model_path)
    writer = PdfWriter()
    writer.append(reader)

    for pagina in writer.pages:
        writer.update_page_form_field_values(pagina, valori)

    # asigura ca valorile se afiseaza corect in orice cititor de PDF
    if "/AcroForm" in writer._root_object:
        writer._root_object["/AcroForm"][NameObject("/NeedAppearances")] = __import__(
            "pypdf.generic", fromlist=["BooleanObject"]
        ).BooleanObject(True)

    with open(iesire_path, "wb") as f:
        writer.write(f)


def genereaza_pagina_flatten(model_path, valori):
    """Completeaza formularul si 'arde' textul in pagina (fara campuri interactive),
    ca sa poata fi asezat oriunde pe o coala A4. Returneaza un obiect pagina pypdf."""
    reader = PdfReader(model_path)
    writer = PdfWriter()
    writer.append(reader)
    for pagina in writer.pages:
        writer.update_page_form_field_values(pagina, valori, flatten=True)

    buf = io.BytesIO()
    writer.write(buf)
    buf.seek(0)
    pagina_plata = PdfReader(buf).pages[0]
    # scoate iconitele de comentariu ramase din PDF-ul original (doar cosmetice)
    if "/Annots" in pagina_plata:
        del pagina_plata["/Annots"]
    return pagina_plata


def construieste_pdf_de_printat(pagini_completate, nr_pe_pagina, cale_iesire):
    """Aseaza mai multe formulare (pagini deja completate) pe coli A4,
    cate `nr_pe_pagina` pe fiecare, cu linii punctate de taiere."""
    A4_W, A4_H = A4
    form_w = float(pagini_completate[0].mediabox.width)
    form_h = float(pagini_completate[0].mediabox.height)

    margine_min = 8  # puncte (~2.8mm), minim intre formulare / margini pagina
    inaltime_ceruta = nr_pe_pagina * form_h + (nr_pe_pagina + 1) * margine_min

    if inaltime_ceruta <= A4_H:
        scale = 1.0
    else:
        scale = (A4_H - (nr_pe_pagina + 1) * margine_min) / (nr_pe_pagina * form_h)

    form_w_sc = form_w * scale
    form_h_sc = form_h * scale
    total_h = nr_pe_pagina * form_h_sc

    if scale == 1.0:
        margine = (A4_H - total_h) / (nr_pe_pagina + 1)
    else:
        margine = margine_min

    x_offset = (A4_W - form_w_sc) / 2

    y_pos = []
    y = A4_H - margine - form_h_sc
    for _ in range(nr_pe_pagina):
        y_pos.append(y)
        y -= (form_h_sc + margine)

    linii_y = set()
    for y in y_pos:
        linii_y.add(round(y + form_h_sc, 2))
        linii_y.add(round(y, 2))

    cut_buf = io.BytesIO()
    c = canvas.Canvas(cut_buf, pagesize=A4)
    c.setDash(4, 3)
    c.setLineWidth(0.5)
    c.setStrokeGray(0.5)
    for ly in sorted(linii_y):
        c.line(15, ly, A4_W - 15, ly)
    c.save()
    cut_buf.seek(0)
    pagina_taiere = PdfReader(cut_buf).pages[0]

    out_writer = PdfWriter()
    for i in range(0, len(pagini_completate), nr_pe_pagina):
        grup = pagini_completate[i:i + nr_pe_pagina]
        pagina_noua = out_writer.add_blank_page(width=A4_W, height=A4_H)
        pagina_noua.merge_page(pagina_taiere)
        for pagina_form, y in zip(grup, y_pos):
            t = Transformation().scale(scale, scale).translate(tx=x_offset, ty=y)
            pagina_noua.merge_transformed_page(pagina_form, t)

    with open(cale_iesire, "wb") as f:
        out_writer.write(f)


def genereaza_tot(expeditor, destinatari, jurnal=print):
    """Genereaza tot: PDF-uri individuale, PDF de printat, borderou si plicuri.
    `expeditor` e un dict, `destinatari` o lista de dict-uri (aceleasi chei ca
    in COLOANE). `jurnal` e o functie apelata cu fiecare linie de mesaj
    (implicit print, dar GUI-ul poate trimite alta, ca sa afiseze in fereastra)."""
    os.makedirs(FOLDER_IESIRE, exist_ok=True)

    generate = 0
    pagini_pentru_print = []
    for i, dest in enumerate(destinatari, start=1):
        valori = {}
        for col in COLOANE:
            valori[col] = str(dest.get(col, "") or "")
            valori[f"{col} 1"] = str(expeditor.get(col, "") or "")

        nume = nume_fisier_sigur(dest.get("Nume Prenume", f"destinatar_{i}"))
        iesire = os.path.join(FOLDER_IESIRE, f"AR_{i:02d}_{nume}.pdf")
        completeaza_pdf(PDF_MODEL, iesire, valori)
        jurnal(f"  -> generat: {iesire}")
        generate += 1

        pagini_pentru_print.append(genereaza_pagina_flatten(PDF_MODEL, valori))

    jurnal(f"\nGata! {generate} PDF-uri generate in folderul '{FOLDER_IESIRE}'.")

    construieste_pdf_de_printat(pagini_pentru_print, NR_PE_PAGINA, FISIER_PRINT)
    jurnal(f"Gata! Fisierul de printat (cate {NR_PE_PAGINA} pe pagina): '{FISIER_PRINT}'.")

    if os.path.exists(genereaza_borderou.BORDEROU_MODEL):
        genereaza_borderou.genereaza_borderou(expeditor, destinatari)
        jurnal(f"Gata! Borderou generat: '{genereaza_borderou.BORDEROU_IESIRE}'.")
    else:
        jurnal(
            f"\n(Nu am generat borderoul: lipseste '{genereaza_borderou.BORDEROU_MODEL}' din acest folder.)"
        )

    genereaza_plicuri.genereaza_plicuri(expeditor, destinatari)
    jurnal(f"Gata! Plicuri generate: '{genereaza_plicuri.FISIER_PLICURI}'.")


def main():
    for fisier in (PDF_MODEL, EXCEL_FILE):
        if not os.path.exists(fisier):
            sys.exit(f"EROARE: nu gasesc fisierul '{fisier}' in acest folder.")

    wb = load_workbook(EXCEL_FILE, data_only=True)
    if FOAIE_EXPEDITOR not in wb.sheetnames or FOAIE_DESTINATARI not in wb.sheetnames:
        sys.exit(
            f"EROARE: excelul trebuie sa aiba foile '{FOAIE_EXPEDITOR}' si '{FOAIE_DESTINATARI}'."
        )

    expeditor = citeste_prima_linie_date(wb[FOAIE_EXPEDITOR])
    if not expeditor:
        sys.exit(f"EROARE: nu am gasit date pe foaia '{FOAIE_EXPEDITOR}'.")

    destinatari = citeste_toate_datele(wb[FOAIE_DESTINATARI])
    if not destinatari:
        sys.exit(f"EROARE: nu am gasit niciun destinatar pe foaia '{FOAIE_DESTINATARI}'.")

    genereaza_tot(expeditor, destinatari)


if __name__ == "__main__":
    main()
