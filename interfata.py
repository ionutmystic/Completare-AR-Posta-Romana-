"""
Interfata grafica pentru completarea AR-urilor Postei Romane.

Permite completarea datelor direct intr-un tabel (fara Excel), cu
posibilitatea de a importa / exporta oricand un fisier .xlsx.

Ruleaza cu:  python interfata.py
(sau prin COMPLETEAZA_AR.exe, dupa ce se construieste cu BUILD_EXE.bat)
"""

import os
import sys
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from openpyxl import Workbook, load_workbook

import cai
import completeaza_AR as motor

COLOANE = motor.COLOANE
LATIMI_COLOANE = {
    "Nume Prenume": 160, "Strada": 150, "Numar": 55, "Bloc": 55, "Etaj": 50,
    "Scara": 50, "Ap": 45, "Cod Postal": 80, "Localitate": 110,
    "Comuna": 100, "Judet/Sector": 100,
}

FOAIE_EXPEDITOR = motor.FOAIE_EXPEDITOR
FOAIE_DESTINATARI = motor.FOAIE_DESTINATARI


class Aplicatie(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Completare AR - Posta Romana")
        self.geometry("1150x650")
        self.minsize(850, 500)

        self._editor_celula = None  # entry temporar folosit la editare
        self._construieste_ui()
        self._incarca_implicit()

    # ---------------------------------------------------------- UI ----

    def _construieste_ui(self):
        frame_exp = ttk.LabelFrame(self, text="Expeditor (datele tale, o singura data)")
        frame_exp.pack(fill="x", padx=10, pady=(10, 5))

        self.exp_vars = {}
        for i, col in enumerate(COLOANE):
            r, c = divmod(i, 4)
            ttk.Label(frame_exp, text=col + ":").grid(
                row=r, column=c * 2, sticky="e", padx=(8, 3), pady=4
            )
            var = tk.StringVar()
            ent = ttk.Entry(frame_exp, textvariable=var, width=20)
            ent.grid(row=r, column=c * 2 + 1, sticky="w", padx=(0, 8), pady=4)
            self.exp_vars[col] = var

        frame_dest = ttk.LabelFrame(self, text="Destinatari")
        frame_dest.pack(fill="both", expand=True, padx=10, pady=5)

        bara = ttk.Frame(frame_dest)
        bara.pack(fill="x", padx=5, pady=5)
        ttk.Button(bara, text="+ Adauga rand", command=self.adauga_rand).pack(side="left", padx=3)
        ttk.Button(bara, text="- Sterge randul selectat", command=self.sterge_rand).pack(side="left", padx=3)
        ttk.Separator(bara, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(bara, text="Importa din Excel...", command=self.importa_excel).pack(side="left", padx=3)
        ttk.Button(bara, text="Exporta in Excel...", command=self.exporta_excel).pack(side="left", padx=3)

        tree_frame = ttk.Frame(frame_dest)
        tree_frame.pack(fill="both", expand=True, padx=5, pady=(0, 5))

        self.tree = ttk.Treeview(tree_frame, columns=COLOANE, show="headings", height=12)
        for col in COLOANE:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=LATIMI_COLOANE.get(col, 100), anchor="w")

        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        self.tree.bind("<Double-1>", self._editeaza_celula)

        ttk.Label(
            frame_dest,
            text="Sfat: dublu-click pe o celula ca sa o editezi. Enter salveaza, Esc anuleaza.",
            foreground="#555",
        ).pack(anchor="w", padx=8, pady=(0, 5))

        jos = ttk.Frame(self)
        jos.pack(fill="x", padx=10, pady=(0, 5))
        ttk.Button(jos, text="Salveaza (date_AR.xlsx)", command=self.salveaza).pack(side="left", padx=3)
        ttk.Button(
            jos, text="GENEREAZA  (AR-uri + Borderou + Plicuri)", command=self.genereaza
        ).pack(side="right", padx=3)

        frame_jurnal = ttk.LabelFrame(self, text="Jurnal")
        frame_jurnal.pack(fill="both", padx=10, pady=(0, 10))
        self.jurnal_text = tk.Text(frame_jurnal, height=7, state="disabled", wrap="word")
        self.jurnal_text.pack(fill="both", expand=True, padx=5, pady=5)

    # ------------------------------------------------------ tabel ----

    def adauga_rand(self):
        self.tree.insert("", "end", values=["" for _ in COLOANE])

    def sterge_rand(self):
        selectie = self.tree.selection()
        if not selectie:
            messagebox.showinfo("Sterge rand", "Selecteaza intai un rand din tabel.")
            return
        for item in selectie:
            self.tree.delete(item)

    def _editeaza_celula(self, event):
        if self._editor_celula is not None:
            self._editor_celula.destroy()
            self._editor_celula = None

        regiune = self.tree.identify("region", event.x, event.y)
        if regiune != "cell":
            return
        rand = self.tree.identify_row(event.y)
        coloana = self.tree.identify_column(event.x)
        if not rand or not coloana:
            return
        idx_col = int(coloana.replace("#", "")) - 1
        if idx_col < 0 or idx_col >= len(COLOANE):
            return
        nume_col = COLOANE[idx_col]

        bbox = self.tree.bbox(rand, coloana)
        if not bbox:
            return
        x, y, w, h = bbox
        valoare_curenta = self.tree.set(rand, nume_col)

        edit = ttk.Entry(self.tree)
        edit.insert(0, valoare_curenta)
        edit.select_range(0, "end")
        edit.place(x=x, y=y, width=w, height=h)
        edit.focus_set()
        self._editor_celula = edit

        def salveaza_editarea(_event=None):
            if self._editor_celula is None:
                return
            self.tree.set(rand, nume_col, edit.get())
            edit.destroy()
            self._editor_celula = None

        def anuleaza_editarea(_event=None):
            edit.destroy()
            self._editor_celula = None

        edit.bind("<Return>", salveaza_editarea)
        edit.bind("<FocusOut>", salveaza_editarea)
        edit.bind("<Escape>", anuleaza_editarea)

    def _linii_tabel(self):
        randuri = []
        for item in self.tree.get_children():
            valori = self.tree.item(item, "values")
            randuri.append({COLOANE[i]: valori[i] for i in range(len(COLOANE))})
        return randuri

    def _populeaza_tabel(self, randuri):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for r in randuri:
            self.tree.insert("", "end", values=[str(r.get(c, "") or "") for c in COLOANE])

    def _seteaza_expeditor(self, dict_valori):
        for col in COLOANE:
            self.exp_vars[col].set(str(dict_valori.get(col, "") or ""))

    def _date_expeditor(self):
        return {col: self.exp_vars[col].get() for col in COLOANE}

    # ------------------------------------------------------ excel ----

    def importa_excel(self):
        cale = filedialog.askopenfilename(
            title="Alege fisierul Excel de importat",
            filetypes=[("Fisiere Excel", "*.xlsx")],
        )
        if not cale:
            return
        try:
            wb = load_workbook(cale, data_only=True)
            if FOAIE_EXPEDITOR in wb.sheetnames:
                randuri = motor.citeste_toate_datele(wb[FOAIE_EXPEDITOR])
                if randuri:
                    self._seteaza_expeditor(randuri[0])
            if FOAIE_DESTINATARI in wb.sheetnames:
                randuri = motor.citeste_toate_datele(wb[FOAIE_DESTINATARI])
                self._populeaza_tabel(randuri)
            self._log(f"Importat din: {cale}")
        except Exception as e:
            messagebox.showerror("Eroare la import", str(e))

    def exporta_excel(self):
        cale = filedialog.asksaveasfilename(
            title="Salveaza ca...",
            defaultextension=".xlsx",
            initialfile="date_AR.xlsx",
            filetypes=[("Fisiere Excel", "*.xlsx")],
        )
        if not cale:
            return
        try:
            self._scrie_excel(cale)
            self._log(f"Exportat in: {cale}")
        except Exception as e:
            messagebox.showerror("Eroare la export", str(e))

    def _scrie_excel(self, cale):
        wb = Workbook()
        ws1 = wb.active
        ws1.title = FOAIE_EXPEDITOR
        ws1.append(COLOANE)
        ws1.append([self.exp_vars[c].get() for c in COLOANE])

        ws2 = wb.create_sheet(FOAIE_DESTINATARI)
        ws2.append(COLOANE)
        for r in self._linii_tabel():
            ws2.append([r.get(c, "") for c in COLOANE])

        wb.save(cale)

    def salveaza(self):
        cale = cai.cale_program("date_AR.xlsx")
        try:
            self._scrie_excel(cale)
            self._log(f"Salvat: {cale}")
        except Exception as e:
            messagebox.showerror("Eroare la salvare", str(e))

    def _incarca_implicit(self):
        cale = cai.cale_program("date_AR.xlsx")
        if not os.path.exists(cale):
            return
        try:
            wb = load_workbook(cale, data_only=True)
            if FOAIE_EXPEDITOR in wb.sheetnames:
                randuri = motor.citeste_toate_datele(wb[FOAIE_EXPEDITOR])
                if randuri:
                    self._seteaza_expeditor(randuri[0])
            if FOAIE_DESTINATARI in wb.sheetnames:
                randuri = motor.citeste_toate_datele(wb[FOAIE_DESTINATARI])
                self._populeaza_tabel(randuri)
            self._log("Date incarcate automat din date_AR.xlsx.")
        except Exception:
            pass  # daca fisierul e stricat/gol, pornim pur si simplu cu tabelul gol

    # --------------------------------------------------- generare ----

    def _log(self, mesaj):
        self.jurnal_text.configure(state="normal")
        self.jurnal_text.insert("end", str(mesaj) + "\n")
        self.jurnal_text.see("end")
        self.jurnal_text.configure(state="disabled")
        self.update_idletasks()

    def genereaza(self):
        expeditor = self._date_expeditor()
        destinatari = self._linii_tabel()

        if not str(expeditor.get("Nume Prenume", "")).strip():
            messagebox.showwarning("Lipsesc date", "Completeaza numele expeditorului.")
            return
        if not destinatari:
            messagebox.showwarning("Lipsesc date", "Adauga cel putin un destinatar in tabel.")
            return

        # salveaza automat inainte de generare, ca datele sa nu se piarda
        try:
            self._scrie_excel(cai.cale_program("date_AR.xlsx"))
        except Exception as e:
            messagebox.showerror("Eroare la salvare", str(e))
            return

        self.jurnal_text.configure(state="normal")
        self.jurnal_text.delete("1.0", "end")
        self.jurnal_text.configure(state="disabled")

        try:
            motor.genereaza_tot(expeditor, destinatari, jurnal=self._log)
            self._log("\nTOATE FISIERELE AU FOST GENERATE CU SUCCES.")
            messagebox.showinfo("Gata", "AR-urile, borderoul si plicurile au fost generate cu succes.")
            self._deschide_folder(cai.folder_program())
        except Exception as e:
            self._log("\nEROARE: " + str(e))
            self._log(traceback.format_exc())
            messagebox.showerror("Eroare la generare", str(e))

    @staticmethod
    def _deschide_folder(cale):
        try:
            if sys.platform.startswith("win"):
                os.startfile(cale)
        except Exception:
            pass


if __name__ == "__main__":
    app = Aplicatie()
    app.mainloop()
