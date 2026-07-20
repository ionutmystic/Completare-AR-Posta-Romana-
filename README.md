# Completare automată AR – Poșta Română

Utilitar Windows care completează automat formularele **Confirmare de
Primire (A.R.)**, generează **borderoul de depunere** pentru trimiteri
recomandate prezentate în serie, și pregătește **plicuri C5** de printat
— toate pornind de la o listă de destinatari.

Nu necesită Python sau altă instalare — doar Windows.

## Descărcare

Cea mai recentă versiune: vezi secțiunea **[Releases](../../releases)**
din dreapta paginii → descarci `COMPLETEAZA_AR.zip` → dezarhivezi →
`COMPLETEAZA_AR.exe`.

Descarcă și fișierul [`date_AR.xlsx`](date_AR.xlsx) din acest repository
dacă vrei să pregătești datele în Excel și să le imporți (opțional —
poți completa totul și direct din program).

> **Notă Windows SmartScreen**: la prima rulare, Windows poate afișa
> „Windows a protejat PC-ul", pentru că fișierul nu are o semnătură
> digitală plătită. Apeși **„More info" → „Run anyway"**. Nu e semn că
> fișierul ar fi periculos — e comportamentul standard pentru orice
> program mic, independent, nesemnat.

## Ce face

Pentru fiecare destinatar din listă, generează automat:

1. **AR-uri individuale** (PDF) — formularul oficial completat, unul per destinatar.
2. **AR de printat** — toate formularele așezate câte 2 pe o pagină A4, cu linii de tăiere, ca să economisești hârtie.
3. **Borderou de depunere** — completat automat, gata de dus la ghișeul poștei.
4. **Plicuri C5** — un PDF cu adresa expeditorului și a destinatarului poziționate corect pentru printare directă pe plic (229×162mm).

## Cum se folosește

1. Deschizi `COMPLETEAZA_AR.exe`.
2. Completezi o dată datele expeditorului (sus).
3. Adaugi destinatarii în tabel — fie manual (`+ Adaugă rând`, apoi
   dublu-click pe fiecare celulă ca s-o completezi), fie prin
   **„Importă din Excel..."**, folosind un fișier cu aceeași structură
   ca [`date_AR.xlsx`](date_AR.xlsx).
4. Apeși **„GENEREAZĂ"**. Toate fișierele rezultate apar în folderul
   unde se află `.exe`-ul.

Datele introduse se salvează automat (`date_AR.xlsx`, lângă `.exe`),
așa că le regăsești data viitoare când redeschizi programul.

## Structura fișierului Excel (pentru import)

Fișierul trebuie să aibă exact două foi (sheet-uri):

- **`Expeditor (fix)`** — un singur rând, cu datele tale.
- **`Destinatari`** — câte un rând pentru fiecare persoană/instituție căreia îi trimiți.

Ambele foi folosesc aceleași coloane, pe primul rând (antet):

| Nume Prenume | Strada | Numar | Bloc | Etaj | Scara | Ap | Cod Postal | Localitate | Comuna | Judet/Sector |
|---|---|---|---|---|---|---|---|---|---|---|

Toate coloanele sunt opționale în afară de `Nume Prenume`, `Strada`/`Localitate` — completezi doar ce ai (de exemplu, o instituție dintr-un oraș nu are de regulă `Bloc`/`Etaj`/`Scara`/`Ap`).

## Verificare integritate fișier (opțional)

Hash-ul SHA256 al versiunii curente (`COMPLETEAZA_AR.exe`):

```
SHA256 hash of COMPLETEAZA_AR.exe:
98ef56bde6d8d48e7b365849ce5607b8b19b84062b6657e7ea3f1b1fcaf35555
```

## Limitări cunoscute

- Testat doar pe Windows.
- Poziționarea textului pe plicul C5 e calibrată pentru o imprimantă standard; în funcție de model, poate fi nevoie de un test de printare și un mic ajustaj/scalare.

## Contact

Probleme sau sugestii: deschide un [Issue](../../issues) în acest repository.
