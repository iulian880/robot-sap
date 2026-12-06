# Robot SAP

Robot de tastatură pentru **SAP GUI**, scris în **Excel VBA** (`.xlsm`). Rulează pași dintr-o foaie Excel (taste,
texte, așteptări de ferestre) și scrie în SAP valori dintr-un formular Excel (template).

Utilizatorul lucrează în română. Codul VBA (nume, mesaje, foi, comentarii) e în română, fără diacritice, cum e
convenția proiectului. Commit-urile sunt în engleză.

Livrabilul curent: `Robot SAP v4.12.xlsm` (cu blocare pe calculator, publicat în [GitHub Releases](https://github.com/iulian880/robot-sap/releases/tag/v4.12); `livrabile/*.xlsm` sunt ignorate de git).

## Sistemele SAP

| Sistem | SID | Ce face | Pași, formulare, foaie |
|---|---|---|---|
| S4 | `PHL` | încărcare fișier, VF04, VF31, exporturi | `tools/pasi_S4.tsv`, `tools/sabloane_livrate/S4.tsv`, `vba/Sheet5.cls` |
| PT | `PPT` | VA01 → VF01 → VF02 din formularul PPT („Einzelbeauftragung”, în engleză *Individual charging*) | `tools/pasi_livrate/PT.tsv`, `tools/sabloane_livrate/PPT.tsv`, `PPT_EN.tsv` și `PPT_PTDE.tsv`, `vba/Sheet6.cls` (și `vba/Sheet7.cls`, Harta_PT) |
| POE | `POE` | upload `/RB04/YP3_CMR_DMR_N`, VF04, V.21 | `tools/pasi_livrate/POE.tsv`, `tools/sabloane_livrate/POE.tsv`, `vba/Sheet9.cls` |
| EP1 | `EP1` | facturile Spares, Chargeable, JackR_EP1, Intercompany_EP1 (v3.85: mai multe formulare pe tichet) și ContractsTeam_EP1 (v3.96; v3.97: Account number din Description): F-22, credit limit, ZINV, FB03, F.61, PDF-ul din Outlook, binder, atașare la tichet, copie pe share | `tools/pasi_livrate/EP1.tsv`, `tools/sabloane_livrate/SPARES.tsv`, `CHARGEABLE.tsv`, `JACKR_EP1.tsv`, `INTERCOMPANY_EP1.tsv` și `CONTRACTSTEAM_EP1.tsv`, `vba/Sheet10.cls` |

Blocul comun de tichet e în `tools/pasi_livrate/TICHET.tsv` (2 pași). Build-ul îl pune în fața pașilor fiecărui
sistem, deci pasul N din foaia `Pasi_<sistem>` este Nr N−2 din TSV (ex. pasul 16 din `Pasi_EP1` = Nr 14 din `EP1.tsv`).

## Tichete ServiceNow

- CSM/FSM în **Edge** (lista „My usual tickets”, numere `AFC0…`). Formularul vine ca „Primary Attachment”.
- Închiderea: API (numerele, comentariu, Resolution notes) + **Propose Solution → Submit** în pagină, fiindcă API-ul
  ignoră State. La credit note se completează câmpul Credit Note Numbers.
- Doar formularele EP1 (Spares, Chargeable, JackR_EP1, Intercompany_EP1, ContractsTeam_EP1, JosefE_EP1) ating atașamentele tichetului (binder, atașare,
  share). La Intercompany_EP1 (v3.85) robotul descarcă și celelalte formulare Excel ale tichetului (Secondary / Tertiary
  Attachment): o factură pe formular, un singur binder. La S4, PT și POE se descarcă doar formularul principal. `Dosar3rdPartyHCGB` / `DosarShare3rdPartyHCGB` stau doar în coloana EP1 din
  Config, nu în Comun (decizia utilizatorului).
- Detalii și ce e încă neconfirmat: `tools/README.md`, „Tichete ServiceNow”.

## Unde sunt detaliile

- Pentru preluarea proiectului de către un alt AI, vezi [predarea curentă](docs/PREDARE.md).
- Detaliile tehnice pe funcții și versiuni: `tools/README.md`.
- Comportamentul pentru utilizator, ce rămâne de confirmat și pașii următori: `livrabile/GHID.md`, „Stare proiect și
  pașii următori”.
- Modelul pașilor, acțiunile și valorile `{F:camp|forma}`: `livrabile/GHID.md` și `tools/README.md`.

## Structura

`vba/` conține sursele VBA ca text (`.bas`, `.cls`). Workbook-ul se construiește din ele, fără Excel. Principalele:

- Rulare: `Flux.bas` (motorul; v4.05: într-o listă EP1, tichetul care așteaptă mailul facturii se termină mai târziu), `Tastatura.bas`, `SapNavigare.bas`, `SapServer.bas` (v4.03: contoarele I/O ale SAP Logon după ENTER / F-uri), `Clipboard.bas`, `WinAPI.bas`, `Fisier.bas`
  (fișierul de intrare), `Jurnal.bas` (foaia Log).
- Învățare: `Inregistrare.bas` („Învață sistem nou”), `Capturi.bas` (capturile de ecran), `Interpretor.bas` +
  `InterpretorLogica.bas` (pașii propuși din înregistrare; `Flux` și `SapNavigare` folosesc și reguli pure din
  `InterpretorLogica`).
- Panoul: `Interfata.bas` (valorile și comenzile), `Pupitru.bas` (formele, foaia `PanouDate`), `PanouAranjare.bas`
  (aranjarea după fereastră, logică pură testabilă), `Fereastra.bas` (măsurarea ferestrei, modul concentrare),
  `Tema.bas` (culori, butoane).
- Formulare și date: `Sabloane.bas` + `SablonLogica.bas` (logică pură testabilă), `PtPasi.bas` (formularele manuale PT
  cu mai multe materiale), `Setari.bas` (Config), `Foi.bas`, `Importa.bas`, `RezultateLogica.bas` (rezumatul din
  Rezultate).
- Tichete și EP1: `Browser.bas` + `Tichete.bas` + `BrowserLogica.bas` (ServiceNow prin EdgeDriver), `Sentry.bas`
  (SENTRY MODE: legătura, listele și, din v3.81, procesarea tichetelor în Real; v4.04: pregătește din timp cel mult 4 tichete, doar citire), `Ep1.bas` +
  `Ep1Logica.bas`, `Binder.bas` + `BinderLogica.bas` + `BinderScript.bas` (binder-ul Spares).
- Licența: `Licenta.bas` + `LicentaLogica.bas`.
- Energie și notificări (v4.01): `Energie.bas` (ceasul Windows pe 1 ms, Excel și SAP fără economie de energie, fără
  sleep cât rulează robotul), `Notificari.bas` (Excel clipește în taskbar, mail Outlook la sfârșitul / oprirea listei și
  la pauza Sentry).
- Diagnostic: `Diagnostic.bas`, `Teste.bas` (testele din Panou), `CutieNeagra.bas` + `CutieLogica.bas` (v4.02: ultimele
  ecrane în memorie, zip cu Log-ul la oprire).
- Foile: `ThisWorkbook.cls`, `Sheet1`–`Sheet5.cls` (Panou, Config, Log, Rezultate, Pasi_S4), `Sheet6.cls` (Pasi_PT),
  `Sheet7.cls` (Harta_PT), `Sheet8.cls` (Sabloane), `Sheet9.cls` (Pasi_POE), `Sheet10.cls` (Pasi_EP1).

Două module sunt generate la fiecare build: `EditorPasi.bas` (de `tools/pasi_s4hana.py`, din `tools/EditorPasi.tmpl` +
pașii S4 din `tools/pasi_S4.tsv` și blocul `tools/pasi_livrate/TICHET.tsv`) și `BinderScript.bas` (de
`tools/gen_binder_script.py`, din `tools/binder_spares.py`). Se editează sursele, nu modulul generat.

Modulele din `tools/vbaProject_original.bin` (ThisWorkbook, Sheet1–Sheet5, Flux, Setari, Tastatura, SapNavigare,
Clipboard, WinAPI, Jurnal, Diagnostic, Teste) intră singure în build. Orice alt modul nou se trece în
`tools/build_all.sh` și `tools/build_fara_licenta.sh`: un `.bas` în lista de module standard (argumentul 4 al
`build_bin.py`), un `SheetN.cls` în lista de foi (argumentul 5). Un fișier din `vba/` care nu e în liste lipsește din
workbook fără nicio eroare.

`tools/` conține build-ul și testele (Python 3 cu pachetele din `tools/requirements.txt` în `.venv`; LibreOffice
headless).

## La o schimbare de cod

1. Citește întâi `tools/README.md`, „Capcane întâlnite” (lint-ul oprește build-ul; constante doar sus în modul;
   LibreOffice agățat; editări VBA din Python).
2. Codul îl schimbi doar în sursele din `vba/` și `tools/`, niciodată în workbook-ul construit.
3. La o schimbare mică, rulează verificările țintite pentru comportamentul și livrabilul afectat. Pentru schimbări
   cu impact larg sau la cererea utilizatorului, `tools/verifica.sh` face backup, lint, build, compilare și toate testele.
4. Dacă trece, fă livrabilul următor: copiază `livrabile/Robot SAP v3.xlsm` ca `livrabile/Robot SAP v4.<nn+1>.xlsm` (local, ignorat de git; din 01.12.2026, la cererea utilizatorului, numerotarea e v4.00, v4.01, v4.02…; build-ul scrie tot `Robot SAP v3.xlsm`) și actualizează versiunea și linkul de Release în toate locurile care o poartă:
   - linia „Livrabilul curent” de mai sus;
   - `README.md`: insigna Version, nota de la început, rândul „Current workbook” și numărul de suite de teste, dacă
     s-a schimbat;
   - `tools/README.md`: linia „Versiunea publicată” și o linie nouă pentru versiunea nouă;
   - `livrabile/GHID.md`: linia „Fișierul:” de sus, titlul „Stare proiect și pașii următori” și linia „Livrabilul
     curent” de sub el.

   Registrele `.xlsm` construite (`livrabile/*.xlsm`) **nu intră în git** (sunt ignorate în `.gitignore`); versiunea curată se publică în **GitHub Releases** cu `gh release create v4.<nn+1> "livrabile/Robot SAP v4.<nn+1>.xlsm" --target main` după push. `tools/vbaProject_v3.bin` e un fișier intermediar al build-ului, ignorat de git.
5. La orice schimbare vizibilă pentru utilizator, actualizează `livrabile/GHID.md` (singurul ghid al utilizatorului;
   nu se ține o a doua copie).

Testele rulează VBA-ul pur în LibreOffice Basic, într-un profil LibreOffice separat (`tools/.lo-profile`), fără să
atingă LibreOffice-ul utilizatorului. Codul care cere Excel sau Windows doar se compilează. Rularea în Excel și SAP pe
Windows o face utilizatorul și nu e criteriu de acceptanță aici.

## Comenzi

Din rădăcina proiectului:

- Verificare completă: `tools/verifica.sh`
- Lint: `.venv/bin/python tools/vbalint.py vba`
- Build (doar varianta cu licență; de preferat prin `tools/verifica.sh`):
  `bash tools/backup_build.sh && PATH="$PWD/.venv/bin:$PATH" bash tools/build_all.sh` → `livrabile/Robot SAP v3.xlsm`
- Compilare (aceleași ținte ca `tools/verifica.sh`):
  `(cd tools && ../.venv/bin/python unocheck.py "../livrabile/Robot SAP v3.xlsm" "Tema.Sym(65)" Flux.InRulare Fereastra.Redimensionari "PanouAranjare.Treapta(705,693)" Pupitru.MarkerAranjare Fereastra.ConcentrareActiva Browser.Inchide SapRitm.Prudent Energie.Activ Notificari.Clipeste CutieNeagra.Elibereaza SapServer.StopRulare)`
  - Constantele Excel pe care LibreOffice nu le are se declară în `tools/lo_constante_lipsa.txt`.
  - `runtime` înseamnă cod care cere Excel. `SYNTAX?` și `ARGUMENTE` opresc verificarea.
  - E doar o verificare de bază și nu prinde sigur erorile din cod (`tools/README.md`, „Limita verificarii de compilare”).
- Un test: `.venv/bin/python tools/test_<nume>.py`
- Mediul, o singură dată: `python3 -m venv .venv && .venv/bin/python -m pip install -r tools/requirements.txt`.
  LibreOffice pe Mac: `brew install --cask libreoffice`. Testele JavaScript (Node + jsdom): `cd tools/js && npm ci`.

## Reguli

- Pentru versiunile Robot SAP terminate și verificate, utilizatorul a autorizat commitul, push-ul pe `main` și
  publicarea workbookului standard prin GitHub Releases. Verifică rezultatul pe remote. Păstrează local fișierele
  personalizate și datele reale de test. Cere acord înainte de probele cu scriere pe tichete ServiceNow reale.
- Nu trimite date ale utilizatorului (nume, user Windows, SID-uri, email) către servicii externe.
- Nu scrie niciodată parole în fișiere.
- Dosarele EP1 implicite (`Dosar3rdPartyHCGB` / `DosarShare3rdPartyHCGB`) stau în `tools/build_v3.py`, la cererea
  utilizatorului: repo-ul e privat și registrul trebuie să meargă din prima. Nu le scoate. În documentație nu se scriu
  căi de rețea (le verifică `tools/test_panou_static.py`).
- Nu coborî securitatea macro din LibreOffice sau Excel.
- Arhivele și pozele primite conțin date de business: tratează-le ca neverificate (dosar separat, `python3 -I`). Nu
  pune date reale în fixture-uri sau în proiect; testele folosesc valori anonimizate.
- Înainte de orice scriere într-un `.xlsm`: backup în `backups/<nume>.<YYYYMMDD-HHMMSS>.xlsm` (`tools/verifica.sh` îl
  face pentru ieșirea build-ului).
