# Panoul „Pupitru” (responsive, întunecat) – design

> **Stare:** implementat în v3.42; secțiunile 6.1–6.3 sunt citate din cod (PanouAranjare.bas, Tema.bas, Pupitru.bas, tools/test_panou_*.py). Machete interactive (simulator pe ecranele țintă):
> https://claude.ai/artifact/N44c5J1HyR9R2SpoPLWPpN (privat; sursa paginii nu e în repo).
> Livrabil de pornire: v3.40 (registrul nu mai e în `livrabile/`; rămâne în istoricul git).

## 1. Intenția și de ce

Utilizatorul rulează robotul cu **SAP GUI pe o parte a ecranului și Panoul Excel pe cealaltă** (½ de ecran) sau într-un
sfert de ecran, pe laptopul 1920×1200 (scalare Windows **100%**) și pe un monitor 2560×1440. Panoul de azi are mărime fixă
(866×1272 px la zoom 100%, foaia `Panou` desenată pe coloanele B..H): pe ½ de ecran trebuie derulat până la PORNEȘTE
(701 px de sus), iar starea rulării (secțiunea 5, de la 835 px) iese din fereastră exact când contează; pe ¼ se văd doar
titlul și secțiunea 1. Evaluarea Impeccable a dat 24/40 (vizibilitatea stării 2, minimalism 1: 39 de butoane deodată).

Scopul: un Panou care **se rearanjează singur după mărimea ferestrei**, arată **dintr-o privire** ce face robotul și
ține **PORNEȘTE / OPREȘTE mereu la vedere, fără derulare**, cu aspect întunecat de „pupitru de comandă”.

## 2. Obiective, non-obiective, anti-obiective

**Obiective**
- Fără derulare pe Panou în cele cinci situații țintă (tabelul din §6.1), cu ribbon-ul extins; cu atât mai mult cu modul
  concentrare pornit.
- Starea rulării lizibilă de la un braț distanță: cuvântul de stare ≥ 13 pt pe S, 15 pt pe M, 19 pt pe L.
- Toate funcțiile de azi (cele 39 de butoane și cele două căsuțe) rămân accesibile în cel mult 2 clicuri.
- Rearanjarea la redimensionare durează sub 0,3 s pe laptop.

**Non-obiective (acum)**
- Celelalte foi (Config, Pasi_*, Log, Rezultate, Sabloane, Harta_PT…) nu se schimbă; rămân luminoase.
- Fără scurtături de tastatură pentru pornire (vezi §10).
- Fără schimbări în logica robotului (pașii, SAP, tichete); doar raportarea stării către Panou.
- Fără diacritice în textele din Excel (regula proiectului: cod fără diacritice).

**Anti-obiective (eșec chiar dacă „merge”)**
- Panoul **nu ia niciodată focusul** în timpul rulării (SAP trebuie să rămână în față; robotul tastează în el).
- Nimic nu se **rearanjează în timpul rulării**; actualizările de stare nu încetinesc robotul (cel mult o scriere pe pas
  și cel mult una pe secundă în timpul unei așteptări).
- Modul Real **nu devine mai ușor de pornit din greșeală** decât azi (același clic, aceleași confirmări).
- Modul concentrare nu lasă niciodată Excel-ul utilizatorului fără ribbon sau bara de formule după ce pleacă de pe Panou,
  închide fișierul sau după un crash.

## 3. Constrângeri

- Excel VBA (Windows, Excel 365), surse text în `vba/`, workbook construit din surse fără Excel (`tools/build_all.sh`).
  `tools/verifica.sh` după orice schimbare de cod; lint-ul (`tools/vbalint.py`) oprește build-ul.
- Pe Mac se poate testa doar VBA pur, în LibreOffice Basic (profil separat `tools/.lo-profile`); codul care atinge
  forme Excel, ferestre sau ribbon doar se compilează (`unocheck.py`). Verificarea vizuală reală o face utilizatorul.
- Textele din cod fără diacritice; simbolurile prin `Tema.Sym(cod)` (ChrW), ca azi.
- Fonturi: doar ce are Windows (Segoe UI / Segoe UI Variable, Segoe UI Symbol, Consolas).
- Robotul trimite taste către SAP: orice cod de Panou care rulează în timpul unei rulări trebuie să fie scurt, fără
  `Activate`/`Select`, fără dialoguri. Focusul e deja tratat de robot: înainte de fiecare pas aduce fereastra SAP în
  față (`Flux.ActiveazaFereastra` → `SapNavigare`, `SetForegroundWindow`), iar OPRESTE doar cere oprirea
  (`Interfata.OpresteRobot` → `Tastatura.CereOprire`; robotul se oprește la pasul următor). Un clic pe Panou în timpul
  rulării se comportă ca azi; Panoul nou nu adaugă cod de focus, doar păstrează aceleași macro-uri pe butoane.
- API-ul de stare folosit de restul codului rămâne: `Interfata.Stare`, `StareFinala`, `ActualizeazaSigur`,
  `NumaratoarePasCuPas`, `EtichetaPasCuPas`, `ArataPanou`, `Asigura` (Flux le apelează de ~40 de ori).

## 4. Abordări

**Ce să pună Panoul în față** (alese de utilizator, din machete): A „Pupitru” (starea întâi) – **aleasă**;
B „Traseu” (pașii 1→4 de azi, pe coloane / acordeon) – cea mai mică schimbare, dar starea rămâne mică în rulare;
C „Consolă” (bară stânga + jurnal live pe lat) – cel mai util pe 2K, dar jurnalul la fiecare pas costă viteză și e
cel mai mult de construit.

**Cum se construiește responsive în Excel** (decizia mea; utilizatorul a lăsat „cum”-ul în seama mea):
1. **Doar forme, așezate în puncte, recalculate la redimensionare; valorile pe o foaie ascunsă** – **ales**. Un singur
   Panou, o singură procedură de aranjare; nicio celulă vizibilă de mutat. Costă: căsuțele în care se scria devin
   dialoguri; motorul de aranjare e cod nou.
2. O foaie per aranjare (Panou_L, Panou_M…), comutate după mărime – simplu de desenat, dar de patru ori formele și
   butoanele de întreținut, iar comutarea foilor e bruscă.
3. Doar zoom (aceeași aranjare, micșorată) – cel mai ieftin, dar pe ¼ textul ajunge la ~30% și devine ilizibil.

## 5. Decizii luate de utilizator (19.11.2026)

- Varianta **A „Pupitru”**; conținutul l-a lăsat în seama mea („decide tu”).
- Aspect **întunecat** („consolă”) – doar Panoul.
- **Mod concentrare** – da, ca opțiune (buton), implicit oprit.
- Laptopul 1920×1200 e la scalare **100%**. Prioritare: ½ și ¼ pe 1920×1200 și pe 2560×1440.
- Primul pas: o probă v3.41 „Măsoară fereastra” (propusă de mine, acceptată în plan).

## 6. Designul

### 6.1 Aranjările (treptele)

Măsura = zona vizibilă a foii în puncte, la zoom 100% (Panoul își fixează zoom-ul la 100%). Pragurile sunt valori de
pornire, calibrate cu proba din §6.7:

| Treaptă | Condiție (lățime W, înălțime H, în pt) | Aranjare |
|---|---|---|
| XS | H < 200 | o bandă: identitate + mod, stare + bară + rezultat, ▶ și ■ |
| S | H < 360 sau W < 440 | bară de sus îngustă, stare compactă, butoane, rezumatul configurării |
| S pe lat | ca S, dar W ≥ 620 | stare în stânga, PORNEȘTE/OPREȘTE unul sub altul în dreapta, rezumat dedesubt |
| M | W < 820 | o coloană: bară de sus cu file, stare, butoane, configurare (întreagă / pe 2 coloane / rezumat) |
| L | restul | două coloane: stare + butoane + ultimele fișiere │ configurarea întreagă |

În M: configurarea întreagă pe o coloană dacă H ≥ 640, pe două coloane dacă 480 ≤ H < 640 și W ≥ 520, altfel rezumat;
„Ultimele fișiere” dacă H ≥ 760. În S pe lat: starea cu cifre mari dacă H ≥ 240, cu etichetele blocurilor dacă H ≥ 300.

Situațiile țintă (estimate pentru Excel 365, ribbon extins, scalare 100%):

| Ecran · fereastră | Zona foii (pt) | Treapta |
|---|---|---|
| 1920×1200 · ½ | ~705 × 693 | M, configurare întreagă pe o coloană |
| 1920×1200 · ¼ | ~705 × 261 | S pe lat |
| 2560×1440 · ½ | ~945 × 873 | L |
| 2560×1440 · ¼ | ~945 × 351 | S pe lat |
| 1920×1200 · întreg | ~1425 × 693 | L |

Modul concentrare adaugă ~88 pt pe înălțime. Sub ~300 pt lățime, banda XS arată doar starea, ▶ și ■.

**Regula fără derulare:** Panoul nu derulează niciodată (`ScrollArea` blocat pe colțul de sus, zoom 100%). Ce nu
încape se strânge: configurarea în rezumat, starea în varianta compactă; pe S, „Modifică” înlocuiește temporar zona de
stare cu pagina de configurare (cu „← Înapoi”), iar PORNEȘTE / OPREȘTE rămân la vedere.

### 6.2 Conținutul

**Bara de sus** (bleumarin închis): `ROBOT SAP` + versiunea fișierului, sistemul activ și SID-ul („S4 · PHL”), eticheta
TEST (verde) / REAL (chihlimbar), filele Config · Pasi · Log · Rezultate (pe S: meniul „Foi ▾”), butonul ⤢ (mod
concentrare, aprins când e pornit) și ⋯ (unelte). În modul Real, o linie chihlimbar de 3 pt sub bară.

**Starea** (zona mare, un card):
- **Cuvântul de stare**, colorat, cu un punct: `Pregatit` (gri), `Ruleaza` (albastru), `Test oprit` (albastru: oprire
  normală în Test înaintea pasului care creează documente), `Oprit la pasul N` (roșu), `Gata` (verde).
- **Ce face acum**: blocul și acțiunea; la așteptarea unei ferestre, `astept "Save As" · 12 s din 30` (secundele cresc
  cel mult o dată pe secundă; fără timp maxim: doar secundele). La oprire: motivul și ce ai de făcut
  („Rezolva in SAP, apoi Continua.”).
- **Bara pe blocuri**: câte un segment pentru fiecare bloc care va rula (în ordinea pașilor; blocurile sărite nu apar,
  maximum 10): terminat = plin, curent = umplut parțial (pas în bloc / pași în bloc), oprit = roșu, Gata = verde.
  Etichete scurte sub segmente când segmentul are ≥ 40 pt. Sub bară: `Pasul 31 din 54` și numele blocului curent.
- **Rezultatul**: Comenzi, Facturi, Tichet (`AFC… ✔` după închidere). Înainte de rulare: aceleași cifre pentru
  ultima rulare, cu „Ultima rulare · azi 11:20”.
- **Rândul Atentie** (chihlimbar), doar când există un avertisment (azi celula `CEL_AVERTIZARE`).
- Timpul scurs al rulării, sus în dreapta (actualizat la fiecare pas, nu ceas care ticăie).

**Butoanele** – un singur buton principal pe stare:
- Pregătit / Gata: **PORNESTE** plin (verde în Test, chihlimbar cu text închis în Real); OPRESTE estompat.
- Rulează: PORNESTE estompat; **OPRESTE roșu plin**; dedesubt „Oprire: tasta Pause sau mouse-ul in coltul stanga-sus.”
- Oprit: **„▶ Continua de la pasul N”** plin (culoarea modului), cu N = pasul la care s-a oprit; „alt pas…” cere alt
  număr; PORNESTE devine secundar (contur). Confirmările de azi ale lui Continuă rămân.
- „Alte moduri ▾” (meniu): Pasi la 5 s, Rulare cu poze, Continua de la un pas… (cere numărul).
- **În rularea „Pasi la 5 s”** (azi: numărătoarea și pauza stau pe butonul `btnPasCuPas`, `Flux.bas` ~679–715,
  `Interfata.NumaratoarePasCuPas`): locul lui PORNESTE devine „⏸ Pauza” / „▶ Reia” (aceeași comutare de pauză ca
  azi, ambră când e pe pauză), iar numărătoarea apare în detaliul stării: `Pasul 31 in 3 s` / `PAUZA – pasul 31`.
  Pe XS, ▶ devine ⏸ / ▶ în același loc. Nu e nevoie de un al treilea buton.
- Modul Real: sub butoane, `⚠ Mod REAL: creeaza comenzi si facturi in SAP.` (chihlimbar).

**Configurarea** (card „Configurare rulare”; blocată și estompată cât rulează, cu „Blocata cat ruleaza”):
- Sistem: comutator segmentat cu sistemele (până la 8) + „se alege dupa formular” + „+ Sistem nou”.
- Sursa: `Tichete | Fisiere` (înlocuiește „Process tickets mode / Process files mode”).
- Fisier: la Tichete, doar textul „vine din tichet, la pornire”; la Fișiere, `Ultimul | Aleg eu`, „Alege…”, numele
  fișierului, o linie de detalii (dosar · modificat · mărime), starea lui (✔ / ⚠ / ✖) și ↻ Reîmprospătează,
  Downloads, Șablon fișier (când e nevoie).
- Mod: `Test | Real` (Real ales = chihlimbar).
- Facturare: comutator „Confirm inainte de facturare”.
- Opreste: „dupa toti pasii ✎” / „dupa pasul N ✎” → cere numărul (0 = toți).
- Blocuri: etichete comutabile (✔ activ / ✖ sărit, tăiat), câte are sistemul activ.
- **Rezumatul** (când nu e loc): `RULARE  S4 · Tichete · Test · Confirmare DA · 7/7 blocuri   Modifica ▾`.

**Ultimele fișiere** (L și M înalt): primele 3 rânduri din rezumatul foii Rezultate (`RezultateLogica.RezumatPeFisier`):
fișier, tichet, facturi, sistem, când.

**⋯ Unelte** (meniu): Invata sistem nou, Invata SAP UI nou, Stop inregistrare, Teste, Goleste Log, Pregateste foile,
Refa panoul, Test ServiceNow, Masoara fereastra, Licenta. Linia de copyright apare mic, jos, pe L și M.

### 6.3 Aspect

Culori (RGB), într-un singur loc în `Tema.bas` (constante noi, cu prefix comun pentru Panou):

| Rol | Culoare | Rol | Culoare |
|---|---|---|---|
| fundal foaie | 14,17,22 | text principal | 230,234,240 |
| carduri | 22,27,34 | text secundar | 163,173,187 |
| comutator / câmp (fundal) | 31,38,48 | text estompat | 107,118,133 |
| linii, contururi | 42,50,61 | bara de sus | 24,35,58 |
| ales / în lucru (accent) | 76,141,255 | ales: fundal / text | 28,46,77 / 157,192,255 |
| Test, Gata (buton) | 35,134,54 | Gata (text) | 86,211,100 |
| Real (buton / text pe buton) | 242,166,13 / 27,19,0 | Real: fundal / text | 46,35,16 / 245,185,66 |
| OPRESTE, eroare | 218,54,51 | eroare (text) / fundal | 255,123,114 / 45,23,23 |

Tipografie (Segoe UI; cifrele sunt deja tabulare): cuvântul de stare 19 / 15 / 13 / 12 pt (L / M / S / XS), detaliile
10 pt, cifrele 22 / 18 pt (L / M), butonul principal 12 pt bold (înalt 34 pt), butoanele secundare 9,5 pt (24 pt),
etichetele de secțiune 7,5 pt bold majuscule, etichetele comutatoarelor 8,5–9 pt, bara de sus 11 pt bold.
Spațiere pe un pas de 4 pt: 8 pt între zone, card cu 9/11 pt înăuntru, colțuri ~6 pt.
Comutatoarele segmentate: șină închisă, opțiunea aleasă cu fundal și text de accent și ✔ (nu doar culoare).
Simboluri (prin `Sym`): ▶ 9654, ■ 9632, ✔ 10004, ✖ 10006, ⚠ 9888, ⚙ 9881, ☰ 9776, ▤ 9636, ▦ 9638, ⋯ 8943,
⤢ 10530, ✎ 9998, ▾ 9662 – constructorul verifică randarea în Segoe UI / Segoe UI Symbol și înlocuiește ce nu apare.

### 6.4 Comportament

- **Rearanjarea** se declanșează la: deschiderea fișierului, activarea foii Panou, `Workbook_WindowResize`; dacă proba
  arată că Snap-ul din Windows nu declanșează evenimentul, o verificare cu `Application.OnTime` la ~1 s, doar cât Panoul
  e foaia activă și robotul nu rulează. Se rearanjează doar când treapta sau mărimea s-a schimbat (cu o toleranță de
  câteva puncte), cu `ScreenUpdating` oprit.
- **În rulare** (`Flux.InRulare`): nicio rearanjare, niciun `Activate`, doar texte, culori și lățimi de segmente.
- **Meniurile** (⋯, Foi, Alte moduri): meniuri pop-up native (`CommandBars.Add(…, msoBarPopup, …)` + `ShowPopup`),
  create la nevoie; dacă nu merg în Excel-ul utilizatorului, un meniu din forme care apare sub buton.
- **Numerele** (Continua de la alt pas, Opreste dupa pasul): `Application.InputBox(…, Type:=1)`; Cancel = nicio
  schimbare; valorile se validează ca azi (`Interfata.ContinuaDeLaPas`, Config).
- **Modifică ▾ / Restrânge** comută starea configurării (ținută pe foaia de date) și rearanjează.
- **Blocarea configurării** se aplică doar cât `Flux.InRulare` e adevărat. În starea Oprit și după Gata,
  configurarea se poate schimba (de ex. Test → Real înainte de Continuă), ca azi.
- **Mod concentrare** (buton ⤢, setare nouă în Config, implicit NU): când Panoul devine activ și setarea e DA, se
  strânge ribbon-ul (rămân filele; `CommandBars.ExecuteMso "MinimizeRibbon"` doar dacă nu e deja strâns) și se
  ascunde bara de formule (`Application.DisplayFormulaBar`). Starea de dinainte se reține (în modul și în registru,
  `SaveSetting`) și se pune la loc la: plecarea de pe Panou, dezactivarea ferestrei fișierului, `Workbook_BeforeClose`
  și la eroare; la `Workbook_Open`, dacă registrul arată o restaurare neterminată (crash), se face atunci.

### 6.5 Date și legături

- O foaie ascunsă (de ex. `PanouDate`) ține valorile afișate: starea, detaliul, avertismentul, ultima rulare,
  comenzile, facturile, tichetul, fișierul și detaliile lui, pasul curent / total, blocurile (nume, stare, umplere),
  timpul, starea configurării (strânsă / deschisă). Casetele de text ale Panoului arată valorile prin legătură la
  celulă (sau sunt scrise direct de o singură procedură de redare – alegerea constructorului, vezi §9).
- Codul care azi scrie în `CEL_STARE`, `CEL_ULTIMA`, `CEL_COMENZI`, `CEL_FACTURI`, `CEL_AVERTIZARE`, `CEL_FISIER`… scrie
  în aceleași valori de pe foaia de date; API-ul public al lui `Interfata` rămâne. Verificat: constantele `CEL_*` sunt
  private în `Interfata.bas` și doar el citește / scrie celulele Panoului; celelalte module doar navighează la Panou
  (`ArataPanou`, `FOAIE_PANOU`, `ThisWorkbook.Workbook_SheetActivate`, `Importa.bas:126`) și rămân neschimbate.
  Celulele-semnătură `H2` / `H3` (refacerea butoanelor de sisteme și blocuri) se mută și ele pe foaia de date.
- **Setările nu se mută:** ce e ales (sistem, sursă, fișier automat / manual, Test / Real, confirmare, oprire după pas,
  blocuri sărite) stă în Config, ca azi; Panoul doar le arată (`Interfata.Actualizeaza`) și le schimbă prin
  procedurile de azi (`ModTest`, `ModReal`, `ComutaBloc`…). `Workbook_SheetChange` urmărește doar Config, deci nu se
  schimbă. `Sheet1.cls` (modulul foii Panou) rămâne, dar `Worksheet_Change` nu mai are ce prinde (căsuța F23 dispare):
  se golește.
- **Pasul de la care continui:** după o oprire, `Flux.InRulare` e fals, iar rândul oprit e marcat `OPRIT` în coloana
  „Rulare” a foii de pași (salvată odată cu fișierul, ca azi). N-ul din „Continua de la pasul N” se citește de acolo;
  dacă nu există (de ex. fișierul nu s-a salvat înainte de un crash), butonul devine „Continua de la un pas…” și cere
  numărul.
- **Blocurile și totalul pașilor** vin din tabloul de pași din memorie al rulării (`Flux`: `v`, `sarite`, `total`),
  nu din Config. În modul Tichete, înainte de descărcarea formularului se vede doar blocul Tichet și „sistemul se
  alege dupa formular”; după `FormularDescarcat` / `SchimbaSistem` (când se schimbă pașii și totalul) bara și totalul
  se recalculează. Pașii consecutivi cu același Bloc fac un segment.
- Progresul: `Flux` raportează pasul curent, totalul pașilor activi și blocul acolo unde azi apelează
  `EditorPasi.StareRularePas` (o procedură nouă, de ex. `Interfata.Progres`). Așteptările: `SapNavigare.AsteaptaFereastra`
  raportează titlul așteptat, secundele trecute și timpul maxim cel mult o dată pe secundă (de ex. `Interfata.Asteptare`).
- `VERSIUNE_PANOU` (azi „v3.36”) e **markerul de aranjare**, nu versiunea fișierului: îl schimbăm, ca Panoul să se
  redeseneze singur la prima deschidere a v3.42. Versiunea afișată în bara de sus se ia din numele fișierului: primul
  „v<cifre>.<cifre>” din `ThisWorkbook.Name` („Robot SAP v3.42.xlsm” → „v3.42”; merge și pentru variantele „fara
  licenta”); dacă numele nu conține așa ceva (fișier redenumit), nu se afișează nimic.

### 6.6 Construirea fișierului

- `tools/build_v3.py` nu mai oglindește Panoul (azi îl desenează din `Interfata.bas`, „ca să arate bine cu macro-urile
  oprite”, liniile ~481–640). Foaia Panou rămâne în fișier (prima, selectată; modulul ei e `Sheet1.cls`), doar cu
  fundal întunecat și textul „ROBOT SAP – apasa Enable Content ca sa porneasca Panoul.”; fără formele oglindite
  (`FORME['Panou']`). Cu macro-urile oprite, utilizatorul vede doar acest ecran. VBA desenează Panoul la prima
  deschidere (`Interfata.Asigura` → markerul diferă → `RefaPanou`); `Foi.FoaieSauNoua` creează foaia dacă lipsește.
  Niciun test nu citește foaia Panou (verificat cu grep în `tools/test_*.py`).
- Fișierul livrat rămâne curat (Log și Rezultate goale); `verifica.sh` rămâne verificarea completă.

### 6.7 Proba v3.41 „Masoara fereastra”

Un buton (în ⋯ Unelte pe Panoul nou; în v3.41, la Unelte avansate pe Panoul de azi) care scrie în Log, pe un rând:
versiunea Excel, DPI-ul Windows, `ActiveWindow.Width/Height`, `UsableWidth/UsableHeight`, `Zoom`, adresa și
`Width/Height` ale lui `VisibleRange`, înălțimea ribbon-ului, `DisplayFormulaBar`, și de câte ori a venit
`Workbook_WindowResize` de la proba anterioară. Utilizatorul apasă butonul după ce așază Excel cu Snap pe ½ și pe ¼, pe
ambele ecrane, și trimite Log-ul. Din cifre se aleg: măsura folosită (Usable* sau VisibleRange), pragurile din §6.1 și
dacă e nevoie de verificarea cu `OnTime`.

Proba verifică o dată și cele trei apeluri Excel de care depinde designul, fiecare cu rezultatul în Log (OK / eroare):
un meniu pop-up nativ cu un singur rând inofensiv (`CommandBars.Add(…, msoBarPopup, …)` + `ShowPopup`, șters după),
strângerea și desfacerea imediată a ribbon-ului (`ExecuteMso "MinimizeRibbon"` de două ori, cu înălțimea ribbon-ului
înainte / între / după) și o scriere-citire-ștergere în registru (`SaveSetting` / `GetSetting` / `DeleteSetting`).
Dacă meniul pop-up nu merge, se construiește meniul din forme; dacă ribbon-ul nu se strânge, modul concentrare
ascunde doar bara de formule.

Măsura (lățimea și înălțimea zonei) vine dintr-o singură funcție înlocuibilă. Pornire: `UsableWidth` / `UsableHeight`
împărțite la zoom / 100, cu `VisibleRange` ca verificare; proba decide. Implementarea Pupitrului nu așteaptă proba: v3.41
pleacă prima (e mică), iar v3.42 începe imediat după. O eroare a estimărilor nu strică „fără derulare”, pentru că
aranjarea folosește mărimea măsurată; pragurile aleg doar treapta. Testele verifică regulile (nimic în afara zonei,
nimic suprapus) pe toate mărimile, iar treptele pe mărimile estimate din §6.1; după probă se actualizează tabelul și
pragurile.

## 7. Testare și verificare

- **Logica aranjării** stă într-un modul pur nou (de ex. `PanouAranjare.bas`, fără obiecte Excel): primește lățimea,
  înălțimea și starea (rulează / oprit / pregătit, Test / Real, Tichete / Fișiere, configurare strânsă / deschisă,
  numărul de sisteme și de blocuri, mod concentrare) și întoarce treapta și dreptunghiul fiecărui element (nume, stânga,
  sus, lățime, înălțime, vizibil, mărimea textului). Test nou în LibreOffice (`tools/test_panou_aranjare.py`, ca
  celelalte `*Logica`), pe matricea: 1920×1200 și 2560×1440 × întreg / ½ / ¼ × 100 / 125 / 150% × mod concentrare ×
  stări × 0 / 7 / 10 blocuri × 3 / 8 sisteme. Verifică: treapta așteptată pentru cele 5 situații țintă; niciun element
  vizibil în afara zonei; nicio suprapunere între elementele vizibile de același nivel; PORNESTE și OPRESTE (sau ▶ ■
  pe XS) vizibile, cu înălțimea ≥ 24 pt; mărimile minime de text pe treaptă. Plus testul pentru textele scurte ale
  blocurilor și pentru citirea versiunii din numele fișierului.
- Restul codului nou se compilează (`unocheck.py`), trece de `vbalint.py` și de `tools/verifica.sh`.
- Pe Windows (utilizatorul), lista de verificare livrată în GHID: cele 5 situații țintă; cele 5 stări; Test și Real;
  bara pe blocuri și secundele la o așteptare; oprire → „Continua de la pasul N” precompletat; meniurile; dialogurile;
  Fișiere (rândul fișierului); modul concentrare pornit / oprit și restaurarea ribbon-ului la plecarea de pe Panou și
  la închidere; o rulare Real cap-coadă cu SAP în față (Panoul nu ia focusul, viteza nu scade).

## 8. Livrare

1. **v3.41** – proba „Masoara fereastra” pe Panoul de azi + o notă în GHID. Construită și trimisă imediat.
2. **v3.42** – Pupitrul complet. GHID: secțiune nouă despre Panou (aranjări, stări, mod concentrare, ce s-a mutat unde:
   Process tickets/files mode → Tichete/Fisiere, căsuțele → dialoguri, unelte → ⋯), „Stare proiect” actualizat;
   `tools/README.md`: motorul de aranjare, modulele și testul nou.
3. Dacă proba sau verificarea pe Windows cer ajustări de praguri sau de aspect: v3.43.

Fiecare versiune: backup, `tools/verifica.sh`, copiere ca `livrabile/Robot SAP v3.<n>.xlsm`, trimisă utilizatorului
(fișierul livrat fără Log și Rezultate). Commit / push doar cu acordul utilizatorului.

## 9. Lăsate constructorului

- Organizarea codului (module noi vs. `Interfata.bas`), numele formelor (prefix comun), legătura la celulă vs. o
  procedură de redare, construirea formelor (de la zero la `RefaPanou`, apoi doar mutate și ascunse).
- Calculul „pasului X din Y” din lista pașilor activi ai rulării și al umplerii blocului curent.
- Prescurtările etichetelor de bloc (≤ 9 caractere) și ce se întâmplă cu mai mult de 10 blocuri (de ex. comasare).
- Detaliile de pixel (rotunjiri, spațieri) în limitele din §6.3, ținând aspectul machetelor.
- Meniul pop-up nativ vs. meniul din forme, după ce merge în Excel-ul utilizatorului.

## 10. Idei pentru mai târziu (nefăcute)

- Scurtături de tastatură (de ex. pentru Continuă), fără pornire în Real dintr-o singură tastă.
- Diacritice în textele Panoului printr-un ajutor cu `ChrW`.
- Jurnalul live din varianta C, doar pe treapta L.
- Buton „Copiaza facturile” în starea Gata.

## 11. Alegerile mele (de verificat de utilizator)

1. Conținutul stării: cuvânt, ce face / ce așteaptă cu secunde, bara pe blocuri, pasul X din Y, cifre, Atentie.
2. Un singur buton principal pe stare; după oprire, „Continua de la pasul N” precompletat.
3. Căsuțele de numere devin dialoguri (schimbat față de propunerea din conversație, care le păstra ca celule).
4. Panoul nu derulează niciodată; ce nu încape se strânge.
5. Panoul îl desenează doar VBA; fișierul construit are doar ecranul „Enable Content”.
6. Meniuri pop-up native pentru ⋯ Unelte, Foi și Alte moduri.
7. „Process tickets mode / Process files mode” devin „Tichete / Fisiere”; textele rămân fără diacritice.
8. Modul concentrare = ribbon strâns (rămân filele) + bara de formule ascunsă; implicit oprit.
9. Fără scurtături de tastatură acum.
10. „Ultimele fișiere” doar pe L și pe M înalt; copyright mic jos pe L și M.
11. Livrare în doi pași: v3.41 proba, v3.42 Pupitrul.
12. În rularea „Pasi la 5 s”, pauza / reluarea stau în locul lui PORNESTE, iar numărătoarea în detaliul stării.
13. Proba v3.41 verifică și meniul pop-up nativ, strângerea ribbon-ului și registrul, înainte să construim pe ele.
14. Versiunea din bara de sus se ia din numele fișierului; un fișier redenumit fără „v3.NN” nu o mai afișează.

## 12. Verificarea constructorului (19.11.2026)

Un cititor independent a citit documentul ca și cum ar face planul. Cele 10 întrebări ale lui au primit răspuns în
document: din cod (focusul în rulare – §3; unde stau setările și cine scrie celulele Panoului – §6.5; foaia Panou în
build – §6.6) sau ca alegeri ale mele (pauza din „Pasi la 5 s”, pasul pentru Continuă, blocurile și totalul,
versiunea, măsura și ordinea v3.41 / v3.42, apelurile verificate de probă). Niciuna nu a cerut o decizie a
utilizatorului.
