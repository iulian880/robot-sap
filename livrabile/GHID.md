# Robot SAP v3 – ghid scurt

*© 2026 Iulian Petcu. Toate drepturile rezervate. Cod proprietar — vezi `LICENTA.md`.*

Fișierul: [Robot SAP v4.12.xlsm](https://github.com/iulian880/robot-sap/releases/tag/v4.12) (GitHub Releases; fără blocare pe calculator: `tools/build_fara_licenta.sh`). La prima deschidere apasă **Enable Content**.
Foile: **Panou** (comanda), **Config** (setări), **Pasi_S4**, **Pasi_PT**, **Pasi_POE** și **Pasi_EP1** (pașii fiecărui sistem), **Log**, **Rezultate**. Mai sunt **Harta_PT** (harta ecranelor PT) și **Sabloane** (formularele livrate: PPT, PPT_EN, PPT_PTDE, Spares, Chargeable, S4, POE). Foile **Inregistrare** și **Propunere** apar când folosești „Învață sistem nou”.

## PT: SCB Ind. gri, robotul reia comanda fără SCB (v4.12)

La tichetul AFC0008292 (ZLA7 / SWP) câmpul **SCB Ind.** era iar gri în SAP. TAB-ul robotului a trecut peste el, tastele
de întoarcere spre **Conditions** au plecat din alt câmp, iar Conditions nu s-a deschis. `ZR03`, prețul și textul au
ajuns în **Bewilligungsort** („... does not exist in Z07V_TBWORT”), iar robotul a stat la ALT+S B. Până acum fiecare caz
a primit o regulă (ZLA3 / SRD, clientul 763144, Kundesitz Inland). Din v4.12 robotul îl recunoaște singur, la orice
client și orice combinație:
- după tastele spre Conditions (pasul 63 din Pasi_PT, nou) robotul măsoară cât s-a schimbat ecranul. Când Conditions se
  deschide, se schimbă zeci sau sute de mii de pixeli; în cutia neagră a lui AFC0008292 s-au schimbat doar 808 și 3.128.
  Pragul e 10.000;
- sub prag înseamnă că SCB Ind. e gri la comanda asta: robotul iese din VA01 cu **/n**, fără să salveze, și reia comanda
  de la început **fără SCB**. În Log apare „SCB Ind. gri: am iesit din comanda fara salvare (/n); reiau blocul VA01 fara
  SCB”. O singură dată pe tichet;
- la fel e verificat și pasul spre **Texts** (pasul 72): dacă Texts nu s-a deschis, robotul se oprește înainte să scrie
  textul și înainte să salveze, în loc să scrie în alt câmp. Într-o listă de tichete, tichetul apare în raportul de la final.

Regulile de până acum rămân: la ele robotul nici nu încearcă SCB. De verificat pe Windows: unul dintre tichetele ZLA7 /
SWP (de ex. AFC0008292), în **Test**, apoi Log-ul: liniile „MIN 10000 px: ecranul s-a schimbat … px” arată numerele reale de la tine.

## PT: la ZLA7 cu SWP, fără cost center și cu referința în loc de PO (v4.11)

În lista din 02.12.2026, șase tichete PT cu **ZLA7 / SWP** s-au oprit înainte de SAP: „Nu are cost center (J35: P01600 PT
Others), desi combinatia ZLA7 SWP il cere”. Cum ai spus, la ZLA7 / SWP nu e nevoie de cost center. Din v4.11:
- robotul nu se mai oprește când J35 e gol sau e un Profit Center și nu scrie centrul de cost (sare blocul Centru cost),
  ca la ZLA3 / SRD și ZLA7 / SSU;
- în **Purch. Order No.** (pasul 19 din Pasi_PT) scrie, în locul PO-ului, referința din chenarul **Vertragliche Grundlage
  der Verrechnung** (celula Vertragsnummer, H75), de ex. `'L-100001` → `L-100001`. Apostroful din față nu se scrie (ca
  la `PurchaseOrderNr.'…`), rândurile se pun pe unul singur și se iau cel mult 34 de caractere (cu câmpul plin, SAP ar
  sări singur în câmpul următor). Dacă acolo scrie un PO („PO …”), se scrie numărul PO-ului, ca până acum. Dacă chenarul
  e gol, merge ca înainte: K35 sau avertismentul „Formularul nu are PO”.

La celelalte combinații nu se schimbă nimic.

## PT: comanda blocată la facturare, Mark as Awaiting Info pe tichet (v4.09, v4.10)

Unele comenzi PT cer aprobare: după **ALT+S B** apare fereastra *Approval Framework: Notification*. Până la v4.08 robotul
apăsa Enter, care nu o închidea, iar apoi a venit în față **SAP Logon** și robotul s-a oprit (tichetul AFC0008280). Din
v4.09 robotul face cum ai arătat tu:
1. pe fereastra *Approval Framework* apasă **TAB**, apoi **Enter** (bifa verde). Dacă fereastra e tot deschisă, mai apasă
   doar Enter (de cel mult 3 ori). Dacă între timp vine în față **SAP Logon**, robotul aduce înapoi fereastra SAP;
2. SAP salvează comanda și încearcă facturarea. Comanda e **blocată** când SAP rămâne pe **Create Billing Document**, cu
   „No billing documents were generated” jos. Atunci robotul dă **Ctrl+A, Ctrl+C** pe comandă (dacă nu merge, o citește
   din /nVA03) și se întoarce la **SAP Easy Access**;
3. pe tichet scrie **Sales Order Numbers** = numărul comenzii și comentariul
   „`<comanda>` please unblock order / contact responsible person to unblock order, thank you!”, apoi apasă
   **Mark as Awaiting Info** în pagina tichetului (din v4.10, la cererea ta; în v4.09 era Request Info, care acum nu mai
   e atins) și verifică că tichetul a trecut pe **Awaiting Info**;
4. nu facturează și nu închide tichetul. În Log și Rezultate scrie „Clientul … necesita aprobare: tichetul … -> comanda …
   (blocata - Approval Framework)” și dacă tichetul e pe Awaiting Info, apoi trece la următorul tichet din listă. În
   raportul de la final, tichetul apare la **NECESITA APROBARE**, cu „Awaiting Info”.

Comentariul îl schimbi în Config → TICHETE → `UnblockComentariu` (`{COMANDA}` = numărul comenzii). Dacă Mark as Awaiting Info
nu merge (de ex. butonul nu e pe pagină sau tichetul nu trece pe Awaiting Info în 30 s), robotul nu se oprește: scrie în
Rezultate ce lipsește și îl faci tu de mână. Numărul și comentariul sunt atunci deja pe tichet. Dacă după fereastră SAP
deschide totuși facturarea (*Overview of Billing Items*), robotul face ca înainte: nu facturează, citește comanda din
/nVA03 și nu atinge tichetul. În **Test** robotul se oprește înainte de ALT+S B, deci partea asta merge doar în Real.

## PT: fără SCB indicator la clienții din Germania (v4.08)

SCB Ind. e doar pentru facturarea în afara Germaniei (nota de sub LZB-Kennzeichen din formular: „(1) nur notwendig für
Verrechnung außerhalb Deutschlands”). La clienții din Germania câmpul e gri în SAP, iar TAB-ul robotului trecea peste el,
așa că tastele următoare ajungeau în alt câmp (tichetul AFC0008280, clientul 768064: `ZR03` în Bewilligungsort). Din v4.08,
când **Kundesitz** (G12) e **Inland** / *Domestic*, robotul nu scrie SCB, chiar dacă formularul are LZB-Kennzeichen: blocul
**SCB** se sare și **Conditions** îl deschide blocul **Fara SCB**. În Log apare „client din Germania (Kundesitz: …)”.
Când Kundesitz e Ausland / Abroad sau gol, SCB se scrie ca până acum.

## PT: clientul 763144 cu ZLA3 / SGK fără SCB indicator (v4.07)

Clientul **763144** cu **ZLA3 / SGK** nu are SCB indicator. Din v4.07 robotul nu-l mai scrie, chiar dacă formularul are
LZB-Kennzeichen (de ex. 555): blocul **SCB** se sare și **Conditions** îl deschide blocul **Fara SCB**. Clientul îl ia din
formular, ca la Sold-To. În Log apare „clientul 763144 cu ZLA3 / SGK nu are SCB Ind.”. La ceilalți clienți cu ZLA3 / SGK
SCB se scrie ca până acum. Dacă mai ai clienți fără SCB, spune-mi numărul și combinația.

## PT: la ZLA3 cu SRD robotul nu mai scrie SCB indicator (v4.06)

La comenzile **ZLA3 cu motivul SRD**, SAP completează singur, pe tab-ul **Additional data B**, **SCB Ind.** (549) și
**Reason for Pmnt** („Research and development”). Robotul nu mai scrie acolo codul din formular (LZB-Kennzeichen, de ex.
555): blocul **SCB** se sare, iar **Conditions** îl deschide blocul **Fara SCB**, ca la formularele fără SCB. În Log apare
„ZLA3 / SRD, SAP pune singur SCB Ind.”.

De ce s-a încurcat tichetul din 02.12.2026: la ZLA3 / SRD, Reason for Pmnt e doar afișat, nu e câmp de scris. După cele
3 cifre din SCB Ind., SAP a sărit în **Bewilligungsort** în loc de Reason for Pmnt, așa că tastele de întoarcere spre
Conditions (numărate din SCB Ind.) au ajuns în alt loc. Conditions nu s-a deschis, iar `ZR03` a intrat în SCB Ind.
(„ZR0”). La celelalte combinații (de ex. W04 cu SGK) blocul SCB rămâne cum era.

## Tichetul următor cât se așteaptă mailul facturii (v4.05)

La EP1, după F.61 robotul aștepta mailul VPSX cu PDF-ul facturii până la `MailFacturaMin` minute (10), fără să facă nimic
altceva. Din v4.05, într-o **listă de tichete**, poate face între timp tichetul următor.

Config → TICHETE → `FacturaMailInFundal`:
- **NU** (implicit): ca până acum.
- **DA**: la pasul FACTURA_MAIL robotul caută o dată mailul. Dacă e deja în Inbox, merge mai departe ca de obicei. Dacă nu,
  tichetul **așteaptă**: factura e creată în SAP, iar robotul trece la tichetul următor (F-22 etc.). Pașii rămași ai
  tichetului care așteaptă nu ating SAP: PDF-ul facturii din mail, binder-ul, atașarea, închiderea tichetului și copia pe
  share. Robotul îi face când vine mailul:
  - **între tichete** (în pauza dintre ele): caută o dată mailul fiecărui tichet care așteaptă și le termină pe cele cu
    mailul venit;
  - **la sfârșitul listei**: așteaptă mailul fiecăruia până la limita lui (`MailFacturaMin` de la F.61), apoi îl termină.
    Un mail care nu vine până atunci e o problemă, ca înainte („In 10 minute nu a venit in Inbox mailul cu factura…”).

Se amână doar tichetele EP1 cu un singur formular (nu Intercompany cu mai multe formulare), doar când în listă mai urmează
un tichet și doar în **Real**. SENTRY MODE (un tichet pe rând) nu amână. Un tichet terminat mai târziu se numără rezolvat în
raportul listei. În Log: „FACTURA_MAIL: mailul cu factura nu e inca in Inbox: tichetul AFC… (factura …, pana la hh:mm)
asteapta”, apoi „a venit mailul facturii: termin tichetul amanat AFC…” și „SFARSIT (tichet amanat AFC…)”. Dacă `ConfirmaTichet`
e DA, întrebarea dinaintea închiderii apare și pentru tichetul amânat.

**La o oprire** (OPREȘTE sau o eroare care oprește lista), un tichet care încă așteaptă mailul rămâne cu factura creată și
neînchis. Robotul îi scrie **DE VERIFICAT** în Rezultate, îl trece în raport și îl numește în fereastra de oprire: îl
termini de mână (PDF-ul facturii din mail, binder-ul, închiderea). „Continua lista” nu îl reia.

Un PDF scanat (JosefE_EP1) citit o dată cu OCR păstrează rezultatul lângă el, deci tichetul amânat nu mai face OCR-ul.

**De verificat pe Windows:** o listă de 2–3 tichete EP1 în **Real** cu `FacturaMailInFundal` = DA. În Log, primul tichet
e amânat la FACTURA_MAIL, al doilea începe imediat, iar primul se termină când vine mailul („SFARSIT (tichet amanat …)”).
În ServiceNow, ambele tichete sunt Resolved, cu factura și binder-ul atașate.

## SENTRY pregătește din timp tichetele din coadă (v4.04)

Cât robotul stă, SENTRY MODE pregătește din timp **cel mult 4 tichete** din capul cozii (Config → TICHETE →
`SentryPregatite`; 0 = deloc, cel mult 4). Doar citește: nu scrie nimic în ServiceNow, nu apasă Assign to me și nu
atinge SAP. Pregătește câte un tichet la câteva secunde, numai când robotul nu e oprit la un tichet, Sentry nu e pe pauză
și nu ai atins mouse-ul sau tastatura de 20 s. Merge și în **Test**.

Pentru fiecare tichet:
- citește starea și numerele lui din ServiceNow: un tichet redeschis sau cu Sales Order / Invoice / Credit Note Numbers
  deja completate e o problemă (robotul l-ar sări);
- descarcă formularul din Primary Attachment în `Downloads\RobotSAP-pregatite\<tichet>`;
- un formular Excel îl recunoaște ca la rulare (registrul la care lucrezi rămâne cel din față): formularul și sistemul,
  formularele învățate care diferă, JackR / Contracts Team, credit note pe EP1;
- un PDF scanat (JosefE_EP1) îl dă OCR-ului în fundal, fără să aștepte; rezultatul îl vede la verificarea următoare;
- la EP1, aprobarea ServiceNow (aprobat, în așteptare, netrimisă, respinsă), dacă Internal User e în
  `AprobareInternalUser`.

Când robotul ia tichetul, folosește formularul descărcat (același atașament) și OCR-ul gata făcut, deci nu le mai
descarcă și nu mai citește PDF-ul. În Log scrie „formularul tichetului … luat din pregatirea SENTRY” și „OCR: formularul
scanat era deja citit”. Un tichet care se schimbă în ServiceNow se pregătește din nou.

**Un tichet cu problemă** apare în Log („pregatit din timp AFC…: PROBLEMA - …”), în meniul butonului SENTRY și pe mail
(`NotificareMail`), o singură dată. În **Real**, Sentry nu îl ia (nici Assign to me) până nu se schimbă în ServiceNow:
îl faci de mână sau îl corectezi. O eroare de legătură la pregătire nu e o problemă: tichetul îl face robotul ca de obicei.

**Meniul SENTRY** are un rând nou, de ex. „Pregatite din timp: 2 gata, 1 cu problema (AFC…)”. Un clic arată fiecare tichet
(gata, PROBLEMA cu motivul, PDF scanat cu OCR în fundal, necitit). Diagnostic Sentry le scrie și el. Formularele
pregătite stau în `Downloads\RobotSAP-pregatite` și se șterg când robotul le ia, când tichetul iese din liste și la
fiecare pornire a Sentry.

**De verificat pe Windows:** în **Test**, pornește Sentry cu 2–3 tichete în coadă și nu atinge calculatorul 1 minut. Log-ul
are câte un „pregatit din timp …” pe tichet, iar meniul SENTRY rândul „Pregatite din timp”. Apoi rulează un tichet gata
din Panou: Log-ul are „luat din pregatirea SENTRY”. Dacă ai un tichet JosefE_EP1, trimite-mi Log-ul cu „OCR: … era deja
citit”.

## Serverul SAP: când a răspuns după ENTER (v4.03)

După ENTER, F-uri sau Save, SAP trimite ecranul la server și așteaptă. Cât așteaptă, procesorul laptopului nu lucrează,
așa că ritmul SAP nu poate spune când a venit răspunsul. Cu mouse-ul în altă parte, robotul aștepta de aceea tot
`PauzaPasMs` (1 s) pe ecranul nou.

Din v4.03 robotul citește, fără drepturi de administrator, contoarele de intrare/ieșire ale programului SAP Logon: rețeaua
(cererea și răspunsul serverului) și fișierele. Nu trimite nimic și nu atinge SAP.

Config → TIMPI DE AȘTEPTARE → `ServerContoare`:
- **MASOARA** (implicit): doar scrie în Log, la pasul de după ENTER, un rând ca „server dupa ENTER: raspuns la 0.35 s,
  ultima I/O la 0.42 s, acum 1.60 s (alte I/O +3 / 9.0 KB; …)”. Robotul merge ca în v4.02.
- **DA**: în plus, cu mouse-ul în altă parte, ecranul nou e gata când serverul a răspuns, nu mai vine nimic de 300 ms,
  procesorul SAP e liniștit și ecranul nemișcat („ecran asezat in … (SAP liber, server (I/O))”). La pașii care creează
  documente robotul așteaptă tot `PauzaPasMs`, ca înainte.
- **NU**: nimic.

**De făcut:** rulează un tichet în **Test** cu MASOARA și trimite-mi Log-ul (sau cutia neagră). Din rândurile „server
dupa …” văd dacă contoarele urmează serverul. Abia apoi trecem pe DA.

## Cutia neagră (v4.02)

După fiecare pas, robotul păstrează în memorie o copie a ecranului din față (SAP, cu popup-ul lui; Excel nu). Rămân doar
ultimele 10 ale tichetului curent (Config → ALTELE → `CutieNeagra`; 0 = oprită, cel mult 30). Copia durează câțiva ms și
nu scrie nimic pe disc.

**La o oprire** (eroare, OPREȘTE, mouse-ul în colț) și la un tichet cu problemă într-o listă, robotul pune într-un zip:
- ultimele ecrane, ca poze (`01_pas16_TASTE…jpg` … până la ecranul de la oprire);
- `cutie.txt`: ce pas era pe fiecare poză, ora și fereastra din față;
- `log.txt`: Log-ul tichetului; `pasi.txt`: pașii sistemului.

Zip-ul e în `Downloads\Robot SAP cutie neagra` și are data și tichetul în nume. Calea apare în fereastra de oprire, în Log
(„Cutie neagra”) și în mailul de notificare. Îl găsești oricând din Panou → **⋯** → **Cutia neagra (ultima)**, care
deschide Explorer cu el selectat. **Trage zip-ul în conversație**: văd exact ce era pe ecran înainte de oprire, fără să
mai repeți tichetul. Rămân ultimele 30 de cutii; cele mai vechi se șterg singure.

Nu se face cutie după un tichet deja terminat (oprire în pauza dintre tichete sau după închidere) și nici la **Rulare cu
poze**, care oricum păstrează toate pozele.

## Energie, pauza dintre tichete și notificări (v4.01)

**Pauza dintre tichetele unei liste** nu mai e 5 s fix: Config → TICHETE → `PauzaIntreTicheteSec`, implicit **1** s
(0 = fără pauză, cel mult 60). Pe Panou vezi tot numărătoarea „urmatorul tichet … in 1 s”, iar OPREȘTE în pauză se
comportă ca înainte: tichetul terminat rămâne terminat.

**Energia (cât rulează robotul, inclusiv o listă întreagă).** Fără drepturi de administrator și fără să miște ferestre:
- ceasul Windows trece pe 1 ms: așteptările scurte ale robotului (ritmul SAP, ferestrele) durează cât le-a cerut, nu
  cam 15 ms fiecare;
- Excel și SAP Logon sunt scoase din economisirea de energie a Windows (pe baterie, Windows 11 încetinește programele
  din spate, iar Excel stă în spate cât SAP e în față);
- laptopul nu intră în sleep și ecranul nu se stinge.

La sfârșit, la OPREȘTE sau la o eroare, totul revine cum era. În Log, la START: „Energie: ceas 1 ms, fara sleep, Excel fara
economie de energie” și, la prima aducere a SAP în față, „SAP (proces …) scos din economia de energie”. Config → TIMPI DE
AȘTEPTARE → `EnergieRulare` = NU: ca până la v4.00.

**Notificări fără să-ți ia focusul.** Când o listă de tichete se termină sau se oprește (nu și când o oprești tu, cu
OPREȘTE sau mouse-ul în colț) și când SENTRY MODE pune pauză:
- butonul Excel din bara de jos clipește până deschizi Excel (SAP rămâne în față);
- primești un mail din Outlook, ca să-l vezi pe telefon: subiectul spune ce s-a întâmplat („Robot SAP: Lista terminata…”,
  „… lista oprita la pasul …”, „… SENTRY MODE pe pauza”), iar corpul are raportul listei sau motivul opririi.

Mailul pleacă la adresa ta din Outlook; altă adresă = Config → TICHETE → `NotificareMailCatre`. `NotificareMail` = NU:
doar clipește. Încearcă o dată din Panou → **⋯** → **Mail de proba (notificari)**. Dacă Outlook cere confirmare la
trimitere („A program is trying to send…”), spune-mi: în SENTRY MODE fereastra aceea ar aștepta un clic. Un mail care
nu pleacă ajunge doar în Log (Notificare), iar robotul merge mai departe.

**De verificat pe Windows:** Mail de proba; o listă de 2 tichete în **Test** (pauza de 1 s, mailul „Lista terminata” și
clipirea); pe baterie, același tichet EP1 ca înainte, cu rândul „Energie:” în Log.

## Ritmul SAP și pasul VERIFICA (v3.98)

Pe baterie, Windows încetinește procesorul și SAP GUI răspunde mai greu la taste. Până la v3.97 robotul trimitea tastele
unui pas la 10 ms una de alta (`PauzaTasteMs`), oricât de ocupat era SAP. În Log-ul din 01.12.2026 (v3.96, EP1),
rulările reușite și cele greșite arată la fel până la pasul 16: `CTRL+TAB*2 TAB` a plecat cât lista de istoric a SAP
(deschisă după Currency) încă se închidea, iar clientul a ajuns în SGL Ind / TType în loc de Account. Pauzele fixe nu
ajută aici: oricât de lungi, pe baterie pot fi prea scurte, iar pe priză doar lungesc rularea.

**Din v3.98 robotul ține ritmul SAP-ului, nu al ceasului.** După fiecare tastă care lucrează doar în ecran (TAB,
CTRL+TAB, SHIFT+TAB, CTRL+A, CTRL+V, URMATORUL și textul tastat), următoarea pleacă abia când:
- SAP a lucrat după tastă (procesorul firului SAP care primește tastele) și apoi a stat liniștit `LinisteTastaMs` (30 ms);
- fereastra din față nu s-a mai schimbat 30 ms (de ex. lista de istoric s-a închis);
- SAP răspunde imediat la un mesaj gol, deci e înapoi în bucla lui.

Pe priză asta înseamnă câteva zeci de ms pe tastă, deci rularea nu se lungește. Pe baterie robotul așteaptă cât îi trebuie
SAP-ului. Tastele care trimit ecranul la server (ENTER, F-urile, CTRL+S, săgețile) păstrează `PauzaTasteMs`, iar ecranul
următor e așteptat ca înainte.
- Cel mult `AsteptareTastaMaxMs` (3000 ms) pe tastă; apoi robotul merge mai departe și scrie în Log.
- Dacă Windows nu dă procesorul firului SAP, dacă SAP pare ocupat 3 taste la rând sau dacă procesorul nu arată nimic după
  4 taste, robotul trece singur pe **ritmul simplu**: `PauzaTasteMs`, apoi fereastra din față stabilă 60 ms. Scrie asta o
  dată în Log.
- Ecranul nou, cu mouse-ul în altă parte: după TAB-uri și text robotul nu mai așteaptă tot `PauzaPasMs` (1 s), ci se uită
  la procesorul SAP („SAP liber, procesor” în Log).
- Din v4.00, după TAB-uri și text ecranul trebuie să stea nemișcat doar `LinisteEcranLocalMs` (100 ms), nu
  `LinisteEcranMs` (300 ms), cu procesorul SAP liniștit („… dupa taste locale” în Log). La toate sistemele.

**Pasul VERIFICA** (Fereastra SAP sau POPUP) citește câmpul în care e cursorul (Ctrl+A, Ctrl+C) și îl compară cu
Valoare, de ex. `{F:Customer Number}`:
- aceeași valoare: merge mai departe;
- doar începutul valorii (litere pierdute): o scrie din nou și citește iar;
- altceva: se uită în câmpul de dinainte (SAP poate sări singur mai departe când valoarea umple câmpul) și, dacă e acolo,
  întoarce cursorul;
- altfel, cu `|RELUARE:<bloc>` la sfârșit (de ex. `{F:Customer Number}|RELUARE:F-22`): iese din tranzacție fără
  salvare (`/n`) și reia blocul de la început, **o singură dată**, cu liniștea dintre taste triplată (cel puțin 100 ms)
  până la tichetul următor;
- a doua oară, sau fără RELUARE: **oprire înainte de ENTER**, fără nimic salvat în SAP (într-o listă, tichetul următor).

Textul pe care îl aveai în clipboard se pune la loc. VERIFICA vede valoarea din câmpul cu cursorul, nu numele câmpului:
o valoare ajunsă întreagă într-un câmp lung greșit trece de VERIFICA, dar atunci SAP se oprește la ENTER (contul lipsește)
și robotul cu el, tot fără nimic salvat. Blocul de reluat poate avea doar pași de navigare în SAP (TASTE, TEXT,
așteptări, DACA, PAUZA, VERIFICA), fără Creeaza, WEB, tichete sau fișiere; **Verifică pașii** îți spune dacă nu e așa.
Pune VERIFICA înainte de un ENTER, nu înainte de URMATORUL: VERIFICA închide lista de istoric, deci SAP nu mai sare
singur în câmpul următor.

**EP1:** **pasul 18** din `Pasi_EP1` (Nr 16 în fișierul pașilor) e acum `VERIFICA` cu
`{F:Customer Number}|RELUARE:F-22`, în locul pauzei de 1 s dinainte de ENTER. Pauzele adăugate de tine în `Pasi_EP1`
nu mai trebuie: la **Importă din versiunea veche**, pașii EP1 livrați îi înlocuiesc pe cei vechi.

**În Log:**
- la START: `ritm SAP: dupa fiecare TAB / text astept ca SAP sa termine (...); liniste 30 ms, cel mult 3000 ms pe tasta`;
- după un pas cu o așteptare de peste 0,25 s: `ritm SAP: 3 taste, cel mai lung 1.20 s (dupa CTRL+TAB)`;
- la VERIFICA: `VERIFICA: campul are '...'`, sau ce a găsit în câmp și ce a făcut (scris din nou, reluare, oprire).

**Config, TIMPI DE AȘTEPTARE:** `RitmSap` (DA; NU = ca până la v3.97), `LinisteTastaMs` (30; mărește la 60 dacă SAP
tot pierde câmpuri), `AsteptareTastaMaxMs` (3000), `LinisteEcranLocalMs` (100, din v4.00; 0 = ca până la v3.100).

Cel mai sigur rămâne tot **SAP GUI → Options → Local Data → History → Off**: fără lista de istoric, tastele nu mai au
ce aștepta.

## Panoul nou „Pupitru” (v3.42)

La prima deschidere a v3.42 (după **Enable Content**) Panoul se desenează singur. E întunecat și **nu mai derulează**:
se rearanjează după mărimea ferestrei Excel, ca să încapă pe jumătate sau pe un sfert de ecran, lângă SAP. Cu
macro-urile oprite vezi doar ecranul „Apasa Enable Content”.

**Cum se așază, după fereastră:**
- **Lată** (ecran întreg; ½ pe monitorul 2K): în stânga starea, butoanele și rezultatele recente; în dreapta configurarea.
- **O coloană** (½ pe laptop): bara de sus, starea, butoanele, configurarea întreagă (sau rezumatul ei, dacă nu e loc).
- **Joasă și lată** (¼ de ecran): starea în stânga, PORNEȘTE și OPREȘTE unul sub altul în dreapta, rezumatul dedesubt.
- **Mică**: starea compactă, butoanele, rezumatul. **Foarte joasă**: o singură bandă cu starea și ▶ / ■.

Când configurarea nu încape, vezi un rând: `RULARE  S4 · Tichete · Test · 7/7 blocuri   Modifica ▾`.
**Modifica ▾** o deschide (pe ferestrele mici ia locul stării, cu **← Inapoi**); **Restrange ▴** o strânge la loc.
PORNEȘTE și OPREȘTE rămân mereu la vedere.

**Starea (sus, mare):**
- un cuvânt colorat: **Pregatit** (gri), **Ruleaza** (albastru), **Test oprit** (albastru: Testul s-a oprit normal
  înaintea pasului care creează documente), **Oprit la pasul N** (roșu), **Gata** (verde);
- dedesubt, ce face robotul acum: pasul și acțiunea; la o așteptare, `astept "Save As" · 12 s din 30`;
  după o oprire, motivul;
- **bara pe blocuri**: câte un segment pentru fiecare bloc care rulează, umplut pe măsură ce merg pașii (roșu unde
  s-a oprit, verde la Gata), cu „Pasul 31 din 54” și blocul curent dedesubt;
- **Comenzi, Facturi, Tichet** (✔ după închiderea tichetului); înainte de rulare, cele ale fișierului ales, cu
  „Ultima rulare · azi 11:20”;
- timpul rulării, sus în dreapta; rândul **Atenție** (chihlimbar) doar când are ceva de spus.

**Butoanele – unul singur e plin: cel de apăsat acum.**
- Pregătit / Gata: **▶ PORNESTE** (verde în Test; chihlimbar cu text închis în Real). OPRESTE e estompat.
- Rulează: **■ OPRESTE** roșu; dedesubt „Oprire: tasta Pause sau mouse-ul in coltul stanga-sus.”
- Oprit: **▶ Continua de la pasul N**, cu N deja completat (pasul la care s-a oprit); **alt pas...** cere alt număr.
  Confirmarea de dinainte (fișierul, tichetul, comenzile din Rezultate) rămâne. PORNESTE devine un buton cu contur.
- **Alte moduri ▾**: Pași la 5 s, Rulare cu poze, Continuă de la un pas...
- În **Real**: eticheta REAL și o linie chihlimbar sub bara de sus, iar sub butoane „⚠ Mod REAL: creeaza comenzi si
  facturi in SAP.” Din v3.46 trecerea pe Real se face fără întrebare (avertismentele rămân pe Panou).

**Configurarea** (blocată cât rulează; în Oprit și după Gata se poate schimba, de ex. Test → Real înainte de Continuă):
Sistem; **Sursa: Tichete | Fisiere** (fostele Process tickets / files mode); Fișier (Ultimul | Aleg eu, Alege..., ↻,
Downloads, Șablon fișier, apoi numele, dosar · modificat · mărime și starea ✔ / ⚠ / ✖); **Mod: Test | Real**;
**Opreste**: „dupa toti pasii ✎” – un clic deschide o casetă cu numărul pasului
(0 = toți); **Blocuri**: ✔ rulează / ✖ sărit, un clic comută. Ce e ales are bifă ✔, nu doar culoare.

**Bara de sus:** ROBOT SAP și versiunea, sistemul și SID-ul (de ex. „S4 · PHL”), TEST / REAL, filele **Config · Pasi
· Log · Rezultate** (pe ferestrele înguste meniul **Foi ▾**), **⤢** (modul concentrare) și **⋯** (unelte: Învață
sistem nou, Învață SAP UI nou, Stop înregistrare, Teste, Golește Log, Pregătește foile, Refă panoul, Test ServiceNow,
Oprește msedgedriver,
Diagnostic aprobare, Măsoară fereastra, Licență; pe ferestrele mici și cele trei moduri). Jos, mic, linia de copyright.

**Modul concentrare (⤢, oprit la început):** cât ești pe Panou, ribbon-ul se strânge (rămân filele) și bara de formule
se ascunde. Revin cum erau când pleci de pe Panou, când treci în altă fereastră Excel, la închidere și, după o
închidere bruscă a Excel, la următoarea deschidere. Se pornește și se oprește din buton (Config: `ModConcentrare`).

**Ce s-a mutat față de v3.41:**

| Înainte | Acum |
|---|---|
| Căsuța „Oprește după pasul” | Configurare → Opreste → „dupa toti pasii ✎” (casetă) |
| Căsuța „Continuă de la pasul” + ▶ Continuă | după o oprire, **▶ Continua de la pasul N** (precompletat); „alt pas...” |
| Process tickets mode / Process files mode | Sursa: **Tichete / Fisiere** |
| Pași la 5 s, Rulare cu poze | **Alte moduri ▾** |
| Config, Pași, Log, Rezultate | filele din bara de sus (sau **Foi ▾**) |
| Unelte avansate (jos) | **⋯** din bara de sus |
| Stare „Acum”, „Ultima rulare”, contoarele | cardul stării, sus |

**De verificat la tine (Windows):**
1. Cele 5 ferestre: ½ și ¼ pe laptop, ½ și ¼ pe 2K, ecran întreg – nimic tăiat, nimic suprapus, fără derulare.
2. Cele 5 stări: Pregătit, Rulează (bara și pasul cresc), Test oprit, Oprit la pasul N (apoi Continuă precompletat), Gata.
3. Test și Real: culorile, eticheta, avertismentul.
4. O așteptare de fereastră: secundele cresc în rândul de detaliu.
5. Meniurile ⋯, Foi și Alte moduri; casetele „Opreste” și „alt pas...” (Cancel nu schimbă nimic).
6. Sursa Fișiere: rândul fișierului.
7. Modul concentrare pornit / oprit; ribbon-ul și bara de formule revin la plecarea de pe Panou și la închidere.
8. O rulare Real cap-coadă cu SAP în față: Panoul nu ia focusul, viteza nu scade.
9. O rulare pe Tichete în care formularul alege alt sistem: bara pe blocuri și etichetele ei se refac curat după descărcare.
10. ⤢ pornit, apoi oprit, pe o fereastră de ¼: Panoul se reașază în cel mult o secundă.
11. Dacă un text iese din formă sau un simbol apare ca pătrățel (de ex. ⤢ sau ⏸), trimite-mi o poză.

## Proba „Măsoară fereastra” (v3.41)

Ca pragurile Panoului să stea pe cifrele de pe calculatorul tău, nu pe estimări, proba **Masoara fereastra** (din v3.42
în meniul **⋯**) scrie în **Log** câteva rânduri „MASOARA FEREASTRA”. Nu atinge SAP și nu schimbă nimic în fișier.
Primit pe 20.11.2026, pe laptop: ecran întreg ~1424 × 737 pt (două coloane), ½ ~702 × 735 pt (o coloană, configurarea
întreagă), ¼ ~702 × 303 pt (starea în stânga, butoanele în dreapta). Meniul, ribbon-ul și registrul merg. La trecerea
de la ½ la ¼ (Win + ↑) Excel nu anunță redimensionarea, așa că Panoul își verifică mărimea o dată pe secundă cât e
foaia activă (doar fereastra; în rulare nu face nimic). Monitorul 2K nu e măsurat încă.

Pașii (câte un clic pe buton după fiecare așezare a ferestrei):
1. Pe laptop (1920×1200): Excel pe jumătatea stângă a ecranului (**Win + ←**), apasă butonul.
2. Tot pe laptop: Excel într-un sfert (**Win + ←**, apoi **Win + ↑**), apasă butonul.
3. Pe monitorul 2560×1440: la fel, pe jumătate și pe un sfert.
4. Trimite-mi Log-ul (o poză cu rândurile „MASOARA FEREASTRA” sau fișierul).

La fiecare apăsare apare pentru o clipă un meniu mic, „Proba - inchide meniul” (închide-l cu un clic pe el sau cu Esc),
iar ribbon-ul se strânge și se desface imediat: sunt verificările pentru meniurile și modul concentrare din Panoul nou.
La sfârșit apare mesajul „Am scris masuratoarea in Log.”. Dacă ribbon-ul rămâne strâns, îl desfaci cu **Ctrl + F1**.

## Credit note și butonul „Test ServiceNow” (v3.40)

**Credit note.** Tichetele cu *Service offering* de credit note nu au câmpul Invoice Numbers, ci **Credit Note Numbers**. La închidere, robotul citește tichetul: dacă Service offering conține „credit”, scrie numerele în câmpul de credit note, altfel în Invoice Numbers. În Log apare ce câmp a ales și ce câmpuri a găsit. Dacă e credit note și nu găsește câmpul, se oprește și îți spune să închizi tichetul de mână.

**Test ServiceNow** (Panou → ⋯ → Test ServiceNow) face o **închidere reală de probă**:
1. pornește Edge-ul robotului și verifică logarea;
2. găsește primul tău tichet Open și ți-l propune;
3. te întreabă **pe ce tichet** face proba (gol / Cancel = se oprește fără să scrie nimic) și cere confirmare;
4. descarcă formularul (doar pentru tichetul propus) și deschide pagina tichetului;
5. scrie **„1”** la Invoice Numbers sau Credit Note Numbers, comentariul „1” (îl vede și clientul) și Resolution notes „1”, apoi **Propose Solution → Submit**; așteaptă State = Resolved.

Tichetul rămâne Resolved: **îl redeschizi tu de mână**. Dacă Submit e refuzat (de ex. lipsește un câmp obligatoriu la credit note), testul se oprește și spune asta: trimite-mi o poză cu fereastra Propose Solution.

## Închiderea tichetului cu Propose Solution (v3.38)

ServiceNow nu lasă robotul să schimbe **State** prin API: câmpul e ignorat fără nicio eroare (v3.37 se oprea cu „State a rămas 10”). Acum închiderea merge așa:
1. prin API: **Invoice Numbers** și comentariul cu facturile, apoi **Resolution notes**;
2. în Edge-ul robotului: deschide tichetul, apasă **Propose Solution**, apoi **Submit** în fereastra ei (Resolution code „Solved”, Resolution notes deja completat; dacă e gol, îl completează cu facturile);
3. așteaptă până la 30 s ca State să devină **Resolved**; altfel se oprește și îți spune să verifici tichetul de mână.

Lista de tichete implicită (Config → `ServiceNowUrl`) e acum lista ta nouă: `…/list-id/00000000000000000000000000000001`.

În Panou, la **Stare**, rândurile „Acum” și „Ultima rulare” se măresc după lungimea mesajului, ca textul să încapă.

**v3.37 nu pornea în Excel** (o eroare de compilare în modulul EditorPasi). Folosește v3.38.

## Pașii colorați în timpul rulării (v3.37)

În foaia de pași a sistemului (de ex. `Pasi_S4`), coloana **Rulare** din dreapta tabelului arată ce s-a întâmplat cu fiecare pas, iar tot rândul se colorează:
- **galben – IN LUCRU**: pasul care se face acum;
- **verde – OK**: pas făcut;
- **gri – SARIT**: fereastră opțională care n-a apărut sau bloc DACA gol;
- **albastru – STOP TEST**: în modul Test, robotul s-a oprit înaintea pasului care creează documente;
- **roșu – OPRIT**: pasul la care s-a blocat robotul. Rămâne roșu până la rularea următoare, ca să știi de unde continui („Continuă de la pasul”).

La fiecare rulare nouă coloana se golește și culorile o iau de la capăt. Cât timp coloana e plină, culorile ei acoperă culorile obișnuite ale acțiunilor (TEXT albastru, EXPORT verde etc.).

**Panoul în Process tickets mode:** niciun sistem nu mai apare ales înainte de rulare, fiindcă sistemul îl alege formularul din tichet. În rulare, după descărcarea formularului, butonul sistemului ales se aprinde.

## Continuă de la pasul (v3.36)

După o oprire (eroare, OPREȘTE, o fereastră neașteptată), rularea poate continua **de la un pas ales până la sfârșit**, cu tot cu închiderea tichetului:
1. Rezolvă de mână în SAP ce a oprit robotul și lasă SAP **pe ecranul pasului** de la care continui (pașii de dinainte nu se mai fac).
2. În Panou apasă **▶ Continua de la pasul N** (din v3.42 N e deja completat: pasul la care s-a oprit) sau **alt pas...** pentru alt număr (de ex. 31). Modul (Test / Real) e cel ales în Panou.
3. Robotul îți arată înainte ce folosește și te întreabă dacă continui:
   - **fișierul**: în Process files mode, cel ales de mână în Panou; altfel (și mereu în Process tickets mode) fișierul ultimei rulări din foaia Rezultate;
   - **tichetul, comenzile și facturile**: din Rezultate, pentru acel fișier (cele de după ultimul tichet al fișierului);
   - la **închiderea tichetului** îl caută în ServiceNow după număr. Dacă fișierul nu are tichet în Rezultate, sau tichetul e deja închis (rândul **TICHET INCHIS** din Rezultate, scris la fiecare închidere reușită), nu închide niciun tichet.
- „Oprește după pasul” se respectă doar dacă e după pasul de la care continui; altfel rularea merge până la sfârșit.
- Nu poți continua de la un pas care ia un tichet nou sau așteaptă un fișier nou (blocul Tichet): pentru asta apasă PORNEȘTE.
- Clientul fiecărei comenzi nu e în Rezultate. Dacă exportul facturilor se face după continuare, ele rămân în ordinea din SAP, iar Log-ul spune asta.

## Rezultate

Foaia **Rezultate** are două vederi, care se comută din bara de sus. Fiecare încape pe jumătate de ecran, lângă SAP,
fără derulare la dreapta:
- **Rezumat** afișează ultimele 25 de rezultate, cu tichetul în prima coloană și ✔ la tichetele închise. Facturile unui tichet apar pe rânduri consecutive, în ordinea jurnalului. Fișierul, ultima activitate, sistemul și contoarele sunt pe primul rând al grupului. Fișierele procesate fără tichet sunt grupate după calea completă. Deasupra tabelului apar totalurile zilei.
- **Jurnal**: tabelul detaliat, un rând pe fiecare comandă, factură, tichet sau „DE VERIFICAT”: Ora · Sistem · Fișier de
  intrare · Tip · Număr / mesaj · Tichet, cu filtru și culori (roșu = DE VERIFICAT, albastru = factură, verde = comandă;
  din v3.77 text roșu la OPRIT și SARIT: tichetul oprit, cu detaliile opririi, sau sărit).
  Fișierul e aliniat la dreapta, ca într-o coloană îngustă să se vadă numele lui; mesajele lungi stau pe un rând (tot
  textul îl vezi când selectezi celula).

Butoanele: **⌂ Panou** · **Rezumat** / **Jurnal** (cea aleasă are ✔) · **⧉ Copiază facturile** · **↻ Reîmprospătează**.
- **⧉ Copiază facturile**: în Rezumat, selectează orice rând din grupul tichetului sau al fișierului și apasă; facturile lui ajung în clipboard, câte una
  pe rând (de ex. pentru un tichet închis de mână). În Jurnal butonul e estompat.
- Eticheta roșie **⚠ N de verificat** apare când în ultimele 7 zile sunt rânduri DE VERIFICAT (robotul s-a oprit după ce
  crease documente); un clic pe ea arată Jurnalul filtrat pe ele. După 7 zile fără probleme dispare.
- Trecerea pe Rezumat scoate filtrul Jurnalului (altfel ar ascunde rânduri din rezumat).

Pentru a vedea rezultatele anterioare în noul registru, folosește **Importă din versiunea veche**. La import, rezumatul asociază documentele cu marcajele TICHET din jurnalul vechi. Un jurnal fără marcaje de tichet permite doar gruparea după fișier.

**De verificat la tine (Windows):** pe ½ de ecran, ambele vederi fără derulare la dreapta; butoanele rămân la vedere în
ambele vederi; un filtru în Jurnal, apoi Rezumat (toate rândurile se văd); Copiază facturile (lipește într-un Notepad);
eticheta ⚠ (întreagă, pe ½ de ecran) și clicul pe ea; importul din v3.42 (Importă din versiunea veche): rezumatul se
umple; Jurnal filtrat cu ⚠, apoi o rulare din Panou: avertismentul „deja procesat” apare și niciun rând nu e suprascris
(robotul scoate singur filtrul înainte să citească sau să scrie); salvează și redeschide în vederea Jurnal: butoanele
sunt la locul lor.

## Facturile în ordinea comenzilor (v3.32)

VF04 facturează lista în ordinea **client (Sold-to), apoi comandă**, iar numerele de factură cresc în această ordine, nu în ordinea comenzilor din template (verificat pe rularea S4 din 18.11.2026: 25 de comenzi, 6 clienți, toate perechile comandă → factură se potrivesc). Din v3.32 robotul pune facturile **în ordinea comenzilor** peste tot: în tichet, în Log și în Rezultate.
- Exportul comenzilor citește și clientul: pasul EXPORT are a patra parte, coloana clientului: `{NUME_FISIER}_ORDERS_{STAMP};B;COMENZI;Customer` (la S4, prima coloană „Customer” = Sold-to).
- În Log apare „facturile în ordinea comenzilor: comandă -> factură, …”.
- **POE (v3.33):** la fel, cu clientul din exportul comenzilor: `…;SD Document;COMENZI;Sold-To Party|Sold-To Pt|Sold-to party|Customer`. Cu `|` dai mai multe nume posibile ale coloanei; robotul o ia pe prima care există în export.
- Dacă VF04 pune mai multe comenzi pe aceeași factură (alt număr de facturi decât de comenzi), robotul nu poate face perechile: facturile rămân în ordinea din SAP și scrie asta în Log.
- **Dacă la „Importă din versiunea veche” îți păstrezi pașii S4**, adaugă de mână `;Customer` la sfârșitul valorii pasului EXPORT al comenzilor.

## Template-urile de mass upload: S4 și POE, fără învățare (v3.31)

Template-urile de **mass upload** se încarcă **întregi** în SAP (S4: `/RB4R/SD_SO_CR`, foaia **Upload_file**; POE: `/RB04/YP3_CMR_DMR_N`, foaia **Basic Testcase**), deci robotul nu citește din ele nicio celulă și nu trebuie să le „învețe”:
- **S4:** template-ul S4 (de ex. `UK_Template_S4_EN…`) e recunoscut după capul de tabel din foaia **Upload_file** → sistemul **S4** (PHL). Până la v3.30 un fișier necunoscut rămânea pe sistemul activ: după o rulare POE, un template S4 ar fi pornit cu pașii POE.
- **POE:** template-ul POE 947W mass request, după foaia **Request** → sistemul **POE**.
- Dacă un template **diferă puțin** de cel cunoscut (alte coloane, altă versiune), robotul nu mai cere „Șablon fișier”: la sistemele de mass upload (fără pași `{F:…}`) îl ia pe sistemul lui. În Panou scrie „Template de mass upload ca S4 -> sistemul S4”. La PT (formularul PPT, din care se citesc celule) varianta tot se învață.

## EP1 – facturile Spares, Chargeable și JackR_EP1 (v3.73)

La un tichet **Spares**, **Chargeable** sau **JackR_EP1** robotul face acum tot, în **sistemul EP1** (foaia **Pasi_EP1**; formularele Spares, Chargeable și JackR_EP1 sunt legate de EP1 în foaia Sabloane). Formularele intercompany HC Central Charge (fără TVA, mai multe pe un tichet) au secțiunea lor, „EP1 – Intercompany_EP1” (v3.85):

**Monedă străină / `Amount in LC` (v3.58):** în F-22 pe Company Code `5570` (monedă locală `GBP`), când moneda din formular este alta decât `GBP` (de ex. `EUR`), SAP schimbă navigarea pe antet și afișează câmpul **Amount in LC** lângă Amount. Robotul adaptează automat tastele din `Pasi_EP1` după `{F:Currency}`:
- **pasul 16** (*Header Data* → Account): `GBP` → `CTRL+TAB*2 TAB`, altă monedă → **`TAB*9`**;
- **pașii 21 și 32** (Item 1 → Tax Amount, Item 2 → Tax Code): `GBP` → `TAB`, altă monedă → **`TAB*2`**.

**Chargeable pe EP1 (v3.57):**
- Formularul **Chargeable** (*Invoice Request Form*, foaia `Sheet1`) vine gata învățat și curățat în foaia `Sabloane`, cu **MOBIL** (recunoaște formularul chiar dacă rândurile sunt deplasate) și cu căutare în celulele alăturate (`D..J`) dacă *Contact*, *Text/Description* sau *SAP Text* nu sunt exact pe celula obișnuită.
- **PO în F-22 (Item 1 și Item 2):** se scrie cu prefixul `PO: ` (ca la Spares). Robotul extrage PO-ul din *Text/Description* (`4000029786 / Quote 014` → `4000029786`, `po PO206944` → `206944`, `PURCHASE ORDER: NCA2859` → `NCA2859`, `PO 4504277122` → `4504277122`, `Customer reference TM00369` → `TM00369`). Dacă textul nu are un PO clar, robotul **te întreabă înainte de SAP** printr-o casetă (`InputBox`) în care îți arată descrierea. *Cost Centre* nu se introduce în SAP.
- **Textul de corespondență (Document Texts → Correspondence):** exact 3 rânduri (fără *Please see the breakdown attached below*):
  1. `FTAO: <Contact Name/Reference No>`
  2. `<Text/Description to be entered on Invoice>`
  3. `<SAP Text> <cod SAP>` (de ex. `INB Chargeable 0T010000130009702S`).
- **Factura PDF din Outlook (`<nr>.pdf`):** rămâne doar PDF-ul facturii primit prin Outlook (formularul Chargeable nu are tabel de produse).
- **Binder-ul și numărul facturii:** se face tot binder-ul din atașamentele tichetului, cu formularul pe pagina 1 (tipărit doar pe zona `A1:J65`, fără tabelele din dreapta), iar la `BINDER_FINAL` numărul facturii se scrie în căsuța **Invoice Number** (`F6:I6`), cu **negru îngroșat**.
- **Dosarele redenumite (comune pentru Spares și Chargeable pe EP1):** `DosarSpares` → **`Dosar3rdPartyHCGB`**, `DosarShareSpares` → **`DosarShare3rdPartyHCGB`** (în Panou → `⋯`: *Dosar 3rdPartyHCGB...* și *Dosar share 3rdPartyHCGB...*). La **Importă din versiunea veche**, valorile vechi se mută automat pe numele noi.

**Spares pe EP1 (v3.48–v3.56):**
1. **Binder-ul** (ca în v3.47), apoi verifică formularul **înainte de SAP**: un tichet de **credit note** pe EP1 se oprește aici („credit note-ul EP1 nu e încă învățat”; F-27 îl învățăm când îmi trimiți o înregistrare); **codul de TVA** se calculează din VAT / Net: 20% → **O3**, 23% → **S1**, 0% → robotul te **întreabă A4 sau A0** (documente intercompany), alt procent → oprire („fă-l de mână”, de ex. Z9).
2. **F-22**: antetul (data de azi, 5570, luna curentă, moneda, clientul), **Item 1** (Gross, VAT, `PO: <PO>`, PstKy 50, General Ledger Code), **Item 2** (Net, codul de TVA, același text). Sumele intră cu punct, fără separator de mii (`56763.54`).
3. **Credit limit**: dacă după ENTER la Item 1 ecranul rămâne „Add Customer Item” (suma nu e încă aprobată), robotul **nu** apasă ENTER: iese din F-22 fără Save (F3, „Exit Editing” → Yes) la SAP Easy Access, pune tichetul pe **Awaiting Info** cu comentariul `Amount not approved yet. Waiting for approval`, scrie rândul **CREDIT LIMIT** în Rezultate și se oprește cu mesaj. Dacă ServiceNow nu primește starea prin API, mesajul îți spune să muți tichetul de mână.
4. **Textul de corespondență** (Extras → Document Texts → Correspondence) se lipește din formular: `FTAO: <Contact>`, `PO: <PO>`, `Industrial <General Text> boiler spares invoices`, tabelul produselor (**doar până la 5 produse**, cu Freight / Packing când au valoare, sumele ca `£ 1.149,96`) și `Please see the breakdown attached below`. Peste 5 produse: textul scurt, iar tabelul merge ca PDF după factură.
5. **ZINV** (Environment → Correspondence), **Simulate**, **Post** (pasul cu Creeaza = FACTURA: în **Test** robotul se oprește înainte), apoi **FB03** citește numărul documentului (rândul FACTURA din Rezultate).
6. **F.61** doar pentru documentul robotului (Document number = factura citită), Output Parameters `OMS_PDF-2-MAIL`.
7. **PDF-ul facturii din Outlook** (Outlook **clasic**, Inbox-ul implicit): robotul așteaptă mailul „OMS Print-to-File Result” de la „VPSX Oms-prod” (cel mult `MailFacturaMin` minute, implicit 10), verifică cu Python că PDF-ul are **numărul documentului** (mailurile colegilor au alte numere) și îl salvează ca **`<număr>.pdf`** în dosarul tichetului. Indiferent de numărul de produse, tabelul complet din formular (fără rândurile goale) vine după factură, în același PDF. Dacă exportul sau unirea eșuează, copia anterioară este păstrată. Reia de la **FACTURA_MAIL** pentru a reconstrui PDF-ul din factura primită prin Outlook.
8. **Binder-ul final**: numărul documentului în **G6** pe formular (roșu, sub „Account number on SAP”), iar prima pagină din Binder1.pdf e înlocuită → **`<număr>_<tichet>.pdf`** (Binder1.pdf dispare).
9. **Închiderea tichetului** cere ambele PDF-uri locale. Robotul atașează factura și binder-ul înainte de Propose Solution. La reluare compară conținutul atașamentelor cu fișierele locale. Dacă găsește o versiune diferită, oprește închiderea și indică fișierul de verificat. Dacă un PDF lipsește sau este gol, refă fișierul și reia închiderea. La un conflict de conținut, verifică și înlocuiește manual atașamentul de pe tichet cu PDF-ul corect înainte să reiei închiderea.
10. **Copia pe share**: dosarul tichetului se copiază în dosarul echipei, în `<an>\<LL. Luna>\` (de ex. `2026\11. November\`, create dacă lipsesc). Dosarul îl alegi din Panou → **⋯ → Dosar share 3rdPartyHCGB...** (Config `DosarShare3rdPartyHCGB`, presetat într-un registru nou cu dosarul echipei; gol = nu se copiază, iar Log-ul primește un rând BINDER). O copie care nu merge (rețea, drepturi) apare în Log ca rând BINDER; tichetul e deja închis.

**Formulare cu tabelul mai lung** (v3.49): subsolul (Grand Total, Currency … General Text) poate fi mutat oricât mai jos, până pe la rândul 1000; robotul îl găsește după etichete. Peste 5 produse, SAP primește textul scurt. PDF-ul facturii include tabelul complet pentru orice număr de produse.

**Formulare completate pe lângă câmpuri** (v3.50): dacă **Purchase Order Number** e gol, robotul caută în subsol (de la Contact până la câteva rânduri sub General Text) o celulă care începe cu „PO” și ia numărul fără prefix (`PO 93460` → în SAP `PO: 93460`, ca de mână); un PO completat cu prefix în câmpul lui se scrie la fel. Dacă **General Text** e gol, ia singurul alt text din subsol. În Log, rândurile **Formular** spun de unde a luat fiecare valoare. Niciun „PO …” sau mai multe → oprire înainte de SAP („Purchase Order Number e gol”), iar în Log scrie ce a văzut.
**Rândul „Industrial … boiler spares invoices”**: General Text intră doar când e un cod scurt (2–6 litere, de ex. `INB`); o descriere (de ex. „Calder Critical Spares (Missed part)”) sau nimic → `Industrial INB boiler spares invoices`.

**Numele dosarului** (pe laptop și pe share) are suma fără simbol: `AFC0003190 INB Spares … 013 498.00 GBP` (`£498.00` → `498.00 GBP`, `€592.00` → `592.00 EUR`).

**Verificat la prima rulare (21.11.2026)**, Real, pe un tichet Spares cu 20 de produse: F-22 (Text la Item 1 = pasul 24), Extras → Document Texts (pasul 46, `ALT+A DOWN*5 ENTER` din v3.51), ZINV (pasul 54), F.61 cu numărul în Document number (pasul 72), PDF-ul din Outlook (un mail mai vechi, al altei facturi, a fost sărit), binder-ul final și închiderea tichetului cu cele două PDF-uri. Fereastra „Information” de după F8 nu apare mereu: din v3.51 pasul 75 e opțional. Numerele pașilor sunt cele de azi din foaia `Pasi_EP1` (v3.85: Item 2 are acum blocurile pentru intercompany, deci pașii de după el au crescut cu 9).
Rămân **DE CONFIRMAT** (numerele din foaia `Pasi_EP1`):
- **pasul 30**: la credit limit, „Exit Editing” → Yes cu ENTER (se vede doar la un tichet cu suma neaprobată);
- **pasul 49**: textul lipit în editor păstrează rândurile (uită-te în PDF-ul facturii: FTAO, PO, Industrial … și Please see … pe rânduri separate);
- **pasul 41** (Intercompany_EP1 cu Cost Centre, v3.86): în **Test cu pași**, verifică dacă după `TAB*13` cursorul este în Text la Item 2, înainte de tastarea PO-ului;
- **pasul 43** (Intercompany_EP1 fără Cost Centre, v3.85): verifică dacă `CTRL+TAB SHIFT+TAB*2` ajunge în Text direct din Business Area.

**Reluarea**: o oprire după Post (de ex. mailul n-a venit în timp) scrie DE VERIFICAT; cu **Continuă de la pasul** (de ex. 81, FACTURA_MAIL) robotul nu reface factura: ia numărul din Rezultate și continuă.

**JackR_EP1 pe EP1 (v3.73):**
- Formularul **JackR_EP1** (*VO Invoice Request Form*, foile `Invoice` și `Credit`, etichetele în coloana B, valorile în C) vine gata învățat în foaia `Sabloane`, legat de **EP1**. Are binder, atașarea PDF-urilor la tichet și copia pe share, ca Spares și Chargeable.
- **Înainte de binder și de SAP** robotul verifică formularul. Se oprește (într-o listă de tichete sare la următorul și îl trece în raportul de la final) când:
  - e completată **doar foaia Credit**: e un credit note (F-27), încă neautomatizat pe EP1, deci îl faci de mână, cu binder-ul;
  - sunt completate **ambele foi**, Invoice și Credit: robotul nu știe ce document să facă;
  - **moneda** nu e £, €, $ sau un cod de 3 litere. Simbolurile intră în SAP ca `GBP`, `EUR`, `USD`;
  - **Net + VAT nu dă Gross** (toleranță 0,01).
- **PO-ul** se ia din *Contact Name/Reference No* (C19), de ex. `FAO <nume> / Purchase Order: <număr>`. Dacă acolo nu e un PO clar, robotul te întreabă înainte de SAP, ca la Chargeable. Într-o listă de tichete nu întreabă: sare tichetul.
- **F-22, Text la Item 1 și Item 2** (pașii 24 și 44 din `Pasi_EP1`): `Purchase Order: <număr>`. La Spares și Chargeable rămâne `PO: <număr>`.
- *Cost Centre* (C21) nu se introduce în SAP (la JackR_EP1; la Intercompany_EP1 da, vezi secțiunea lui). Bifele EU din formular sunt ignorate.
- **Textul de corespondență:** rândul *Contact Name/Reference No* (C19) exact cum e scris, apoi rândurile completate din *Text/description to be entered on invoice* (C30–C35), fiecare pe rândul lui. Fără FTAO și fără *Please see...*.
- **Factura PDF din Outlook (`<nr>.pdf`):** doar factura, ca la Chargeable.
- **Binder-ul:** formularul pe pagina 1, apoi checklist-ul și celelalte PDF-uri. Din formular intră doar foaia completată (Invoice), pe o pagină; foaia goală nu intră. La `BINDER_FINAL` numărul facturii se scrie în **C3** (lângă *Invoice Number (finance only)*), cu negru. Numele rămâne `<număr>_<tichet>.pdf`.

## EP1 – ContractsTeam_EP1: formularul Contracts Team, UK / ROI (v3.96)

Formularul echipei **Contracts Team** (*VO Invoice Request Form*, foile `Invoice` și `Credit`, cu *DCS for Boilers
installed in UK / ROI*, de ex. re-claim-urile către instalatori) seamănă cu JackR_EP1, dar are altă etichetă la VAT
(`VAT (UK @ 20% ROI @ 23%)`) și rândurile UK / ROI / *Any other details*. Robotul îl recunoaște ca **ContractsTeam_EP1**
(foaia `Sabloane`, legat de **EP1**). Are binder, atașarea PDF-urilor la tichet și copia pe share, ca JackR_EP1.

**Ce ia robotul și de unde (regulile tale din 01.12.2026):**
- **Moneda** din semnul sumelor **Net / VAT / Gross** (formatul celulelor C25–C27): `£` → `GBP`, `€` → `EUR`. C24
  (*Amount*) rămâne de obicei cu textul din template, „£ or €”, și nu contează.
- **Contul G/L** după monedă, nu din C20 (care are de obicei textul din template, „GB 1222100065/IE 1222100067”):
  **GBP → 1222100065**, **EUR → 1222100067**.
- **Fără PO:** la **Text** pe Item 1 și Item 2 din F-22 (pașii 24 și 44 din `Pasi_EP1`) robotul scrie *Any other
  details* (**C41**), de ex. `2026 Mar 117000001 re-claim re. <serial>`. Câmpul Text din SAP are **50 de caractere**;
  robotul scrie cel mult **49** (din v3.99: la 50 caseta se umple, SAP sare singur în PstKy și tastele de după ajung
  în SGL Ind / TType). Textul întreg ajunge în corespondență.
- **Textul de corespondență:** *Contact Name/Reference No* (C19), rândurile completate din C30–C35, apoi C41 pe rândul lui.
- **Clientul** din C8 (*Account Number*), Net / VAT / Gross din C25–C27, codul TVA din procent (20% → O3, 23% → S1).
  *Cost Centre* (C21) nu se introduce. Numărul facturii intră în **C3** la `BINDER_FINAL`, ca la JackR_EP1.
- **Account number din Description (v3.97):** requesterul scrie uneori contul și în *Description*-ul tichetului (de ex.
  `Account no. 31000123`; robotul recunoaște și *Account number*, *Acc No*, *A/C no*, *Customer number*). Robotul citește
  Description-ul după ce recunoaște formularul, înainte de aprobare, binder și SAP:
  - fără cont în Description: factura se face pe contul din formular (C8);
  - același cont ca în C8 (zerourile din față nu contează): merge mai departe;
  - **alt cont decât C8** sau **mai multe conturi** în Description: oprire, cu ambele numere în mesaj și în Log; într-o
    listă de tichete, tichetul rămâne nerezolvat și robotul trece la următorul;
  - C8 gol (sau fără număr) și cont în Description: factura se face pe contul din Description.

**Oprire înainte de SAP** (într-o listă de tichete, tichetul e sărit și apare în raportul de la final): nicio monedă
recunoscută la Net / VAT / Gross (nici în C24), altă monedă decât GBP / EUR, *Any other details* (C41) gol, doar foaia
Credit completată sau ambele foi, Net + VAT diferit de Gross, un Account number în Description-ul tichetului diferit de
C8 (sau mai multe).

## EP1 – Intercompany_EP1: HC Central Charge, fără TVA (v3.85)

Formularele **HC Central Charge** (*VO Invoice Request Form*, de ex. CRM Support, OneCRM, PDM MDM, S4HANNA, PTS and
Others) sunt intercompany: au doar suma în **C24** (Amount, cu formatul monedei, de ex. `£`), iar Net / VAT / Gross
sunt goale. Robotul le recunoaște ca **Intercompany_EP1** (foaia `Sabloane`, legat de **EP1**, cu **MOBIL**). Un formular
JackR_EP1 obișnuit (cu Net / VAT / Gross) rămâne JackR_EP1.

**Ce ia robotul și de unde:**
- **Suma**: C24 → Net = Gross = C24, VAT = 0. **Moneda** din formatul celulei C24 (`£` → `GBP`, `€` → `EUR`).
- **Clientul** (Account în F-22): din **Description**-ul tichetului (`Customer number: 36000001`). Dacă lipsește de
  acolo, din C8; dacă lipsește și din C8, robotul te întreabă înainte de SAP (într-o listă de tichete, tichetul se sare).
  Un client din Description diferit de cel din C8 oprește tichetul înainte de SAP.
- **PO-ul**: din rândul din Description care se potrivește cu textul din **C3** al formularului (de ex.
  `PO8700000154 SLA HCGB CRM Support 2026` → `8700000154`), nu din C30. Un rând care nu se potrivește cu niciun
  formular, același rând pentru două formulare sau mai multe rânduri PO decât formulare opresc tichetul înainte de SAP.
  Fără Description (rulare pe un fișier), robotul cere PO-ul ca la JackR_EP1.
- **Codul de TVA** la Item 2: **A4** (Config `CodTvaIntercompany`, coloana EP1).
- **Business Area și Cost Center** la Item 2: cu **Cost Centre** completat în C21, robotul pune Business Area **1090**
  (Config `BusinessAreaIntercompany`) și Cost Center = C21. Cu C21 gol, nu le completează pe niciunul.
- **Text la Item 1 și Item 2**: `PO: <număr>` (PO-ul din Description). La Item 2 cu Cost Centre, din v3.86 robotul apasă `Tab` de 13 ori după ce completează Cost Center.
- **Textul de corespondență**: rândul C19 (*Contact Name/Reference No*), apoi **rândul întreg din Description** al
  formularului (`PO8700000154 SLA HCGB CRM Support 2026`), apoi rândurile completate din C31–C35.
- **Anexa facturii** (v3.87): captura tabelului din secțiunea *Text/description* a formularului. La `FACTURA_MAIL`, robotul
  adaugă captura ca ultima pagină în `<nr>.pdf`. Dacă lipsește captura, robotul oprește tichetul înainte de SAP și indică
  formularul în mesaj.

**Mai multe formulare pe un tichet** (Primary, Secondary, Tertiary Attachment): **o factură pe formular și un singur
binder**.
1. După descărcarea formularului principal, robotul citește Description-ul și atașamentele tichetului, descarcă și
   celelalte formulare Excel și le verifică pe toate **înainte de SAP** (o problemă la oricare = niciun formular nu
   intră în SAP).
2. F-22, ZINV, FB03, F.61 și PDF-ul din Outlook pentru primul formular; pasul **FORMULAR_URMATOR** (după FACTURA_MAIL)
   încarcă formularul următor și reia de la F-22. La ultimul formular merge mai departe.
3. **Binder-ul final**: fiecare formular primește numărul facturii lui în **C3**, în dreapta textului de acolo (cu
   negru), iar paginile formularelor (în ordinea din binder) înlocuiesc primele pagini din Binder1.pdf →
   **`<factura formularului principal>_<tichet>.pdf`**.
4. **Închiderea tichetului**: atașează toate facturile (`<nr>.pdf`) și binder-ul, apoi închide tichetul cu toate
   numerele de factură.
5. **Copia pe share** (v3.90): pentru Intercompany EP1 cu TVA 0%, dosarul complet al tichetului merge în
   `30_FACTURI+REQUESTS\<an>\<LL. Luna>\<tichet>`. Robotul găsește `30_FACTURI+REQUESTS` lângă folderul
   `80_3rd Party invoices` din `DosarShare3rdPartyHCGB`.

**De știut:**
- În **Test** robotul se oprește înainte de primul Post (CTRL+S), deci vezi doar primul formular în F-22; toate
  formularele sunt totuși verificate înainte de SAP (Log: „INTERCOMPANY: … formulare verificate”).
- **Continuă de la pasul** pe un tichet intercompany cu mai multe formulare se oprește înainte de binder și de
  închidere: robotul nu știe care formulare au deja factură. Termini de mână (facturile rămase, binder-ul, închiderea).
- Navigarea spre Text la Item 2 (pașii 41 și 43) rămâne **DE CONFIRMAT** la prima rulare intercompany.

## Instalare automată la PORNEȘTE (v3.92, în fundal din v3.93)

La prima apăsare pe **PORNEȘTE** pe un calculator (la fel la *Rulare cu poze*, *Pași la 5 s* și în SENTRY MODE),
robotul verifică ce îi trebuie pentru binder, factura EP1 și OCR: **pypdf**, **Pillow**, **extract-msg** și
**Tesseract OCR** cu limba engleză. Ce lipsește instalează singur, fără ferestre și fără drepturi de administrator:

- pachetele Python cu `pip install --user`, în același Python pe care îl pornește robotul (`py -3`), prin proxy-ul
  firmei. Robotul află proxy-ul singur din setarea Windows, ca în comanda PowerShell de la „Python pe laptop”.
- Tesseract 5.5.3 (instalatorul UB Mannheim, de pe pagina oficială Tesseract) în
  `%LOCALAPPDATA%\Programs\Tesseract-OCR`, doar pentru utilizatorul tău. Înainte să pornească instalatorul, robotul îi
  verifică suma SHA-256. Dacă suma nu se potrivește, nu îl pornește.

**În fundal (v3.93).** PORNEȘTE nu mai așteaptă verificarea și instalarea: Excel rămâne liber, iar rularea merge mai
departe imediat. În Log apare rândul „INSTALARE AUTOMATA: verific in fundal …”. Doar pașii care au nevoie de pachete
(OCR-ul JosefE_EP1, binder-ul, PDF-ul facturii EP1) așteaptă sfârșitul instalării. Cât așteaptă, rândul de detaliu din
Panou arată ce face, de exemplu „Instalare automata (o singura data), inainte de OCR formular scanat: descarc Tesseract
OCR: 12 din 25 MB... (40 s)”. **OPREȘTE** merge și atunci, iar instalarea continuă în fundal. Prima instalare durează de
obicei 1–3 minute (instalatorul Tesseract are ~25 MB). Instalarea se oprește singură după 14 minute.

**O singură dată pe calculator (v3.93).** După ce totul e instalat, robotul ține minte asta în fișierul
`%LOCALAPPDATA%\RobotSAP\dependinte.ok`. La deschiderile următoare ale registrului (și cu o versiune nouă a robotului)
nu mai verifică nimic. Dacă un pas găsește totuși ceva lipsă (de exemplu Tesseract a fost dezinstalat), robotul șterge
fișierul, iar următorul PORNEȘTE verifică și instalează din nou. Ca să forțezi o verificare, șterge fișierul.

**Jurnalul instalării (v3.93).** Fiecare etapă se scrie pe loc în `%LOCALAPPDATA%\RobotSAP\instalare.log`. Fișierul
rămâne și dacă închizi Excel din Task Manager, așa că îl poți trimite când ceva nu merge.

Dacă instalarea nu reușește (proxy cu parolă, site blocat, Python lipsă), robotul **nu se oprește**. Scrie în Log un rând
**INSTALARE AUTOMATA** cu ce lipsește, de ce și ce nu va merge (de exemplu „formularele scanate JosefE_EP1 (OCR)”). Rândul
apare când un pas așteaptă instalarea sau la următorul PORNEȘTE. Reîncearcă la următoarea deschidere a registrului.
Dacă un formular JosefE_EP1 nu se poate citi din cauza asta, mesajul OCR spune și ce n-a mers la instalare. Între timp
poți instala de mână („Python pe laptop” la binder și secțiunea JosefE_EP1). Python nu se instalează automat.

Config → TICHETE → `InstalareAutomata` = NU oprește verificarea și instalarea.

**De verificat la tine (Windows):** pe laptopul de serviciu apasă PORNEȘTE în **Test**. Excel trebuie să rămână liber,
iar Log-ul să aibă rândul „INSTALARE AUTOMATA: verific in fundal …”. După câteva minute, `instalare.log` arată ce s-a
instalat, iar `dependinte.ok` apare lângă el. Apoi încearcă un formular JosefE_EP1 în **Test**.

## EP1 – JosefE_EP1, cererea de facturare PDF (v3.91)

Robotul citește formularul *Invoice Request Form* scanat din `Primary Attachment`. OCR-ul local extrage de pe prima pagină
contul clientului, contul G/L, Cost Centre, contactul, moneda, sumele și descrierea. Dacă un câmp necesar e neclar sau
`Net + VAT` diferă de `Gross`, robotul oprește tichetul înainte de SAP și scrie motivul în Log.

- În F-22, Text la ambele linii vine din descrierea facturii (primele 49 de caractere; din v3.99, ca SAP să nu sară singur din caseta plină). Textul de corespondență include
  contactul și descrierea completă. Dacă formularul are Cost Centre, la Item 2 robotul completează **Business Area 1090**
  și Cost Center din PDF.
- Pentru Demo User B se aplică aprobarea existentă din ServiceNow. În binder, toate paginile scanului original vin primele,
  iar numărul facturii intră în numele binderului final. Factura și binderul se atașează ca la celelalte tichete EP1.
- Din v3.93, OCR-ul nu mai blochează Excel. Panoul arată etapa (de exemplu „OCR formular scanat: Tesseract citeste
  scanul (2480x3508 px) (12 s)”), iar **OPREȘTE** merge. Scanurile mari se micșorează la ~300 dpi înainte de OCR. Dacă
  OCR-ul nu termină în 2 minute, robotul îl oprește, iar tichetul se oprește înainte de SAP cu etapa la care a rămas.
  Log-ul spune în câte secunde s-a citit formularul.
- Din v3.94, un formular pe care OCR-ul nu-l poate citi nu mai blochează Excel (până atunci robotul intra într-o buclă
  fără sfârșit, „Not Responding”). Log-ul are rândul „OCR: formularul scanat nu s-a putut citi …” cu motivul, de exemplu
  „nu am identificat un singur camp Account Number”, iar tichetul se oprește înainte de SAP. Textul citit de Tesseract pe
  Windows (cu sfârșit de rând CRLF) se recunoaște acum. Etapele fiecărui OCR, fără câmpurile formularului, se scriu în
  `%LOCALAPPDATA%\RobotSAP\ocr.log`.
- Pe Windows, OCR-ul cere Tesseract cu limba engleză și Pillow în Python-ul robotului. Din v3.92, **PORNEȘTE** le
  instalează singur (secțiunea „Instalare automată la PORNEȘTE”). De mână: instalează
  [Tesseract cu limba engleză](https://tesseract-ocr.github.io/tessdoc/Installation.html#windows) și rulează
  `py -3 -m pip install --user Pillow`. Tesseract poate fi în `PATH`, în `Program Files\Tesseract-OCR` sau, instalat doar
  pentru tine, în `%LOCALAPPDATA%\Programs\Tesseract-OCR`.
- Pentru probă, poți alege scanul local în **Process files mode** cu **Test**. Pentru facturare în **Real**, pornește din
  tichetul ServiceNow, ca să se aplice aprobarea. Verificarea pe Windows începe în **Test**, înainte de Post.

## msedgedriver ascuns (v3.84)

Robotul pornește `msedgedriver.exe` **ascuns**: nu mai apare fereastra neagră (consola driverului) și nici butonul ei în
bara de jos. Driverul rulează în spate pe portul `DriverPort` (9515), iar robotul îl găsește și îl folosește ca înainte.
Edge-ul robotului rămâne vizibil.
- **Versiuni diferite** (după o actualizare a lui Edge): robotul oprește singur driverul vechi, ca să poți înlocui
  fișierul, și îți spune ce versiune să descarci. Până nu înlocuiești fișierul de la `EdgeDriverCale`, nu-l mai
  pornește (nici SENTRY MODE, la verificarea de la fiecare minut).
- **Oprire de mână:** Panou → ⋯ → **Oprește msedgedriver** (nu în timpul unei rulări). Edge-ul robotului rămâne deschis,
  iar la următorul tichet robotul pornește din nou driverul, ascuns. Merge și din Task Manager (`msedgedriver.exe`).
- Un driver pornit de o versiune mai veche a robotului (cu fereastra neagră) rămâne deschis până îl închizi o dată
  (fereastra lui sau **Oprește msedgedriver**); de la următoarea pornire e ascuns.

## Taburile din Workspace (v3.82)

ServiceNow ține deschis doar un număr limitat de taburi în Workspace. Înainte să deschidă un tichet, robotul închide în
Edge-ul lui taburile de tichete rămase deschise (butoanele „Close Tab”); rămân Home, List și tichetul la care lucrează.
Dacă un tab cere confirmare (de ex. are modificări nesalvate), robotul apasă doar **Cancel**: tabul rămâne deschis și
robotul merge mai departe. Log-ul scrie câte a închis („Workspace: am inchis 5 taburi vechi …”). Merge la orice tichet,
nu doar în SENTRY MODE. Config → TICHETE → `TichetInchideTaburi` = NU, dacă vrei să le lași deschise.

## SENTRY MODE (v3.80–v3.81)

SENTRY MODE ține robotul de pază pe tichete. Verifică legătura cu ServiceNow, citește listele tale și, din v3.81, în
modul **Real** ia singur tichetele tale Open și pe cele nealocate, unul câte unul. În modul **Test** doar citește.
Tichetele alocate altcuiva nu le atinge niciodată.

**Butonul.** Pe Panou, în modul Tichete, lângă OPREȘTE: „◎ SENTRY MODE”. Un clic deschide meniul lui (v3.81):
- **Pornește / Oprește SENTRY MODE** (sau **Reia**, când e pe pauză);
- câte un rând pentru fiecare listă din `SentryListe`, cu ✓ (pornită) sau ✗ (oprită) și numărul de tichete de la ultima
  citire. Un clic pe o listă o oprește sau o pornește: o listă oprită nu mai e citită și tichetele din ea nu mai sunt
  luate (un tichet care e și într-o listă pornită se ia în continuare). Alegerea rămâne în Config (`SentryListeOprite`);
- **Diagnostic Sentry**.

Pornit, butonul e albastru, cu „SENTRY activ” și ora ultimei verificări. Roșu („fără legătură”) înseamnă că Edge-ul robotului nu
răspunde, nu ești logat sau o listă nu se poate citi; Sentry reîncearcă singur la fiecare minut. Portocaliu („pauză”)
înseamnă că Sentry verifică în continuare, dar nu mai pornește tichete; un clic îl reia. Pe ferestrele mici butonul e în
meniul ⋯ (Pornește / Oprește SENTRY MODE). OPREȘTE oprește și Sentry. Când închizi registrul, Sentry se oprește; la
deschidere nu pornește singur.

**Cum ia tichetele (Real, v3.81).**
- Ordinea: cel mai vechi deschis primul, câte unul. După fiecare tichet citește din nou listele.
- Pornește un tichet doar dacă: ecranul nu e blocat (blocat, tastele nu ajung în SAP), nu ai atins mouse-ul sau tastatura
  de 2 minute (Config `SentryInactivMin`) și robotul nu e oprit la alt tichet (Continuă de la pasul / Continuă lista).
- Înainte de fiecare tichet apare un anunț de 15 s (Config `SentryAnuntSec`): **Da** = începe acum, **Nu** = amână 10
  minute, niciun clic = începe.
- Tichetele **nealocate** (New sau Open, fără nimeni): robotul recitește tichetul (dacă l-a luat între timp un coleg, îl
  lasă), apasă **Assign to me** pe pagina lui și așteaptă cel mult 30 s să devină al tău. Dacă rămâne New, îl procesează
  oricum (l-ai luat tu).
- Tichetul trece pe drumul obișnuit (formular, sistem, SAP, închidere), ca o listă de un tichet: o problemă îl sare și
  ajunge în Log și în Rezultate, fără ferestre de raport la sfârșit. Regulile de până acum rămân: tichetele redeschise
  și cele cu numere deja completate se sar, aprobarea EP1 merge ca înainte, un tichet care nu e Open se sare fără
  întrebare.
- Un tichet încercat nu se mai ia din nou până nu se schimbă ceva la el în ServiceNow (de ex. aprobat sau completat).
- Din v4.04, Sentry pregătește din timp cel mult 4 tichete din coadă, doar citire. Unul la care a găsit o problemă nu se
  ia (secțiunea „SENTRY pregătește din timp tichetele din coadă”).
- **Pauză:** după o oprire a rulării (de ex. OPREȘTE în timpul tichetului sau o eroare care cere omul) și după 3 tichete
  la rând cu probleme. Clic pe butonul portocaliu = reia. Din v4.01 Excel clipește în bara de jos și primești un mail
  (secțiunea „Energie, pauza dintre tichete și notificări”).

**Ce face.**
- La fiecare minut verifică Edge-ul robotului, driverul, sesiunea și logarea, și le repornește dacă lipsesc (ca la
  pornirea robotului). Cât e pornit, sesiunea ServiceNow nu expiră.
- La 2 minute citește listele din Config `SentryListe` și împarte tichetele: ale tale Open (de procesat), New sau Open
  fără nimeni alocat (nealocate, cer Assign to me), New ale tale, redeschise, ale colegilor și în altă stare.
- Cât robotul lucrează un tichet, verificările așteaptă. O verificare ține Excel ocupat câteva secunde.

**Listele.** Config → TICHETE → `SentryListe`: link-urile listelor din ServiceNow Workspace, câte unul pe rând. Vin
presetate cele două liste ale tale. Când lista are un filtru pus de tine (link-ul are `__state__`), robotul îl citește
direct din link. Altfel îl caută prin API, după id-ul listei. Dacă nu-l găsește, Log-ul îți spune: deschide lista, pune
un filtru (de ex. pe State) și copiază link-ul nou în `SentryListe`. Gol = lista din `ServiceNowUrl`.

**Log-ul (categoria Sentry).** START (cu modul: Test sau Real) și STOP, schimbările legăturii, prima căutare, tichetele
noi (de ex. „noi în liste: AFC… de procesat, AFC… nealocat”), de ce așteaptă („astept: ecranul e blocat”, „lucrezi la
calculator”), fiecare tichet pornit și rezultatul lui (REZOLVAT, APROBARE, PROBLEMA, OPRIT), pauzele și un rând „încă
activ” la 30 de minute. Verificările fără nicio schimbare nu se scriu.

**Diagnostic Sentry (meniul ⋯, doar citire).** Arată, pentru fiecare listă, de unde vine filtrul și câte tichete are
(compară cu numărul din ServiceNow), apoi tichetele pe categorii și ce ar face Sentry acum: modul, dacă ecranul e
blocat, de câte secunde nu ai atins mouse-ul și tastatura și care e următorul tichet. Dacă există un tichet nealocat,
îl deschide în Edge-ul robotului și scrie butoanele de pe pagina lui, fără niciun clic. Raportul ajunge în Log și în
`Downloads\RobotSAP-diagnostic-sentry.txt`.

**De verificat pe Windows (v3.81):**
1. În modul **Test**, pornește Sentry: Log-ul are „Mod Test: doar citesc” și niciun tichet nu e pornit.
2. Treci pe **Real**, pornește Sentry și lasă mouse-ul și tastatura 2 minute: apare anunțul de 15 s cu cel mai vechi
   tichet. Apasă **Nu**: Log-ul are „ai amanat tichetul … 10 minute”.
3. Lasă anunțul să treacă singur: robotul face tichetul ca de obicei; la sfârșit Log-ul are „tichetul …: REZOLVAT” (sau
   motivul), fără fereastră de raport, iar după câteva secunde Sentry citește din nou listele.
4. La un tichet nealocat: Log-ul are „Assign to me apasat” și „e acum al tau (stare …)”; în ServiceNow tichetul e
   alocat ție. Spune-mi starea pe care o vezi după Assign to me (New sau Open).
5. Apasă OPREȘTE în timpul unui tichet: rularea se oprește ca de obicei, iar butonul Sentry rămâne portocaliu (pauză).
6. Blochează ecranul (Win+L) cât Sentry e pornit: Log-ul are „astept: ecranul e blocat”, fără niciun tichet pornit.

## Siguranță la tichete și liste (v3.79)

v3.79 vine după auditul v3.78. Drumul normal rămâne același; se schimbă ce face robotul în situațiile neobișnuite.

**Factura altui tichet (cel mai important).** Dacă salvarea facturii nu reușește fără să apară vreo fereastră, SAP
propune în VF02 (PT) sau FB03 (EP1) numărul facturii de dinainte, adică al tichetului anterior. Robotul compară acum
orice factură sau comandă citită din SAP (și pe cele din exportul V.21) cu Rezultate. Dacă numărul e deja al altui
tichet, nu îl ia, scrie DE VERIFICAT și se oprește înainte să închidă tichetul: „FACTURA citita din SAP (…) e deja in
Rezultate la tichetul …”. Verifici în SAP ce s-a salvat.

**Tichete cu numere deja completate.** Un tichet care are deja ceva la *Sales Order Numbers*, *Invoice Numbers* sau
*Credit Note Numbers* în ServiceNow (de ex. trecut prin Awaiting Info și redeschis) nu se procesează: robotul nu
descarcă formularul și nu intră în SAP. În Log, în Rezultate (rândul **SARIT**) și în raportul listei apare: „Tichetul …
are deja numere in ServiceNow (…): nu il procesez. Verifica-l de mana”. Regula se aplică oricărui tichet care nu e
închis și are aceste câmpuri completate.

**OPREȘTE după un tichet terminat.** Dacă apeși OPREȘTE (sau Pause, ori mouse-ul în colț) în pauza dintre tichete (5 s
până la v4.00, din v4.01 `PauzaIntreTicheteSec`) sau în timp ce robotul închide tichetul, tichetul terminat rămâne terminat: nu mai primește DE VERIFICAT sau
OPRIT. **▶▶ Continua lista** pornește cu următorul tichet și nu sare nimic.

**Tichet deja procesat.** Întrebarea „Tichetul … apare deja în Rezultate ca procesat” vine acum imediat după ce robotul
recunoaște formularul, înainte de aprobarea ServiceNow și de binder (într-o listă, tichetul e sărit).

**EP1: verificare înainte de SAP.** La tichetele Spares, Chargeable și JackR_EP1, înainte de binder și de SAP, robotul
verifică Python cu pypdf, Outlook clasic și dosarul tichetelor. Dacă lipsește unul, se oprește înainte de SAP și îți
spune ce să instalezi sau să pornești. Dacă dosarul de pe share nu se vede, scrie doar o atenționare în Log.

**FACTURA_MAIL.** Robotul așteaptă în continuare mailul cu factura până la `MailFacturaMin` minute (implicit 10). Doar
dacă Python nu poate citi PDF-urile din mail (lipsește pypdf) se oprește imediat: „Python nu poate citi PDF-ul din mail
(lipseste pypdf)… reia cu Continua de la pasul FACTURA_MAIL”.

**Tichetele care nu sunt Open, într-o listă.** Întrebarea „Confirmi procesarea lui?” are acum 60 de secunde: dacă nu
apeși nimic, tichetul e sărit (ca la **Nu**), ca o listă nesupravegheată să nu stea pe loc.

**Raportul listei.** Raportul de la sfârșit intră și în Log și într-un fișier `Downloads\RobotSAP-raport-<data>.txt`.
Îl redeschizi din Panou → **⋯** → **Raportul ultimei liste**. Un raport lung apare scurtat în fereastră, cu trimitere la
fișier.

**Altele:**
- **Log-ul:** peste 20.000 de rânduri, cele mai vechi trec la pornire în `Downloads\Robot SAP Log arhiva\Log_<data>.txt`;
  rămân ultimele 5.000.
- **Copia text a Log-ului (v3.93):** fiecare rând din Log se scrie pe loc și în
  `Downloads\Robot SAP Log arhiva\Log_zilnic_<AAAALLZZ>.txt`, câte un fișier pe zi. Rămâne și dacă Excel se blochează
  și îl închizi din Task Manager, înainte să salvezi registrul.
- **Binder-ul:** la o rulare nouă pe același tichet, factura și binder-ul final puse de robot pe tichet
  (`<nr>.pdf`, `<nr>_<tichet>.pdf`) nu mai intră în Binder1.pdf.
- **Închiderea reluată** (Continuă de la pasul TICHET_INCHIDE): dacă numerele sunt deja pe tichet, robotul nu mai scrie
  încă o dată comentariul văzut de client.
- **Ceasul robotului** nu mai sare la miezul nopții (așteptările care trec de 00:00 nu mai dau timeout fals).
- **Config:** cheile nefolosite `PasCuPas` și `MarimeCalup` nu mai apar.

**De verificat la tine (Windows):** o listă de 2–3 tichete PT în Real, cu OPREȘTE în pauza dintre tichete (tichetul terminat nu
primește DE VERIFICAT / OPRIT, iar Continua lista pornește cu următorul); un tichet EP1 normal în Real (în Log apare
„VERIFICARE EP1 inainte de SAP: … OK”, din v3.100 doar la primul tichet din sesiune, iar FACTURA_MAIL merge ca înainte); un tichet cu Invoice Numbers completat
(trebuie sărit); Panou → ⋯ → Raportul ultimei liste după o listă.

## Liste de tichete: confirmare, aprobare, Continuă lista (v3.77)

**Tichetele care nu sunt Open.** Când robotul ia un tichet care nu e **Open** (de ex. **Awaiting Info** sau **New**), te
întreabă înainte de orice altceva: „Tichetul … are starea Awaiting Info, nu Open. Confirmi procesarea lui?”. Întrebarea
apare la fiecare astfel de tichet, și într-o listă.
- **Da**: îl procesează ca de obicei.
- **Nu** (butonul implicit): îl sare, fără să intre în SAP. Într-o listă trece la următorul tichet; în Rezultate apare
  rândul **SARIT**, iar în raportul de la final tichetul e la „Tichete cu probleme”.
- Lista **Toate tichetele?** ia oricum doar tichete Open, deci acolo nu întreabă.

**Clientul cere aprobare (PT, `Approval Framework: Notification`).** La unii clienți (de ex. cu preț schimbat manual)
SAP arată fereastra *Approval Framework: Notification* după **ALT+S B**. Robotul (din v4.09, cu comanda blocată și
Mark as Awaiting Info pe tichet: secțiunea „PT: comanda blocată la facturare, Mark as Awaiting Info pe tichet”):
1. așteaptă ca SAP să termine, apasă **TAB**, apoi **Enter** (din v4.09; până atunci doar Enter) și verifică că fereastra
   s-a închis. Dacă e tot deschisă, mai apasă Enter (de cel mult 3 ori). Dacă tot nu se închide, sau apare altă
   fereastră decât SAP Logon, se oprește și îți spune ce să verifici;
2. citește numărul comenzii salvate (din v4.09 din VF01 când comanda e blocată, altfel din **/nVA03**) și se întoarce la
   **SAP Easy Access**. Dacă numărul citit e comanda
   altui tichet din Rezultate, nu îl ia drept comanda acestui tichet: scrie **DE VERIFICAT** (comanda poate să nu se fi
   salvat);
3. nu facturează și nu închide tichetul (la comanda blocată, din v4.09, îl pune pe Awaiting Info; din v4.10 cu Mark as Awaiting Info). Scrie
   în Log și în Rezultate: „Clientul 100001 necesita aprobare: tichetul AFC… -> comanda …”, apoi trece la următorul
   tichet din listă;
4. la sfârșit, raportul listei are o parte separată, **NECESITA APROBARE – cere aprobarea în tichet**, cu fiecare
   tichet → comandă (client). La un singur tichet apare același mesaj la sfârșitul rulării. Cu el mergi în tichet și
   ceri aprobarea.

**Oprire într-o listă: ▶▶ Continua lista.** Dacă robotul se oprește la un tichet din listă (îl oprești tu, cu mouse-ul
în colțul stânga-sus sau cu tasta Pause, ori o eroare după ce s-au creat documente), mesajul de oprire îți spune câte
tichete au rămas. În Panou, sub **Continua de la pasul N**, apare butonul **▶▶ Continua lista cu AFC… (+n)** (pe
ferestrele mici: Panou → ⋯ → **Continua lista de tichete**).
- Un clic îți arată ce face și cere confirmarea. Tichetul oprit e sărit (rămâne de făcut de mână; în Rezultate primește
  rândul **SARIT**), iar robotul continuă cu tichetele rămase. Raportul de la final le cuprinde și pe cele de dinainte de
  oprire.
- Dacă ai terminat tichetul oprit cu **Continua de la pasul N**, butonul rămâne și după aceea: lista continuă, iar
  tichetul se numără rezolvat.
- Înainte de clic lasă SAP la **SAP Easy Access**, fără ferestre deschise peste el.
- **PORNESTE**, alt tichet ales sau **OPRESTE** după oprire renunță la lista oprită (butonul dispare).

**Ce se scrie pentru depanare.** La orice oprire pe un tichet și la orice tichet sărit dintr-o listă din cauza unei
probleme:
- în **Log**, liniile **DIAGNOSTIC**: tichetul, starea lui la preluare (Open, Awaiting Info…), locul în listă (de ex.
  2/5), titlul, pasul (numărul, blocul, acțiunea, fereastra), eroarea, documentele create până atunci (COMANDA, FACTURA),
  numerele comenzilor și facturilor, clientul, sistemul, modul (Test / Real), formularul și fereastra din față la oprire;
- în **Rezultate**, rândul **OPRIT** (text roșu): „Pas 83: motivul | stare tichet: … | documente create: … | comenzi: … |
  facturi: … | client: …”. În Test se scrie doar Log-ul.

**De verificat la tine (Windows):** o listă cu un tichet Awaiting Info (întrebarea, Nu → sărit, Da → procesat); tichetul
clientului cu aprobare (de ex. AFC0007883) în Real: fereastra se închide, comanda apare în raportul final la
„NECESITA APROBARE”; o listă de 3 tichete oprită de tine la al doilea, apoi **▶▶ Continua lista** (raportul final are toate
3 tichetele); liniile DIAGNOSTIC din Log și rândul OPRIT din Rezultate.

## Aprobarea ServiceNow și tichetele redeschise (v3.78, v3.83)

**Tichetele redeschise.** Un tichet care a fost **Resolved** și a revenit în **Open** (de ex. solicitantul a respins
soluția) nu se atinge: robotul nu descarcă formularul, nu intră în SAP și nu scrie nimic în ServiceNow. Îl recunoaște
după data rezolvării (`resolved_at`), care rămâne completată după redeschidere. În Log, în Rezultate (rândul **SARIT**) și
în raportul listei apare exact: **Reopened ticket by requester, check manually. Ticket skipped**. Într-o listă, robotul
trece la următorul tichet. La **Primul Open**, robotul îl sare și ia următorul tichet Open, iar Log-ul îl numește pe cel sărit.

**Aprobarea (Initiate Approval).** Se aplică tichetelor EP1 al căror **Internal User** din ServiceNow este unul din numele
din Config (`AprobareInternalUser`, coloana EP1). Din **v3.83** cheia e o listă: numele se despart cu `;` (de ex.
`Nume Unu; Nume Doi`), fără diferențe de litere mari sau spații. E presetată cu cele două Internal User-uri pe care le-ai
cerut: cel din v3.78 și cel adăugat pe 01.12.2026, cu același aprobator, același comentariu și aceeași întrebare Da/Nu
de 60 s. Pentru încă un nume îl adaugi la listă după `;`; gol = fără aprobare. La **Importă din versiunea veche**, lista
ta veche se unește cu cea nouă (fiecare nume o dată), deci nu pierzi niciun nume. Robotul citește aprobarea tichetului
din ServiceNow după ce recunoaște formularul, înainte de binder și de SAP:
- **Aprobat** (Approval: Approved): merge mai departe ca de obicei (binder, SAP, factura, închiderea).
- **Netrimis** (Not Yet Requested, tichet Open): apasă **Initiate Approval**, alege aprobatorul din Config
  (`AprobareApprover`), scrie comentariul (`AprobareComentariu`, cu numărul clientului din formular în locul lui
  `{CLIENT}`) și bifează **toate fișierele, pe toate paginile** listei. Apoi:
  - în **Real**, îți arată ce a completat și te întreabă **Da / Nu** (Config `ConfirmaAprobare` = DA), cu **60 de secunde**:
    dacă nu apeși nimic, trimite singur („Trimit automat in 60 s daca nu apesi nimic”). **Da** sau nimic = apasă
    **Request Approval**; **Nu** = închide fereastra cu X, fără trimitere. Log-ul spune dacă ai confirmat tu sau a trecut timpul;
  - în **Test**, completează fereastra și o închide cu X. Nu apasă niciodată Request Approval.

  Tichetul nu intră în SAP: în listă trece la următorul. Îl reiei după aprobare.
- **În așteptarea aprobării** (Requested, de obicei cu starea Awaiting Info): nu retrimite și nu intră în SAP. Un astfel
  de tichet care nu e Open se sare fără întrebarea pentru tichetele care nu sunt Open.
- **Respins** sau **neclar**: robotul se oprește înainte de SAP și îți spune să verifici de mână. Fără aprobare robotul nu
  intră niciodată în SAP.

Dacă robotul nu poate completa singur fereastra (de ex. lista Approvers nu răspunde), o lasă deschisă și te roagă să o
completezi tu: comentariul e în clipboard. **OK** = ai trimis; **Cancel** = robotul închide fereastra cu X și sare tichetul.
Un formular JackR_EP1 cu un Internal User care nu e în listă merge mai departe fără aprobare (scrie asta în Log).

**În raport:** la sfârșitul listei, partea **APROBARE SERVICENOW** arată fiecare tichet trimis la aprobare sau în
așteptare, separat de comenzile PT care cer aprobare în SAP. În Rezultate, rândul **SARIT** („Aprobare ServiceNow: …”).

**De verificat la tine (Windows):** întâi în **Test**, pe un tichet al Internal User-ului netrimis la aprobare: fereastra
se completează (aprobatorul, comentariul, toate fișierele) și se închide cu X. Apoi în **Real**, pe același tichet: Da →
tichetul apare cu aprobarea cerută. Un tichet aprobat trebuie să meargă în SAP, iar un tichet redeschis să fie sărit cu
mesajul de mai sus.

## Diagnostic aprobare (v3.75, doar citire)

Pregătește automatizarea *Initiate Approval* (Internal User) pentru tichetele JackR_EP1. Nu atinge SAP și nu scrie nimic în ServiceNow.

Panou → **⋯** → **Diagnostic aprobare** → scrii numărul tichetului (de ex. `AFC0123456`) → la întrebarea „Deschid și fereastra Initiate Approval?”:
- **Nu** (implicit): robotul citește tichetul prin API și pagina lui în Edge:
  - câmpurile legate de utilizator și aprobare (de ex. Internal User, approval, state), cu valoarea afișată;
  - aprobările existente (stare, aprobator, data);
  - intrările din Activity care conțin „approv”;
  - butoanele vizibile pe pagină și textele cu „approv”.
- **Da**: face tot ce face la **Nu**, apoi apasă **Initiate Approval** și citește fereastra: textele, câmpurile, câte căsuțe sunt (și câte bifate), butoanele. Apoi o închide cu **X** (Close dialog). Nu apasă niciodată **Request Approval**. Dacă nu găsește Cancel sau Close, te anunță: atunci închide fereastra de mână, cu Cancel.

Raportul apare într-o fereastră, în Log și în fișierul `RobotSAP-diagnostic-aprobare-<tichet>.txt` din Downloads. Dacă o sursă e refuzată (de ex. `EROARE 403` la aprobări), restul raportului merge mai departe.

## Binder pentru tichetele Spares (v3.47)

**Binder-ul pe EP1 se aplică formularelor Spares, Chargeable și JackR_EP1.** Pentru S4, PT și POE, robotul descarcă doar formularul principal. Din v3.73, checklist-ul (*Manual Invoice Request Checklist*) e recunoscut și când numele fișierului are ceva în față, de ex. numele clientului.

La un tichet **Spares** (formularul Commercial Spares, sistemul EP1) robotul face singur dosarul cu binder-ul, ca de mână:
1. **După ce recunoaște formularul Spares și trece pe sistemul lui (EP1)** (din v3.52), înainte de SAP, ia prin API **toate atașamentele** tichetului
   (ca „More actions → Download all”).
2. **Excel tipărește fișierele Excel în PDF** după regulile tale: formularul și checklist-ul pe o pagină; Mark-Up și Quote
   cu toate coloanele pe o pagină și fără rândurile goale de după ultimul produs. Atașamentele se deschid **doar
   citire, cu macro-urile oprite**; setările Excel se pun la loc.
3. **Scriptul Python** (în robot; îl scrie singur în `%LOCALAPPDATA%\RobotSAP`) șterge dublura formularului, scoate
   aprobarea RBGA din email când nu e și ca PDF, pune în ordine (formular, checklist, aprobare, PDF-urile, Mark-Up) și
   unește totul în **`<Dosar3rdPartyHCGB>\<număr> <titlu tichet>\Binder1.pdf`**. Atașamentele nu ajung în dosar; ce era deja acolo (de ex. binder-ul final redenumit) nu se șterge.
4. **După factură** (v3.48), binder-ul final devine **`<număr document>_<număr tichet>.pdf`**, cu numărul în G6 pe
   prima pagină (secțiunea „EP1 – facturile Spares”).

O rulare nouă pe același tichet refă binder-ul. În Log: rândurile **BINDER** (câte atașamente, unde e
binder-ul, câte pagini, ce n-a intrat: imagini, aprobare lipsă, un Excel care nu s-a putut tipări). O eroare la pregătirea binder-ului inițial se înregistrează în Log. Pentru închiderea tichetului sunt obligatorii factura și binder-ul final.

**Dosarul Spares:** Panou → **⋯ → Dosar 3rdPartyHCGB...**. Setarea EP1 este `Dosar3rdPartyHCGB`. Un registru nou o are presetată cu dosarul tău din Documents (*Spares + Chargable Tickets*); goală = dosarele se fac în `Downloads\3rdPartyHCGB`.
Binder-ul se oprește din Config: `BinderSpares` = NU.

**Python pe laptop (o singură dată):** robotul pornește scriptul cu `py`. Ai nevoie de Python 3 și de două biblioteci.
Din v3.92, **PORNEȘTE** le instalează singur (secțiunea „Instalare automată la PORNEȘTE”). De mână, le instalezi prin
proxy-ul firmei, într-un PowerShell **normal** (nu ca administrator). Adresa proxy-ului o afli cu:
```
[System.Net.WebRequest]::GetSystemWebProxy().GetProxy("https://pypi.org").AbsoluteUri
```
apoi (cu adresa afișată în loc de `PROXY`):
```
py -m pip install --user --proxy PROXY pypdf extract-msg
```
Fără Python, Log-ul spune „Python (py) nu porneste”; fără pypdf, „BINDER: EROARE … ModuleNotFoundError”; fără extract-msg, aprobarea din email nu se poate scoate („email necitit”, „fara aprobare RBGA”). Rularea merge mai departe.

**De verificat la tine (Windows):** Dosar 3rdPartyHCGB...; un tichet Spares în Tichete (Test e de ajuns): dosarul `<număr>
<titlu>` cu doar Binder1.pdf, paginile în ordinea și forma din exemplul tău; rândurile BINDER din Log.

## Valori implicite, Panou și formularul Spares (v3.46)

**Valorile implicite** (fișierul nou, fără import): `ConfirmaTichet` = NU, `ConfirmaFactura` = NU, `ModProcesare` =
TICHETE, `SistemActiv` gol. La „Importă din versiunea veche” îți rămân valorile tale, ca înainte.
- **Mod Real fără întrebare:** un clic pe Real trece direct pe Real. Eticheta REAL, linia chihlimbar și „⚠ Mod REAL” rămân.
- **„Facturare DA | NU” nu mai e în Panou** (nici în rezumat). Confirmarea facturării se schimbă doar în Config,
  `ConfirmaFactura`; robotul o respectă ca înainte.
- **Sistem activ gol până alege formularul:** în modul Tichete, la fiecare PORNEȘTE, `SistemActiv` se golește; după
  descărcare formularul alege sistemul, care rămâne pus după rulare. Cât e gol, Panoul arată „-”, iar fila Pași și Config
  deschid primul sistem (S4). În modul Fișiere sistemul îl alege fișierul, ca înainte.

**Formularul Commercial Spares** (VAT 20 UK și VAT 23 Northern Ireland, foaia Data) vine **gata învățat**, curățat, în
foaia Sabloane (rândurile „Spares”):
- **Etichetele** sunt doar textele fixe ale formularului (Customer Number, Invoice Address, Shipping Address, General
  Ledger Code, capul tabelului de produse, Grand Total, Currency, Net, VAT, Gross, Contact Name at Company, Purchase Order
  Number, General Text). Produsele, titlul (diferă UK / Northern Ireland), „Quote …”, lista de monede și notițele
  „Formula” nu mai sunt etichete: se schimbă de la un formular la altul și opreau recunoașterea.
- **Tabelul de produse poate avea altă lungime.** Rândul SABLON are în coloana Celula **MOBIL**: robotul caută etichetele
  mutate în aceeași coloană (în aceeași ordine) și citește fiecare câmp cu cât s-a mutat eticheta cea mai apropiată (de
  ex. Purchase Order Number și Currency cu 2 rânduri mai jos când tabelul are 2 rânduri în plus). În Log: „N campuri
  citite din randuri mutate”. Celelalte formulare (PPT, POE, S4) rămân stricte: un rând mutat = avertisment.
- **Câmpurile** (pentru pașii de mai târziu): `Customer Number`, `Invoice Address`, `Shipping Address`, `General Ledger
  Code`; tabelul pe pozițiile 1–10: `Description [1]`, `Part No. [1]`, `Quantity [1]`, `Commodity Code [1]`,
  `Weight (kg) [1]`, `Value [1]`, `Totals [1]` … `[10]`; `Freight`, `Packing`, `Grand Total`, `Currency`, `Net`, `VAT`,
  `Gross`, `Contact Name at Company`, `Purchase Order Number`, `General Text`.
- **Fără sistem încă:** un formular Spares (din tichet sau ales de mână) se oprește **înainte de SAP**, cu „formularul nu
  are inca pasi”. Când înveți pașii SAP (de ex. sistemul EP1, „Învață sistem nou”), leagă formularul de sistem în foaia
  Sabloane, coloana Sistem, la rândul SABLON „Spares”.
- Verificat pe cele 4 formulare primite (VAT 20 și VAT 23, tabele de lungimi diferite): toate recunoscute ca Spares.
- **Nu-l reînvăța cu „Șablon fișier”**: învățarea scrie din nou etichetele din fișier (cu produsele și titlul) și scoate
  MOBIL, iar formularele cu alt tabel nu mai sunt recunoscute. Dacă un formular Spares e oprit ca „diferit”, trimite-mi-l.
- În pași, valorile Spares se scriu după **numele câmpului** (`{F:Purchase Order Number}`), nu după adresă (`{F:C192}`):
  doar numele urmează rândurile mutate.
- La import, formularul tău „Spares” (legat de EP1) e înlocuit de cel curățat; un formular fără sistem nu mai e legat
  singur de PT.

**De verificat la tine (Windows):** Panoul fără rândul Facturare (Panoul se redesenează la prima deschidere); Real fără
întrebare; un formular Spares ales de mână (Fișiere): Panoul îl arată recunoscut, iar PORNEȘTE se oprește înainte de SAP
cu mesajul despre pași.

## Alegerea tichetelor

În **Panou → Configurare rulare**, alege sursa **Tichete**, apoi folosește rândul **Tichet**.

- **✔ Primul Open** cu **Toate tichetele?** debifată preia doar cel mai vechi tichet Open alocat ție.
- **✔ Toate tichetele?** preia la pornire toate tichetele active și Open alocate ție, de la cel mai vechi. Între tichete robotul așteaptă `PauzaIntreTicheteSec` (din v4.01 1 s; până atunci 5 s). Dacă un tichet are o eroare, îl trece în raport și continuă când poate reveni într-o stare sigură în SAP. **Oprește** întrerupe lista.
- **Ales... ✎** – un clic deschide o casetă: scrii numărul (de ex. `AFC0003190`; spațiile și literele mici nu contează).
  Butonul devine **✔ Ales: AFC0003190 ✎**. Caseta goală (sau `0`) = înapoi la Primul Open; **Cancel** nu schimbă nimic.
  Rezumatul de configurare scrie „Tichet AFC0003190”.

**Ce face robotul cu tichetul ales:** îl caută după număr, îl deschide în Edge-ul lui, îi descarcă formularul din
**Primary Attachment** și continuă ca de obicei (sistemul după formular, SAP, închiderea tichetului cu facturile).
- **Nu verifică al cui e tichetul**: merge și pe tichetul unui coleg. În Log scrie al cui e, ca informație.
- Dacă tichetul e deja **Resolved, Closed sau Cancelled**, se oprește înainte de SAP și îți spune starea.
- **Din v3.77**, un tichet care nu e **Open** (de ex. **Awaiting Info** sau **New**) se procesează doar dacă tu confirmi:
  robotul te întreabă la fiecare astfel de tichet, și într-o listă (secțiunea „Liste de tichete (v3.77)”).
- **Pentru un singur tichet ales:** după ce robotul închide tichetul, Panoul revine singur pe **Primul Open**.
  În **Test** sau după o oprire tichetul rămâne ales, ca să-l poți relua.
- În **Ales... ✎** poți introduce și o listă de numere separate prin virgulă. Robotul le parcurge în ordine, cu pauza `PauzaIntreTicheteSec` între tichete (din v4.01 1 s; până atunci 5 s). Dacă un tichet are o eroare sau figurează deja ca procesat, îl sare și îl include în raportul final. **Oprește** întrerupe lista; din v3.77 o continui cu **▶▶ Continua lista** din Panou.
- Pentru un singur tichet ales, o rulare reală cere confirmare dacă Rezultatele confirmă procesarea anterioară. Dacă apeși **Oprește** înainte de confirmarea comenzii în SAP sau, în EP1, înainte de citirea numărului facturii, tichetul rămâne neprocesat.
- Panoul salvează selecția manuală în `TichetAles` și bifa în `TicheteToateOpen`, în secțiunea **TICHETE** din Config. Tichetele intrate sau realocate după pornire se preiau la următoarea rulare.

**Proba (fără SAP, fără să scrie în ServiceNow):** Panou → **⋯** → **Proba tichet ales** → scrii `AFC0003190` → OK.
Robotul pornește Edge-ul lui, găsește tichetul, îl deschide și descarcă formularul într-un dosar propriu sub Downloads; la sfârșit îți arată
starea, titlul, al cui e, numele formularului și unde l-a salvat. Dacă tichetul nu există sau nu are Primary Attachment,
îți spune asta.

**De verificat la tine (Windows):** proba pe `AFC0003190`; rândul Tichet pe ½ și ¼ de ecran (nimic tăiat); caseta (număr,
gol, Cancel, un text greșit); o rulare în Test pe tichetul ales (deschide tichetul lui, nu primul Open).

## S4: output VF31 la final (v3.45)

După fiecare fișier S4 (în **Process tickets mode** și în **Process files mode**), robotul procesează în **VF31** facturile create din acel fișier. Blocul **Output VF31** (pașii 56–70 din `Pasi_S4`) vine **la final**, după exportul V.21 și după închiderea tichetului:
1. Caseta de comandă → `VF31` → ENTER (ecranul **Output from Billing**).
2. `CTRL+TAB TAB*2 ENTER` → popup-ul **Multiple Selection for Billing Document**.
3. Facturile fișierului (citite din exportul V.21) ajung în clipboard; `CTRL+TAB TAB*8 ENTER` le încarcă din clipboard, iar robotul așteaptă până termină SAP încărcarea (pasul 62, `ASTEAPTA_SCHIMBARE 500|800`).
4. **F8** în popup, apoi încă un **F8** pe ecranul **Output from Billing**, care afișează lista (din v3.69, după calibrarea ta). După fiecare F8 robotul așteaptă după SAP (pașii 64 și 66).
5. `CTRL+TAB*4 TAB*2 ENTER`, apoi `CTRL+TAB ENTER`; robotul așteaptă până termină SAP procesarea (până la 5 minute).
6. F3 până la **SAP Easy Access**, ca următorul fișier să pornească de acolo.

- **Fără facturi** (exportul V.21 n-a dat niciuna), robotul se oprește înainte de VF31, cu mesaj în Log. VF31 nu rulează niciodată cu selecția goală.
- **Facturare fără efect (v3.70):** dacă după **F9** din VF04 (pasul cu Creează = FACTURA) ecranul SAP nu se schimbă deloc în așteptarea de la pasul 32, robotul se oprește înainte de V.21. Robotul nu mai decide după rezervă (11 s), ci așteaptă o schimbare cât **Timeout sec** al pasului (300 s). Motivul: o facturare lungă, cu mouse-ul în afara SAP, nu arată clepsidra, iar la tichetul S4 din 25.11.2026 ecranul s-a schimbat abia după 10,3 s. Dacă nu se schimbă nimic, în Log apare „nicio schimbare peste prag … am așteptat cât Timeout sec al pasului”, iar mesajul spune „probabil SAP nu a facturat nimic”. Robotul nu mai citește facturi, pentru că V.21 ar da ultima rulare a zilei, adică facturile altei rulări. Regula e aceeași la orice pas cu Creează = FACTURA urmat de o așteptare: VF04 în POE și postarea CTRL+S în EP1. Dacă ecranul nu s-a putut citi, robotul merge mai departe ca înainte.
- În modul **Test** robotul se oprește înainte de crearea comenzilor, deci nu ajunge la VF31.
- **De confirmat:** titlul ecranului cu lista de după execute e presupus tot „Output from Billing” (pașii 64–69 au „DE CONFIRMAT” în Observații). Dacă robotul se oprește la pasul 64, uită-te la titlu în **Diagnostic ferestre** și corectează-l în `Pasi_S4` (sau spune-mi-l).
- **Calibrat de tine (v3.69):** F8 în popup doar închide selecția; lista apare după al doilea **F8** (pasul 65). În foaia ta din v3.67, coloana **Rulare** arăta „OK” la toți pașii VF31. Pasul 66 (așteptarea după al doilea F8) e adăugat în v3.69 la cererea ta.
- **La trecerea pe v3.45**, la **Importă din versiunea veche**, răspunde **Nu** la întrebarea despre pași. Cu *Da* îți rămân pașii S4 vechi, fără VF31. *Nu* înseamnă pașii noi la **toate** sistemele: dacă ai ajustat pași S4 (sau ai sisteme proprii), refă ajustările în fișierul nou. PT și POE primesc oricum pașii noi.
- **Continuă de la pasul** (de ex. de la pasul 56, după o oprire în VF31) ia facturile **ultimei** rulări a fișierului (din v3.45 și fără tichet), nu și pe cele din rulările mai vechi ale aceluiași fișier.
- Un pas greșit se poate sări fără să-l ștergi (Activ = NU), ca la orice pas.

## Sistemul POE (v3.28)

Al treilea sistem livrat gata făcut, alături de S4 și PT: **POE** (SAP `POE`). Template-ul: **POE 947W mass request** (`EBU…_POE_947W_Mass_Request_Template.xlsx`), recunoscut după capul de tabel din foaia **Request**; robotul îl încarcă întreg (foaia **Basic Testcase**) și alege singur sistemul POE.

Pașii (foaia `Pasi_POE`), făcuți din înregistrarea ta din 18.11.2026 și din pașii S4, care sunt foarte asemănători:
1. **Încărcare:** `/n/RB04/YP3_CMR_DMR_N` (Credit / Debit Notes Excel Upload) → calea template-ului în „Excel File to read data from” → **F8** → așteaptă lista.
2. **Comenzi:** **Create** (ca la S4, `CTRL+TAB*2 TAB*3 ENTER`, confirmat). Toate rândurile primesc aceeași comandă. În **Test** robotul se oprește înainte.
3. **Export comenzi:** meniul contextual → Spreadsheet → **XLSX** (ENTER) → numele în **Save As** → robotul citește coloana **SD Doc.**
4. **VF04:** varianta ta **IULIAN_947W** (cu Order-related bifat; Get Variant = Shift+F5), comenzile din clipboard în SD Document → lista → **Collective billing document** (cu confirmare).
5. **V.21:** data de azi → lista rulărilor (poate dura ~20 s) → ultima rulare → **Documents** → export ca la pasul 3 → facturile din coloana **SD Doc.**
6. **Tichet:** în Process tickets mode, blocul **Tichet inchidere** închide tichetul cu facturile.

Exporturile se citesc acum și după **numele coloanei** din capul de tabel (`…;SD Document;COMENZI`), nu doar după literă (`…;B;COMENZI`).

**De verificat o dată, cu Pași la 5 s** (sunt luați de la S4, nu văzuți în POE): poziția lui **Spreadsheet** în meniul contextual (`DOWN*9` / `DOWN*8`). Dacă una nu nimerește, spune-mi ce s-a întâmplat (sau corectezi numărul în `Pasi_POE` și îmi trimiți fișierul).

## Sistemele: S4 și PT; sistemul îl alege template-ul (v3.10)

Din v3.10 sistemele au nume scurte: **S4** (fost S4HANA, SID `PHL`) și **PT** (fost R3_PPT, SID `PPT`). La **Importă din versiunea veche**, numele vechi trec singure pe cele noi: coloanele din Config, `SistemActiv`, foile de pași, formularele din Sabloane, Log și Rezultate.

**Sistemul SAP îl alege fișierul (template-ul), nu tu:**
- un formular învățat (foaia Sabloane, de ex. formularul PPT) → sistemul lui (**PT**). Formularul PPT vine **gata învățat** în fișier (foaia Sabloane, rândul SABLON „PPT”, legat de PT): dacă alegi de mână un template PT cât e activ S4, robotul trece singur pe PT, și pe un fișier nou, fără import. **Panoul trece pe sistemul fișierului imediat ce alegi fișierul** (sau apare unul nou în Downloads): butonul PT din secțiunea 1 se aprinde înainte de PORNEȘTE. Dacă apoi dai click pe alt sistem (ca să-i vezi pașii), rămâne așa până la următorul fișier nou;
- un fișier care nu e formular învățat (de ex. fișierul de încărcare pentru S4, ales de mână) → sistemul ai cărui pași nu scriu din formular (**S4**), chiar dacă în Panou era activ PT de la rularea trecută;
- în **Process tickets mode** robotul nu știe sistemul la pornire: îl alege abia formularul descărcat din tichet (vezi mai jos). **Din v3.70, la tichete, un fișier care nu e formular învățat nu mai merge la S4:** robotul nu atinge SAP-ul, iar tichetul îl faci de mână. Într-o listă de tichete (Ales sau Toate tichetele), robotul sare peste el și îl trece în raportul de la final. Template-urile de mass upload S4 și POE sunt recunoscute ca înainte („template de mass upload ca S4” în Log), deci merg mai departe. Cu `RecunoasteFormulare = NU` în Config, niciun fișier din tichet nu mai e recunoscut, deci toate tichetele se sar.

Butonul **Detectează sistemul** a fost scos (era redundant), împreună cu setarea `DetectareAutomata`; Învață SAP UI nou e în meniul **⋯** din bara de sus (vezi mai jos). Butoanele cu sistemele din Panou (secțiunea 1) arată doar ce sistem e activ acum, adică foaia „Pasi (sistem activ)” și coloana din Config pe care le editezi. Încap 8 butoane; peste 8 apare **Alte sisteme...** cu o listă.

### Deschidere automată SAP din SAP Logon (v3.10)

Nu mai trebuie să deschizi tu SAP înainte de rulare. Lasă pe ecran **SAP Logon** (de ex. „SAP Logon 800”) și apasă **PORNEȘTE**:
1. Robotul alege sistemul după fișier: un formular învățat (de ex. PPT) → sistemul lui (PT); un fișier care nu e formular (de ex. fișierul de încărcare pentru S4) → singurul sistem fără formular (S4), chiar dacă în Panou era activ PT de la rularea trecută. În Process tickets mode, alegerea se face după descărcarea formularului din tichet, iar un fișier nerecunoscut oprește tichetul înainte de SAP (v3.70).
2. Dacă SAP nu e deschis pentru acel sistem (nicio fereastră SAP cu `SapTitluContine` în titlu, de ex. PPT sau PHL), aduce SAP Logon în față, apasă **Ctrl+F**, scrie SID-ul (**PPT** sau **PHL**) și **ENTER**.
3. Așteaptă fereastra SAP a sistemului (logarea), cel mult `TimeoutLogonSec` (90 s). Dacă SAP cere ceva la logare (de ex. „alt logon deschis”), rezolvi tu în timpul ăsta; robotul așteaptă.
4. Continuă cu pasul 1, ca de obicei. În Log apare „SAP Logon: am deschis PPT …”.

Dacă SAP e deja deschis pe sistemul bun, nu mai deschide nimic. Setări în Config: `DeschideSapAutomat` (DA/NU), `SapLogonCauta` (ce scrie după Ctrl+F; gol = `SapTitluContine`; pune numele conexiunii dacă SID-ul găsește mai multe intrări în SAP Logon), `TimeoutLogonSec`. SAP Logon trebuie să fie o fereastră pe ecran sau în bara de jos, nu doar iconița de lângă ceas.

### Process tickets mode / Process files mode (v3.10)

În Panou, la **Sursa** (din v3.42 **Tichete / Fisiere**; înainte se numeau Process tickets / files mode), alegi de unde vine formularul:
- **Process tickets mode** — robotul începe cu blocul **Tichet** (același la toate sistemele): deschide primul tichet și descarcă formularul. Abia atunci alege sistemul SAP, după formular (formularul PPT → **PT**, un fișier de încărcare → **S4**), și continuă cu pașii acelui sistem, de după blocul Tichet. În Log apare „formular recunoscut: … → sistemul PT” și „sistemul PT (după formular): continui cu pașii lui”.
- **Process files mode** (implicit) — sare peste tichete și pornește direct cu SAP pe fișierul de intrare (ultimul din Downloads sau cel ales), ca înainte. Sistemul se alege tot după fișier.

În **Process tickets mode** nu alegi tu fișierul: butoanele „Ultimul fișier”, „Aleg eu fișierul” și „Alege fișierul...” sunt gri și, dacă le apeși, îți spun că fișierul vine din tichet. Cardul fișierului arată „(îl descarcă robotul din tichet)”, iar **imediat după descărcare se reîmprospătează singur**: numele formularului descărcat, dosarul, mărimea și, la Stare, tichetul și formularul recunoscut. Textele lungi din card se micșorează ca să încapă în chenar.

Butonul de bloc „Tichet” (la Blocuri de pași) arată modul: ✔ în tickets mode, ✖ în files mode; un click pe el schimbă modul. Celelalte blocuri le sari ca înainte. Setarea e în Config: `ModProcesare` (TICHETE / FISIERE).

### Tichete: robotul ia singur primul tichet și îl închide cu factura (v3.22)

Pașii **celor patru sisteme livrate** (S4, PT, POE și EP1) încep cu blocul **Tichet** (2 pași; rulează doar în **Process tickets mode**). Robotul nu mai apasă taste în Edge: lucrează prin **Edge-ul lui** și **API-ul ServiceNow**, din pagina în care e deja logat:
1. **TICHET_DESCHIDE** — pornește Edge-ul robotului (un profil separat, cu port de depanare; logarea se face singură) și `msedgedriver.exe`. Ia tichetul din coadă, tichetul ales sau cel mai vechi tichet Open alocat ție, în funcție de selecție. Îl deschide în Edge și descarcă formularul din **Primary Attachment** într-un dosar propriu sub Downloads.
2. **ASTEAPTA_FISIER** preia formularul primit de la pasul anterior. Robotul îl recunoaște, verifică valorile și continuă cu pașii sistemului corespunzător.

La sfârșitul pașilor PT, POE și S4 (S4 din v3.34), blocul **Tichet inchidere** (**TICHET_INCHIDE** `{FACTURI}`) închide tichetul ca de mână: **Invoice Numbers** (sau **Credit Note Numbers** la tichetele de credit note, v3.40) = facturile, comentariul cu facturile, **Resolution notes** = facturile, apoi **Propose Solution → Submit** în pagina tichetului (din v3.38: ServiceNow nu lasă API-ul să schimbe State) și așteptarea lui **State = Resolved**. Mai multe facturi: câte una pe rând. **Sales Order Numbers** rămâne gol. După o închidere reușită, în Rezultate apare rândul **TICHET INCHIS**. Detaliile: secțiunile v3.38 și v3.40 de mai sus.

**Config, secțiunea TICHETE (SERVICENOW)** (de obicei nu trebuie schimbat nimic):
- `ServiceNowUrl` — link-ul listei tale de tichete din ServiceNow (din v3.25 e deja completat cu lista ta); robotul o deschide în Edge-ul lui, iar din adresa serverului citește și închide tichetele prin API. Merge și doar adresa serverului;
- `EdgeDriverCale` — unde e `msedgedriver.exe` (implicit `C:\WebDriver\msedgedriver.exe`). **Versiunea lui trebuie să fie exact a lui Edge** (`edge://version`): când IT-ul actualizează Edge, robotul se oprește și îți spune ce versiune de driver să descarci. Din v3.84 driverul pornește ascuns (fără fereastră neagră) și robotul îl oprește singur când versiunea nu se potrivește (secțiunea „msedgedriver ascuns (v3.84)”);
- `EdgeProfil`, `EdgePort` (9222), `DriverPort` (9515) — de obicei rămân cum sunt;
- `ConfirmaTichet` — DA = în Real te întreabă înainte să închidă tichetul (din v3.46 implicit NU).

Ca să verifici legătura fără să schimbi nimic în ServiceNow: Panou → ⋯ → **Teste** → **7** (legătura cu Edge) sau **8** (primul tichet și formularul lui, descărcat în Downloads).

De reținut:
- În tickets mode, fișierul din Downloads de la pornire nu contează: robotul folosește calea exactă a atașamentului principal al tichetului (`CaleFisier` din Config rămâne gol).
- **Rezultate (v3.31):** numerele de comandă și factură se scriu ca **text**, aliniate la stânga (cu zerourile din față). Până la v3.30 se scriau ca numere, aliniate la dreapta coloanei late, și nu se vedeau.
- În Log robotul scrie ce tichete caută, câte a găsit, primele 5 (număr, data deschiderii, starea) și pe care l-a ales (număr, titlu, formular). Log-ul și Rezultatele din fișierul livrat sunt goale. Ca să rulezi pe un fișier pe care îl ai deja, apasă **Process files mode** (atunci blocurile Tichet și Tichet inchidere se sar).
- În **Test** robotul deschide tichetul, descarcă formularul și face VA01 până înainte de salvare; nu scrie nimic în SAP și nimic în ServiceNow.
- La rularea **reală**, confirmarea unui document SAP anterior declanșează verificarea pentru procesare dublă înainte de a trimite taste în SAP. Rândul **TICHET** notează preluarea formularului și permite asocierea cu documentele la reluare.
- Edge-ul robotului e separat de Edge-ul tău: îl poți lăsa deschis; robotul îl folosește pe el la fiecare rulare.
- **Din v3.27**, dacă SAP Logon nu e pe ecran (închis sau doar lângă ceas), robotul îl pornește singur (`saplogon.exe`; altă cale: Config `SapLogonCale`) și deschide din el sistemul cerut.
- **Din v3.26**, în tickets mode robotul **nu mai deschide SAP la pornire**: întâi tichetul și formularul, apoi deschide (din SAP Logon) și aduce în față sistemul cerut de formular. Ca să aducă SAP în față peste Edge, robotul ocolește regula Windows care lasă doar programul din față să schimbe fereastra activă.
- Până la v3.21 blocul Tichet avea 16 pași cu tastatura în Edge (Ctrl+F, `AFC`...); din v3.22 are 2, deci numerele pașilor de după el au scăzut cu 14.

### Sisteme R3 cu format diferit

Fiecare sistem R3 care are alte ecrane devine un sistem separat în robot:
1. Alege sistemul cel mai apropiat (de ex. `PT`) și apasă **+ Sistem nou**. Dă-i un nume clar, de ex. `PL1`.
2. În Config, coloana `PL1`, verifică `SapTitluContine` = SID-ul lui (îl vezi în titlul ferestrei SAP, de ex. `PPT` în `PPT(1)/011 SAP Easy Access`). Din v3.8, **+ Sistem nou** nu mai copiază SID-ul sistemului de pornire: dacă e deschisă o fereastră SAP cu un SID nefolosit, îl pune singur; altfel lasă câmpul gol și îți spune să-l completezi. Iar când SID-ul nu se potrivește cu fereastra deschisă (de ex. un sistem PPT care caută încă „PHL”), Testul 4 și pornirea robotului îți propun SID-ul corect (Da/Nu).
3. În foaia `Pasi_PL1` corectezi doar pașii care diferă. Un formular nou îl înveți cu **Sablon fișier** și îl legi de sistemul lui (foaia Sabloane, coloana Sistem): de atunci robotul alege singur sistemul după formular.

Din v3.9 nu mai există sistemul `R3` (era doar copia pașilor S4HANA, „de confirmat”): sistemul R3 real este `PT` (fost `R3_PPT`), cu pașii lui. Pentru alt sistem R3, cel mai simplu e **Învață sistem nou** (mai jos): face pașii și setările singur, dintr-o rulare făcută de mână.

## Învață un sistem nou (R3 sau altul)

Faci fluxul o dată, de mână, în sistemul nou. Robotul notează tot ce faci, compară cu pașii unui sistem care merge deja (de obicei S4) și îți propune pașii și setările.

**Pașii:**
1. Deschide SAP-ul sistemului nou la ecranul de start (SAP Easy Access).
2. Panou → **● Învață sistem nou** → OK.
3. Fă tot fluxul de mână, cum îți e comod (din v3.10):
   - cu **mouse-ul** (click-uri), iar de la tastatură doar ce scrii: valori, tranzacții, Enter;
   - la fiecare click se face o **poză a ferestrei SAP întregi, cu popup-ul deasupra**, cu un **cerc roșu** unde ai dat click; poze se fac și la ferestre noi (inclusiv popup-urile SAP), la taste și când termină SAP;
   - la fiecare ecran așteaptă să termine SAP, ca de obicei;
   - se notează la fel (click-uri, taste, poze) și **paginile de tichete din browser** (Edge, Chrome) al căror titlu conține ce e în Config → `WebTitluContine` (implicit `CSM/FSM|ServiceNow`); alte pagini și programe nu se notează;
   - nu te loga și nu scrie parole cât rulează înregistrarea.

   Robotul repetă doar taste. Din poze, din ce ai tastat și din timpii înregistrării scriu eu pașii cu taste (câte TAB, CTRL+TAB, scurtături, meniuri) și pauzele: la sfârșit apasă **Arhiva pentru Claude** și trimite-mi arhiva. Interpretarea robotului (pasul 5) merge în continuare, dar click-urile le lasă de completat (VERIFICA).
4. Oprește cu **■ Stop înregistrare** (Panou sau foaia Inregistrare) sau cu tasta Pause.
5. La întrebare răspunde **Da**. Scrie numele sistemului (robotul propune `SISTEM_NOU`: dă-i un nume clar, de ex. `R3_PL1`, sau alege unul existent) și modelul (de ex. `S4`).
6. Se deschide foaia **Propunere**:
   - sus, setările propuse pentru Config, fiecare cu explicația și cu Aplic = DA/NU;
   - jos, pașii propuși: galben = de verificat (Observații spune de ce), verde = pas nou, tăiat = dezactivat;
   - poți corecta direct în foaie.
7. Apasă **✔ Aplică**. Pașii intră în `Pasi_<sistem>`, iar setările în coloana sistemului din Config.
8. Alege sistemul în Panou și rulează întâi în modul **Test**.

**Ce deduce singur:**
- **Ferestrele:** titlurile fără „SID(sesiune)/client”, popup-urile, clasele ferestrelor și SID-ul pentru `SapTitluContine`.
- **Tastele:** TAB-urile, ENTER-ul, scurtăturile. Drumul înapoi cu F3 devine TASTE_PANA_LA.
- **Textele:**
  - tranzacția din caseta de comandă, care merge cu Ctrl+V;
  - calea fișierului: `{CALE_FISIER}`;
  - data de azi: `{AZI}`;
  - numele exporturilor: `{NUME_FISIER}_…_{STAMP}`, după model.
- **Așteptările:**
  - unde SAP lucrează fără să schimbe fereastra, pune ASTEAPTA_SCHIMBARE;
  - unde SAP a lucrat mai mult decât prevede modelul, mărește rezerva și Timeout;
  - pentru ferestrele care apar greu, propune un `TimeoutSec` mai mare.
- **Ce nu se vede la tastatură:** le ia din model. Asta înseamnă exporturile, lista de comenzi din clipboard și marcajul Creeaza al pașilor care creează documente.
- **Ce lipsește față de model:** pasul rămâne, dar dezactivat (Activ = NU) și marcat.
- **Ce e nou față de model:** îl adaugă și îl marchează.

**Ce mai știe din v3.9** (învățat din înregistrarea PPT, unde fluxul nu a mers „fluid”):
- **Model greșit:** dacă modelul ales are alte tranzacții decât înregistrarea (de ex. S4 cu /RB4R + VF04 + V.21, iar tu ai făcut VA01 + VF01), îl lasă deoparte singur și face propunerea fără model. Îți spune de ce, în mesaj și în rezumat.
- **Lista de istoric a SAP** (fereastra mică de sub câmp, cu valorile tastate altă dată, „TypeAheadPopup”): nu mai e o fereastră nouă. Textele rupte de ea („0” + „060”) sunt lipite la loc, iar clasa ei nu mai e propusă la `SapClase`.
- **Litere inversate la citire:** când tastezi foarte repede, înregistrarea putea scrie două litere în altă ordine (903012 apărea 093012, „of questions” apărea „o fquestions”). Înregistrarea le ordonează acum mai bine. Interpretorul recunoaște valorile din formular și cu două litere inversate și pune VERIFICA. Textele fixe lungi primesc nota „verifică-l pe captură”.
- **Cod tastat direct în SAP Easy Access** (de ex. `va01` fără CTRL+/): devine CTRL+/ și `/nVA01`, ca să meargă din orice ecran.
- **Saltul automat în câmpul următor** (o valoare care umple câmpul, ca ZLA3 sau ZR03): unde ai continuat fără TAB, pune tasta **URMATORUL** (vezi mai jos).
- **Textul rupt la o pauză** în același câmp (de ex. o descriere lungă tastată în două bucăți): lipit la loc, ca să fie recunoscut din formular.
- **Click-uri:** dublu-click devine **F2**. Click pe meniu urmat de click pe comandă devine un singur pas, cu nota „ALT + litera meniului, apoi litera comenzii” (de ex. `ALT+S B` = Sales document > Billing). Un click după care SAP se întoarce la ecranul de start devine **CTRL+S**. Click-urile în afara ferestrei SAP (de ex. pe butonul Stop) sunt ignorate.
- **VF01 deschis din meniu:** ecranele de facturare sunt recunoscute după titlu (VF01, VF02, VF03, VF04), chiar fără tranzacție tastată. Salvarea acolo e FACTURA. Trecerea din VA în VF fără Ctrl+S (meniul Billing) marchează pasul de dinainte cu Creeaza = COMANDA.
- **Numărul copiat:** Ctrl+C pe numărul unui document (de ex. factura propusă în VF02) devine pasul **CITESTE** (vezi mai jos).
- **Ocoluri:** șirurile lungi de taste de navigare fără text între ele (20 sau mai multe, ori 8 CTRL+TAB) sunt marcate „ocol?”. De obicei căutai ceva. Păstrează doar drumul spre câmpul următor, numărat pe capturi.

**Ce rămâne la tine:** rândurile galbene. De obicei sunt:
- un click, de înlocuit cu taste;
- un text fix;
- o tastă ținută apăsată;
- un export fără pereche în model.

Foaia **Inregistrare** arată tot ce s-a notat: ferestre, taste, text și cât a lucrat SAP. Poți reinterpreta oricând, cu **↻ Reinterpretează** din foaia Propunere. În alte programe decât SAP nu se notează nici tastele, nici titlurile.

**Capturi de ecran și arhiva pentru interpretare** (`CapturiInregistrare` = DA, implicit):
- În timpul înregistrării, robotul salvează o captură a ferestrei SAP:
  - la fiecare tastă (la TAB TAB TAB doar prima);
  - la fiecare click, cu un cerc roșu exact unde ai dat click (săgeata mouse-ului nu apare în capturi);
  - la fiecare fereastră nouă, după ce se așază;
  - când termină SAP de lucrat.
- Capturile ajung în `Downloads\Robot SAP inregistrari\<data_ora>\`, cu numele rândului din foaia Inregistrare, de ex. `0042_TASTA_ENTER.jpg`. Coloana **Captura** din Inregistrare și din Propunere spune care e captura fiecărui pas.
- După interpretare se face singură arhiva `<data_ora>.zip`, cu capturile și cu foile Inregistrare și Propunere ca text, și se deschide în Explorer. O refaci oricând cu **✉ Arhivă pentru Claude**.
- Arhiva o poți trage în conversație. Din capturi se vede ce nu se vede din taste: pe ce câmp e cursorul (numărul de TAB-uri), ce ai apăsat cu click, ce scrie în popup-uri și în bara de jos a SAP, ce coloane are exportul.
- Capturile arată tot ce e pe ecranul SAP, inclusiv clienți, prețuri și numere. Verifică regulile firmei înainte să le trimiți în afara ei.

## Formulare: PPT Manual (VA01 + VF01 din valorile formularului)

Pentru sistemul PPT, comanda și factura se fac de mână: **VA01** (comanda) și **VF01** (factura), fără V.21. Fișierul de intrare este formularul „Einzelbeauftragung” (PT-Charging...xlsx). Robotul învață formularul, apoi învață din rularea ta ce valoare din formular se scrie în ce câmp SAP, când și cum.

**O singură dată (învățarea):**
1. **Sistemul:** dacă ai creat `PPT_Manual` cu **+ Sistem nou**, pune în Config, coloana `PPT_Manual`, `SapTitluContine` = `PPT` (sau acceptă propunerea robotului la Testul 4).
2. **Formularul:** alege fișierul completat (Panou → **Aleg eu fișierul**), apoi **▣ Șablon fișier** (lângă Stare). Robotul găsește singur:
   - **etichetele** (textele fixe, de ex. „Belegart”, „Menge”, codul `PTDE_PPT`): după ele recunoaște formularul;
   - **câmpurile** (celulele completate sau de completat): numele vine din eticheta din stânga sau din capul de coloană, de ex. `Auftragsart`, `Auftraggeber (AG)`, `Menge [1]` (= coloana Menge, prima poziție din tabel), `Preis pro ME [1]`.

   Îi dai un nume (de ex. `PPT_Manual`) și sistemul cu pașii lui (`PPT_Manual`). Totul apare în foaia **Sabloane**, unde poți corecta numele câmpurilor.
3. **Fluxul:** cu formularul încă ales, Panou → **● Învață sistem nou** și fă de mână VA01, apoi VF01, ca de obicei.
   - Valorile din formular le **scrii** sau le **lipești** (Ctrl+C în Excel, Ctrl+V în SAP).
   - Tranzacțiile: **Ctrl+/** și `VA01`, sau scrie direct `/nVA01`.
   - Câmpurile le atingi cu **Tab**, nu cu mouse-ul.
4. **Interpretează:**
   - **Sistemul:** robotul îți propune singur `PPT_Manual`.
   - **Modelul:** lasă `-` (fără model). Pașii vin doar din înregistrare.
   - **Ce face robotul în propunere:**
     - fiecare text tastat care e o valoare din formular devine `{F:câmp}`, de ex. `{F:Auftragsart}`; în Observații vezi celula: „din formular: Auftragsart (H27) = 'ZLA3'”;
     - formatul se învață din ce ai tastat: `{F:Preis pro ME [1]|0,##}` scrie `1319,2`, `{F:Auftraggeber (AG)|PARANTEZE}` scrie `903012` din „Demo Corp AG (903012)”;
     - blocurile de pași se numesc după tranzacție (`VA01`, `VF01`): în Panou poți sări VF01 ca să testezi doar comanda;
     - salvarea (Ctrl+S) din VA01 primește **Creeaza = COMANDA**, cea din VF01 **Creeaza = FACTURA**: în modul Test robotul se oprește înainte, iar înainte de factură cere confirmare;
     - un număr fix tastat după salvare (de ex. numărul comenzii scris în VF01) e **dezactivat**: robotul l-ar scrie mereu la fel. VF01 propune singur ultima comandă creată.
   - **Ce verifici:** rândurile galbene (VERIFICA), mai ales:
     - valorile care apar în mai multe celule (de ex. prețul = totalul, cantitatea 1 = Pos. 1);
     - textele fixe (de ex. canalul de distribuție `10`), care rămân la fel la fiecare rulare.
5. **Aplică.** Formularul `PPT_Manual` e legat de pașii sistemului `PPT_Manual`.

**La fiecare formular nou:**
- **Alegi fișierul.**
  - Panou → Stare arată „Formular PPT_Manual recunoscut → sistemul PPT_Manual”.
  - La **PORNEȘTE**, robotul trece singur pe `PPT_Manual` (oricare sistem era activ).
- **Robotul verifică formularul înainte să atingă SAP:**
  - toate câmpurile folosite de pași au valori; altfel se oprește și îți spune care celulă e goală;
  - dacă formularul are completată și a doua poziție (`Menge [2]` etc.), dar pașii au fost învățați pe o singură poziție, te întreabă dacă vrei să continui.
- **Rezultate:** comanda și factura apar ca „creat în SAP” (robotul nu le citește numărul, fiindcă nu e export). Așa, o rulare dublă pe același fișier e semnalată.

**Formular diferit = avertisment.**
- **Când se oprește:** fișierul seamănă cu `PPT_Manual`, dar are ceva diferit, de exemplu:
  - alt cod (`PTDE_P13` în loc de `PTDE_PPT`);
  - rânduri mutate;
  - etichete schimbate sau o versiune nouă.

  Robotul se oprește **înainte de SAP** și îți arată ce diferă, de ex. „G15: 'PTDE_P13' în loc de 'PTDE_PPT'”. Același avertisment apare în Panou.
- **Cum îl înveți:** **▣ Șablon fișier** → „Îl învăț acum ca variantă nouă?”.
  - Dacă etichetele sunt aceleași, câmpurile primesc **aceleași nume**, chiar mutate, iar pașii existenți merg mai departe. Robotul îți spune dacă toate câmpurile folosite de pași există în varianta nouă.
  - Dacă lipsesc câmpuri, înregistrează din nou fluxul.
- **Ce nu blochează:** valorile completate (alt client, alt preț, Rechnung/Gutschrift). Nu sunt etichete.

**În pași (pentru corecturi de mână):**
- `{F:Nume}` scrie valoarea cum e afișată în Excel.
- `{F:Nume|forma}` o scrie într-o formă dată:

  | Forma | Ce scrie |
  |---|---|
  | `0,##`, `0,00`, `#.##0,00`, `0.00` | numere |
  | `dd.mm.yyyy`, `yyyymmdd` | date |
  | `PARANTEZE` | textul din paranteză |
  | `FARA_PARANTEZE` | textul fără paranteză |
  | `PRIMUL` | primul cuvânt |
  | `CIFRE` | cel mai lung număr din text |
  | `STANGA:40` | primele 40 de caractere |
  | `FARA_PO` | fără „PO” în față („PO 12345678” → 12345678); un număr rămâne număr, alt text rămâne cum e |
  | `RAND_NOU_DACA_LIPSESTE` | valoarea pe un rând nou, doar dacă nu apare deja în textul scris înainte în același pas |
  | `LIPSA` | `DA` când câmpul e gol, altfel nimic; pentru un pas DACA, ca un bloc să ruleze doar când valoarea lipsește (de ex. blocul Fara SCB, v3.16) |
  | `COD:3` | primul cuvânt, doar dacă are exact 3 cifre (`555 - Engineering services` → 555; `Empty` → nimic) |
  | `FARA_COD:3` | `DA` când valoarea nu începe cu un cod de 3 cifre (gol sau `Empty`); pentru un pas DACA |
  | `SCB_PT` / `FARA_SCB_PT` | v4.06, PT: ca `COD:3` / `FARA_COD:3`, dar la ZLA3 cu SRD (SAP pune singur SCB Ind.) și, din v4.07 / v4.08, la clientul 763144 cu ZLA3 / SGK și când Kundesitz e Inland, `SCB_PT` e gol și `FARA_SCB_PT` e `DA` |
  | `RAND_NOU_PO` | „PO <număr>” pe un rând nou, doar dacă valoarea e un PO (scrie „PO…”) și numărul nu apare deja în textul scris înainte în același pas; altfel nimic, fără oprire |
  | `PO_VANZARE_PT` | numărul PO din „PO…” sau din „PurchaseOrderNr.” / „Purchase Order” / „Bestell…”, doar la ZLA8 / SAN (altfel robotul trece la varianta următoare) (v3.74) |
  | `RAND_NOU_PO_PT` | la ZLA8 / SAN tot textul câmpului pe un rând nou (rândurile celulei unite cu un spațiu), dacă nu apare deja în textul scris înainte; la celelalte combinații ca `RAND_NOU_PO` (v3.74) |

- Două variante despărțite prin `||`: robotul o folosește pe prima care are valoare. De ex. `{F:AG-Nr}||{F:Auftraggeber (AG)|PARANTEZE}`: numărul clientului e uneori în `AG-Nr`, alteori doar în paranteza de la Auftraggeber.
- Formele noi din v3.10: `DOAR_PO` (numărul unui PO scris cu „PO” în față; alt text → gol), `INLOCUIESTE:A=B;C=D` (valoarea A devine B); din v3.21 `*=X` = orice altă valoare devine X (de ex. `INLOCUIESTE:ZLA8 SAN=ZR02;*=ZR03`), `{F:camp+L35}` (câmpul împreună cu o celulă sau alt câmp, cu spațiu între ele) și `{F:L35}` (o celulă oarecare a formularului, după adresă).

**Ce nu e testat încă:** citirea fișierului și foaia Sabloane rulează doar în Excel și au fost verificate doar prin compilare. Logica (etichete, câmpuri, recunoaștere, formate, legarea valorilor, VA01/VF01) e testată pe o copie anonimizată a formularului tău. Prima dată rulează în modul **Test**.

**Oprire:** Config → `RecunoasteFormulare` = NU (robotul ignoră formularele).

Foaia `Pasi_PT` conține 92 de pași de bază. Blocul Tichet ocupă pașii 1–2. După Enter la client, pasul 16 așteaptă până la 60 de secunde validarea sau fereastra **Partner selection**, care este tratată la pasul 17. Pasul 83 confirmă salvarea comenzii la apariția ecranului de facturare. Pasul 90 eliberează factura în contabilitate, pasul 91 închide tichetul în modul de tichete, iar pasul 92 revine la SAP Easy Access. **Harta_PT** trimite la rândurile din foaia de pași. Exemplele de mai jos păstrează numerotarea versiunilor în care au fost verificate.

### Mai multe materiale în formularele manuale PT

Formularele `PPT` și `PPT_EN` acceptă rânduri suplimentare de material în tabel, înainte de subtotal. Robotul introduce materialul, cantitatea și descrierea din fiecare rând completat. Un rând rezervat, marcat cu o liniuță, este omis dacă restul câmpurilor sunt goale. După ultima poziție, urcă la prima și intră cu `F2`. La cinci materiale, combinația este `UP*5 F2`.

Pentru fiecare poziție, robotul completează Shipping Plant, condiția de preț și prețul poziției. Codul SCB Ind. se aplică tuturor pozițiilor când există un cod valid în formular. După preț, textul facturii se scrie în **Texts** doar pe prima poziție și include **„In case of questions, your contact:”**. Poziția 2 intră în **Shipping** din **Texts** cu `CTRL+TAB*5 LEFT*5 ENTER`. De la poziția 3, robotul pleacă din **Conditions** și folosește `CTRL+TAB*6 LEFT*2` până la **Billing**, apoi `LEFT ENTER` pentru a deschide **Shipping**. În **Shipping** urmează `TAB*2 DOWN*2` pentru Plant. După preț, pozițiile de la a doua încolo rămân în Conditions. Panoul și Log-ul afișează numerele din planul extins.

**Formulare verificate (v3.9, v3.10):** PT-Charging, Recurring SSF, Kostenverrechnung (Logistik Murrhardt) și W04 au aceleași etichete (82 din 82 la locul lor), deci toate sunt recunoscute ca același formular și merg cu pașii PT. Diferă doar valorile, iar unele diferențe cereau reguli în pași (numerele de pași sunt cele din foaia `Pasi_PT`):
- **Clientul (pasul 14):** la unele formulare numărul e doar în paranteza de la `Auftraggeber (AG)`, la altele doar în `AG-Nr` (Auftraggeber fără paranteză). Pasul scrie acum `{F:AG-Nr}||{F:Kunde|PARANTEZE}||{F:Auftraggeber (AG)|PARANTEZE}`: prima variantă care are valoare.
- **Condiția de preț ZR02 la ZLA8 cu SAN (v3.21):** pasul 64 (Conditions) scrie `{F:Auftragsart+Auftragsgrund|INLOCUIESTE:ZLA8 SAN=ZR02;*=ZR03}`: **ZR02** când Auftragsart e ZLA8 și Auftragsgrund e SAN, altfel **ZR03**, ca înainte.
- **SCB doar cu un cod de 3 cifre (v3.20):** SCB Ind. e valid doar ca un cod de 3 cifre (de ex. `555 - Engineering services` → 555). Unele formulare (de ex. ESM) au în LZB-Kennzeichen textul `Empty`, care până la v3.19 pornea blocul SCB. Acum blocul SCB folosește `{F:LZB-Kennzeichen (1)|COD:3}`, iar blocul Fara SCB `{F:LZB-Kennzeichen (1)|FARA_COD:3}`. **Din v4.06** formele sunt `SCB_PT` și `FARA_SCB_PT`: la fel, plus ZLA3 cu SRD, unde robotul nu scrie SCB (SAP îl pune singur).
- **Materialul (v3.19):** când în formular materialul are un cod în paranteză (de ex. `F01S7700A3 (MAE)`), robotul scrie doar numărul (`F01S7700A3`): `{F:SNR-Nr. [1]|FARA_PARANTEZE}||{F:SNR-Nr. [1]}`. Fără paranteză, se scrie valoarea întreagă, ca înainte.
- **Alte tipuri de comandă (v3.18):** pașii de pe ecranul Overview au la „Titlu conține” doar `: Overview`, nu `OH: Overview`, ca să meargă și când titlul e altul, de ex. ZLA8 („Create debt memo sale:asset: Overview”), nu doar ZLA3 („Create Debt memo revenue OH: Overview”).
- **Centrul de cost (blocul Centru cost, pașii 28–33, v3.17):** pe tabul Account assignment robotul scrie `Sender-CO-Objekt in der GmbH (3)` (J35). La unele formulare (de ex. ESM) J35 e gol și centrul de cost nu se pune: blocul începe cu un pas **DACA** pe J35, deci fără J35 robotul sare pașii 29–33, iar F3 revine la Overview. Pentru **ZLA8 / SAN**, robotul sare completarea centrului de cost în Account Assignment și adaugă numărul din J35 pe un rând separat în textul facturii de pe prima poziție, de exemplu `82501`. **Din v3.73:** când combinația Auftragsart + Auftragsgrund **nu** e ZLA8 / SAN (deci cere centru de cost), dar J35 e gol sau are un **Profit Center** (în I35 scrie „Profit Center” sau valoarea e `P` + cifre, de ex. `P00614`), robotul se oprește înainte de SAP: „Nu are cost center (J35: …), desi combinatia … il cere”. Într-o listă de tichete, tichetul e sărit și apare în raportul de la final. **Din v3.95**, la **ZLA3 + SRD** și **ZLA7 + SSU** (exact aceste combinații) SAP nu cere centru de cost: robotul nu se mai oprește când J35 e gol sau e un Profit Center și sare blocul Centru cost (nici în textul facturii nu-l pune). **Din v4.11** la fel la **ZLA7 + SWP**.
- **Description (pasul 46):** câmpul din SAP are 40 de caractere, iar o descriere avea 67. Pasul scrie acum `{F:Beschreibung der Position [1]|STANGA:40}`, adică primele 40 de caractere (ca la Ctrl+V). Fără limită, cu saltul automat al SAP, restul textului ar fi ajuns în câmpul următor.
- **Purch. Order No. (pasul 18):** `{F:Vertragsnummer|DOAR_PO}||{F:Empfänger CO-Objekt (beim Kunden) [1]|FARA_PO}`. Întâi PO-ul de jos (`Vertragsnummer`, H75), dar doar când acolo scrie „PO…” (la W04); altfel K35, fără „PO” în față, ca înainte: la un formular e numărul PO, la altul „PO …” (scrie doar numărul), la altul două obiecte CO despărțite prin „;” (rămân așa). Dacă formularul nu are un PO sau o referință de client cu cifre, pentru vânzările ZLA8 cu motiv SAN câmpul rămâne gol. Pentru celelalte fluxuri PT, lipsa ambelor valori oprește rularea înainte de SAP. **Din v3.95** nu mai oprește: robotul afișează avertismentul „Formularul nu are PO” cu Da și Nu (de ex. H75 „see attachement”, K35 „n.a.”). **Da** sau **niciun clic în 60 de secunde** = câmpul rămâne gol și facturarea continuă (rând în Log); **Nu** = tichetul se oprește înainte de SAP (într-o listă e sărit). **Din v3.74, la ZLA8 / SAN** pasul are încă o variantă, după prima: `{F:Vertragsnummer|PO_VANZARE_PT}`, care ia numărul PO și când H75 scrie `PurchaseOrderNr.'8380000001; …` (sau `Purchase Order …`), nu doar „PO…”. Așa câmpul nu mai rămâne gol la vânzările PTDE. **Din v4.11, la ZLA7 / SWP**, după PO vine referința din `Vertragsnummer` (H75, chenarul Vertragliche Grundlage der Verrechnung), fără apostroful din față și cel mult 34 de caractere: `{F:Vertragsnummer|REFERINTA_PT}`, înainte de K35 (secțiunea „PT: la ZLA7 cu SWP, fără cost center și cu referința în loc de PO”).
- **K35 și în text (pasul 71; 85 în v3.17–v3.21, 84 în v3.16, 83 în v3.12–v3.15, 82 până la v3.11):** după descriere (`Detaillierte Leistungsbeschreibung`), K35 vine pe un rând nou, doar dacă nu apare deja în descriere: `{F:Detaillierte Leistungsbeschreibung}{F:Empfänger CO-Objekt (beim Kunden) [1]+L35|RAND_NOU_DACA_LIPSESTE}{F:Vertragsnummer|RAND_NOU_PO}`. La PT-Charging și Recurring SSF e deja în descriere (nu se repetă), la Kostenverrechnung se adaugă. Când se adaugă, textul se lipește cu Ctrl+V (are două rânduri). `+L35` = împreună cu celula din dreapta: la W04, K35 = „Kostenstelle” și L35 = numărul sunt celule separate, deci în text vine „Kostenstelle <numărul>”; la celelalte formulare K35:L35 e o singură celulă și L35 e gol. **PO-ul și în text:** la sfârșit, PO-ul din `Vertragsnummer` (H75) vine pe încă un rând, ca „PO <număr>”, doar când acolo scrie „PO…” (la W04) și numărul nu e deja scris în descriere sau în rândul cu K35 (nici ca „PO 87…”, „PO87…”, „PO-Nr. 87…” sau doar numărul). La W04 textul are deci trei rânduri: descrierea, „Kostenstelle <numărul>” și „PO <numărul>”; la PT-Charging, Recurring SSF și Kostenverrechnung nu se adaugă nimic (`Vertragsnummer` nu e PO sau PO-ul e deja în descriere). Dacă `Vertragsnummer` e gol sau nu e PO, robotul nu se oprește: rândul pur și simplu lipsește. **Din v3.74, la ZLA8 / SAN** pasul se termină cu `{F:Vertragsnummer|RAND_NOU_PO_PT}`: pe ultimul rând vine tot textul din H75 (cu PO-ul și tichetul CS), nu doar „PO <număr>”. De ex.: descrierea, „Kostenstelle <numărul>” (K35 + L35, dacă nu e deja în descriere), centrul de cost din J35 (de ex. `82501`) și `PurchaseOrderNr.'8380000001; Anlagenverkaufsantrags Workflow (Ticket CS1000001); …`. Fără PO sau fără tichet CS în H75, robotul se oprește înainte de SAP.
- **Auftragsart ZLAW → ZLA3 (pasul 6) și Auftragsgrund S30 → SGK (pasul 21), v3.10:** `{F:Auftragsart|INLOCUIESTE:ZLAW=ZLA3}`, `{F:Auftragsgrund|INLOCUIESTE:S30=SGK}`. Alte valori rămân cum sunt (celelalte formulare au deja ZLA3 / SGK). Mai multe înlocuiri într-un pas: `INLOCUIESTE:ZLAW=ZLA3;ZLAX=ZLA4`.
- **Serv.rendered (pașii 35–37, v3.10):** data din `Leistungszeitraum bzw -datum` (G24) intră în câmpul Serv.rendered din Overview, tab-ul Item overview: robotul se oprește acolo (`CTRL+TAB*5 TAB*2`), scrie `{F:Leistungszeitraum bzw -datum|dd.mm.yyyy}`, apoi `URMATORUL F4` (câmpul plin trece singur în Billing block, F4 deschide lista, ca înainte). G24 e o dată (uneori `=TODAY()`); în Excel se vede lună-zi-an, dar robotul o scrie zz.ll.aaaa, ca în SAP.
- **Popup-ul de taxe „Information” (pasul 49, v3.12):** la unele formulare (de ex. clienți din UK), după ENTER-ul de după descrierea poziției (pasul 47), SAP deschide popup-ul „Taxes have been re-determined”. Pasul 49 (TASTE_DACA_APARE, Titlu conține = Information) îi dă ENTER; robotul îl așteaptă 3 s și, dacă nu apare, merge mai departe. Până la v3.11 robotul se oprea la pasul 62 (acum 50), cu „Asteptam fereastra … OH: Overview”.
- **W04: moneda EUR (pașii 23–27) și SCB indicator 555 (blocul SCB, pașii 56–61; 68–73 până la v3.11), v3.10.** Câmpurile le-am găsit în înregistrarea ta „Învață SAP UI nou”:
  - **Doc. Currency** e în Header Data, tab-ul Sales, grupul Pricing and Statistics, primul câmp după Order Reason. Robotul trece acolo cu CTRL+TAB, selectează moneda propusă de SAP (Ctrl+A) și scrie `{F:Dok.Währung}` (N8, EUR). Merge la toate formularele: unde SAP propune deja EUR nu se schimbă nimic, la W04 USD devine EUR. După EUR, SAP deschide singur **lista de istoric** de sub câmp (mini-fereastra de selecție, nu e popup): pasul **39** (ASTEAPTA_LISTA) o așteaptă să apară (cel mult 1,5 s), altfel tastele pasului următor ajung înaintea ei și SAP le ia ca pe un ENTER. Când moneda din template e alta decât cea propusă de SAP, după ENTER-ul de la pasul 40 (spre tab-ul Account assignment) apare popup-ul **Information**: pasul **41** (TASTE_DACA_APARE, Titlu conține = Information) îi dă ENTER; robotul îl așteaptă 3 s și, dacă nu apare, merge mai departe.
  - **SCB Ind.** e în Item Data, tab-ul Additional data B, grupul Z4-Reporting. Blocul **SCB** începe cu un pas **DACA** `{F:LZB-Kennzeichen (1)|PRIMUL}`: rulează doar dacă formularul are SCB completat (W04: „555 - Engineering services” → 555); altfel robotul sare tot blocul. După SCB se întoarce pe tabul Shipping, ca pasul spre Conditions să meargă la fel, cu sau fără SCB. **Din v3.14**, întoarcerea (pasul 61; 75 în v3.17–v3.21, 74 până la v3.16) pornește mereu din câmpul SCB Ind.: după `555` SAP sare singur în câmpul următor doar dacă nu s-a deschis lista de istoric, așa că până la v3.13 tastele porneau uneori din alt câmp, iar `ZR03` ajungea în Bewilligungsort. Pasul începe acum cu `URMATORUL SHIFT+TAB`. **Din v3.16** (tastele tale din v3.15): `URMATORUL SHIFT+TAB CTRL+TAB*7 LEFT*8 ENTER`, adică blocul SCB deschide singur Conditions. Fără SCB, Conditions îl deschide blocul nou **Fara SCB** (pașii 62–63): un pas DACA `{F:LZB-Kennzeichen (1)|FARA_COD:3}` (până la v3.19 `LIPSA`), care rulează doar când formularul nu are un SCB valid, apoi `RIGHT*2 ENTER` (Shipping → Conditions). Nu sări din Panou doar unul dintre blocurile SCB și Fara SCB: fără niciunul, Conditions nu se mai deschide. **Din v4.12** blocul SCB se termină cu un `ASTEAPTA_SCHIMBARE` cu `MIN:10000|FARA_SCB:VA01`: dacă Conditions nu s-a deschis (SCB Ind. gri), robotul iese cu /n fără salvare și reia comanda fără SCB (secțiunea „PT: SCB Ind. gri, robotul reia comanda fără SCB”).
  - Tastele până la cele două câmpuri sunt deduse din pașii tăi care merg (aceleași CTRL+TAB ca la Order Reason și la Shipping). **Verificate în SAP pe formularul W04 (17.11.2026): moneda și SCB ies la locul lor.** Dacă după o schimbare în SAP un câmp nu mai iese unde trebuie, Rulare cu poze arată unde a ajuns cursorul și se corectează un număr de TAB-uri.
- Textele pe mai multe rânduri din Excel (Alt+Enter) se scriu pe un rând, cu spațiu între rânduri; SAP le rupe singur pe ecran.

## Cum adaugi un pas

1. Deschide foaia de pași a sistemului (Panou → *Pasi (sistem activ)*).
2. Dă click pe pasul **după** care vrei pasul nou.
3. Apasă **+ Pas după selecție** (sau **+ Pauză după selecție** pentru o pauză de 1000 ms).
4. Completează Valoare (și Titlu conține, dacă e alt ecran). Listele derulante îți arată variantele.
   - Dacă tastele pasului sunt pentru un **popup** (de ex. Choose Layout, Export as), pune Fereastra = **POPUP** și Titlu conține = titlul popup-ului. Pasul nou copiază Fereastra și Titlul de pe rândul de deasupra, așa că verifică-le.
   - Robotul trimite tastele doar ferestrei din pas. Dacă în față e alta, așteaptă TimeoutSec și se oprește. Mesajul de oprire îți spune ce să pui la Fereastra și la Titlu conține.
5. Apasă **Validează pașii**. Pașii cu probleme primesc Nr-ul roșu și primești lista lor.

Nr se renumerotează singur. Poți scrie și direct sub tabel: rândul intră în tabel și primește Activ = DA.

## Cum schimbi o pauză sau un timp de așteptare

- **O pauză anume:** în foaia de pași, rândul PAUZA, coloana Valoare (milisecunde: 1000 = 1 secundă).
- **Așteptarea unui ecran anume:** coloana *Timeout sec* a acelui pas.
- **Pentru toți pașii:** Config, secțiunea TIMPI DE AȘTEPTARE (TimeoutSec, PauzaTasteMs, PauzaPasMs).

## Viteză: așteptări inteligente în loc de pauze fixe

Robotul nu mai are pauze fixe în pașii S4. Folosește trei feluri de așteptare inteligentă.

**1. După fiecare ecran nou.** Robotul așteaptă cel mult `PauzaPasMs` (1000 ms). Pleacă mai devreme când ecranul a stat nemișcat `LinisteEcranMs` (300 ms):
- pe ecranul SAP, doar dacă mouse-ul e deasupra ferestrei și nu arată clepsidra;
- la popup-uri (Export as, Save As, Find Variant, Multiple Selection), oricum: un popup apărut înseamnă că SAP a terminat cererea;
- înainte de pașii care creează documente (8 și 31) robotul așteaptă mereu tot.

**2. ASTEAPTA_SCHIMBARE**, la ecranele al căror titlu nu se schimbă cât lucrează SAP. E folosită în pașii 9, 11, 26, 28, 30, 32, 40, 42, 44, 46, 48 din `Pasi_S4` (și în VF31: 62, 64, 66, 69) (din v3.22 pașii 1–2 sunt blocul Tichet; în v3.10–v3.21 numerele erau cu 14 mai mari).
- Chiar înainte de **ultima tastă** a pasului anterior, robotul face o copie a ferestrei SAP.
- Apoi așteaptă ca fereastra să se schimbe cu cel puțin 200 de pixeli față de copie și să stea nemișcată *liniștea* din Valoare.
- Cât mouse-ul e pe SAP și arată clepsidra, robotul așteaptă. După ce clepsidra dispare, ajung 0,5 s de liniște, sau 1 s după crearea comenzilor și a facturilor.
- Dacă nu se vede nicio schimbare, așteaptă pauza veche plus `PauzaPasMs`, adică exact cât aștepta înainte.
- Valoare = `liniste|rezerva` în ms, de ex. `800|3000`. Timeout sec = cât așteaptă cel mult cât SAP tot lucrează.
- **Din v4.12**, opțional: `liniste|rezerva|MIN:<pixeli>`, de ex. `500|2000|MIN:10000`. Dacă ecranul s-a schimbat mai puțin decât MIN (tabul cerut nu s-a deschis), robotul se oprește înainte de pasul următor. Cu încă `|FARA_SCB:<bloc>` (doar la PT, după SCB), în loc să se oprească iese cu /n fără salvare și reia blocul fără SCB. MIN cere fereastra SAP și o rezervă mai mare ca 0. Cu Config AsteptareInteligenta = NU, MIN nu se verifică (rând în Log).

**Între taste (v3.98):** după TAB, CTRL+TAB și textul tastat robotul așteaptă ca SAP să termine tasta (secțiunea
„Ritmul SAP și pasul VERIFICA”).

**3. TASTE_PANA_LA**, pentru drumul înapoi cu F3: pașii 17, 33, 55 și 70 din `Pasi_S4`.
- Robotul apasă F3, așteaptă inteligent, apoi verifică titlul. Repetă până ajunge la „SAP Easy Access”.
- Un F3 pierdut se reapasă după 2,5 s fără nicio schimbare pe ecran.
- Nu apasă niciodată după ce a ajuns la țintă.
- Valoare = `taste|maxim apăsări`, de ex. `F3|5`. Titlu conține = ecranul la care trebuie să ajungă.
- Înlocuiește vechile lanțuri: pauza de 3 s + F3, F3, F3 de după exporturi și F3, F3 de după facturare. Așa a dispărut și locul unde se pierdea un F3.

**Ce scrie în Log:**
- la fiecare ecran: „ecran așezat în 0.4 s (SAP liber)” sau „(popup nemișcat)”;
- dacă fereastra pasului n-a fost imediat în față: „fereastra pasului în față după 9.8 s (până atunci în față: …)”. Așa se vede cât a lucrat SAP înainte să apară ecranul sau popup-ul;
- la ASTEAPTA_SCHIMBARE: „SAP a terminat după 3.4 s … | schimbare 1240 px față de înainte de tastă; prag 200 px”;
- la TASTE_PANA_LA: „am ajuns la 'SAP Easy Access' după 3 x F3 în 2.9 s (Sales Order Creation Tool > …)”;
- la final, durata totală a rulării.

**Sfaturi:**
- Lasă mouse-ul **deasupra ferestrei SAP** cât rulează robotul, într-o zonă goală, nu în colțul de oprire.
- Dacă un pas pleacă prea devreme, mărește *liniștea* la pasul acela, sau `LinisteEcranMs` în Config.

**Setări de viteză în Config:**
- `PauzaPasMs` = 1000: maximul după un ecran nou.
- `LinisteEcranMs` = 300. 0 = mereu `PauzaPasMs`.
- `PauzaTasteMs` = 10. Din v3.98 contează doar după ENTER, F-uri și săgeți (și la ritmul simplu); între TAB-uri și litere robotul ține ritmul SAP (`RitmSap`, `LinisteTastaMs`).

**Testul pe calculatorul tău, fără SAP:** Panou → ⋯ → Teste → **5** (Notepad). Testul **6** verifică tastarea directă a textelor.

**Dacă ceva nu merge:** `LinisteEcranMs` = 0 oprește așezarea rapidă a ecranelor. `AsteptareInteligenta` = NU face din ASTEAPTA_SCHIMBARE pauze fixe.

**Exportul:** dacă SAP deschide exportul în **alt** Excel, robotul observă imediat și citește fișierul de pe disc. În Log scrie cum a obținut exportul și în cât timp.

## Textele: tastate, tranzacțiile cu Ctrl+V

**Implicit (`TextPrinTaste` = DA):**
- **Tranzacțiile** din caseta de comandă (la S4 pașii 4, 19, 35 și 57, textul de după CTRL+/) se lipesc cu **Ctrl+V**. Când primește litere tastate, SAP GUI deschide acolo lista de căutare a tranzacțiilor. Așa s-a oprit v3.3, iar TAB LEFT din v3.5 nu a ajutat.
- **Celelalte texte** (la S4 pașii 6, 13, 38 și 50: calea fișierului, numele exporturilor, data) se **tastează** literă cu literă, fără clipboard. Regula de siguranță e aceeași ca la taste: fiecare literă pleacă doar dacă fereastra așteptată e în față.
- **Clipboardul** rămâne pentru tranzacții, pentru lista de comenzi de la pasul 24 (S4) și pentru textele cu mai multe rânduri sau mai lungi de 200 de caractere. Robotul nu-l mai recitește imediat după ce l-a scris. Proprietarul clipboardului e o fereastră ascunsă a robotului, nu Excel.
- În Log, coloana Taste arată „(tastat)” sau „CTRL+V”.

**Dacă ceva nu merge:** `TextPrinTaste` = NU trimite toate textele cu Ctrl+V, ca în v3.4–v3.4.3. Pune NU și dacă SAP GUI e setat să sară singur la câmpul următor când un câmp se umple: data de la pasul 38 (S4) umple exact câmpul.

**Lista de istoric a SAP** (v3.9). Când tastezi o valoare folosită înainte, SAP GUI deschide sub câmp o listă cu valorile vechi. Uneori lista ajunge în față și, cât e deschisă, SAP nu mai sare singur în câmpul următor când valoarea umple câmpul. Până la v3.8, robotul se oprea aici cu „fereastra din prim-plan s-a schimbat”. Din v3.9:
- lista contează ca ecranul de sub ea: robotul nu se mai oprește, iar tastele trec prin ea în câmp, ca atunci când tastezi tu;
- tasta **URMATORUL** (după o valoare care umple câmpul) apasă TAB doar când lista a oprit saltul;
- în Log apare un rând la fiecare pas în care lista a fost deschisă, iar la sfârșitul rulării unul cu numărul lor.

Din v3.98 robotul așteaptă și ca lista să se închidă între taste (ritmul SAP), iar pasul VERIFICA o închide înainte să citească câmpul.

Robotul merge totuși cel mai sigur fără listă: **SAP GUI → Options → Local Data → History → Off**, apoi redeschizi SAP Logon.

## Tasta URMATORUL și pașii noi (v3.9)

**URMATORUL** (în Valoare, ca orice tastă: `URMATORUL CTRL+A`). Se pune după un TEXT care umple câmpul (ZLA3, 0060, ZR03), ca să ajungă cursorul în câmpul următor:
- SAP sare singur acolo (*Automatic TAB*, cum e la tine), deci de obicei URMATORUL nu apasă nimic;
- apasă TAB doar dacă lista de istoric a oprit saltul;
- Config → `SapSaltAutomat` = NU (saltul automat oprit în SAP GUI, pe alt calculator): URMATORUL apasă mereu TAB.
În Log scrie ce a făcut (de ex. „URMATORUL: nimic (SAP a sărit singur…)”).

**TASTE_DACA_APARE** — tastele din Valoare, doar dacă fereastra pasului apare:
- așteaptă fereastra cel mult **Timeout sec** al pasului (gol = `TimeoutPopupOptionalSec` din Config, 5 s);
- dacă apare, trimite tastele; dacă nu, scrie în Log „nu a apărut… sar peste pas” și merge mai departe;
- e pentru popup-urile care apar doar uneori, de ex. *Partner selection*, care apare doar la clienții cu mai mulți Ship-to;
- Valoare goală (v3.10) = doar așteaptă fereastra, fără taste;
- dacă fereastra e un POPUP și nu apare, se sar și pașii **imediat următori de pe același popup** (același „Titlu conține”): așa rulează pașii învățați pentru o fereastră nouă doar când ea apare (vezi „Învață diferența”).

**Fereastra WEB** (v3.10) — pasul se face într-o pagină din browser (de ex. tichetele); „Titlu conține” = o bucată din titlul paginii. Robotul aduce browserul în față dacă nu e deja; după pașii WEB, la primul pas SAP aduce SAP înapoi (și îl deschide din SAP Logon dacă trebuie).

**ASTEAPTA_FISIER** (fereastra `-`) folosește calea formularului salvat de **TICHET_DESCHIDE**. Pentru un flux care descarcă fișierul prin alte acțiuni, așteaptă un fișier nou în Downloads (implicit 60 de secunde). Robotul verifică formularul și pașii înainte de SAP. La o rulare reală verifică istoricul după numărul tichetului, iar pentru un fișier fără tichet după calea completă.

**CITESTE TICHET** (v3.10) — numărul tichetului din titlul paginii (de ex. `AFC0002639`), pentru Rezultate și pentru `{TICHET}` în pașii de după. Dacă titlul nu-l are, robotul merge mai departe.

**CITESTE** — Valoare = `FACTURA` sau `COMANDA`:
- după creare, SAP propune numărul documentului în câmpul de start al tranzacțiilor de modificare sau afișare (VF02 pentru factură, VA03 pentru comandă);
- pasul face Ctrl+A, Ctrl+C în acel câmp și scrie numărul în **Rezultate** (și în `{FACTURI}` / `{COMENZI}` pentru pașii următori);
- dacă nu poate citi, notează în Log și merge mai departe, pentru că documentul e deja creat; în Rezultate rămâne rândul „creat în SAP”.

**Rândurile „LENT:” din Log.** Dacă într-un pas ceva ține Excel ocupat peste 0,3 s, după pas apare un rând „LENT:” care spune ce a fost și cât a durat. De exemplu: `LENT: punere in clipboard (95 caractere) 2.10 s [golire 2.05] [clipboardul era al: ...]`. Sunt măsurate:
- clipboardul, cu programul care îl avea înainte;
- apăsările de taste și tastarea textelor, dacă Windows le ține (de exemplu un program care urmărește tastatura);
- citirea ferestrei din față;
- copia și compararea ecranului;
- scrierea în Log, actualizarea Panoului și închiderea exportului în Excel;
- timpul în care Excel își procesează propriile mesaje.

Dacă Excel mai apare „Not responding”, rândurile „LENT:” arată ce l-a ținut ocupat.

**Testul 6** (Panou → ⋯ → Teste) tastează un text cu `/`, `\` și diacritice într-un Notepad nou și îl compară. Arată că tastarea directă merge pe calculator. Despre câmpurile SAP nu spune nimic.

## Stare: comenzi și facturi create

În modul **Tichete**, cardul din Panou arată comenzile și facturile înregistrate pentru tichetul curent. Dacă două tichete au câte un atașament numit `Model.xlsx`, fiecare își păstrează propriul total. În modul **Fișiere**, Panoul afișează grupul cel mai recent asociat căii selectate.

- O rulare în **Test** păstrează valorile deja înregistrate. Un tichet nou începe cu zero.
- un contor apare doar dacă pașii sistemului activ citesc acel număr: la **S4 (PHL)** ambele (exporturile de comenzi și de facturi), la **PT** doar facturile (pasul CITESTE din VF02). Numărul comenzii nu se citește la PT (nu are pași VA03), deci contorul de comenzi nu apare. Comanda creată rămâne totuși notată în Rezultate („creat în SAP”), ca o rulare dublă pe același fișier să fie semnalată.

**O clipă fără nicio fereastră în față** (v3.10): uneori, când SAP își reface ecranul, Windows nu are nicio fereastră în prim-plan pentru o fracțiune de secundă. Înainte, robotul se oprea cu „Fereastra din prim-plan s-a schimbat… Acum este: (nicio fereastra)”. Acum așteaptă cel mult 2 s să revină SAP și merge mai departe (în Log apare un rând „LENT:” cu cât a așteptat). Dacă în față apare altă fereastră adevărată, se oprește ca înainte.

## Pași la 5 s (debugging) — v3.10

Panou → **Alte moduri ▾ → Pași la 5 s**: rulează ca **PORNEȘTE**, în modul ales (Test sau Real), **toți pașii**, dar așteaptă **5 secunde înainte de fiecare pas**, ca să vezi ce face:
- **numărătoarea inversă e în rândul de detaliu al stării**: „Pasul 23 in 5 s”, „in 4 s” … „in 1 s”, apoi „Pasul 23 acum” cât se face pasul;
- în locul lui PORNEȘTE apare **⏸ Pauza**: un click = pauză (butonul devine **▶ Reia**, chihlimbar, „PAUZA - pasul 23”); încă un click = continuă numărătoarea;
- înainte de fiecare pas robotul aduce înapoi în față fereastra pasului (SAP, popup-ul SAP deschis sau browserul cu tichetul), dacă între timp ai dat click în Excel;
- **din v3.13:** dacă SAP e deja în față, robotul nu-l mai reactivează. Până la v3.12, reactivarea închidea lista de istoric a SAP de sub câmp, așa că valorile următoare ajungeau în același câmp (de ex. Sales Organization pe ecranul inițial VA01 sau SCB Ind. cu ZR03 după el). Un pas care începe cu **URMATORUL** se face imediat după textul de dinainte, fără cele 5 s: el trebuie să vadă lista de istoric exact cum a lăsat-o textul;
- **atenție:** orice click în Excel cât merge numărătoarea, inclusiv pauza de pe buton, mută focusul din SAP și închide lista de istoric. Dacă îl dai imediat după ce robotul a scris un text într-un câmp SAP, pasul următor poate greși la fel; atunci oprește și pornește din nou;
- **OPREȘTE** (sau tasta Pause) oprește oricând; la sfârșit revine PORNEȘTE;
- face și **poze**, ca „Rulare cu poze”: după fiecare pas, iar la sfârșit (sau la oprire) arhiva `.zip` din `Downloads\Robot SAP rulari\`, pe care mi-o poți trimite.

Cele 5 secunde se schimbă din Config: `DebugPauzaSec` (secțiunea TIMPI DE AȘTEPTARE); meniul arată valoarea din Config.

## Rulare cu poze (verificare) — v3.10

Panou → **Alte moduri ▾ → Rulare cu poze**: rulează ca **PORNEȘTE**, în modul ales (Test sau Real), dar după fiecare pas face o **poză a ecranului SAP** (cu popup-ul, dacă e unul). Pe ea se vede unde a ajuns pasul: în ce câmp e cursorul, ce fereastră s-a deschis.
- **Test** (recomandat pentru pași noi): se oprește înainte de primul pas care creează documente, deci nu salvează nimic. **Real**: pozele acoperă și salvarea și facturarea.
- La sfârșit (sau la oprire) face o arhivă `.zip` în `Downloads\Robot SAP rulari\` și o arată în Explorer. Arhiva are pozele (`012_pas12_TEXT.jpg`...), `rulare.txt` (pas → poză, ce fereastră era în față după pas, rezultatul), `log.txt` (Log-ul rulării) și `pasi.txt`.
- **Mi-o trimiți**, mă uit poză cu poză unde a ajuns fiecare pas și îți dau pașii corectați. Nu mai cauți tu de ce n-a mers.
- Rularea e puțin mai lentă: după fiecare pas așteaptă 0,35 s, ca SAP să deseneze ecranul înainte de poză.

## Învață diferența — v3.10

Când robotul se oprește la un pas fiindcă în SAP e altceva decât știu pașii (o fereastră nouă, de ex. un avertisment care apare doar la unii clienți, sau un ecran care nu vine), mesajul de oprire te întreabă **„Învață diferența?”**:
1. **Da** → robotul pornește singur înregistrarea (cu poze, ca la Învață sistem nou). Treci în SAP și faci de mână, cum îți e comod, ce trebuia făcut ca să ajungi la ecranul pe care îl aștepta pasul (de ex. închizi fereastra nouă, completezi ce cere, apeși OK).
2. Apeși **Pause** (sau Stop înregistrare).
3. Robotul propune, în foaia **Propunere**, pașii de **adăugat înainte de pasul** la care s-a oprit:
   - **fereastră nouă:** pașii de pe ea rulează **doar când ea apare** (primul devine `TASTE_DACA_APARE`); la formularele fără fereastra asta robotul trece mai departe;
   - **diferență pe ecranul așteptat** (nu o fereastră nouă): pașii ar rula mereu, deci sunt marcați VERIFICA;
   - **click-urile** apar ca pași de completat (VERIFICA): robotul nu dă click.
4. **✔ Aplică** îi adaugă în `Pasi_<sistem>` înainte de pasul acela; pașii de acum rămân, cei de după se renumerotează.
5. Arhiva (Explorer) are tot: rularea (dacă a fost cu poze) și ce ai făcut de mână, cu poze. Dacă ai folosit click-uri sau nu ești sigur, **mi-o trimiți** și îți dau pașii cu taste.

## Învață SAP UI nou (harta ecranelor) — v3.10

Panou → **⋯ → Invata SAP UI nou**. E înregistrarea de la „Învață sistem nou”, dar pentru **cum arată ecranele SAP**, nu pentru pași: din ea se face harta ecranelor (o foaie `Harta_<sistem>` cu câmpurile la locul lor, ce valoare intră în fiecare și ce scurtături duc acolo; pentru PT e gata: **Harta_PT**).

1. Alege în Panou sistemul (de ex. PT) și apasă **Învață SAP UI nou** → OK.
2. Treci în SAP și arată-i ecranele, pe rând: deschide tranzacția (de ex. VA01) și treci cu **TAB** prin câmpuri, în ordine, câte unul și rar (ca să se vadă în poze unde e cursorul); deschide fiecare tab al ecranului (Ctrl+Tab sau click) și popup-urile lui; folosește scurtăturile obișnuite (Enter, F3, Ctrl+S, meniurile cu Alt).
3. Nu trebuie să salvezi nimic în SAP: poți ieși cu F3, fără salvare.
4. Oprire: **Stop înregistrare** sau tasta **Pause** (singură după 60 de minute).

Pozele sunt ca la „Învață sistem nou” (fereastra SAP întreagă, cu popup-ul deasupra; cerc roșu la click), dar se fac **mereu** (chiar dacă `CapturiInregistrare` = NU) și **la fiecare tastă**, inclusiv la TAB-urile repetate. La oprire nu propune pași: face direct arhiva (`Downloads\Robot SAP inregistrari\<data_ora>_SAP_UI.zip`, cu pozele, foaia Inregistrare și pașii sistemului activ) și o deschide în Explorer. Trimite-mi arhiva și fac harta.

## Trecerea pe o versiune nouă: Importă din versiunea veche

Ca să nu refaci setările la fiecare versiune nouă:
1. Deschide fișierul nou și apasă **Enable Content**.
2. În foaia **Config**, apasă **⇩ Importă din versiunea veche** și alege fișierul tău de până acum.
3. Răspunde la cele două întrebări:
   - **Pașii:** *Nu* păstrează pașii versiunii noi, recomandat când versiunea aduce pași îmbunătățiți. *Da* îi aduce pe ai tăi.
     Sistemele livrate gata făcute cu versiunea (din v3.10: **PT**, fost R3_PPT) își păstrează pașii noi chiar dacă răspunzi *Da*. La trecerea de la v3.8 la v3.9, răspunde **Da**: îți păstrezi pașii celorlalte sisteme, iar PT rămâne cu pașii rescriși.
     Pașii tăi vechi fără blocul **Tichet** îl primesc singuri în față, ca Process tickets mode să meargă pe toate sistemele.
   - **Timpii** (secțiunea TIMPI DE AȘTEPTARE): *Nu* păstrează timpii noi. *Da* îi aduce pe ai tăi.
4. Restul setărilor (fișier de intrare, mod Test sau Real, sisteme), Log-ul, Rezultatele și formularele învățate (foaia Sabloane, din v3.8) se copiază mereu. Excepție: `TextPrinTaste` nu se copiază; în fișierul nou rămâne valoarea versiunii noi (DA).
   Un formular legat de un sistem care nu există sau ai cărui pași nu scriu nimic din formular (`{F:...}`) e legat singur de sistemul livrat (PT).
   Formularul livrat **PPT** rămâne **primul** în foaia Sabloane (pașii PT livrați folosesc numele câmpurilor din el); formularele tale vin după el, iar unul vechi cu același nume („PPT”) e înlocuit. Mesajul de la sfârșit îți spune asta. Mesajul de la sfârșit îți spune ce formular a trecut și de pe ce sistem.
   Sistemul `R3` (scos în v3.9) nu se mai aduce din fișierul vechi: nici coloana din Config, nici foaia `Pasi_R3`. Dacă era sistemul activ, rămâne cel din versiunea nouă.
   Sistemele redenumite în v3.10 (`S4HANA` → `S4`, `R3_PPT` → `PT`) vin cu numele nou: setările din coloana lor, `SistemActiv`, pașii, formularele din Sabloane și coloana Sistem din Log și Rezultate. Mesajul de la sfârșit îți arată redenumirile.
5. Salvează fișierul nou.

Fișierul vechi se deschide doar pentru citire, fără să-i ruleze macro-urile.

## Cum sari pași fără să-i ștergi

- **Un pas:** Activ = NU (rândul devine gri și tăiat).
- **Un bloc întreg** (de ex. *Export facturi V.21*): click pe bloc în Panou, secțiunea 3. Blocurile sărite apar cu ✖.
- **Un bloc doar la unele formulare — pasul DACA (v3.10):** primul pas al blocului are Actiune = **DACA**, Fereastra = `-` și Valoare = o valoare din formular (de ex. `{F:LZB-Kennzeichen (1)|PRIMUL}`). Dacă e goală în formular, robotul sare pașii următori din același bloc (în Log: „DACA … gol în formular”); dacă are valoare, blocul rulează. Valorile din blocul sărit nu se mai cer la verificarea formularului. Exemplu: blocul **SCB** din `Pasi_PT`.

## Harta ecranelor: foaia Harta_PT (v3.10)

Lângă `Pasi_PT` e foaia **Harta_PT**: ecranele SAP ale sistemului PT (VA01, VF01, VF02, cu popup-urile Partner selection și Cost center), desenate ca la tine (tema închisă, aceleași câmpuri, tab-uri și grupuri, din pozele „Învață SAP UI nou”):
- **galben** = câmp completat de robot, cu numărul pasului (de ex. „20 Auftragsart”, „38 Waehrung”, „49 Leistungsdatum”, „72 SCB”); **click** pe el te duce la pasul din `Pasi_PT`; ținând mouse-ul pe el vezi tot pasul (valoarea, din ce celulă a formularului, regula);
- rândul **„Tastele robotului”** = câte un buton pentru fiecare scurtătură folosită pe ecran (Enter, F3, F4, Ctrl+Tab, Ctrl+S, Alt+S B…), cu pașii care o folosesc;
- butoanele din bara SAP pe care le apasă robotul sunt tot galbene (de ex. „Release to accounting · 99”, „Antet · 33”, „Popup Information · 41”);
- **legenda din dreapta** fiecărui ecran: pașii lui, în ordine, ce scriu, din ce celulă a formularului (de ex. Auftragsart (H27): ZLAW → ZLA3) și cu ce regulă.

Sus e cuprinsul (click = sari la ecran). Harta se face din pașii PT la fiecare versiune: dacă se schimbă pașii, numerele și valorile de pe hartă urmează pașii. Pentru alt sistem (de ex. S4/PHL): **Învață SAP UI nou** pe acel sistem și îmi trimiți arhiva.

## Config: Comun și coloanele de sistem

- **Comun** = valoarea pentru toate sistemele.
- O valoare scrisă în coloana unui sistem o înlocuiește pe Comun **doar pentru acel sistem**, iar celula devine galbenă. Gol = se folosește Comun.

| Cheie | Ce face |
|---|---|
| SistemActiv | Sistemul activ (foaia de pași și coloana din Config pe care le editezi). La rulare, sistemul îl alege fișierul / formularul din tichet. Din v3.46: gol până alege formularul (în Tichete se golește la fiecare PORNEȘTE); cât e gol, robotul lucrează cu primul sistem (S4) și Panoul arată „-”. |
| SapTitluContine | Fragment din titlul ferestrei SAP care identifică sistemul. Pe S4 e `PHL` (SID-ul din titluri), pe PT e `PPT`, pe POE `POE`, pe EP1 `EP1`. Cu ambele sisteme deschise, robotul alege fereastra corectă. |
| SapClase / PopupClase | Clasele ferestrelor SAP. Le vezi cu Diagnostic ferestre. |
| TimeoutSec | Câte secunde așteaptă un ecran. |
| TimeoutExportSec | Câte secunde așteaptă ca Excel să deschidă exportul. |
| PauzaTasteMs | Pauza dintre două taste: 10 ms (pe lângă 15 ms fixe în cod). Din v3.98 doar după ENTER, F-uri și săgeți și la ritmul simplu. |
| RitmSap / LinisteTastaMs / AsteptareTastaMaxMs | v3.98: DA = după TAB, CTRL+TAB și textul tastat robotul așteaptă ca SAP să termine (liniște 30 ms, cel mult 3000 ms pe tastă). NU = ca până la v3.97. Mărește liniștea la 60 dacă SAP tot pierde câmpuri. |
| PauzaPasMs | Cel mult atât așteaptă robotul după ce apare un ecran: 1000 ms. Mai puțin doar când vede că SAP e liber. |
| LinisteEcranMs | Cât trebuie să stea nemișcat un ecran nou ca robotul să plece înainte de PauzaPasMs: 300 ms. Pe SAP doar cu mouse-ul deasupra și fără clepsidră; la popup-uri oricum. |
| LinisteEcranLocalMs | v4.00: după TAB-uri și text, ecranul stă nemișcat atât (100 ms), cu procesorul SAP liniștit, în loc de LinisteEcranMs. 0 = LinisteEcranMs. |
| ServerContoare | v4.03: MASOARA = după ENTER / F-uri robotul scrie în Log când a răspuns serverul (contoarele I/O ale SAP Logon). DA = le și folosește ca să nu aștepte tot PauzaPasMs cu mouse-ul în altă parte. NU = nimic. |
| EnergieRulare | v4.01: DA = cât rulează robotul, ceasul Windows pe 1 ms, Excel și SAP fără economie de energie, fără sleep. NU = ca până la v4.00. |
| PauzaIntreTicheteSec | v4.01: pauza dintre tichetele unei liste, în secunde (1; 0 = fără, cel mult 60). Până la v4.00, 5 s fixe. |
| UnblockComentariu | v4.09, PT: comentariul scris pe tichet când comanda e blocată de Approval Framework, înainte de Mark as Awaiting Info (v4.10; în v4.09 Request Info). `{COMANDA}` = numărul comenzii. Implicit: `{COMANDA} please unblock order / contact responsible person to unblock order, thank you!` |
| FacturaMailInFundal | v4.05: DA = într-o listă de tichete EP1, dacă mailul facturii nu e încă în Inbox, robotul face tichetul următor și îl termină pe acesta când vine mailul (implicit NU). |
| SentryPregatite | v4.04: câte tichete din coadă pregătește SENTRY din timp, doar citire (4; 0 = deloc, cel mult 4). Un tichet cu problemă se vede în Log, în meniul SENTRY și pe mail; în Real nu e luat. |
| NotificareMail / NotificareMailCatre | v4.01: DA = mail din Outlook când lista se termină sau se oprește și când SENTRY MODE pune pauză (Excel clipește oricum). Adresa: gol = a ta din Outlook. |
| AsteptareInteligenta | DA = pașii ASTEAPTA_SCHIMBARE așteaptă cât lucrează SAP. NU = devin pauzele fixe vechi. |
| TextPrinTaste | DA = textele se tastează direct, tranzacțiile din caseta de comandă merg cu Ctrl+V. NU = toate textele cu Ctrl+V. |
| DryRun | DA = Test (se oprește înaintea pașilor care creează documente). Din Panou. |
| ConfirmaFactura | Cere confirmare înainte de facturare. Din v3.46 doar aici, în Config (implicit NU); nu mai e în Panou. |
| Dosar3rdPartyHCGB / BinderSpares | Unde se fac dosarele tichetelor 3rd Party HCGB (Spares și Chargeable; presetat într-un registru nou; gol = `Downloads\3rdPartyHCGB`; din Panou, ⋯ → Dosar 3rdPartyHCGB...) și dacă robotul face binder-ul (DA/NU). **Doar EP1** (coloana EP1; goală = Comun). Redenumit din `DosarSpares` în v3.57 (migrat automat la Import). |
| DosarShare3rdPartyHCGB / MailFacturaMin | EP1 (Spares și Chargeable; doar în coloana EP1): dosarul echipei unde se copiază dosarul tichetului după închidere, în `<an>\<LL. Luna>` (presetat într-un registru nou cu dosarul echipei; gol = nu se copiază, iar Log-ul primește un rând BINDER; din Panou, ⋯ → Dosar share 3rdPartyHCGB...; redenumit din `DosarShareSpares` în v3.57), și câte minute așteaptă robotul în Outlook mailul cu PDF-ul facturii (implicit 10). |
| RuleazaPanaLaPasul | 0 = toți pașii, altfel se oprește după pasul cu acel Nr. Din Panou. |
| BlocuriSarite | Blocurile care nu rulează. Din Panou. |
| ModConcentrare | DA = cât ești pe Panou, ribbon strâns și fără bara de formule. Din Panou (⤢). |
| SursaFisier / CaleFisier | AUTO = ultimul fișier din Downloads, MANUAL = fișierul ales. Din Panou. |
| DosarDownloads / FiltruDownloads / IgnoraDownloads | Unde și ce fișiere caută modul AUTO. |
| DosarExport | Unde se salvează exporturile. Gol = dosarul fișierului de intrare. |
| CutieNeagra | v4.02: câte ecrane ține robotul în memorie, ca să le pună într-un zip cu Log-ul la o oprire (10; 0 = oprită, cel mult 30). |
| CapturiInregistrare | DA = „Învață sistem nou” salvează capturi de ecran ale ferestrei SAP și o arhivă .zip, pentru interpretare. NU = fără capturi. |
| PasCuPas / MarimeCalup | Păstrate din versiunea veche, nefolosite. |

## Drepturi de autor și protecție

**© 2026 Iulian Petcu. Toate drepturile rezervate.** Cod și marcă proprietare. Vezi `LICENTA.md`.

**Ce e deja în fișier (făcut, verificat):**
- notă de copyright în fiecare modul de cod;
- notă vizibilă pe Panou (jos);
- proprietățile fișierului (autor „Iulian Petcu", mențiune de copyright) — se văd în Excel la *Fișier → Informații*;
- fișierul de licență `LICENTA.md`, care interzice copierea, modificarea, decompilarea și distribuirea fără acordul tău scris.

Acestea sunt **protecția reală**: dreptul de autor e al tău, iar licența îl face explicit și opozabil.

**Sincer despre parola VBA:** blocarea codului VBA cu parolă (mai jos) **nu e criptare**. Ține deoparte omul obișnuit, dar un specialist o poate scoate cu unelte gratuite. Nu te baza pe ea ca pe ceva de nespart — baza e nota de copyright + licența.

**Cum blochezi codul (o faci tu în Excel, 30 de secunde):**
1. Deschide fișierul, apasă **Alt+F11** (editorul VBA).
2. Meniu **Tools → VBAProject Properties → fila Protection**.
3. Bifează **Lock project for viewing** și scrie o **parolă** (de două ori).
4. **OK**, apoi **Ctrl+S** (salvează), închide și redeschide fișierul.
5. De acum, cine vrea să vadă codul (Alt+F11) trebuie să știe parola.

**Opțional — blochează și structura foilor** (ca să nu se poată copia/redenumi/șterge foi):
- **Review → Protect Workbook →** scrie o parolă, bifează **Structure → OK**. (Nu bloca foaie cu foaie — robotul scrie în ele și s-ar opri.)

**Important:**
- Ține o **copie neblocată**, cu parola ta notată într-un loc sigur. Dacă uiți parola VBA, **nu mai poți edita** niciodată codul.
- Dacă îmi trimiți fișierul pentru modificări, **reaplici blocarea** după ce ți-l dau înapoi (eu lucrez pe surse neblocate).

## Blocare pe calculator (licență per PC)

Robot SAP poate rula **doar pe calculatoarele autorizate de tine**. Pe un PC neautorizat, robotul refuză să ruleze și arată un **Cod calculator**. Din el, tu (proprietarul) generezi o **Cheie de activare**.

> **Ține doar împreună cu parola de cod VBA.** Blocarea pe calculator e un descurajator puternic, dar e cod VBA: fără parola de cod (capitolul de mai sus) se poate ocoli. Nu e de nespart.

**La tine, o singură dată — activarea:**
1. Panou → **⋯ → Licenta** → se deschide foaia **Licenta**.
2. **Activează protecția** → scrie numele titularului și o **parolă de proprietar** (de două ori). Calculatorul tău se autorizează automat.
3. Pune și **parola de cod VBA** (vezi capitolul anterior). Salvează (Ctrl+S).

**Cum dai fișierul unui client (licență pentru PC-ul lui):**
1. Foaia **Licenta** → **Administrare** → *4 - Pregătește copie pentru distribuție* (șterge autorizările). Salvează copia **cu alt nume** și trimite-i-o clientului. (Apoi reautorizează-ți PC-ul tău: Autorizează acest calculator → parola de proprietar.)
2. Clientul deschide fișierul → e blocat → vede **Cod calculator: XXXX-XXXX-XXXX-XXXX** → ți-l trimite.
3. Tu: foaia **Licenta** → **Generează cheie** → parola de proprietar → lipești codul clientului → primești **Cheia de activare** → i-o trimiți.
4. Clientul: foaia **Licenta** → **Autorizează acest calculator** → lipește cheia → gata. Salvează (Ctrl+S).

Fiecare cheie merge **doar pe calculatorul cu codul respectiv**. Dacă clientul copiază fișierul pe alt PC, nu rulează fără o cheie nouă.

**Administrare** (foaia Licenta → Administrare, cu parola de proprietar): vezi calculatoarele autorizate, șterge unul, schimbă parola de proprietar, dezactivează protecția.

**Important (ca să nu te blochezi singur):**
- Dacă uiți **parola de proprietar**, nu mai poți autoriza calculatoare noi (dar cele deja autorizate merg). Noteaz-o la loc sigur.
- Păstrează o **copie neprotejată** (înainte de activare) într-un loc sigur.
- Oprire completă a blocării: foaia Licenta → Administrare → *Dezactivează protecția* (protecția juridică — copyright, licență — rămâne). Sau, la o reconstrucție din surse, `LICENTA_POSIBILA = False` în `Licenta.bas`.

**Ce e testat și ce nu:** miezul (generarea și verificarea cheilor, codul de calculator din componente) e testat automat (`tools/test_licenta.py`). Citirea amprentei hardware (serial volum, nume PC, MachineGuid) și meniurile rulează **doar în Excel pe Windows** și nu au fost testate aici. **Înainte să distribui, încearcă pe 2 calculatoare de-ale tale:** activează pe unul, generează o cheie pentru al doilea și verifică că se autorizează.

## Stare proiect și pașii următori (02.12.2026, v4.12)

**Livrabilul curent, v4.12**: la PT, când SCB Ind. e gri în SAP (Conditions nu se deschide după SCB), robotul iese din
comandă cu /n fără salvare și o reia fără SCB, la orice client (tichetul AFC0008292; secțiunea „PT: SCB Ind. gri,
robotul reia comanda fără SCB”). Pasul spre Texts se oprește înainte de salvare dacă Texts nu s-a deschis. De verificat
pe Windows, în **Test**: AFC0008292, apoi Log-ul (liniile „MIN 10000 px: ecranul s-a schimbat … px” de la pașii 63 și 72).

**v4.11**: la PT cu ZLA7 / SWP robotul nu mai cere și nu mai scrie cost center, iar în
Purch. Order No. pune referința din Vertragliche Grundlage der Verrechnung în locul PO-ului (secțiunea „PT: la ZLA7 cu
SWP, fără cost center și cu referința în loc de PO”). De verificat pe Windows: unul dintre tichetele ZLA7 / SWP oprite
pe 02.12 (de ex. AFC0008284), în **Test**, cu poze din Overview (Purch. Order No.) și Account assignment.

**v4.10**: la comanda PT blocată de Approval Framework, pe tichet robotul apasă
**Mark as Awaiting Info** în loc de Request Info (cererea ta). Restul e ca în v4.09. De verificat pe Windows, în Real:
un tichet cu comanda blocată, apoi Log-ul. Nevăzute de aici: fereastra lui Mark as Awaiting Info (dacă apare una) și
numele exact al câmpului Sales Order Numbers (robotul îl caută după nume).

**v4.09**: la PT, comanda blocată de Approval Framework: TAB, Enter pe fereastră, SAP Logon trecut
deoparte, comanda din VF01 (Ctrl+A, Ctrl+C), apoi pe tichet Sales Order Numbers, comentariul și Request Info (din v4.10
Mark as Awaiting Info), și tichetul următor (secțiunea „PT: comanda blocată la facturare, Mark as Awaiting Info pe
tichet”).

**v4.08**: la PT, robotul nu mai scrie SCB indicator când Kundesitz (G12) e Inland (clienții din
Germania au SCB Ind. gri în SAP; secțiunea „PT: fără SCB indicator la clienții din Germania”). De verificat pe Windows:
tichetul AFC0008280 (768064) din nou, în **Test**, cu poze.

**v4.07**: la PT, clientul 763144 cu ZLA3 / SGK nu mai primește SCB indicator de la robot, chiar dacă
e în formular (secțiunea „PT: clientul 763144 cu ZLA3 / SGK fără SCB indicator”). De verificat pe Windows: un tichet al
clientului 763144 în **Test**, cu poze.

**v4.06**: la PT, comenzile ZLA3 cu SRD nu mai primesc SCB indicator de la robot (SAP îl pune singur);
blocul SCB se sare și Conditions se deschide din blocul Fara SCB (secțiunea „PT: la ZLA3 cu SRD robotul nu mai scrie SCB
indicator”). De verificat pe Windows: tichetul PPT ZLA3 / SRD din nou, în **Test**, cu poze.

**v4.05**: într-o listă de tichete EP1, robotul nu mai stă după mailul VPSX al facturii. Dacă mailul nu
a venit, face tichetul următor și îl termină pe primul (PDF-ul facturii, binder, închidere) când vine mailul (Config
`FacturaMailInFundal`, implicit NU; secțiunea „Tichetul următor cât se așteaptă mailul facturii”). De verificat pe
Windows: o listă de 2–3 tichete EP1 în Real cu `FacturaMailInFundal` = DA, apoi Log-ul în conversație.

**v4.04**: SENTRY MODE pregătește din timp cel mult 4 tichete din coadă, doar citire (formularul,
recunoașterea, OCR-ul PDF-urilor scanate în fundal, aprobarea EP1). Robotul ia apoi formularul și OCR-ul gata făcute,
iar un tichet cu problemă se vede înainte și nu e luat (secțiunea „SENTRY pregătește din timp tichetele din coadă”). De
verificat pe Windows: Sentry în **Test** cu câteva tichete în coadă, apoi Log-ul în conversație.

**v4.03** citește contoarele de intrare/ieșire ale SAP Logon după ENTER și F-uri, ca să
vadă când a răspuns serverul (secțiunea „Serverul SAP: când a răspuns după ENTER”). Implicit doar scrie în Log (`MASOARA`).
De făcut pe Windows: un tichet în **Test**, apoi Log-ul în conversație; după ce văd rândurile „server dupa …”, putem trece pe
`ServerContoare` = DA.

**v4.02** adaugă cutia neagră: robotul ține în memorie ultimele 10 ecrane ale tichetului
și, la o oprire, le pune într-un zip cu Log-ul, gata de tras în conversație (secțiunea „Cutia neagră”). De verificat pe
Windows: un tichet în **Test** oprit cu OPREȘTE la jumătate; în fereastra de oprire apare calea zip-ului, iar Panou → ⋯ →
Cutia neagra (ultima) îl arată în Explorer.

**v4.01** scurtează pauza dintre tichetele unei liste de la 5 s la 1 s (Config
`PauzaIntreTicheteSec`), ține ceasul Windows pe 1 ms, Excel și SAP fără economie de energie și laptopul fără sleep cât
rulează robotul (`EnergieRulare`), și te anunță fără să-ți ia focusul: Excel clipește în bara de jos și primești un mail
în Outlook când lista se termină sau se oprește și când SENTRY MODE pune pauză (`NotificareMail`, secțiunea „Energie,
pauza dintre tichete și notificări”). De verificat pe Windows: Panou → ⋯ → Mail de proba (fără confirmare cerută de
Outlook), o listă de 2 tichete în **Test**, rândul „Energie:” din Log.

**v4.00** (de la ea numerotarea e v4.00, v4.01…) scoate pauzele fixe care mai rămăseseră, la toate
sistemele (S4, PT, POE, EP1). Ritmul SAP dintre taste era deja comun din v3.98. Acum, după TAB-uri și text, ecranul
trebuie să stea nemișcat doar `LinisteEcranLocalMs` (100 ms) înainte de pasul următor, nu 300 ms, dacă și procesorul
SAP e liniștit. La EP1, după ENTER la Item 1 robotul nu mai stă 5 s fix: merge mai departe imediat ce SAP a trecut pe
ecranul următor; dacă ecranul rămâne (credit limit sau SAP lent), așteaptă ca înainte. După ENTER, F-uri și Save,
așteptarea după ecran rămâne: cât lucrează serverul, SAP nu folosește procesorul laptopului. De verificat pe Windows,
în **Test**: un tichet EP1 și un formular PT; în Log, „ecran asezat in 0,1–0,2 s (… dupa taste locale)” și
„CREDIT_LIMIT: … a trecut (suma aprobata), dupa x s”. Dacă SAP pierde câmpuri, pune `LinisteEcranLocalMs` = 0.

**v3.100** face verificarea EP1 de dinainte de SAP (Python + pypdf, Outlook, dosarul tichetelor)
o singură dată pe sesiune, nu la fiecare tichet: dura cam 10 s pe tichet. La tichetele următoare, Log-ul scrie
„VERIFICARE EP1 … facuta la hh:mm in sesiunea asta; nu o repet”. Sesiunea ține cât timp registrul e deschis. Dacă mai
târziu lipsește pypdf sau Outlook nu poate fi citit la FACTURA_MAIL, tichetul următor verifică din nou. De verificat pe
Windows: o listă de 2 tichete EP1 în **Test**; la al doilea, rândul „nu o repet” și pornirea mai rapidă spre SAP.

**v3.99** repară Item 1 din F-22 la **ContractsTeam_EP1** și **JosefE_EP1**, văzut în prima rulare
v3.98 (01.12.2026): textul de la Text avea exact 50 de caractere, adică umplea caseta, iar SAP a sărit singur în PstKy.
`TAB*2` de după a dus cursorul în SGL Ind, iar `50` a ajuns ca `5` în SGL Ind și `0` în TType. Nu ținea de baterie:
se întâmpla la orice text de 50 de caractere sau mai lung. Acum robotul scrie cel mult 49 de caractere la Text (textul
întreg rămâne în corespondență). De verificat pe Windows, în **Test**: același tichet Contracts Team până la Post
(PstKy 50, contul G/L în Account).

**v3.98** face robotul sigur pe baterie fără pauze fixe (secțiunea „Ritmul SAP și pasul VERIFICA”).
După TAB, CTRL+TAB și textul tastat, tasta următoare pleacă abia după ce SAP a terminat-o (procesorul SAP liniștit,
fereastra din față stabilă), deci pe priză merge la fel de repede, iar pe baterie așteaptă cât trebuie. La EP1, înainte
de ENTER în F-22 Header Data, pasul nou **VERIFICA** citește câmpul Account: litere pierdute = le scrie din nou; clientul
în alt câmp = iese cu `/n` și reia F-22 o dată, mai rar; a doua oară se oprește înainte de ENTER, fără nimic salvat.
De verificat pe Windows, **pe baterie**: un tichet EP1 în **Test** (F-22 până la Post), apoi în Log rândurile „ritm SAP”
și „VERIFICA”; pe priză, durata rulării ar trebui să rămână cam aceeași.

**v3.97** compară, la tichetele **Contracts Team** (ContractsTeam_EP1), contul scris de requester în
*Description*-ul tichetului (de ex. `Account no. 31000123`) cu *Account Number* din formular (C8). Fără cont în
Description rămâne C8; alt cont sau mai multe conturi = oprire înainte de SAP (în listă, tichetul următor); C8 gol = contul
din Description. De verificat pe Windows, în **Test**: un tichet Contracts Team cu contul în Description (rândul
„CONTRACTS TEAM: Account number…” în Log) și, dacă ai, unul cu un cont diferit (oprire cu ambele numere).

**v3.96** știe formularul EP1 al echipei **Contracts Team** (*VO Invoice Request Form* cu „DCS for
Boilers installed in UK / ROI”), ca **ContractsTeam_EP1** (secțiunea „EP1 – ContractsTeam_EP1”). Moneda vine din semnul
sumelor Net / VAT / Gross, contul G/L după ea (GBP 1222100065, EUR 1222100067), iar *Any other details* (C41) merge la
Text în F-22 (cel mult 50 de caractere; din v3.99, 49) și la sfârșitul textului de corespondență. De verificat pe Windows, în **Test**:
un tichet Contracts Team (recunoașterea, moneda și contul în Log), apoi unul în **Real** (F-22, textul, binder-ul cu C3).

**v3.95** schimbă două reguli PT, după notele tale. La **ZLA3 + SRD** și **ZLA7 + SSU** SAP nu cere
centru de cost, deci robotul nu se mai oprește când J35 e gol sau e un Profit Center și sare blocul Centru cost din antet.
Un formular PT **fără PO** (de ex. H75 „see attachement” și K35 „n.a.”), pe o combinație care nu e ZLA8 / SAN, nu se mai
oprește: apare avertismentul „Formularul nu are PO”, cu Da și Nu. Da sau niciun clic în 60 de secunde = Purch. Order No.
rămâne gol și facturarea continuă; Nu = tichetul se oprește înainte de SAP. De verificat pe Windows, în **Test**: un tichet
ZLA3 + SRD sau ZLA7 + SSU (comanda trece de Account assignment fără centru de cost) și un formular fără PO (avertismentul,
apoi comanda fără Purch. Order No.).

**v3.94** repară blocarea de la formularele JosefE_EP1. Când OCR-ul nu putea citi formularul, robotul
intra într-o buclă fără sfârșit (din v3.91), iar Excel rămânea „Not Responding”. Acum motivul apare în Log, iar tichetul
se oprește înainte de SAP. Textul Tesseract cu CRLF (Windows) se recunoaște, rezultatul scriptului se citește cu
reîncercări (antivirusul îl poate ține o clipă), iar OPREȘTE în timpul OCR-ului oprește rularea. OCR-ul și parsarea au
fost probate pe scanul Giffords cu Tesseract 5.5.4 (modelele standard, fast și best), cu ieșire LF și CRLF. `vbalint`
prinde acum tiparul buclei oriunde în cod. De verificat pe Windows: un tichet JosefE_EP1 în **Test**, apoi rândurile
„OCR:” din Log.

**v3.93** nu mai ține Excel blocat („Not responding”). Verificarea și instalarea de la PORNEȘTE rulează
în fundal, iar doar OCR-ul, binder-ul și PDF-ul facturii EP1 așteaptă sfârșitul lor. După ce totul e instalat o dată,
robotul ține minte asta (`dependinte.ok`) și nu mai verifică la deschiderile următoare. OCR-ul rulează fără să blocheze
Excel, cu progres pe Panou, OPREȘTE activ și o limită de 2 minute. Log-ul are o copie text zilnică, iar instalarea are
`instalare.log`, ambele scrise pe loc. De verificat pe Windows, pe laptopul de serviciu: PORNEȘTE în Test cu Excel liber,
apoi `instalare.log` și un formular JosefE_EP1. Verificare aici: lint, build, compilare și testele țintite (scriptul
Python, BinderLogica, verificările statice, siguranța tichetelor).

**v3.92** instalează singur, la prima apăsare pe PORNEȘTE, ce lipsește pentru binder, factura EP1 și
OCR: pypdf, Pillow, extract-msg și Tesseract, fără drepturi de administrator (secțiunea „Instalare automată la
PORNEȘTE”). O instalare nereușită lasă doar un rând în Log, iar rularea merge mai departe.

**v3.91** adaugă OCR local pentru cererile de facturare scanate `JosefE_EP1`.

**v3.90** copiază tichetele Intercompany EP1 cu TVA 0% în `30_FACTURI+REQUESTS`, în aceleași subfoldere de an și lună.

**v3.89** revine la cele 13 apăsări `Tab` din v3.87, după completarea Cost Center la Item 2.

**v3.87** adaugă captura tabelului din formularul Intercompany_EP1 după paginile facturii din Outlook.
Fiecare factură dintr-un tichet cu mai multe formulare primește captura din formularul ei.

**v3.86** corectează navigarea la Text pentru Item 2 cu Cost Centre. Pasul 41 apasă `Tab` de 13 ori
după completarea Cost Center. În **Test cu pași** pe Windows, după pasul 41 cursorul trebuie să fie în Text înainte de
tastarea PO-ului la pasul 44.

**v3.85** (secțiunea „EP1 – Intercompany_EP1: HC Central Charge, fără TVA (v3.85)”): formularele
HC Central Charge (intercompany, fără TVA) sunt recunoscute ca **Intercompany_EP1**. Suma vine din C24, clientul și
PO-ul din Description-ul tichetului, codul de TVA e A4, iar cu Cost Centre în C21 robotul pune Business Area 1090 și
Cost Center. Un tichet cu mai multe formulare (Primary, Secondary, Tertiary Attachment) primește o factură pe formular,
un singur binder (fiecare formular cu factura lui în C3) și se închide cu toate facturile. Verificare: lint, build,
compilare și cele 22 de suite au trecut, cu testele noi pentru Description, atașamente, PO, client, monedă și pașii
Item 2. De verificat pe Windows: întâi în **Test**, pe tichetul cu cele 3 formulare: Log-ul are „INTERCOMPANY: 3
formulare verificate” și F-22 se oprește înainte de Post cu clientul, PO-ul, A4, 1090 și Cost Center; apoi o rulare
**Real** urmărită cu ochii (vezi mai sus ce rămâne de confirmat la Item 2).

**v3.84** (secțiunea „msedgedriver ascuns (v3.84)”): `msedgedriver.exe` pornește ascuns, fără
fereastra neagră și fără buton în bara de jos; robotul îl folosește ca înainte. La versiuni diferite de Edge îl oprește
singur, ca să poți înlocui fișierul, iar din meniul ⋯ îl poți opri cu **Oprește msedgedriver**. Verificare: lint, build,
compilare (acum și modulul Browser) și cele 22 de suite au trecut, cu testele noi pentru linia de comandă, mesaj și
pornirea fără fereastră. De verificat pe Windows: închide o dată fereastra neagră de acum (sau **Oprește
msedgedriver**), apoi la următorul tichet Log-ul are „pornesc msedgedriver ascuns” și nu mai apare nicio fereastră.

**v3.83** (secțiunea „Aprobarea ServiceNow și tichetele redeschise (v3.78, v3.83)”): aprobarea
ServiceNow (Initiate Approval) se face acum și pentru al doilea Internal User cerut de tine pe 01.12.2026, la fel ca
pentru primul (același aprobator, același comentariu, aceeași întrebare Da/Nu de 60 s). Config `AprobareInternalUser`
primește mai multe nume despărțite cu `;`; la Importă din versiunea veche, lista ta veche se unește cu cea nouă.
Verificare: lint, build, compilare și cele 22 de suite au trecut, cu testele noi pentru listă (oricare nume, alt nume,
spații și litere mari, intrări goale) și pentru unirea listelor la import. De verificat pe Windows: întâi în **Test**, pe
un tichet EP1 al noului Internal User netrimis la aprobare: Log-ul are „aprobare ServiceNow (Internal User …)”, iar
fereastra Initiate Approval se completează și se închide cu X. Apoi în **Real**, Da → aprobarea cerută.

**v3.82** (secțiunea „Taburile din Workspace (v3.82)”): înainte de fiecare tichet robotul închide
taburile de tichete rămase deschise în Workspace, ca să nu treacă de limita ServiceNow; un tab care cere confirmare
rămâne deschis (doar Cancel). Config `TichetInchideTaburi`. Verificare: lint, build, compilare și cele 22 de suite au
trecut, cu testele noi pe o pagină Workspace simulată. De verificat pe Windows: la următorul tichet, Log-ul are
„Workspace: am inchis … taburi vechi” și în Edge-ul robotului rămâne doar tichetul curent.

**v3.81** (SENTRY MODE procesează; secțiunea „SENTRY MODE (v3.80–v3.81)”):
- în modul Real, Sentry ia singur tichetele tale Open și pe cele nealocate (Assign to me), cel mai vechi primul, câte
  unul, doar cu ecranul deblocat, după 2 minute fără mouse și tastatură și după un anunț de 15 s (Nu = amână 10 minute);
- tichetele alocate altcuiva nu se ating (decizia ta din 01.12.2026); un tichet încercat se reia doar dacă se schimbă;
- pauză după o oprire a rulării sau după 3 tichete la rând cu probleme; butonul portocaliu reia;
- în modul Test, Sentry doar citește; Diagnostic Sentry arată și ce ar face acum.

**Verificare v3.81.** Lint, build, compilare și cele 22 de suite locale au trecut, cu testele noi (coada, tichetele
încercate, inactivitatea, Assign to me pe o pagină simulată, ordinea verificărilor). De verificat pe Windows: lista de la
sfârșitul secțiunii SENTRY MODE.

**v3.80** (SENTRY MODE, doar citire):
- butonul SENTRY MODE pe Panou (tichete), lângă OPREȘTE, și în meniul ⋯; OPREȘTE și închiderea registrului îl opresc;
- verificarea legăturii cu ServiceNow la fiecare minut și citirea listelor din `SentryListe` la 2 minute, cu tichetele
  noi în Log; nu procesează, nu alocă și nu scrie nimic în ServiceNow;
- Diagnostic Sentry (meniul ⋯): filtrul și numărul de tichete al fiecărei liste și butoanele unui tichet nealocat.

**Verificare v3.80.** Lint, build, compilare și cele 22 de suite locale au trecut, cu testele noi pentru Sentry (logica
pură în LibreOffice, scripturile pe un ServiceNow simulat, doar GET, butonul în aranjarea Panoului). De verificat pe
Windows: lista de la sfârșitul secțiunii SENTRY MODE. Urmează: procesarea automată a tichetelor tale Open, apoi Assign
to me.

**v3.79** (siguranță, după auditul v3.78; secțiunea „Siguranță la tichete și liste (v3.79)”):
- factura sau comanda citită din SAP care e deja a altui tichet oprește robotul înainte de închiderea tichetului;
- tichetele cu Sales Order / Invoice / Credit Note Numbers deja completate în ServiceNow sunt sărite și apar în raport;
- OPREȘTE după un tichet terminat nu-l mai marchează DE VERIFICAT / OPRIT; Continua lista nu sare nimic;
- verificarea „deja procesat” înainte de aprobare și binder; la EP1, Python + pypdf, Outlook și dosarul verificate înainte
  de SAP; FACTURA_MAIL așteaptă mailul ca înainte și se oprește imediat doar dacă lipsește pypdf;
- întrebarea pentru tichetele care nu sunt Open: 60 s fără clic = sărit; raportul listei păstrat (⋯ → Raportul ultimei
  liste); Log-ul arhivat peste 20.000 de rânduri; binder-ul fără fișierele vechi ale robotului; fără comentariu dublu la
  o închidere reluată; ceasul fără salt la miezul nopții; Config fără cheile nefolosite.

**Verificare v3.79.** Lint, build, compilare și cele 22 de suite locale au trecut, cu testele noi pentru regulile de mai
sus. De verificat pe Windows: lista de la sfârșitul secțiunii v3.79. Propuse pe mai târziu: N6 (ferestrele opționale PT
așteptate la fiecare tichet, 8 s). Lăsate deoparte la cererea ta: I6 (recitirea tichetului înainte de SAP) și I7
(numărul comenzii PT).

**v3.78** (ServiceNow): două cereri din 30.11.2026 (secțiunea „Aprobarea ServiceNow și tichetele redeschise (v3.78, v3.83)”):
- **Initiate Approval** pentru tichetele EP1 cu Internal User-ul din Config: aprobat = merge în SAP; netrimis = robotul
  completează fereastra (aprobatorul, comentariul cu clientul, toate fișierele) și trimite după Da sau după 60 s fără
  clic; în așteptare = sărit;
  respins sau neclar = oprire înainte de SAP. În Test fereastra se închide cu X, fără trimitere.
- **Tichetele redeschise** (Resolved → Open): sărite înainte de orice, cu „Reopened ticket by requester, check manually. Ticket skipped”.

**Verificare v3.78.** Lint, build, compilare și testele au trecut, inclusiv fereastra Initiate Approval pe o pagină
simulată ca în proba din 30.11.2026 (shadow DOM, ferestre ascunse, fișiere pe mai multe pagini). De verificat pe Windows:
lista de la sfârșitul secțiunii de mai sus. Prima trimitere reală o faci tu, pe un tichet ales de tine.

**v3.77** (liste de tichete, PT): trei cereri din rularea din 30.11.2026 (secțiunea „Liste de tichete: confirmare, aprobare, Continuă lista (v3.77)”):
- **Approval Framework (clienții cu blocaj, de ex. AFC0007883):** robotul apasă Enter până se închide fereastra (în v3.76 un singur Enter o lăsa deschisă și robotul aștepta degeaba). Raportul de la final arată separat, la **NECESITA APROBARE**, fiecare tichet → comanda creată și clientul, ca să ceri aprobarea în tichet.
- **Tichetele care nu sunt Open** (de ex. Awaiting Info): robotul te întreabă la fiecare, și într-o listă. Nu = îl sare.
- **Oprire într-o listă:** butonul **▶▶ Continua lista** sare peste tichetul oprit și continuă cu restul. La fiecare oprire, Log-ul (DIAGNOSTIC) și Rezultate (OPRIT) au tot ce trebuie pentru depanare: tichetul, starea lui la preluare, pasul, eroarea, comenzile și facturile deja create, clientul.

**Verificare v3.77.** Lint, build, compilare și testele au trecut. De verificat pe Windows: lista de la sfârșitul secțiunii de mai sus.

**v3.76** (corectură): v3.75 nu se deschidea corect în Excel („An error occurred while loading 'BrowserLogica'”). Un text prea lung din *Diagnostic aprobare* depășea o limită a Excel-ului; acum e împărțit. Restul e ca în v3.75. Nu folosi v3.75.

**v3.75** (ServiceNow, doar citire):
- **Diagnostic aprobare** (Panou → ⋯): pregătește *Initiate Approval* pentru tichetele JackR_EP1. Citește tichetul, aprobările și pagina lui. La cerere deschide fereastra *Initiate Approval*, o descrie și o închide (din v3.78 textele spun corect: cu X). Nu scrie nimic în ServiceNow (secțiunea „Diagnostic aprobare”).

**Verificare v3.75 / v3.76.** Lint, build, compilare și testele au trecut. Din v3.76, lint-ul verifică și limitele Excel care au oprit v3.75. De făcut pe Windows, cu v3.76: *Diagnostic aprobare* pe un tichet JackR_EP1 care nu e încă trimis la aprobare, întâi cu **Nu**, apoi cu **Da** (fereastra). Dacă ai, și pe unul *Pending* sau *Approved*. Trimite-mi fișierele `.txt` din Downloads: pe baza lor fac pasul real.

**v3.74** (PT, ZLA8 / SAN):
- **Tot textul din `Vertragsnummer` (H75) în textul mare:** la combinația ZLA8 + SAN, textul facturii de pe prima poziție se termină cu un rând nou cu tot ce scrie în H75, de ex. `PurchaseOrderNr.'8380000001; Anlagenverkaufsantrags Workflow (Ticket CS1000001); …`. Rândurile din celulă se unesc cu un spațiu. La celelalte combinații rămâne ca înainte: doar „PO <număr>”, când H75 începe cu PO.
- **Purch. Order No. din `PurchaseOrderNr.`:** la ZLA8 + SAN, câmpul Purch. Order No. din antet primește numărul PO și când H75 scrie `PurchaseOrderNr.'8380000001`, nu doar „PO…”. Până acum rămânea gol la aceste formulare.
- **PO-ul și tichetul CS trebuie să fie în H75:** la ZLA8 + SAN, dacă în H75 lipsește PO-ul (de ex. `PurchaseOrderNr.'…` sau `PO …`) sau tichetul CS (de ex. `Ticket CS…`), robotul se oprește înainte de SAP: „La ZLA8 / SAN lipseste … din Vertragsnummer”. Într-o listă de tichete, tichetul e sărit și apare în raportul de la final.

**Verificare v3.74.** Lint, build, compilare și cele 22 de suite locale au trecut. De verificat pe Windows: un tichet PT ZLA8 + SAN (de ex. o vânzare PTDE către Demo Corp) în **Test**, cu Purch. Order No. completat din H75 și cu textul facturii din VA01 (descrierea, centrul de cost, apoi tot textul din H75).

**v3.73** (issue #2):
- **Formularul nou JackR_EP1 pe EP1** (*VO Invoice Request Form*): F-22 cu `Purchase Order: <număr>` pe ambele linii, textul de corespondență din C19 și C30–C35, factura PDF simplă, binder-ul cu numărul în C3. Oprire înainte de SAP la foaia Credit (credit note), la ambele foi completate, la o monedă necunoscută și când Net + VAT nu dă Gross. PO-ul lipsă îl cere robotul (secțiunea „EP1 – facturile Spares, Chargeable și JackR_EP1”).
- **PT fără cost center:** când combinația nu e ZLA8 / SAN și J35 e gol sau e un Profit Center, tichetul se oprește înainte de SAP; într-o listă e sărit și apare în raportul final (secțiunea „Formulare: PPT Manual”, Centrul de cost).
- **Binder:** checklist-ul e recunoscut și cu ceva în fața numelui fișierului.

**Verificare v3.73.** Lint, build, compilare și cele 22 de suite locale au trecut. De verificat pe Windows (dacă nu e deja făcut): un tichet JackR_EP1 în **Test** (recunoașterea, PO-ul în Log, binder-ul cu doar foaia Invoice), apoi unul în **Real** (F-22 cu `Purchase Order:`, textul de corespondență, C3 în binder-ul final); un tichet JackR_EP1 cu doar foaia Credit (trebuie să se oprească înainte de binder); un tichet PT cu Profit Center în J35 într-o listă (sărit, în raportul final).

**Decis de tine (30.11.2026):** un tichet PT cu J35 **gol** (nu doar cu Profit Center), pe o combinație care nu e ZLA8 / SAN, se sare, la fel ca la Profit Center.

**Ghidul EP1 (v3.73):** numerele pașilor din secțiunea EP1 (21 și 32, 30 și 40, 72 etc.) sunt acum cele din foaia `Pasi_EP1`; unele rămăseseră cu unul sau doi în urmă după pașii adăugați în v3.67.

**Urmează (etapă separată):** în ServiceNow, *Initiate Approval* cu Internal User pentru tichetele JackR_EP1. Proba doar de citire e în v3.75 (*Diagnostic aprobare*); scrierea reală vine după rezultatele ei și numai cu acordul tău.

**v3.72.** Patru îmbunătățiri din rularea reală PT din 30.11.2026:
- **Template PT vechi (`PPT_PTDE`):** formularele `Einzelbeauftragung` cu `PTDE` în `G15` (și `(3) Buchung…` în `C39`) sunt recunoscute automat pe sistemul `PT` (inclusiv cu mai multe materiale), în timp ce `PTDE_P13` rămâne respins.
- **PO oriunde în `Vertragsnummer` (`DOAR_PO` / `RAND_NOU_PO`):** celule precum `E-Mail 17.11.2026, PO …` extrag acum corect numărul PO (fără a prinde cuvinte ca `POLAND` sau `REPORT`).
- **Popup `Approval Framework: Notification` în PT:** când apare după `ALT+S B`, robotul apasă automat **Enter**, citește numărul comenzii salvate din `/nVA03`, revine la **SAP Easy Access**, scrie în Log, Rezultate (`COMANDA` + `DE VERIFICAT`) și în raportul final că a creat doar comanda pentru tichet deoarece necesită unblock (fără facturare și fără închiderea tichetului), apoi trece la următorul tichet din listă.
- **Eroare `msedgedriver` / Edge în listă:** dacă Edge și `msedgedriver.exe` au versiuni diferite sau browserul nu poate porni, lista de tichete se oprește imediat la primul tichet, fără să consume restul listei din `TichetAles`.

**Verificare v3.72.** Lint, build, compilare și cele 22 de suite locale au trecut. De verificat pe Windows: un formular `PPT_PTDE`, un tichet PT cu PO în mijlocul `Vertragsnummer` și un tichet care declanșează `Approval Framework: Notification`.

**v3.71.** Curățenie internă, fără schimbări pentru tine: robotul merge la fel ca v3.70, iar ambele dosare EP1 (Dosar3rdPartyHCGB și DosarShare3rdPartyHCGB) vin presetate ca până acum.

**Verificare v3.71.** Lint, build, compilare și cele 22 de suite locale au trecut.

**v3.70** vine după tichetul **AFC0004896** (un PPD, 25.11.2026). Robotul nu a recunoscut fișierul din tichet și l-a încărcat ca mass upload S4 în PHL. VF04 nu a facturat nimic, iar V.21 a dat facturile rulării de dinainte (tichetul S4 oprit cu puțin înainte). Cu ele robotul a închis tichetul PPD, la Credit Note Numbers. Două protecții noi:
- **A. Tichet cu fișier nerecunoscut:** nu mai merge la S4. Robotul se oprește înainte de SAP, iar într-o listă de tichete sare la următorul (secțiunea „Sistemele: S4 și PT”).
- **B. Facturare fără efect:** dacă ecranul nu se schimbă după F9 din VF04 cât Timeout sec al pasului (300 s), robotul se oprește înainte de V.21. O facturare reușită merge mai departe imediat ce SAP termină (secțiunea „S4: output VF31 la final”).

**Ce rămâne:** a treia protecție, „facturile din V.21 trebuie să fie ale comenzilor rulării”, nu se poate face. Exportul V.21 nu are coloana comenzii. Tichetele PPD se fac în continuare de mână.

**Verificare v3.70.** Lint, build, compilare și cele 22 de suite locale, inclusiv suita nouă `test_siguranta_tichete.py`. De verificat la tine, pe Windows: un tichet cu un fișier care nu e formular (de ex. un PPD) într-o listă. În Log trebuie să apară „LISTA TICHETE - PROBLEMA la … nu e un formular invatat”, iar SAP nu trebuie atins. Apoi un tichet S4 normal, care trebuie să meargă ca înainte.

**v3.69** a preluat pașii S4 schimbați de tine în v3.67 (foaia `Pasi_S4`):
- **VF04:** pasul 27 apasă **F8** în popup-ul **Multiple Selection for SD Document** (în loc de `CTRL+TAB ENTER`). Pasul 28 e o pauză nouă de 200|800 ms. Pasul 29 apasă **F8** pentru **Display Billing List** (în loc de `CTRL+TAB*5 ENTER`). Pasul 31 apasă **F9** pentru **Collective Billing Document** (în loc de `CTRL+TAB TAB*2 ENTER`).
- **VF31:** pasul 62 e `ASTEAPTA_SCHIMBARE 500|800` (în loc de 400|800): așteaptă până termină SAP încărcarea din clipboard. Pasul 64 are liniștea 300 ms (în loc de 800). Pasul 65 este nou: **F8** pe **Output from Billing**. Pasul 66 este nou: `ASTEAPTA_SCHIMBARE 300|3000` (cel mult 120 s), ca tastele de la pasul 67 să plece abia după ce SAP afișează lista.
- Pașii de după pasul 27 s-au decalat cu un număr, iar cei de după pasul 65 cu încă unul (VF31 = pașii 56–70).
- **De urmărit la prima rulare S4:** pașii 28 și 29 au fereastra **POPUP „Multiple Selection for SD Document”**, așa cum i-ai pus. Dacă F8 de la pasul 27 închide popup-ul, robotul așteaptă popup-ul la pasul 28 și se oprește la timeout, înainte de F9 (deci fără facturi create). Atunci schimbă la pasul 29 Fereastra în `SAP` și Titlu contine în `Maintain Billing Due List` (sau spune-mi).

**Verificare v3.69.** Lint, build, compilare și cele 21 de suite locale. Rularea S4 în Excel și SAP GUI pe Windows rămâne la tine.

**v3.68** adaugă bifa **Toate tichetele?** lângă **Primul Open**, cu aceeași trecere la următorul tichet după o problemă ca la selecția manuală.

Verificare v3.68: au trecut cele 21 de suite locale, inclusiv testele de aranjare a Panoului și răspunsurile ServiceNow simulate. Mai rămâne verificarea fluxului în Excel și SAP GUI pe Windows.

**v3.67.** Pentru ZLA8 cu motiv SAN, centrul de cost apare pe un rând separat în textul facturii de pe prima poziție. Robotul sare completarea centrului de cost în Account Assignment pentru această combinație. În PT, materialul 2 pornește din Texts. Materialele de la poziția 3 pornesc din Conditions și trec prin Billing spre Shipping. În PT, rândurile rezervate cu liniuță se omit, iar un centru de cost identic pe mai multe poziții se citește o singură dată, în antet. La vânzările ZLA8 cu motiv SAN, câmpul PO poate rămâne gol. Versiunea păstrează procesarea mai multor materiale în formularele PT manuale, protecția de procesare la STOP și câte un rând pentru fiecare factură în Rezumat. În EP1, robotul așteaptă până la 2 secunde lista de istoric după monedă, face o pauză de 1 secundă înainte de Enter la cont și așteaptă stabilizarea ferestrei **Correspondence selection** timp de 1,5 secunde.

**Verificare v3.67.** Toate cele 21 de suite locale au trecut. În Excel și SAP GUI pe Windows rămân de verificat navigarea între pozițiile PT și comportamentul ferestrelor SAP în timpul așteptărilor.

**v3.61** a introdus următoarele corecții.
- **Butonul OPREȘTE în timpul rulării** nu mai dă eroare de compilare în Excel (`Interfata.OpresteRobot` declara variabila locală `stare`, care ascundea procedura `Stare` din același modul; linterul `tools/vbalint.py` prinde acum automat astfel de coliziuni).
- **Recunoașterea formularului manual PPT în engleză** (*Individual charging*, `PTDE_PPT`, versiunea `2025-02-26` cu `GS/ACR-DE`): livrat șablonul `PPT_EN` legat direct de sistemul `PT` (aceleași celule și aceiași pași `Pasi_PT` ca formularul în germană); șablonul în germană (`PPT`) acceptă acum atât `GS/OBC`, cât și `GS/ACR-DE`. La *Importă din versiunea veche*, ambele șabloane livrate (`PPT` și `PPT_EN`) se aduc automat primele în foaia `Sabloane`.

**v3.60:** Corectează eroarea de compilare de la butonul **Ales... ✎** din Panou (`Interfata.CereTichetAles`: apelurile inexistente `Clipboard.CitesteText` / `Clipboard.PuneText` au fost înlocuite cu `Clipboard.Citeste()` / `Clipboard.Pune`, cu protecție ca un clipboard ocupat să nu blocheze deschiderea casetei). Linterul `tools/vbalint.py` verifică automat toți membrii apelați între module VBA.

**v3.59:** Panoul și Rezultatele grupează comenzile și facturile după tichet. Fiecare descărcare păstrează numele formularului într-un dosar propriu, de exemplu `Downloads\RobotSAP-AFC0000123`. La o nouă descărcare a aceluiași tichet, dosarul primește un sufix numeric. Dacă setarea `DosarExport` este goală, exporturile se găsesc lângă formular.

Versiunea 3.58 tratează automat monedele străine / **`Amount in LC`** în F-22 (EP1, Spares și Chargeable: când moneda formularului diferă de `GBP`, pasul **16** trimite `TAB*9` în loc de `CTRL+TAB*2 TAB`, iar pașii **20** și **31** din `Pasi_EP1` trimit `TAB*2` în loc de `TAB`, rezolvate dinamic pe acțiunea `TASTE`), permite procesarea automată a unei **liste de tichete** în butonul **`Ales... ✎`** (cu **pauză de 5 secunde** între tichete, trecere automată peste tichetele cu probleme cu notare în `Log` și **popup final** cu tichetele și problemele lor), pornește direct la **PORNEȘTE (REAL)** fără casetă de atenționare, termină o rulare simplă fără fereastră `MsgBox` la final, iar când robotul este **oprit la un pas** (de ex. la pasul 2), butonul **OPREȘTE** (sau alegerea altui tichet) readuce Panoul la `PREGĂTIT`. **v3.57** adaugă formularul **Chargeable** (*Invoice Request Form*, `Sheet1`, `MOBIL`) pe sistemul **EP1** (aceiași pași F-22 → ZINV → FB03 → F.61; PO extras din *Text/Description* sau cerut prin `InputBox` înainte de SAP; text de corespondență în 3 rânduri fără *Please see...*; factura PDF fără tabel; binder cu formularul pe pagina 1 tipărit pe `A1:J65` și numărul facturii în `F6:I6` cu negru) și redenumește cheile Config `DosarSpares` / `DosarShareSpares` în **`Dosar3rdPartyHCGB`** / **`DosarShare3rdPartyHCGB`** (cu migrare automată la *Importă din versiunea veche*). **v3.56** verifică dosarul înainte de închidere și publică factura după unirea cu tabelul. **v3.55** adaugă tabelul complet după factura PDF inclusiv pentru 1–5 produse. **v3.54** = v3.53 + **atașamentele tichetului doar la EP1 (Spares / Chargeable)**: la S4, PT și POE robotul descarcă doar formularul principal; binder-ul, atașarea PDF-urilor și copia pe share se fac numai când formularul e Spares/Chargeable pe EP1. v3.53 = v3.52 + dosarele locale/share ale lui EP1 se citesc și se scriu mereu în coloana EP1 din Config (dacă e goală, din Comun), oricare ar fi sistemul activ. v3.52 = v3.51 + **binder-ul se face după trecerea pe sistemul formularului (EP1)**: tot tichetul folosește același dosar din Config. v3.51 = v3.50 + corecturile de după prima rulare EP1 (Document Texts cu `DOWN*5`, „Information” opțional după F8, rând în Log când dosarul de pe share nu e ales). v3.50 = v3.49 + **PO-ul și General Text scrise pe lângă câmpurile lor** în formularul Spares (secțiunea EP1, „Formulare completate pe lângă câmpuri”). v3.49 = v3.48 + **formularele Spares cu tabelul lung** (de ex. 20 de produse, subsolul pe la rândul 350) recunoscute: robotul citea doar primele 300 de rânduri, acum 1000. v3.48 = v3.47 + **facturile Spares în EP1 cap-coadă** (secțiunea „EP1 – facturile Spares, Chargeable și JackR_EP1”: F-22, credit limit, textul de corespondență, ZINV, F.61, PDF-ul din Outlook, binder-ul final, atașarea la tichet, copia pe share; cere Outlook clasic și Python + pypdf). v3.47 = v3.46 + **binder-ul pentru tichetele Spares** (secțiunea „Binder pentru tichetele Spares”; cere Python + pypdf + extract-msg pe laptop). v3.46 = v3.45 + **tichetul ales după număr** (secțiunea „Alegerea tichetelor”; Panou: rândul Tichet, meniul ⋯ → Proba tichet ales) + **valorile implicite fără confirmări, Panoul fără Facturare, sistemul activ gol și formularul Spares** (secțiunea „Valori implicite, Panou și formularul Spares”). v3.45 = v3.44 + blocul **Output VF31** la finalul pașilor S4 (secțiunea „S4: output VF31 la final”; la import răspunde **Nu** la pași). v3.44 = v3.43 (starea fișierului din Panou pe un rând întreg) = v3.42 (Panoul „Pupitru”) + pagina Rezultate cu vederile Rezumat și Jurnal (secțiunea „Rezultate”). **v3.37 nu pornește în Excel** (eroare de compilare în EditorPasi); nu o folosi.

**Verificare v3.61.** Buildul, lintul extins (apeluri între module + variabile locale care ascund proceduri), verificarea de compilare în LibreOffice și toate cele 20 de suite locale au trecut (inclusiv recunoașterea `PPT_EN` pentru formularul PPT în engleză *Individual charging* / `PTDE_PPT`, respingerea `PTDE_P13`, și varianta `PPT` germană cu `GS/ACR-DE`). Pe Windows rămâne de confirmat apăsarea **OPREȘTE** în timpul rulării, recunoașterea formularului PPT în engleză (atât în Process files cât și în Process tickets), butonul **Ales... ✎** și verificarea Rezumatului / **Copiază facturile**.

**Verificări EP1 introduse în v3.57 (Windows):**
1. La **Importă din versiunea veche** din `v3.56`: șablonul curățat `Chargeable` înlocuiește copia veche din `Sabloane`, iar valorile `DosarSpares` / `DosarShareSpares` apar automat în `Dosar3rdPartyHCGB` / `DosarShare3rdPartyHCGB`.
2. Un formular **Chargeable** în **Test** (Fișiere sau Tichete): verifică recunoașterea → `EP1`, extragerea PO-ului în Log (`PO: ...`), textul de corespondență în 3 rânduri (fără *Please see...*) și binder-ul inițial (pagina 1 = doar formularul `A1:J65`).
3. O rulare **Real** Chargeable: factura PDF din Outlook fără tabel atașat, numărul facturii scris cu negru în căsuța `F6:I6` pe pagina 1 a binder-ului final, atașarea la tichet și copia pe share.

**Verificări v3.56.** Buildul, lintul VBA și cinci suite locale au trecut, inclusiv probele cu tabel invalid, tabel fără pagini și reluarea unirii. Verificarea de compilare în LibreOffice s-a oprit înainte de execuție. Fluxul complet pentru această versiune rămâne de confirmat pe Windows, cu Excel, Outlook și ServiceNow.

**De la tine pentru Panou:** lista „De verificat la tine” din secțiunea Panoului și, când poți, proba Măsoară fereastra pe monitorul 2K (½ și ¼). Dacă pragurile sau aspectul trebuie ajustate, urmează o versiune nouă.
Designul: `docs/superpowers/specs/2026-11-19-panou-pupitru-design.md`.

**Verificat de tine în SAP cap-coadă:**
- **EP1 Spares** (v3.50–v3.52, 21.11.2026): două tichete reale cap-coadă (formular cu 20 de produse și PO / General Text scrise pe lângă câmpuri; formular standard): F-22, ZINV, F.61, PDF-ul din Outlook, binder-ul final, tichetul închis cu PDF-urile, copia pe share. Rămân de confirmat pasul 30 (credit limit) și pasul 49 (rândurile textului în PDF-ul facturii); credit note F-27 nu e încă învățat.
- **PT** (v3.21, 18.11.2026): formulare cu SCB și fără SCB, ESM (ZLA8 cu SAN → ZR02, fără centru de cost, LZB-Kennzeichen „Empty”), material cu cod în paranteză, popup-ul de taxe; W04 (moneda, SCB) la 17.11.2026. Detaliile: pașii `Pasi_PT` (90), VA01 → VF01 → VF02, harta `Harta_PT`, „Învață SAP UI nou”, „Pași la 5 s”, rulare cu poze, Învață diferența.
- **POE** (v3.29): pașii tăi, „100% funcțional” — nu se modifică fără tine (doar exportul comenzilor a primit, în v3.33, coloana clientului). La 19.11.2026 ai decis: POE rămâne exact ca în v3.40.
- **S4** (PHL): mass upload, VF04, exporturi; rulat de tine pe 18.11.2026 (25 de comenzi, 6 clienți: regula „facturile în ordinea comenzilor” verificată pe datele tale).
- **Tichete**: citirea primului tichet, descărcarea formularului, scrierea Invoice Numbers / comentariu / Resolution notes prin API (văzută pe AFC0003822 în v3.37). **State nu se poate schimba prin API** — de aici v3.38.
- **Test ServiceNow (v3.40)**, 19.11.2026: închiderea cu Propose Solution → Submit merge, atât pe un tichet **cu invoice**, cât și pe unul **cu credit note** (robotul a găsit singur câmpul Credit Note Numbers; nu a mai cerut alt câmp obligatoriu).

**De verificat la tine (în ordinea asta):**
00. **EP1 Spares (v3.48–v3.51)**: Panou → ⋯ → **Dosar share 3rdPartyHCGB...** (fără el, din v3.51 Log-ul spune „dosarul tichetului NU s-a copiat pe share”); apoi tichetele Spares în Real. De urmărit: textul de corespondență pe rânduri în PDF-ul facturii (pasul 49) și, la primul tichet neaprobat, credit limit (pasul 30).
0a. **Binder Spares (v3.47)**: Dosar 3rdPartyHCGB..., apoi un tichet Spares în Test: dosarul `<număr> <titlu>` cu Binder1.pdf ca în exemplul tău; rândurile BINDER din Log.
0b. **Tichet ales (v3.46)**: Proba tichet ales pe `AFC0003190` (se deschide tichetul și formularul ajunge în Downloads), apoi rândul Tichet din Panou. Tot în v3.46: Panoul fără Facturare, Real fără întrebare, un formular Spares oprit înainte de SAP (până la pașii EP1).
1. **Output VF31 (v3.45)**: o rulare Real S4 pe un fișier: VF31 primește facturile fișierului, procesarea se termină, robotul revine la SAP Easy Access. Din v3.69, lista apare după al doilea F8 (pasul 65), ca în foaia ta. Dacă se oprește la pasul 64, titlul listei de după execute nu e „Output from Billing” (spune-mi-l).
2. **O rulare Real în Process tickets mode** pe un tichet ales de tine: în Log, „închid din pagină (Propose Solution > Submit)”, iar tichetul ajunge Resolved cu facturile.
3. **Pașii colorați (v3.37/v3.38)**: o rulare în Test; rândurile din foaia de pași devin verzi, pasul curent galben, iar la o oprire pasul rămâne roșu (coloana K „Rulare”). De văzut și dacă Excel lipește coloana K de tabel (inofensiv).
4. **Continuă de la pasul (v3.36)**: o oprire în Test, apoi Continuă de la pasul următor; în Log, „CONTINUA DE LA PASUL …” cu tichetul, comenzile și facturile din Rezultate.
5. **Rezumatul din Rezultate (v3.35)**: tichetul și facturile lângă fiecare fișier.

**Urmează pentru EP1:** credit note (F-27, PstKy 40, SAP11) după ce îl înregistrezi; aprobarea sumei și semnarea documentului rămân de mână.

**Idei pentru mai târziu (nefăcute):** reîncercarea închiderii unui tichet care a rămas cu facturile scrise, dar fără Resolved (azi: mesaj + închidere de mână); păstrarea clientului comenzilor în Rezultate, ca „Continuă de la pasul” să poată ordona și facturile.

## Pentru cine modifică codul

- Sursele VBA sunt în `vba/`. Uneltele sunt în `tools/`.
- Verificarea completă (backup, lint, build, compilare, teste): `tools/verifica.sh`. Detalii în `tools/README.md`.
