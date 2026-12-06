# Pagina Rezultate: comutator Rezumat / Jurnal – design scurt

> Document istoric al versiunii v3.43. Gruparea după tichet și structura coloanelor din v3.59 sunt descrise în [ghidul de operare](../../../livrabile/GHID.md) și în [documentația tehnică](../../../tools/README.md).

Data: 20.11.2026. Varianta aleasă de utilizator: **1 – comutator pe aceeași foaie** (din trei, vezi „Abordări”).

## De ce

Utilizatorul lucrează cu SAP pe o jumătate de ecran și Excel pe cealaltă (laptop 1920×1200 la 100%: foaia are
~702 pt lățime, măsurat cu proba v3.41). Pe foaia Rezultate:
- tabelul (jurnalul) are ~840 pt, iar rezumatul pe fișier (tichetul și facturile) stă lângă el, încă ~740 pt: pe
  jumătate de ecran rezumatul nu se vede deloc, iar pe ecran întreg nu încape tot;
- filtrul jurnalului ascunde rânduri întregi, deci și rânduri din rezumat;
- un „DE VERIFICAT” (robotul s-a oprit după ce crease documente) e doar un rând roșu în listă.

## Ce se face

- **Comutator „Rezumat | Jurnal”** în bara foii. „Rezumat” (implicit) arată doar rezumatul pe fișier, „Jurnal” doar
  tabelul detaliat. Fiecare vedere încape pe jumătate de ecran (≤ ~690 pt la zoom 100%). Varianta aleasă are ✔ și
  culoare, ca opțiunile din Panou.
- **Rezumatul**, ultimele 25 de fișiere, cele mai noi sus, cu coloanele: Când („azi 11:20”) · Fișier (doar numele) ·
  Tichet (cu ✔ dacă a fost închis) · Facturi · Sistem · C/F („3/3” = comenzi / facturi) · De verificat.
- **Jurnalul**, aceleași coloane de date ca azi (Ora · Sistem · Fișier de intrare · Tip · Număr / mesaj), cu lățimi
  compacte; filtrul rămâne. Fișierul se aliniază la dreapta, ca într-o coloană îngustă să se vadă sfârșitul căii
  (numele fișierului), nu „C:\Users\…”.
- **Sus, în ambele vederi:** titlul și un rând de context („Azi: 6 comenzi · 6 facturi · 0 de verificat” la Rezumat;
  ce înseamnă culorile la Jurnal), plus eticheta roșie **⚠ N de verificat** când există rânduri DE VERIFICAT în
  ultimele 7 zile. Un clic pe ea trece pe Jurnal, filtrat pe DE VERIFICAT.
- **⧉ Copiază facturile:** cu un rând din rezumat selectat, copiază facturile lui în clipboard, câte una pe rând (de
  ex. pentru un tichet închis de mână). În vederea Jurnal butonul e estompat.
- Trecerea pe Rezumat golește filtrul jurnalului (altfel ar ascunde rânduri din rezumat).
- Aspect luminos, ca Config și Log (Panoul rămâne singura foaie întunecată), cu lățimi, alinieri și formate curățate.

```
 REZULTATE   Azi: 6 comenzi · 6 facturi · 0 de verificat
 [⌂ Panou] [✔ Rezumat] [Jurnal] [⧉ Copiază facturile] [↻]   [⚠ 1 de verificat]
 Când        Fișier             Tichet         Facturi              Sist  C/F  De verif.
 azi 11:20   comenzi_42.xlsx    AFC0003822 ✔   9300101, 9300102…    S4    3/3
 ieri 15:02  PPT_manual.xlsx    AFC0003790     9400555              PT    –/1
```

## Ce nu se face (non-obiective)

- Nu se mută și nu se redenumesc coloanele de date ale jurnalului (A–E, de la rândul 7): le citesc Flux („Continuă de
  la pasul”, fișier / tichet deja procesat), Interfata (cifrele din Panou), Pupitru (ultimele fișiere) și Importa.
- Nicio foaie nouă, nicio temă întunecată, nicio rearanjare după fereastră (foaia derulează în jos ca orice tabel;
  contează doar lățimea).

## Anti-obiective (ar fi un eșec chiar dacă „merge”)

- Orice schimbare a ce citește robotul din Rezultate; orice pierdere de rânduri la actualizarea unui fișier vechi.
- Un rezumat ascuns de un filtru; o vedere care tot cere derulare la dreapta pe jumătate de ecran.

## Constrângeri

- Se editează doar `vba/` și `tools/`; `tools/verifica.sh` (backup, lint, build, compilare, teste), apoi GHID; `tools/build_v3.py` oglindește foaia pentru fișierul construit (macro-urile oprite).
- Fișierele deja în uz trec pe aspectul nou singure, la prima deschidere (fără să se atingă datele).
- Livrare: v3.43 (registrul nu mai e în `livrabile/`; rămâne în istoricul git), curat (Log și Rezultate goale).

## Abordări

1. **Comutator pe aceeași foaie (aleasă).** Ascunde un bloc de coloane sau pe celălalt; datele nu se mută. Cea mai
   mică, cu cel mai mic risc pentru robot; rezolvă jumătatea de ecran și filtrul.
2. **Foaie nouă „Facturi”, întunecată, cu carduri pe tichet.** Cea mai arătoasă, dar o foaie în plus și aceleași
   informații în două locuri.
3. **Rezumatul în Panou** (o pagină nouă a Panoului). Totul într-un loc, dar Panoul se încarcă și pagina nouă cere iar
   aranjare după fereastră.

## Alegerile mele (de verificat)

1. Vederea curentă = blocul de coloane ascuns (jurnalul A–F sau rezumatul); nu se ține nicăieri altundeva.
2. Titlul și rândul de context se scriu și deasupra jurnalului, și deasupra rezumatului, ca să se vadă în ambele
   vederi; butoanele și eticheta sunt forme care nu se mișcă la ascunderea coloanelor.
3. Rezumatul rămâne de 25 de fișiere; calculul lui (`RezultateLogica.RezumatPeFisier`, folosit și de Panou) nu se
   schimbă, doar ordinea coloanelor pe foaie; „tichet închis” și „DE VERIFICAT în ultimele 7 zile” sunt funcții pure
   noi, testate în LibreOffice.
4. Eticheta ⚠ numără ultimele 7 zile (după o săptămână fără probleme dispare); 0 = ascunsă.
5. Fișierele în uz trec pe aspectul nou la prima deschidere a v3.43 (marcaj în capul rezumatului), cu vederea Rezumat.
6. Lucrul se face într-o copie separată a proiectului (git worktree, ramura `rezultate` din `main` = v3.42), pentru că
   altă sesiune lucrează pe ramura `pupitru` în folderul principal.
7. Verificare: un test static care calculează, din constantele de lățime, că fiecare vedere încape în 700 pt, plus
   testele LibreOffice pentru funcțiile noi și `tools/verifica.sh`. Cum arată în Excel verifici tu pe Windows.
