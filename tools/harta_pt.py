"""Harta ecranelor SAP pentru sistemul PT: foaia Harta_PT din registru.

Fiecare ecran (VA01, VF01, VF02) e desenat din celule, in tema SAP inchisa a utilizatorului,
dupa pozele din "Invata SAP UI nou" (coordonate in pixeli ai unei ferestre de 960 px; o coloana
= 12 px, un rand = 21 px). Campurile pe care le completeaza robotul sunt galbene, cu numarul
pasului; un click duce la pasul din Pasi_PT. Randul "Tastele robotului" are cate un buton pentru
fiecare scurtatura folosita pe ecran. Legenda din dreapta: pasii ecranului, ce scriu, de unde din
formular (celula) si cu ce regula. Totul vine din pasii PT: daca se schimba pasii, harta se
reface la build (pasii se gasesc dupa actiune si valoare, nu dupa numar).

Fara date reale: in locul valorilor din SAP sunt descrieri intre paranteze.
"""
import re
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment

FOAIE = 'Harta_PT'
COL0 = 2            # coloana B = x 0
NCOL = 80           # 80 x 12 px = 960 px
LEG = COL0 + NCOL + 1   # prima coloana a legendei (dupa o coloana libera)

# tema SAP (culori luate din pozele utilizatorului)
SAP = dict(meniu='345E36', titlu='345F34', titlu_text='E5F4D7', fundal='293A28', camp='29323B', chenar='6D7B85',
           afisare='34423C', afisare_chenar='4D5B55', afisare_text='B0B9C2', eticheta='D7DED6', linie='4D634E',
           tab='B7B9B4', tab_activ='A4C4DB', grup='5C7A5E', stare='2C4F2E', marcaj='F2C14E', marcaj_text='1B1B1B',
           buton='3B5A3D', buton_text='E5F4D7', tasta='4A6B4C', tasta_text='FFFFFF', popup='31452F', antet='1F2D1F')

# celulele campurilor din formularul PPT (foaia Einzelbeauftragung), pentru legenda
CELULE = {'Auftragsart': 'H27', 'Auftragsgrund': 'L27', 'Verkaufsorganisation': 'K46', 'Werk/Organisation': 'K47',
          'AG-Nr': 'D58', 'Kunde': 'N53', 'Auftraggeber (AG)': 'H56', 'Vertragsnummer': 'H75',
          'Empfänger CO-Objekt (beim Kunden) [1]': 'K35', 'Dok.Währung': 'N8',
          'Sender-CO-Objekt in der GmbH (3) [1] J35': 'J35', 'SNR-Nr. [1]': 'D35', 'Menge [1]': 'G35',
          'Beschreibung der Position [1]': 'M35', 'Preis pro ME [1]': 'H35', 'LZB-Kennzeichen (1)': 'H31',
          'Detaillierte Leistungsbeschreibung': 'G20', 'Name/Abteilung Leistungsempfänger': 'H68',
          'Ansprechpartner (Abteilung/Person)': 'H44', 'Leistungszeitraum bzw -datum': 'G24'}

TABURI_ANTET = [(43, 'Sales'), (106, 'Shipping'), (200, 'Billing Document'), (303, 'Accounting'), (389, 'Conditions'),
                (499, 'Account assignment'), (602, 'Partners'), (665, 'Texts'), (734, 'Order Data'), (805, 'Status'),
                (885, 'Additional d...')]
TABURI_POZ = [(48, 'Sales A'), (113, 'Sales B'), (182, 'Shipping'), (255, 'Billing Document'), (377, 'Conditions'),
              (482, 'Account assignment'), (590, 'Partners'), (653, 'Texts'), (721, 'Order Data'), (792, 'Status'),
              (861, 'Structure'), (918, '›')]
TABURI_POZ_B = [(18, '‹'), (58, 'Conditions'), (161, 'Account assignment'), (271, 'Partners'), (334, 'Texts'),
                (413, 'Order Data'), (473, 'Status'), (540, 'Structure'), (637, 'Additional data A'),
                (755, 'Additional data B')]

ANTET_HDR = [('D', 156, 119, 76, ''), ('L', 10, 119, 'Debt memo revenue OH'), ('L', 256, 119, 'Purchase order no.'),
             ('D', 401, 119, 146, ''), ('L', 10, 140, 'Sold-to party'), ('D', 156, 140, 76, '(client)'),
             ('T', 256, 140, '(numele si adresa clientului)')]
ANTET_POZ = [('L', 10, 118, 'Sales Document Item'), ('D', 148, 118, 46, '10'), ('L', 289, 118, 'Item Category'),
             ('D', 381, 118, 34, 'ZL2N'), ('T', 423, 118, 'Stock item w. qty'), ('L', 10, 139, 'Material'),
             ('D', 148, 139, 124, '(material)'), ('T', 289, 139, '(descrierea materialului)')]
MENIU_VA = 'Sales document    Edit    Goto    Extras    Environment    System    Help'
MENIU_VF = 'Billing document    Edit    Goto    Extras    Environment    System    Help'

ECRANE = [
    dict(cheie='init', tranz='VA01', titlu='Create Sales Order: Initial Screen', meniu=MENIU_VA,
         app=['Create with Reference', 'Sales', 'Item overview', 'Ordering party', 'Cancel'],
         segmente=[(('TASTE', 'CTRL+/'), ('TASTE', 'ENTER', 2))],
         nota='Inainte: in SAP Easy Access robotul deschide VA01 (CTRL+/, /nVA01, ENTER).',
         el=[('L', 18, 161, 'Order Type'), ('C', 163, 161, 34, ('TEXT', '{F:Auftragsart'), 'Auftragsart'),
             ('G', 9, 224, 440, 308, 'Organizational Data'),
             ('L', 18, 224, 'Sales Organization'), ('C', 163, 224, 34, ('TEXT', '{F:Verkaufsorganisation'), 'Verkaufsorg.'),
             ('L', 18, 245, 'Distribution Channel'), ('C', 163, 245, 24, ('TEXT', '20'), '20'),
             ('L', 18, 266, 'Division'), ('C', 163, 266, 24, ('TEXT', 'EW'), 'EW'),
             ('L', 18, 287, 'Sales Office'), ('C', 163, 287, 34),
             ('L', 18, 308, 'Sales Group'), ('C', 163, 308, 26)]),
    dict(cheie='overview', tranz='VA01', titlu='Create Debt memo revenue OH: Overview', meniu=MENIU_VA,
         app=['Orders', 'Cancel'],
         segmente=[(('TEXT', '{F:AG-Nr'), ('TASTE', 'TAB*3 ENTER')), (('TASTE', 'F3'), ('TASTE', 'UP F2'))],
         nota='Ecranul apare de doua ori: antetul (client, PO), apoi, dupa Header Data (F3), pozitia.',
         el=[('L', 10, 119, 'Debt memo revenue...'), ('D', 128, 119, 76, ''), ('L', 290, 119, 'Net value'),
             ('D', 401, 119, 150, ''), ('D', 555, 119, 40, 'EUR'),
             ('L', 10, 140, 'Sold-To Party'), ('C', 128, 140, 76, ('TEXT', '{F:AG-Nr'), 'AG-Nr'),
             ('T', 214, 140, '(numele si adresa clientului)'),
             ('L', 10, 161, 'Ship-To Party'), ('D', 128, 161, 76, '(ship-to)'), ('T', 214, 161, '(propus de SAP)'),
             ('L', 10, 182, 'Purch. Order No.'), ('C', 128, 182, 160, ('TEXT', '{F:Vertragsnummer'), 'PO'),
             ('L', 290, 182, 'PO Date'), ('C', 401, 182, 76),
             ('B', 556, 182, 72, 'Antet', ('TASTE', 'TAB*3 ENTER')),
             ('TAB', 228, [(13, 'Sales'), (69, 'Item overview'), (168, 'Item detail'), (250, 'Ordering party'),
                           (353, 'Procurement'), (453, 'Reason for rejection')], 1),
             ('L', 18, 266, 'Billing Date'), ('C', 128, 266, 76), ('L', 312, 266, 'Serv.rendered'),
             ('C', 422, 266, 76, ('TEXT', '{F:Leistungszeitraum'), 'Leistungsdatum'),
             ('L', 18, 287, 'Billing block'), ('V', 128, 287, 174, ('TASTE', 'URMATORUL F4'), 'blocare: gol'),
             ('L', 312, 287, 'Pricing Date'), ('C', 422, 287, 76),
             ('L', 24, 329, 'All items'),
             ('TBL', 18, 351, [(18, ''), (48, 'Item'), (96, 'Material'), (96, 'Target quantity'), (26, 'Uo..'),
                               (32, 'ItCa'), (33, 'Plant'), (20, 'D..'), (172, 'WBS Element'), (75, 'Profit Center'),
                               (230, 'Description'), (62, 'Net value')], 3,
              {(1, 0): ('TASTE', 'UP F2', 'F2'), (2, 0): ('TEXT', '{F:SNR-Nr', 'SNR-Nr.'),
               (3, 0): ('TEXT', '{F:Menge', 'Menge'), (10, 0): ('TEXT', '{F:Beschreibung', 'Beschreibung')})]),
    dict(cheie='partner', tranz='VA01', titlu='Partner selection  (popup, doar la unii clienti)', meniu=MENIU_VA, app=[],
         segmente=[(('TASTE_DACA_APARE', 'ENTER'), ('TASTE_DACA_APARE', 'ENTER'))],
         nota='Apare doar la clientii cu mai multi Ship-to: robotul il asteapta cateva secunde si pastreaza partenerul propus.',
         el=[('POP', 40, 140, 540, 350, 'Partner selection'),
             ('TBL', 56, 182, [(90, 'Funct Name'), (20, 'M'), (20, 'P'), (110, 'Partners'), (90, 'Title'),
                               (170, 'Name 1')], 3, {(0, 0): ('t', 'SH Ship-to party')}),
             ('B', 64, 329, 34, '✓', ('TASTE_DACA_APARE', 'ENTER'))]),
    dict(cheie='hdr_sales', tranz='VA01', titlu='Create Debt memo revenue OH: Header Data  —  tab Sales', meniu=MENIU_VA,
         app=['Cancel'], segmente=[(('TASTE', 'DOWN*4 F4'), ('TASTE_DACA_APARE', 'ENTER'))],
         nota='Cursorul porneste din Document Date. Doc. Currency e primul camp din grupul Pricing and Statistics. '
              'Dupa EUR robotul asteapta lista de istoric de sub camp. Daca moneda din template e alta decat cea propusa de SAP, '
              'dupa ENTER apare popup-ul Information: robotul ii da ENTER.',
         el=ANTET_HDR + [
             ('TAB', 186, TABURI_ANTET, 0),
             ('L', 18, 224, 'Order Type'), ('D', 135, 224, 34, 'ZLA3'), ('T', 186, 224, 'Debt memo revenue OH'),
             ('L', 333, 224, 'Document Date'), ('C', 443, 224, 76),
             ('L', 18, 245, 'Sales Area Data'), ('D', 135, 245, 34, ''), ('D', 185, 245, 20, ''), ('D', 220, 245, 20, ''),
             ('T', 256, 245, '(organizatia de vanzari)'),
             ('L', 18, 266, 'Sales Office'), ('C', 135, 266, 34), ('L', 333, 266, 'Created By'), ('D', 443, 266, 90, ''),
             ('L', 18, 287, 'Sales Group'), ('C', 135, 287, 26), ('L', 333, 287, 'Created On'), ('D', 443, 287, 76, ''),
             ('L', 18, 308, 'Version'), ('C', 135, 308, 90), ('L', 333, 308, 'Guarantee'), ('C', 443, 308, 76),
             ('L', 18, 329, 'Order Reason'), ('V', 135, 329, 300, ('TEXT', '{F:Auftragsgrund'), 'Auftragsgrund (F4)'),
             ('G', 16, 371, 572, 434, 'Pricing and Statistics'),
             ('L', 24, 371, 'Doc. Currency'), ('C', 135, 371, 40, ('TEXT', '{F:Dok.W'), 'Waehrung'),
             ('D', 191, 371, 90, '1,00000'), ('L', 312, 371, 'Pricing Date'), ('C', 422, 371, 76),
             ('L', 24, 392, 'Pric. procedure'), ('D', 135, 392, 48, ''), ('L', 312, 392, 'Customer group'), ('V', 422, 392, 160),
             ('L', 24, 413, 'Price List'), ('V', 135, 413, 174), ('L', 312, 413, 'Usage'), ('V', 422, 413, 160),
             ('L', 24, 434, 'Price group'), ('V', 135, 434, 174), ('L', 312, 434, 'Sales district'), ('C', 422, 434, 48),
             ('B', 612, 371, 300, 'Popup Information (moneda): Enter', ('TASTE_DACA_APARE', 'ENTER'))]),
    dict(cheie='hdr_acc', tranz='VA01', titlu='Create Debt memo revenue OH: Header Data  —  tab Account assignment',
         meniu=MENIU_VA, app=['Cancel'], segmente=[(('TASTE', 'CTRL+TAB TAB'), ('TASTE', 'ENTER'))],
         nota='Dupa ENTER, SAP cere centrul de cost intr-un popup (Cost center). Pentru ZLA8 / SAN, centrul apare doar in textul facturii.',
         el=ANTET_HDR + [
             ('TAB', 186, TABURI_ANTET, 5),
             ('L', 18, 224, 'Business Area'), ('C', 128, 224, 34),
             ('L', 18, 245, 'Cost Center'), ('C', 128, 245, 90, ('TEXT', '{F:Sender'), 'Kostenstelle'),
             ('L', 18, 266, 'WBS Element'), ('C', 128, 266, 174)]),
    dict(cheie='costcenter', tranz='VA01', titlu='Cost center  (popup)', meniu=MENIU_VA, app=[],
         segmente=[(('TEXT', '{F:Sender', 'POPUP'), ('TASTE', 'ENTER', 'POPUP'))],
         nota='Popup-ul de dupa ENTER pe Account assignment. Dupa el, F3 inchide Header Data (inapoi in Overview).',
         el=[('POP', 180, 161, 400, 308, 'Cost center'), ('T', 200, 203, 'Please specify an allowed cost center'),
             ('C', 200, 245, 90, ('TEXT', '{F:Sender', 'POPUP'), 'Kostenstelle'),
             ('B', 452, 287, 110, '✓ Continue', ('TASTE', 'ENTER', 'POPUP'))]),
    dict(cheie='item_a', tranz='VA01', titlu='Create Debt memo revenue OH: Item Data  —  tab Sales A', meniu=MENIU_VA,
         app=['Cancel'], segmente=[(('TASTE', 'CTRL+TAB*5 RIGHT*2 ENTER'), ('TASTE', 'CTRL+TAB*5 RIGHT*2 ENTER'))],
         nota='Dupa toate materialele din Overview, robotul urca la prima pozitie si deschide Item Data cu F2.',
         el=ANTET_POZ + [
             ('TAB', 186, TABURI_POZ, 0),
             ('G', 16, 245, 580, 245, 'Order Quantity and Delivery Date'),
             ('L', 24, 245, 'Target quantity'), ('C', 171, 245, 137, None, 'cursorul porneste aici'), ('D', 313, 245, 24, 'ST'),
             ('G', 16, 307, 580, 433, 'General Sales Data'),
             ('L', 24, 307, 'Net value'), ('D', 171, 307, 140, ''), ('D', 316, 307, 30, 'EUR'),
             ('L', 395, 307, 'Exch. Rate'), ('D', 472, 307, 90, ''),
             ('L', 24, 328, 'Pricing Date'), ('C', 171, 328, 72), ('L', 24, 349, 'Material entered'), ('D', 171, 349, 130, ''),
             ('L', 24, 370, 'EAN/UPC'), ('C', 171, 370, 150), ('L', 24, 391, 'Usage'), ('V', 171, 391, 150),
             ('L', 24, 412, 'Bus.transaction type'), ('C', 171, 412, 20),
             ('L', 24, 433, 'Reason for rejection'), ('V', 171, 433, 285)]),
    dict(cheie='item_ship', tranz='VA01', titlu='Create Debt memo revenue OH: Item Data  —  tab Shipping', meniu=MENIU_VA,
         app=['Cancel'], segmente=[(('TASTE', 'TAB*2 DOWN*2'), ('TASTE', 'CTRL+TAB*7')),
                                   (('TASTE', 'RIGHT*2 ENTER'), ('TASTE', 'RIGHT*2 ENTER'))],
         nota='Dupa Plant robotul merge in randul de taburi (focus pe Shipping); de acolo, cu sau fara blocul SCB, la Conditions.',
         el=ANTET_POZ + [
             ('TAB', 186, TABURI_POZ, 2),
             ('L', 18, 223, 'Ship-To Party'), ('D', 150, 223, 76, '(ship-to)'), ('T', 242, 223, '(numele clientului)'),
             ('G', 16, 285, 590, 453, 'Shipping'),
             ('L', 24, 285, 'Unloading Point'), ('C', 149, 285, 183), ('L', 333, 285, 'Receiving point'), ('C', 443, 285, 150),
             ('L', 24, 306, 'Department'), ('C', 149, 306, 34), ('L', 333, 306, 'Delivery Prior.'), ('D', 443, 306, 24, ''),
             ('L', 24, 327, 'Plant'), ('C', 149, 327, 40, ('TEXT', '{F:Werk'), 'Werk'),
             ('L', 333, 327, 'Storage Loc.'), ('C', 443, 327, 34),
             ('L', 24, 348, 'Shipping Point'), ('C', 149, 348, 34), ('L', 333, 348, 'Part.Dlv./Item'), ('C', 443, 348, 14),
             ('L', 24, 369, 'Route'), ('C', 149, 369, 48), ('L', 333, 369, 'Max.Part.Deliv.'), ('D', 443, 369, 14, ''),
             ('L', 24, 390, 'Mat.freight grp'), ('C', 149, 390, 62), ('L', 333, 390, 'Order Combinat.'),
             ('L', 24, 411, 'MnsOfTrns type'), ('C', 149, 411, 34), ('L', 333, 411, 'Shipping type'), ('C', 443, 411, 24),
             ('L', 24, 432, 'MeansTransp.'), ('C', 149, 432, 131), ('L', 333, 432, 'Spec.processing'), ('C', 443, 432, 34),
             ('L', 16, 474, 'Weight and Volume'), ('L', 333, 474, 'Delivery Tolerance')]),
    dict(cheie='item_scb', tranz='VA01', titlu='Create Debt memo revenue OH: Item Data  —  tab Additional data B  (blocul SCB)',
         meniu=MENIU_VA, app=['Cancel'], segmente=[(('DACA', '{F:LZB'), ('ASTEAPTA_SCHIMBARE', '500|2000|MIN:10000|FARA_SCB:VA01'))],
         nota='Doar la formularele cu SCB indicator (de ex. W04: 555). Altfel blocul SCB se sare (pasul DACA). v4.12: daca dupa SCB nu se deschide Conditions (SCB Ind. gri), comanda se reia fara SCB.',
         el=ANTET_POZ + [
             ('TAB', 186, TABURI_POZ_B, 9),
             ('G', 16, 265, 280, 265, 'GTS: Bewilligungsort'),
             ('L', 24, 265, 'Bewilligungsort:'), ('C', 169, 265, 40),
             ('G', 16, 327, 790, 327, 'Z4-Reporting'),
             ('L', 24, 327, 'SCB Ind.'), ('C', 113, 327, 34, ('TEXT', '{F:LZB'), 'SCB'),
             ('L', 177, 327, 'Reason for Pmnt'), ('C', 290, 327, 40)]),
    dict(cheie='item_cond', tranz='VA01', titlu='Create Debt memo revenue OH: Item Data  —  tab Conditions', meniu=MENIU_VA,
         app=['Cancel'], segmente=[(('TEXT', '{F:Auftragsart+Auftragsgrund'), ('ASTEAPTA_SCHIMBARE', '500|2000|MIN:10000'))],
         nota='Dupa ENTER pe tab, cursorul ajunge singur in coloana CnTy a unui rand nou.',
         el=ANTET_POZ + [
             ('TAB', 186, TABURI_POZ, 4),
             ('L', 18, 222, 'Quantity'), ('D', 100, 222, 124, '(cantitatea)'), ('L', 283, 222, 'Net'), ('D', 352, 222, 152, ''),
             ('D', 508, 222, 34, 'EUR'), ('L', 283, 243, 'Tax'), ('D', 352, 243, 152, ''),
             ('L', 28, 264, 'Pricing Elements'),
             ('TBL', 24, 285, [(18, ''), (16, 'N..'), (40, 'CnTy'), (100, 'Description'), (118, 'Amount'), (28, 'Crcy'),
                               (30, 'per'), (30, 'Uo..'), (120, 'Condition value'), (40, 'Curr.')], 5,
              {(3, 0): ('t', 'Gross'), (3, 1): ('t', 'Item net'), (3, 2): ('t', '...'), (3, 3): ('t', 'Contribution margin'),
               (2, 4): ('TEXT', '{F:Auftragsart+Auftragsgrund', 'ZR03 / ZR02'), (4, 4): ('TEXT', '{F:Preis', 'Preis')})]),
    dict(cheie='item_text', tranz='VA01', titlu='Create Debt memo revenue OH: Item Data  —  tab Texts', meniu=MENIU_VA,
         app=['Cancel'], segmente=[(('TEXT', '{F:Detaillierte'), ('TASTE', 'ALT+S B'))],
         nota='Item note 1 primeste textul numai pe prima pozitie, inclusiv centrul de cost pentru ZLA8 / SAN. Dupa completarea tuturor pozitiilor, Alt+S B salveaza comanda si deschide VF01.',
         el=ANTET_POZ + [
             ('TAB', 186, TABURI_POZ, 7),
             ('TBL', 10, 224, [(95, 'Txt ty.'), (45, 'Lang.')], 4,
              {(0, 0): ('t', 'Item note 1'), (0, 1): ('t', 'Item note 2'), (0, 2): ('t', 'Material sales text'),
               (0, 3): ('t', 'Customer material text')}),
             ('ED', 240, 224, 400, 455, [
                 (('TEXT', '{F:Detaillierte'), 'Leistungsbeschreibung (+ K35 si PO pe rand nou)'),
                 (('TASTE', 'ENTER*2'), '(rand gol)'),
                 (('TEXT', 'Our contact:'), 'Our contact:'),
                 (('TEXT', '{F:Name/Abteilung'), 'Name/Abteilung Leistungsempfaenger'),
                 (('TEXT', 'In case of questions, your contact:'), 'In case of questions, your contact:'),
                 (('TEXT', '{F:Ansprechpartner'), 'Ansprechpartner (Abteilung/Person)')])]),
    dict(cheie='vf01_ovw', tranz='VF01', titlu='De. Memo revenue OH (ZLA3) Create: Overview of Billing Items', meniu=MENIU_VF,
         app=['Billing documents', 'Cancel'], segmente=[(('TASTE', 'CTRL+S'), ('TASTE', 'CTRL+S'))],
         nota='Factura propusa pentru comanda salvata. In modul Test robotul se opreste inainte de Ctrl+S.',
         el=[('D', 8, 119, 150, 'ZLA3 De. Memo revenue OH'), ('D', 160, 119, 80, '$000000001'),
             ('L', 255, 119, 'Net Value'), ('D', 330, 119, 110, ''), ('D', 445, 119, 34, 'EUR'),
             ('L', 8, 140, 'Payer'), ('D', 110, 140, 70, ''), ('T', 255, 140, '(platitorul)'),
             ('L', 8, 161, 'Billing Date'), ('D', 110, 161, 70, ''),
             ('TBL', 8, 203, [(40, 'Item'), (120, 'Description'), (90, 'Material'), (90, 'Invoiced Quantity'), (30, 'SU'),
                              (80, 'Net value'), (80, 'Reference Doc.'), (50, 'Referen..'), (80, 'Sales Docum..'),
                              (40, 'Item'), (80, 'Tax amount'), (70, 'Cost')], 3, {(0, 0): ('t', '10')})]),
    dict(cheie='vf01_create', tranz='VF01', titlu='Create Billing Document', meniu=MENIU_VF,
         app=['Billing due list', 'Billing document overview', 'Selection list', 'Log', 'Cancel'],
         segmente=[(('ASTEAPTA', '', 'SAP'), ('TASTE', 'ENTER'))],
         nota='Dupa salvare SAP revine aici, cu "Document ... has been saved" jos. Apoi robotul deschide VF02.',
         stare='Document (numarul facturii) has been saved',
         el=[('G', 8, 140, 560, 161, 'Default data'),
             ('L', 16, 140, 'Billing Type'), ('V', 120, 140, 150), ('L', 320, 140, 'Serv.rendered'), ('C', 430, 140, 76),
             ('L', 16, 161, 'Billing Date'), ('C', 120, 161, 76), ('L', 320, 161, 'Pricing Date'), ('C', 430, 161, 76),
             ('L', 16, 203, 'Docs to be processed'),
             ('TBL', 16, 224, [(90, 'Document'), (40, 'Item'), (220, 'SD document categ.'), (220, 'Processing status')], 3, {})]),
    dict(cheie='vf02', tranz='VF02', titlu='Change Billing Document', meniu=MENIU_VF,
         app=['Billing items', 'Accounting', ('Release to accounting', ('TASTE', 'CTRL+TAB*3 TAB*9 ENTER')), 'Cancel'],
         segmente=[(('CITESTE', 'FACTURA'), ('TASTE_PANA_LA', 'F3|4'))],
         nota='SAP propune numarul facturii abia create: robotul il citeste (Ctrl+A, Ctrl+C) si il scrie in Rezultate.',
         el=[('L', 8, 161, 'Billing document'), ('C', 120, 161, 110, ('CITESTE', 'FACTURA'), 'nr. factura'),
             ('G', 8, 224, 300, 287, 'More Search Criteria'),
             ('L', 16, 224, 'Document Number'), ('C', 120, 224, 76), ('L', 16, 245, 'Company Code'), ('C', 120, 245, 34),
             ('L', 16, 266, 'Fiscal Year'), ('C', 120, 266, 34), ('L', 16, 287, 'Reference'), ('C', 120, 287, 120),
             ('B', 16, 315, 150, 'Search', None)]),
]

# ---------------------------------------------------------------- pasi
def _potriveste(p, sel):
    act, val = sel[0], sel[1]
    fer = next((x for x in sel[2:] if isinstance(x, str)), None)
    if p['act'].upper() != act:
        return False
    if fer and p['fer'].upper() != fer:
        return False
    if val is None:
        return True
    if val.startswith('{F:'):
        return p['val'].startswith(val)
    return p['val'] == val

def gaseste(pasi, sel, de_la=0):
    """Indexul pasului potrivit (a n-a potrivire de la de_la, n din selector; implicit 1)."""
    n = next((x for x in sel[2:] if isinstance(x, int)), 1)
    for i in range(de_la, len(pasi)):
        if _potriveste(pasi[i], sel):
            n -= 1
            if n == 0:
                return i
    raise ValueError('Harta_PT: nu gasesc pasul %r in pasii PT' % (sel,))

def segmente(pasi, ecran):
    rez = []
    for a, b in ecran['segmente']:
        i = gaseste(pasi, a)
        j = gaseste(pasi, b, i)
        rez.append((i, j))
    return rez

def pas_in_ecran(pasi, segs, sel):
    for i, j in segs:
        try:
            k = gaseste(pasi, sel, i)
        except ValueError:
            continue
        if k <= j:
            return k
    raise ValueError('Harta_PT: pasul %r nu e in ecranul lui' % (sel,))

FORME = {'': '', 'PRIMUL': 'primul cuvant', 'PARANTEZE': 'numarul din paranteza', 'FARA_PO': 'fara "PO" in fata',
         'DOAR_PO': 'doar daca incepe cu "PO"', 'LIPSA': 'DA doar daca e gol', 'COD:3': 'codul de 3 cifre', 'FARA_COD:3': 'DA daca nu e un cod de 3 cifre', 'SCB_PT': 'codul de 3 cifre, nu la ZLA3 / SRD (SAP il pune singur), Kundesitz Inland si clientul 763144 cu ZLA3 / SGK', 'FARA_SCB_PT': 'DA daca nu e un cod de 3 cifre, la ZLA3 / SRD, Kundesitz Inland sau clientul 763144 cu ZLA3 / SGK', 'RAND_NOU_DACA_LIPSESTE': 'pe rand nou, daca nu e deja in text',
         'RAND_NOU_PO': '"PO <numar>" pe rand nou, daca e PO si nu e deja in text',
         'PO_VANZARE_PT': 'PO-ul (si din PurchaseOrderNr.), doar la ZLA8 / SAN',
         'REFERINTA_PT': 'referinta (fara apostroful din fata, cel mult 34 de caractere), doar la ZLA7 / SWP',
         'RAND_NOU_PO_PT': 'la ZLA8 / SAN tot textul pe rand nou (cu PO si tichet CS), altfel ca RAND_NOU_PO',
         '0,##': 'numar', 'FARA_PARANTEZE': 'fara paranteze', 'CIFRE': 'cel mai lung numar',
         'DD.MM.YYYY': 'data zz.ll.aaaa'}

def explica(val):
    """{F:...} pe intelesul utilizatorului: campul, celula si regula."""
    if '{F:' not in val:
        return ''
    variante = []
    for alt in val.split('||'):
        parti = []
        for m in re.finditer(r'\{F:([^}]*)\}', alt):
            interior = m.group(1)
            camp, forma = (interior.rsplit('|', 1) + [''])[:2] if '|' in interior else (interior, '')
            nume = []
            for c in camp.split('+'):
                c = c.strip()
                if re.fullmatch(r'[A-Z]{1,3}[0-9]{1,5}', c):
                    nume.append('celula ' + c)
                else:
                    nume.append('%s (%s)' % (c, CELULE[c]) if c in CELULE else c)
            if forma.upper().startswith('INLOCUIESTE:'):
                regula = ', '.join(x.replace('=', ' -> ') for x in forma[12:].split(';'))
            elif forma.upper().startswith('STANGA:'):
                regula = 'primele %s caractere' % forma[7:]
            else:
                regula = FORME.get(forma.upper(), forma)
            parti.append(' + '.join(nume) + (': ' + regula if regula else ''))
        variante.append('; '.join(parti))
    return '  SAU  '.join(variante)

NUME_TASTE = {'ENTER': '✓ Enter', 'F2': 'F2 Detalii', 'F3': '‹ F3 Inapoi', 'F4': 'F4 Lista', 'CTRL+S': 'Ctrl+S Salveaza',
              'ALT+S B': 'Alt+S B Billing', 'CTRL+/': 'Ctrl+/ Comanda', 'CTRL+A': 'Ctrl+A Selecteaza',
              'CTRL+TAB': 'Ctrl+Tab Grup', 'TAB': 'Tab', 'SHIFT+TAB': 'Shift+Tab', 'UP': '↑', 'DOWN': '↓', 'LEFT': '←',
              'RIGHT': '→', 'URMATORUL': 'Camp urmator', 'ESC': 'Esc', 'CITESTE': 'Ctrl+A Ctrl+C Citeste'}

def taste_pas(p):
    if p['act'] == 'CITESTE':
        return ['CITESTE']
    if p['act'] not in ('TASTE', 'TASTE_DACA_APARE', 'TASTE_PANA_LA'):
        return []
    v = p['val'].split('|')[0].upper()
    rez = []
    if 'ALT+S B' in v:
        rez.append('ALT+S B')
        v = v.replace('ALT+S B', ' ')
    for t in v.split():
        t = re.sub(r'\*\d+$', '', t)
        if t not in rez:
            rez.append(t)
    return rez

# ---------------------------------------------------------------- desen
def deseneaza(ws, pasi, font_ui, rand_pas, foaie_pasi='Pasi_PT'):
    def umple(c):
        return PatternFill(fill_type='solid', fgColor='FF' + c)

    def font(size=9, bold=False, culoare=SAP['eticheta'], italic=False, sub=False):
        return Font(name=font_ui, size=size, bold=bold, italic=italic, color='FF' + culoare,
                    underline='single' if sub else None)

    def chenar(r1, c1, r2, c2, culoare, stil='thin'):
        s = Side(style=stil, color='FF' + culoare)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cell = ws.cell(r, c)
                b = cell.border
                cell.border = Border(left=s if c == c1 else b.left, right=s if c == c2 else b.right,
                                     top=s if r == r1 else b.top, bottom=s if r == r2 else b.bottom)

    def link(cell, nr):
        if cell is not None:
            cell.hyperlink = "#'%s'!A%d" % (foaie_pasi, rand_pas(nr))

    def nota(cell, text):
        if cell is None:
            return
        c = Comment(text, 'Robot SAP')
        c.width, c.height = 320, 150
        cell.comment = c

    def col(x):
        return COL0 + int(round(x / 12.0))

    def latime(w):
        return max(1, int(round(w / 12.0)))

    ocupat = set()

    def scrie(r, c, n, text, f=None, fundal=None, aliniere='left', sus=False):
        # fara suprapuneri: o celula deja folosita (camp, eticheta) nu se rescrie; textul se scurteaza
        if (r, c) in ocupat:
            return None
        m = 0
        while m < n and (r, c + m) not in ocupat:
            m += 1
        n = max(1, m)
        for k in range(n):
            ocupat.add((r, c + k))
        if n > 1:
            ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + n - 1)
        cell = ws.cell(r, c, text)
        if f:
            cell.font = f
        if fundal:
            for k in range(n):
                ws.cell(r, c + k).fill = umple(fundal)
        cell.alignment = Alignment(horizontal=aliniere, vertical='top' if sus else 'center', indent=0, wrap_text=False,
                                   shrink_to_fit=(aliniere == 'center'))
        return cell

    for c in range(1, LEG + 5):
        ws.column_dimensions[_litera(c)].width = 1.71 if COL0 <= c < COL0 + NCOL else 2.5
    for c, w in zip(range(LEG, LEG + 4), (6, 14, 44, 50)):
        ws.column_dimensions[_litera(c)].width = w
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.sheet_properties.tabColor = 'FF' + SAP['titlu']

    # titlu si cuprins
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 20
    for r in (1, 2):
        for c in range(1, LEG + 4):
            ws.cell(r, c).fill = umple('1F2A44')
    scrie(1, 2, 40, 'HARTA ECRANELOR SAP  —  PT (PPT)', font(18, True, 'FFFFFF'))
    scrie(2, 2, LEG + 2, 'Ecranele VA01 / VF01 / VF02 asa cum le completeaza robotul. Galben = camp completat de robot '
          '(numarul = pasul din Pasi_PT; click = mergi la pas). Randul "Tastele robotului" = scurtaturile folosite pe ecran. '
          'Legenda din dreapta: ce scrie fiecare pas, din ce celula a formularului si cu ce regula.', font(9, False, 'FFFFFF'))
    c = scrie(3, 2, 20, '‹ inapoi la ' + foaie_pasi, font(9, True, '1F6FB2', sub=True))
    if c is not None:
        c.hyperlink = "#'%s'!A1" % foaie_pasi
    r = 5
    scrie(r, 2, 30, 'Ecranele (click = sari la ecran):', font(10, True, '1F2A44'))
    r_cuprins = r + 1
    r = r_cuprins + len(ECRANE) + 2
    nr_tichet = [p['nr'] for p in pasi if p['bloc'] in ('Tichet', 'Tichet inchidere')]
    scrie(r_cuprins - 1, 40, LEG + 3 - 40 + 1, 'Pasii %s (blocurile Tichet si Tichet inchidere) lucreaza cu ServiceNow, nu in SAP: '
          'nu apar pe harta.' % ', '.join(str(n) for n in nr_tichet),
          font(9, False, '5F6B7A', italic=True))

    for nr_ecran, e in enumerate(ECRANE, 1):
        segs = segmente(pasi, e)
        indici = [k for i, j in segs for k in range(i, j + 1)]
        nr_pasi = [pasi[k]['nr'] for k in indici]
        # randurile ecranului
        ys = []
        for el in e['el']:
            ys.extend(_ys(el))
        ultim_y = max(ys) if ys else 200
        r0 = r
        r_meniu, r_titlu, r_tool, r_taste = r0 + 1, r0 + 2, r0 + 3, r0 + 4
        r_cont = r0 + 5                       # randul pentru y = 119
        r_fin = r_cont + int(round((ultim_y - 119) / 21.0)) + 2
        r_stare = r_fin + 1

        def rand(y):
            return r_cont + int(round((y - 119) / 21.0))

        # antet in afara ecranului
        titlu_sec = '%d.  %s  ·  %s    (pasii %s)' % (nr_ecran, e['tranz'], e['titlu'], _interval(nr_pasi))
        cell = scrie(r0, 2, NCOL, titlu_sec, font(11, True, '1F2A44'))
        link(cell, nr_pasi[0])
        cc = scrie(r_cuprins + nr_ecran - 1, 2, 36, '%d.  %s  ·  %s' % (nr_ecran, e['tranz'], e['titlu']),
                   font(9, False, '1F6FB2', sub=True))
        if cc is not None:
            cc.hyperlink = "#'%s'!B%d" % (FOAIE, r0)
        scrie(r_cuprins + nr_ecran - 1, 40, 30, 'pasii ' + _interval(nr_pasi), font(9, False, '5F6B7A'))
        ws.row_dimensions[r0].height = 22

        # fundal
        for rr in range(r_meniu, r_stare + 1):
            ws.row_dimensions[rr].height = 16
            for c in range(COL0, COL0 + NCOL):
                ws.cell(rr, c).fill = umple(SAP['fundal'])
        for c in range(COL0, COL0 + NCOL):
            ws.cell(r_meniu, c).fill = umple(SAP['meniu'])
            ws.cell(r_titlu, c).fill = umple(SAP['titlu'])
            ws.cell(r_stare, c).fill = umple(SAP['stare'])
            ws.cell(r_taste, c).fill = umple(SAP['antet'])
        ws.row_dimensions[r_titlu].height = 22
        ws.row_dimensions[r_taste].height = 20
        scrie(r_meniu, COL0, 50, '≡   ' + e['meniu'], font(8, False, SAP['titlu_text']))
        scrie(r_meniu, COL0 + 66, 14, '›   PPT (1) 011    INS', font(8, False, SAP['titlu_text']), aliniere='right')
        scrie(r_titlu, COL0, 4, '‹  SAP', font(10, True, SAP['titlu_text']))
        scrie(r_titlu, COL0 + 8, NCOL - 16, e['titlu'], font(11, False, SAP['titlu_text']), aliniere='center')
        # bara SAP: ✓, caseta de comanda, butoanele aplicatiei
        scrie(r_tool, COL0, 2, '✓', font(9, True, SAP['titlu_text']), aliniere='center')
        cmd = scrie(r_tool, COL0 + 2, 8, '', None, SAP['camp'])
        chenar(r_tool, COL0 + 2, r_tool, COL0 + 9, SAP['chenar'])
        c = COL0 + 11
        for a in e['app']:
            nume, sel = (a if isinstance(a, tuple) else (a, None))
            n = max(4, int(len(nume) * 0.62) + 2)
            if c + n > COL0 + NCOL - 4:
                break
            if sel:
                k = pas_in_ecran(pasi, segs, sel)
                cell = scrie(r_tool, c, n, '%s · %d' % (nume, pasi[k]['nr']), font(8, True, SAP['marcaj_text']), SAP['marcaj'],
                             aliniere='center')
                link(cell, pasi[k]['nr'])
                nota(cell, _nota_pas(pasi[k]))
            else:
                scrie(r_tool, c, n, nume, font(8, False, SAP['buton_text']), aliniere='center')
            c += n + 1
        scrie(r_tool, COL0 + NCOL - 4, 4, 'Exit', font(8, False, SAP['buton_text']), aliniere='center')

        # tastele robotului pe acest ecran (butoane = scurtaturi)
        taste = []
        for k in indici:
            for t in taste_pas(pasi[k]):
                gasit = next((x for x in taste if x[0] == t), None)
                if gasit:
                    gasit[1].append(pasi[k]['nr'])
                else:
                    taste.append([t, [pasi[k]['nr']]])
        scrie(r_taste, COL0, 13, '⌨ Tastele robotului:', font(8, True, SAP['marcaj']))
        c = COL0 + 13
        for t, nrs in taste:
            text = '%s · %s' % (NUME_TASTE.get(t, t), _interval(nrs, scurt=True))
            n = max(4, int(len(text) * 0.62) + 2)
            if c + n > COL0 + NCOL:
                break
            cell = scrie(r_taste, c, n, text, font(8, True, SAP['tasta_text']), SAP['tasta'], aliniere='center')
            chenar(r_taste, c, r_taste, c + n - 1, SAP['marcaj'])
            link(cell, nrs[0])
            c += n + 1

        # elementele ecranului: intai campurile, tabelele, grupurile; apoi etichetele si textele
        for el in sorted(e['el'], key=lambda el: 1 if el[0] in ('L', 'T') else 0):
            tip = el[0]
            if tip == 'L':
                _, x, y, text = el[:4]
                n = latime(el[4]) if len(el) > 4 else max(3, int(len(text) * 0.6) + 1)
                rr, c1 = rand(y), col(x)
                scrie(rr, c1, n, text, font(9, False, SAP['eticheta']))
                for k in range(n):
                    ws.cell(rr, c1 + k).border = Border(bottom=Side(style='thin', color='FF' + SAP['linie']))
            elif tip == 'T':
                _, x, y, text = el
                scrie(rand(y), col(x), max(3, int(len(text) * 0.6) + 1), text, font(9, False, SAP['afisare_text'], italic=True))
            elif tip == 'D':
                _, x, y, w, text = el
                rr, c1, n = rand(y), col(x), latime(w)
                scrie(rr, c1, n, text, font(8, False, SAP['afisare_text']), SAP['afisare'])
                chenar(rr, c1, rr, c1 + n - 1, SAP['afisare_chenar'])
            elif tip in ('C', 'V'):
                x, y, w = el[1:4]
                sel = el[4] if len(el) > 4 else None
                scurt = el[5] if len(el) > 5 else ''
                rr, c1, n = rand(y), col(x), latime(w)
                if sel:
                    k = pas_in_ecran(pasi, segs, sel)
                    text = '%d %s' % (pasi[k]['nr'], scurt) if n >= 4 else str(pasi[k]['nr'])
                    cell = scrie(rr, c1, n, text + (' ▾' if tip == 'V' and n >= 6 else ''),
                                 font(8, True, SAP['marcaj_text']), SAP['marcaj'], aliniere='center')
                    chenar(rr, c1, rr, c1 + n - 1, 'FFFFFF', 'medium')
                    link(cell, pasi[k]['nr'])
                    nota(cell, _nota_pas(pasi[k]))
                else:
                    cell = scrie(rr, c1, n, (scurt or '') + ('   ▾' if tip == 'V' else ''), font(8, False, SAP['afisare_text'],
                                 italic=bool(scurt)), SAP['camp'], aliniere='right' if tip == 'V' and not scurt else 'left')
                    chenar(rr, c1, rr, c1 + n - 1, SAP['chenar'])
            elif tip == 'B':
                _, x, y, w, text, sel = el
                rr, c1, n = rand(y), col(x), latime(w)
                if sel:
                    k = pas_in_ecran(pasi, segs, sel)
                    cell = scrie(rr, c1, n, '%s · %d' % (text, pasi[k]['nr']), font(8, True, SAP['marcaj_text']),
                                 SAP['marcaj'], aliniere='center')
                    link(cell, pasi[k]['nr'])
                    nota(cell, _nota_pas(pasi[k]))
                else:
                    cell = scrie(rr, c1, n, text, font(8, False, SAP['buton_text']), SAP['buton'], aliniere='center')
                chenar(rr, c1, rr, c1 + n - 1, SAP['chenar'])
            elif tip == 'G':
                _, x, y1, w, y2, titlu = el
                r1, r2, c1, n = rand(y1), rand(y2), col(x), latime(w)
                scrie(r1 - 1, c1, max(6, int(len(titlu) * 0.65) + 1), titlu, font(9, True, SAP['eticheta']))
                chenar(r1, c1, r2, c1 + n - 1, SAP['grup'])
            elif tip == 'TAB':
                _, y, taburi, activ = el
                rr = rand(y)
                for i, (x, nume) in enumerate(taburi):
                    n = max(2, int(len(nume) * 0.6) + 1)
                    c1 = col(x)
                    if i + 1 < len(taburi):
                        n = max(1, min(n, col(taburi[i + 1][0]) - c1 - 1))
                    if c1 + n > COL0 + NCOL:
                        n = COL0 + NCOL - c1
                        if n < 1:
                            break
                    if i == activ:
                        cell = scrie(rr, c1, n, nume, font(9, True, SAP['tab_activ']), aliniere='center')
                        for k in range(n):
                            ws.cell(rr, c1 + k).border = Border(bottom=Side(style='medium', color='FF' + SAP['tab_activ']))
                    else:
                        scrie(rr, c1, n, nume, font(9, False, SAP['tab']), aliniere='center')
                for k in range(COL0 + 1, COL0 + NCOL - 1):
                    if not ws.cell(rr + 1, k).border.top.style:
                        ws.cell(rr + 1, k).border = Border(top=Side(style='thin', color='FF' + SAP['chenar']))
            elif tip == 'TBL':
                _, x, y, coloane, nr_r, celule = el
                rr, c1 = rand(y), col(x)
                cc = c1
                poz = []
                for w, nume in coloane:
                    n = latime(w)
                    if cc + n > COL0 + NCOL:
                        n = COL0 + NCOL - cc
                    if n < 1:
                        break
                    scrie(rr, cc, n, nume, font(8, True, SAP['eticheta']), '33413B')
                    chenar(rr, cc, rr, cc + n - 1, SAP['chenar'])
                    poz.append((cc, n))
                    cc += n
                for (ci, ri), val in sorted(celule.items(), key=lambda kv: 0 if kv[1][0] != 't' else 1):
                    if ci >= len(poz):
                        continue
                    c2, n = poz[ci]
                    if val[0] == 't':
                        scrie(rr + 1 + ri, c2, n, val[1], font(8, False, SAP['afisare_text']), SAP['camp'])
                    else:
                        k = pas_in_ecran(pasi, segs, val[:2])
                        cell = scrie(rr + 1 + ri, c2, n, '%d %s' % (pasi[k]['nr'], val[2]) if n >= 4 else str(pasi[k]['nr']),
                                     font(8, True, SAP['marcaj_text']), SAP['marcaj'], aliniere='center')
                        chenar(rr + 1 + ri, c2, rr + 1 + ri, c2 + n - 1, 'FFFFFF', 'medium')
                        link(cell, pasi[k]['nr'])
                        nota(cell, _nota_pas(pasi[k]))
                for ci, (c2, n) in enumerate(poz):
                    for j in range(1, nr_r + 1):
                        scrie(rr + j, c2, n, '', None, SAP['camp'])
                        chenar(rr + j, c2, rr + j, c2 + n - 1, '3B464D')
            elif tip == 'POP':
                _, x, y1, w, y2, titlu = el
                r1, r2, c1, n = rand(y1), rand(y2), col(x), latime(w)
                for rr in range(r1, r2 + 1):
                    for k in range(c1, c1 + n):
                        ws.cell(rr, k).fill = umple(SAP['popup'])
                scrie(r1, c1, n, '≡   PPT(1)/011 ' + titlu + '                                         ✕',
                      font(9, False, SAP['titlu_text']), SAP['titlu'])
                chenar(r1, c1, r2, c1 + n - 1, SAP['chenar'])
            elif tip == 'ED':
                _, x, y1, w, y2, linii = el
                r1, r2, c1, n = rand(y1), rand(y2), col(x), latime(w)
                for rr in range(r1, r2 + 1):
                    for k in range(c1, c1 + n):
                        ws.cell(rr, k).fill = umple(SAP['camp'])
                scrie(r1, c1, n, '  ✂   ⎘   ⎗   ↶   ↷   ⌕', font(9, False, SAP['afisare_text']), '33413B')
                chenar(r1, c1, r2, c1 + n - 1, SAP['chenar'])
                for i, (sel, text) in enumerate(linii):
                    k = pas_in_ecran(pasi, segs, sel)
                    cell = scrie(r1 + 1 + i, c1 + 1, n - 2, '%d  %s' % (pasi[k]['nr'], text),
                                 font(8, True, SAP['marcaj_text']), SAP['marcaj'])
                    link(cell, pasi[k]['nr'])
                    nota(cell, _nota_pas(pasi[k]))

        if e.get('stare'):
            scrie(r_stare, COL0 + 1, 50, '✓  ' + e['stare'], font(8, False, SAP['titlu_text']))
        chenar(r_meniu, COL0, r_stare, COL0 + NCOL - 1, '1B261B', 'medium')

        # legenda: pasii ecranului
        rl = r_meniu
        for cidx, t in enumerate(('Pas', 'Ce face', 'Valoare (din pasul robotului)', 'Din formular / regula')):
            cell = ws.cell(rl, LEG + cidx, t)
            cell.font = font(9, True, 'FFFFFF')
            cell.fill = umple('1F2A44')
            cell.alignment = Alignment(vertical='center', horizontal='center' if cidx == 0 else 'left', indent=0 if cidx == 0 else 1)
        rl += 1
        if e.get('nota'):
            ws.merge_cells(start_row=rl, start_column=LEG, end_row=rl, end_column=LEG + 3)
            cell = ws.cell(rl, LEG, e['nota'])
            cell.font = font(9, False, '5F6B7A', italic=True)
            cell.alignment = Alignment(vertical='center', wrap_text=True, indent=1)
            ws.row_dimensions[rl].height = max(ws.row_dimensions[rl].height or 16, 28)
            rl += 1
        for k in indici:
            p = pasi[k]
            cell = ws.cell(rl, LEG, p['nr'])
            cell.font = font(9, True, '1F6FB2', sub=True)
            cell.alignment = Alignment(horizontal='center', vertical='center')
            link(cell, p['nr'])
            if p.get('obs'):
                nota(cell, p['obs'][:900])
            vals = (_ce_face(p), _scurt(p['val'], 70), explica(p['val']))
            for cidx, v in enumerate(vals, 1):
                cc = ws.cell(rl, LEG + cidx, v)
                cc.font = font(9, False, '1F2A44')
                cc.alignment = Alignment(vertical='center', wrap_text=(cidx >= 2), indent=1)
            if p['bloc'] in ('SCB', 'Fara SCB', 'Centru cost') or p['act'] == 'DACA':
                for cidx in range(4):
                    ws.cell(rl, LEG + cidx).fill = umple('FFF4D6')
            if len(explica(p['val'])) > 55 or len(p['val']) > 48:
                ws.row_dimensions[rl].height = 28
            rl += 1
        r = max(r_stare, rl) + 3
    ws.freeze_panes = 'A4'
    return ws

def _litera(c):
    from openpyxl.utils import get_column_letter
    return get_column_letter(c)

def _ys(el):
    tip = el[0]
    if tip in ('L', 'T', 'D'):
        return [el[2]]
    if tip in ('C', 'V', 'B'):
        return [el[2]]
    if tip in ('G', 'POP', 'ED'):
        return [el[2], el[4]]
    if tip == 'TAB':
        return [el[1]]
    if tip == 'TBL':
        return [el[2] + 21 * el[4]]
    return []

def _interval(nrs, scurt=False):
    nrs = sorted(set(nrs))
    if not nrs:
        return ''
    bucati, a, b = [], nrs[0], nrs[0]
    for n in nrs[1:]:
        if n == b + 1:
            b = n
        else:
            bucati.append((a, b)); a = b = n
    bucati.append((a, b))
    txt = ', '.join(str(x) if x == y else ('%d-%d' % (x, y)) for x, y in bucati)
    if scurt and len(txt) > 14:
        txt = txt[:12] + '…'
    return txt

def _scurt(s, n):
    s = s.replace('\n', ' ')
    return s if len(s) <= n else s[:n - 1] + '…'

def _ce_face(p):
    a = p['act']
    return {'TASTE': 'taste', 'TEXT': 'scrie', 'ASTEAPTA': 'asteapta ecranul', 'ASTEAPTA_SCHIMBARE': 'asteapta SAP',
            'TASTE_PANA_LA': 'taste pana apare', 'TASTE_DACA_APARE': 'taste daca apare', 'CITESTE': 'citeste numarul',
            'DACA': 'DACA (conditie)', 'PAUZA': 'pauza'}.get(a, a.lower())

def _nota_pas(p):
    rand = 'Pasul %d: %s %s' % (p['nr'], p['act'], p['val'])
    ex = explica(p['val'])
    if ex:
        rand += '\nDin formular: ' + ex
    if p.get('obs'):
        rand += '\n' + p['obs'][:600]
    return rand
