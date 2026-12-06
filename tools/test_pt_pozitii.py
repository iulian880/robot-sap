"""Ruleaza citirea randurilor PPT si planul PT extins in LibreOffice Basic."""
import csv
import re
from pathlib import Path
from tempfile import TemporaryDirectory

from test_interpretor_util import curata, instaleaza, ruleaza, vb

TOOLS = Path(__file__).resolve().parent
VBA = TOOLS.parent / 'vba'
with (TOOLS / 'pasi_livrate/PT.tsv').open(encoding='utf-8') as stream:
    steps = list(csv.reader(stream, delimiter='\t'))[1:]
constants = re.findall(r'^Public Const (?:P_\w+|NR_COL_PASI) As Long = \d+',
                       (VBA / 'EditorPasi.bas').read_text(), re.M)

with TemporaryDirectory(prefix='test_pt_pozitii_') as scratch:
    output = Path(scratch) / 'pt.txt'
    code = [
        'Option VBASupport 1',
        *constants,
        'Sub Main',
        'Dim sursa As Variant, plan As Variant, formular As Variant, pozitii As Collection, p As Variant',
        'Dim f As Integer, r As Long, poz As Long, n As Long',
        'f = FreeFile',
        f'Open {vb(output)} For Output As #f',
        f'ReDim sursa(1 To {len(steps)}, 1 To 10)',
    ]
    for row, step in enumerate(steps, 1):
        for col, value in enumerate(step, 1):
            if value:
                code.append(f'sursa({row}, {col}) = {vb(value)}')
    code += [
        'ReDim formular(1 To 43, 1 To 15)',
        'formular(35, 4) = "MAT1"',
        'formular(36, 4) = " - "',
        'formular(36, 7) = 0',  # formulele de pe randurile libere
        'formular(36, 8) = 0',
        'formular(37, 4) = ChrW(8211)',
        'Set pozitii = SablonLogica.RanduriMaterialePt(formular, 35, 37)',
        'For Each p In pozitii: Print #f, "SINGUR" & Chr(9) & p: Next p',
        'formular(38, 4) = "MAT2"',
        'formular(39, 4) = "MAT3"',
        'formular(40, 4) = "-"',  # un marcaj nu ascunde pretul deja completat
        'formular(40, 8) = 135',  # rand incomplet: trebuie verificat
        'formular(41, 4) = "MAT5"',
        'formular(42, 13) = "Invoice net total"',
        'Set pozitii = SablonLogica.RanduriMaterialePt(formular, 35, 41)',
        'For Each p In pozitii: Print #f, "RAND" & Chr(9) & p: Next p',
        'Print #f, "VANZARE" & Chr(9) & CStr(SablonLogica.EsteVanzarePt(" ZLA8  SAN ", "")) & Chr(9) & CStr(SablonLogica.EsteVanzarePt("ZLA3 SGK", ""))',
        'Print #f, "CENTRU" & Chr(9) & SablonLogica.CentruCostPt(True, 82501, "") & Chr(9) & SablonLogica.CentruCostPt(False, 82501, "")',
        'Print #f, "TEXT" & Chr(9) & Replace(SablonLogica.CentruCostPt(True, 82501, "82.501", True, "Descriere"), Chr(13) & Chr(10), "|") & Chr(9) & SablonLogica.CentruCostPt(False, 82501, "", True, "Descriere")',
        'Print #f, "TEXT_GOL" & Chr(9) & SablonLogica.CentruCostPt(True, Empty, "", True, "Descriere") & Chr(9) & SablonLogica.CentruCostPt(True, 82501, "", True, "Descriere 82501")',
        'Print #f, "FARA_CENTRU" & Chr(9) & CStr(SablonLogica.FaraCentruCostPt(82501, "", "Kostenstelle")) & Chr(9) & CStr(SablonLogica.FaraCentruCostPt(Empty, "", "Kostenstelle")) & Chr(9) & CStr(SablonLogica.FaraCentruCostPt("P00614", "", "")) & Chr(9) & CStr(SablonLogica.FaraCentruCostPt("612345", "", "Profit Center")) & Chr(9) & CStr(SablonLogica.FaraCentruCostPt("PROJ1", "", "Kostenstelle")) & Chr(9) & CStr(SablonLogica.FaraCentruCostPt(" p 00614 ", "", ""))',
        # v3.95: ZLA3 / SRD si ZLA7 / SSU nu cer centru de cost (exact aceste combinatii); v4.11: si ZLA7 / SWP (nu ZLA3 / SWP)
        'Print #f, "FARA_CC_COMB" & Chr(9) & CStr(SablonLogica.FaraCentruCombinatiePt("ZLA3 SRD", "")) & Chr(9) & CStr(SablonLogica.FaraCentruCombinatiePt(" zla7  ssu ", "")) & Chr(9) & CStr(SablonLogica.FaraCentruCombinatiePt("ZLA3 SGK", "")) & Chr(9) & CStr(SablonLogica.FaraCentruCombinatiePt("ZLA7 SRD", "")) & Chr(9) & CStr(SablonLogica.FaraCentruCombinatiePt("ZLA8 SAN", "")) & Chr(9) & CStr(SablonLogica.FaraCentruCombinatiePt(Empty, "")) & Chr(9) & CStr(SablonLogica.FaraCentruCombinatiePt(" ZLA7  swp ", "")) & Chr(9) & CStr(SablonLogica.FaraCentruCombinatiePt("ZLA3 SWP", ""))',
        # v4.11: la ZLA7 / SWP Purch. Order No. = referinta din H75 (fara apostroful din fata, cel mult 34 de caractere)
        'Print #f, "REF_COMB" & Chr(9) & CStr(SablonLogica.ReferintaInLocDePoPt("ZLA7 SWP", "")) & Chr(9) & CStr(SablonLogica.ReferintaInLocDePoPt(" zla7  swp ", "")) & Chr(9) & CStr(SablonLogica.ReferintaInLocDePoPt("ZLA7 SSU", "")) & Chr(9) & CStr(SablonLogica.ReferintaInLocDePoPt("ZLA3 SWP", "")) & Chr(9) & CStr(SablonLogica.ReferintaInLocDePoPt(Empty, ""))',
        'Print #f, "REF_PT" & Chr(9) & SablonLogica.ReferintaPt("\'L-100001") & Chr(9) & SablonLogica.ReferintaPt("  " & ChrW(8217) & "L-100002 ") & Chr(9) & SablonLogica.ReferintaPt("Vertrag A" & Chr(13) & Chr(10) & "  Nr 5") & Chr(9) & SablonLogica.ReferintaPt("ABCDEFGHIJABCDEFGHIJABCDEFGHIJABCDEFGHIJ") & Chr(9) & SablonLogica.ReferintaPt(String(33, "x") & " y") & Chr(9) & SablonLogica.ReferintaPt("") & Chr(9) & SablonLogica.ReferintaPt("\'") & Chr(9) & SablonLogica.FormateazaCamp("\'L-100001", "\'L-100001", "REFERINTA_PT") & Chr(9) & SablonLogica.FormateazaCamp(Empty, "", "referinta_pt")',
        # v4.06: la ZLA3 / SRD SAP pune singur SCB Ind.: SCB_PT gol, FARA_SCB_PT = DA
        'Print #f, "FARA_SCB_COMB" & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA3 SRD", "", "", "")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt(" zla3  srd ", "", "", "")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA7 SSU", "", "", "")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA3 SGK", "", "", "")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA7 SRD", "", "", "")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt(Empty, "", "", ""))',
        # v4.07: clientul 763144 cu ZLA3 / SGK nu are SCB Ind. (clientul din Sold-To, cifrele fara zerouri in fata)
        'Print #f, "FARA_SCB_CLIENT" & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA3 SGK", "", "763144", "")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA3 SGK", "", "0000763144", "")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("zla3  sgk", "", "Kunde GmbH (763144)", "")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA3 SGK", "", "136462", "")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA3 SGK", "", "", "")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA3 SRD", "", "136462", "")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA8 SAN", "", "763144", ""))',
        'Print #f, "MOTIV_SCB" & Chr(9) & SablonLogica.MotivFaraScbPt("ZLA3 SGK", "", "763144", "") & Chr(9) & SablonLogica.MotivFaraScbPt("ZLA3 SRD", "", "", "") & Chr(9) & SablonLogica.MotivFaraScbPt("ZLA3 SGK", "", "7631440", "")',
        # v4.08: Kundesitz Inland (Domestic) -> fara SCB Ind. (gri in SAP); Ausland / gol -> ca inainte
        'Print #f, "KUNDESITZ" & Chr(9) & CStr(SablonLogica.KundesitzInland("Inland")) & Chr(9) & CStr(SablonLogica.KundesitzInland("Domestic (within DE)")) & Chr(9) & CStr(SablonLogica.KundesitzInland(" inland  (innerhalb DE) ")) & Chr(9) & CStr(SablonLogica.KundesitzInland("Ausland")) & Chr(9) & CStr(SablonLogica.KundesitzInland("Abroad (outside DE)")) & Chr(9) & CStr(SablonLogica.KundesitzInland("")) & Chr(9) & CStr(SablonLogica.KundesitzInland("Ausland (au" & ChrW(223) & "erhalb DE)"))',
        'Print #f, "SCB_INLAND" & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA3 SGK", "", "768064", "Inland")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA3 SGK", "", "136462", "Ausland")) & Chr(9) & CStr(SablonLogica.FaraScbCombinatiePt("ZLA3 SGK", "", "763144", "Ausland")) & Chr(9) & SablonLogica.MotivFaraScbPt("ZLA3 SGK", "", "768064", "Domestic (within DE)") & Chr(9) & SablonLogica.MotivFaraScbPt("ZLA3 SRD", "", "", "Inland")',
        'Print #f, "SCB_PT" & Chr(9) & SablonLogica.ScbPt(False, "555 - Engineering services", "", False) & Chr(9) & SablonLogica.ScbPt(True, "555 - Engineering services", "", False) & Chr(9) & SablonLogica.ScbPt(False, "555 - Engineering services", "", True) & Chr(9) & SablonLogica.ScbPt(True, "555 - Engineering services", "", True) & Chr(9) & SablonLogica.ScbPt(False, "Empty", "", True) & Chr(9) & SablonLogica.ScbPt(False, Empty, "", False)',
        'Print #f, "PO_LIPSA_MSG" & Chr(9) & Replace(SablonLogica.MesajPoLipsaPt("ZLA3 SGK", "H75 = see attachement", SablonLogica.SECUNDE_FARA_PO_PT), Chr(13) & Chr(10), "|") & Chr(9) & Replace(SablonLogica.MesajPoLipsaPt("", "", 60), Chr(13) & Chr(10), "|")',
        # v3.74: la ZLA8 / SAN tot Vertragsnummer (H75) in textul facturii; PO-ul si tichetul CS trebuie sa fie acolo
        'Dim h75 As String',
        'h75 = "PurchaseOrderNr.\'8380000001; Anlagenverkauf Workflow (Ticket CS1000001); Innenauftrag 800000001" & Chr(10) & "Beispielmaschine 2"',
        'Print #f, "VZ_TEXT" & Chr(9) & Replace(SablonLogica.TextVanzarePt("Verkauf Beispiel" & Chr(13) & Chr(10) & "82501", h75, h75), Chr(13) & Chr(10), "|") & Chr(9) & Replace(SablonLogica.TextVanzarePt("", "  PO 8380000002 " & Chr(10) & Chr(10) & " Ticket CS1000002  ", ""), Chr(13) & Chr(10), "|") & Chr(9) & SablonLogica.TextVanzarePt("Verkauf", Empty, "") & Chr(9) & SablonLogica.TextVanzarePt("Verkauf PO 8380000003 Ticket CS1000003", "PO 8380000003 Ticket CS1000003", "")',
        'Print #f, "VZ_PO" & Chr(9) & SablonLogica.PoVanzarePt(h75) & Chr(9) & SablonLogica.PoVanzarePt("PO 8380000002; Ticket CS1000002") & Chr(9) & SablonLogica.PoVanzarePt("Purchase Order: see Ticket CS1000003") & Chr(9) & SablonLogica.PoVanzarePt("Bestellnummer 4500000001") & Chr(9) & SablonLogica.PoVanzarePt("PurchaseOrderNr.\'; Innenauftrag 800000001") & Chr(9) & SablonLogica.PoVanzarePt("Anlagenverkauf (Ticket CS1000004)")',
        'Print #f, "VZ_CS" & Chr(9) & SablonLogica.TichetCsPt(h75) & Chr(9) & SablonLogica.TichetCsPt("Workflow (TicketCS1000002)") & Chr(9) & SablonLogica.TichetCsPt("cs-1000003") & Chr(9) & SablonLogica.TichetCsPt("Electronics12345") & Chr(9) & SablonLogica.TichetCsPt("Ticket CS123") & Chr(9) & SablonLogica.TichetCsPt("PurchaseOrderNr.\'8380000001")',
        'Print #f, "VZ_FORMA" & Chr(9) & SablonLogica.FormateazaCamp(h75, h75, "PO_VANZARE_PT") & Chr(9) & SablonLogica.FormateazaCamp("Anlagenverkauf (Ticket CS1000004)", "", "po_vanzare_pt")',
        'Print #f, "VZ_LIPSA" & Chr(9) & SablonLogica.LipsaReferinteVanzarePt(h75) & Chr(9) & SablonLogica.LipsaReferinteVanzarePt("PurchaseOrderNr.\'8380000001") & Chr(9) & SablonLogica.LipsaReferinteVanzarePt("Ticket CS1000001") & Chr(9) & SablonLogica.LipsaReferinteVanzarePt("")',
        'For Each p In Array(2, 5)',
        '    plan = PtPasi.PlanPozitii(sursa, CLng(p))',
        '    Print #f, "PLAN" & Chr(9) & p',
        '    For r = 1 To UBound(plan, 1)',
        '        Print #f, plan(r, 1) & Chr(9) & plan(r, 4) & Chr(9) & plan(r, 6) & Chr(9) & plan(r, 7) & Chr(9) & plan(r, 8) & Chr(9) & plan(r, 11) & Chr(9) & plan(r, 12)',
        '    Next r',
        'Next p',
        'Close #f',
        'End Sub',
    ]
    modules = {'PtPasi': VBA / 'PtPasi.bas', 'SablonLogica': VBA / 'SablonLogica.bas'}
    instaleaza(modules, {'TestPtPozitii': '\n'.join(code)})
    try:
        result = ruleaza('Standard.TestPtPozitii.Main', 90)
    finally:
        curata([*modules, 'TestPtPozitii'])
    if not output.exists():
        raise RuntimeError(result.stderr[-1000:])
    lines = [line.split('\t') for line in output.read_text().splitlines()]

assert [int(row[1]) for row in lines if row[0] == 'RAND'] == [35, 38, 39, 40, 41]
assert [int(row[1]) for row in lines if row[0] == 'SINGUR'] == [35]
assert ['VANZARE', 'True', 'False'] in lines
assert ['CENTRU', '', '82501'] in lines
assert ['TEXT', '|82501', ''] in lines
assert ['TEXT_GOL', '', ''] in lines
assert ['FARA_CENTRU', 'False', 'True', 'True', 'True', 'False', 'True'] in lines
assert ['FARA_CC_COMB', 'True', 'True', 'False', 'False', 'False', 'False', 'True', 'False'] in lines, [l for l in lines if l[0] == 'FARA_CC_COMB']
assert ['REF_COMB', 'True', 'True', 'False', 'False', 'False'] in lines, [l for l in lines if l[0] == 'REF_COMB']
assert ['REF_PT', 'L-100001', 'L-100002', 'Vertrag A Nr 5', 'ABCDEFGHIJABCDEFGHIJABCDEFGHIJABCD', 'x' * 33, '', '', 'L-100001', ''] in lines, [l for l in lines if l[0] == 'REF_PT']
assert ['FARA_SCB_COMB', 'True', 'True', 'False', 'False', 'False', 'False'] in lines, [l for l in lines if l[0] == 'FARA_SCB_COMB']
assert ['SCB_PT', '555', '', '', 'DA', 'DA', ''] in lines, [l for l in lines if l[0] == 'SCB_PT']
assert ['KUNDESITZ', 'True', 'True', 'True', 'False', 'False', 'False', 'False'] in lines, [l for l in lines if l[0] == 'KUNDESITZ']
assert ['SCB_INLAND', 'True', 'False', 'True', 'client din Germania (Kundesitz: Domestic (within DE)), SCB Ind. e doar pentru facturarea in afara Germaniei', 'ZLA3 / SRD, SAP pune singur SCB Ind.'] in lines, [l for l in lines if l[0] == 'SCB_INLAND']
assert ['FARA_SCB_CLIENT', 'True', 'True', 'True', 'False', 'False', 'True', 'False'] in lines, [l for l in lines if l[0] == 'FARA_SCB_CLIENT']
assert ['MOTIV_SCB', 'clientul 763144 cu ZLA3 / SGK nu are SCB Ind.', 'ZLA3 / SRD, SAP pune singur SCB Ind.', ''] in lines, [l for l in lines if l[0] == 'MOTIV_SCB']
msg = next(l for l in lines if l[0] == 'PO_LIPSA_MSG')
assert msg[1].startswith('Formularul nu are PO (ZLA3 SGK).|H75 = see attachement||') and 'Da = continui fara PO' in msg[1] \
    and 'Nu = opresc tichetul inainte de SAP' in msg[1] and msg[1].endswith('nimic in 60 s, robotul continua fara PO.'), msg
assert msg[2].startswith('Formularul nu are PO.||Se poate factura'), msg
assert ['VZ_TEXT', "|PurchaseOrderNr.'8380000001; Anlagenverkauf Workflow (Ticket CS1000001); Innenauftrag 800000001 Beispielmaschine 2",
        'PO 8380000002 Ticket CS1000002', '', ''] in lines, [l for l in lines if l[0] == 'VZ_TEXT']
assert ['VZ_PO', '8380000001', '8380000002', '', '4500000001', '', ''] in lines, [l for l in lines if l[0] == 'VZ_PO']
assert ['VZ_CS', 'CS1000001', 'CS1000002', 'CS1000003', '', '', ''] in lines, [l for l in lines if l[0] == 'VZ_CS']
assert ['VZ_FORMA', '8380000001', ''] in lines, [l for l in lines if l[0] == 'VZ_FORMA']
assert ['VZ_LIPSA', '', 'tichetul CS', 'PO-ul', 'PO-ul si tichetul CS'] in lines, [l for l in lines if l[0] == 'VZ_LIPSA']
for n in (2, 5):
    start = lines.index(['PLAN', str(n)]) + 1
    end = lines.index(['PLAN', '5']) if n == 2 else len(lines)
    plan = lines[start:end]
    assert [int(r[0]) for r in plan] == list(range(1, len(plan) + 1))
    material_rows = [r for r in plan if r[2] == 'TEXT' and r[3].startswith('{F:SNR-Nr.')]
    assert [r[-1] for r in material_rows] == [str(i) for i in range(1, n + 1)]
    assert all(f'SNR-Nr. [{r[-1]}]' in r[3] for r in material_rows)
    assert all(r[5] == material_rows[0][5] for r in material_rows)
    detail = next(i for i, r in enumerate(plan) if r[3] == f'UP*{n} F2')
    assert all(int(r[0]) <= detail for r in material_rows)
    for field in ('Menge', 'Beschreibung der Position', 'Preis pro ME'):
        assert [r[3].split('|')[0] for r in plan if r[3].startswith(f'{{F:{field} ')] == [
            f'{{F:{field} [{i}]' for i in range(1, n + 1)]
    assert sum(r[3] == '{F:Werk/Organisation|PRIMUL}' for r in plan) == n
    shipping = [
        (row[3], plan[i + 1][3], row[-1]) for i, row in enumerate(plan)
        if row[3] in ('CTRL+TAB*5 RIGHT*2 ENTER', 'CTRL+TAB*5 LEFT*5 ENTER', 'CTRL+TAB*6 LEFT*2 LEFT ENTER')
    ]
    assert shipping == [
        ('CTRL+TAB*5 RIGHT*2 ENTER', 'TAB*2 DOWN*2', '1'),
        ('CTRL+TAB*5 LEFT*5 ENTER', 'TAB*2 DOWN*2', '2'),
        *(('CTRL+TAB*6 LEFT*2 LEFT ENTER', 'TAB*2 DOWN*2', str(i)) for i in range(3, n + 1))]
    for i in range(2, n + 1):
        position_values = [row[3] for row in plan if row[-1] == str(i)]
        assert position_values[-2:] == ['ENTER', '500|2000']
        assert 'CTRL+TAB*5 RIGHT*3 ENTER' not in position_values
    assert sum(r[2] == 'TEXT' and r[3] == '{F:LZB-Kennzeichen (1)|SCB_PT}' for r in plan) == n
    assert sum(r[2] == 'DACA' and 'LZB-Kennzeichen' in r[3] for r in plan) == n * 2
    assert [(r[3], r[-1]) for r in plan if r[3].startswith('In case of questions')] == [
        ('In case of questions, your contact:', '1')]
    assert [r[3] for r in plan if r[3].startswith('CTRL+HOME DOWN')] == [
        'CTRL+HOME DOWN F2', *(f'CTRL+HOME DOWN*{i} F2' for i in range(2, n))]
    assert [r[4] for r in plan if r[4]] == ['COMANDA', 'FACTURA']
print('OK PT: 1, 2 si 5 pozitii, fara cost center (gol / Profit Center; ZLA3 SRD, ZLA7 SSU si ZLA7 SWP nu il cer), avertismentul fara PO, linii cu marcaje, campuri pe material, SCB comun (nu la ZLA3 SRD, Kundesitz Inland si clientul 763144 cu ZLA3 SGK), PO optional la vanzari si text doar pe prima pozitie')
