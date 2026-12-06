"""Testul pentru PanouAranjare.bas: treptele Panoului "Pupitru" (L / M / S / SL / XS) si dreptunghiul fiecarei forme,
pe marimile ferestrelor din spec (docs/superpowers/specs/2026-11-19-panou-pupitru-design.md, sectiunea 6.1) si pe
ferestre extreme, plus functiile mici (etichete, versiune, blocuri, umplere, rezumat, scurtare). Ruleaza in LibreOffice.
    python3 tools/test_panou_aranjare.py
"""
import os, re, sys, tempfile
from itertools import combinations
from test_interpretor_util import instaleaza, curata, ruleaza, vb

AICI = os.path.dirname(os.path.abspath(__file__))
SCR = tempfile.mkdtemp(prefix='test_panou_aranjare_')
OUT = os.path.join(SCR, 'out.txt')

TINTE = [((705, 693), 'M'), ((705, 261), 'SL'), ((945, 873), 'L'), ((945, 351), 'SL'), ((1425, 693), 'L'),   # spec 6.1
         ((702, 735), 'M'), ((1424, 737), 'L'), ((702, 303), 'SL')]   # masurate cu proba v3.41 pe laptop
         # (1/2, ecran intreg, 1/4; ribbon strans, bara de formule vizibila), 20.11.2026
ALTE = [((561, 513), 'M'), ((465, 393), 'M'), ((300, 250), 'S'), ((430, 700), 'S'), ((620, 300), 'SL'),
        ((900, 150), 'XS'), ((150, 60), 'XS'), ((1900, 1000), 'L'), ((705, 781), 'M')]   # extreme_*, concentrare
STARI = ['pregatit', 'ruleaza', 'oprit', 'stoptest', 'gata']
CONTAINERE = {'pp_bara', 'pp_stare_card', 'pp_cfg_card', 'pp_rezumat', 'pp_recent_card', 'pp_banda'}
MIN_STARE = {'XS': 120, 'S': 130, 'SL': 130, 'M': 150, 'L': 190}

BLOC7 = 'Tichet,Incarcare fisier,Creare comenzi,Export comenzi,Facturare VF04,Export facturi V.21,Tichet inchidere'
LUNGI = ['Bloc numarul %02d cu nume lung' % i for i in range(1, 13)]          # 12 blocuri de 25+ caractere
SET = {
    'baza': 'mod=test;sursa=tichete;cfg=strans;sisteme=S4,PT,POE;blocuri=%s;segmente=%s;recent=3' % (BLOC7, BLOC7),
    'real': 'mod=real;sursa=fisiere;cfg=strans;sisteme=S4,PT,POE;blocuri=%s;segmente=%s;sablon=1;atentie=1;recent=3'
            % (BLOC7, BLOC7),
    'tichet_ales': 'mod=test;sursa=tichete;tichet=AFC0000190;cfg=strans;sisteme=S4,PT,POE;blocuri=%s;segmente=%s;recent=3'
                   % (BLOC7, BLOC7),
    'multe': 'mod=test;sursa=tichete;cfg=strans;sisteme=S4,PT,POE,R3,SYS5,SYS6,SYS7,SYS8;blocuri=%s;segmente=%s;recent=0'
             % (','.join(LUNGI[:10]), ','.join(LUNGI[:9] + ['+3'])),
}

cazuri = []    # (id, W, H, treapta, stare, set, optiuni)
for (w, h), tr in TINTE + ALTE:
    for st in STARI:
        for nume, opt in SET.items():
            extra = ';continua=38' if st == 'oprit' else ''
            cazuri.append(('%dx%d_%s_%s' % (w, h, st, nume), w, h, tr, st, nume, 'stare=%s;%s%s' % (st, opt, extra)))
for (w, h), tr in [((705, 261), 'SL'), ((465, 393), 'M'), ((300, 250), 'S')]:
    cazuri.append(('%dx%d_deschis' % (w, h), w, h, tr, 'pregatit', 'baza',
                   'stare=pregatit;' + SET['baza'].replace('cfg=strans', 'cfg=deschis')))
for (w, h), tr in TINTE:
    cazuri.append(('%dx%d_pas5' % (w, h), w, h, tr, 'ruleaza', 'baza', 'stare=ruleaza;pas5=1;' + SET['baza']))
# v3.77: lista de tichete oprita -> butonul Continua lista (oprit, gata, stoptest); niciodata cat ruleaza sau in Pregatit
for (w, h), tr in TINTE + ALTE:
    for st in STARI:
        for nume in ('baza', 'real'):
            extra = ';continua=38' if st == 'oprit' else ''
            cazuri.append(('%dx%d_%s_%s_lista' % (w, h, st, nume), w, h, tr, st, nume,
                           'stare=%s;%s%s;lista=2' % (st, SET[nume], extra)))

linii = ['Sub Main', '    Dim f As Integer, s As String', '    f = FreeFile', '    Open %s For Output As #f' % vb(OUT),
         '    Print #f, "N" & Chr(9) & Replace(PanouAranjare.NumeElemente(), Chr(10), "~")']
for cid, w, h, tr, st, nume, opt in cazuri:
    linii.append('    Print #f, "T" & Chr(9) & %s & Chr(9) & PanouAranjare.Treapta(%d, %d)' % (vb(cid), w, h))
    linii.append('    Print #f, "A" & Chr(9) & %s & Chr(9) & Replace(PanouAranjare.Aranjeaza(%d, %d, %s), Chr(10), "~")'
                 % (vb(cid), w, h, vb(opt)))
    linii.append('    Print #f, "C" & Chr(9) & %s & Chr(9) & CStr(PanouAranjare.Taiate())' % vb(cid))
MICI = [
    ('et_incarcare', 'PanouAranjare.EtichetaScurta("Incarcare fisier")'),
    ('et_comenzi', 'PanouAranjare.EtichetaScurta("Creare comenzi")'),
    ('et_export', 'PanouAranjare.EtichetaScurta("Export comenzi")'),
    ('et_vf04', 'PanouAranjare.EtichetaScurta("Facturare VF04")'),
    ('et_v21', 'PanouAranjare.EtichetaScurta("Export facturi V.21")'),
    ('et_inchidere', 'PanouAranjare.EtichetaScurta("Tichet inchidere")'),
    ('et_lung', 'PanouAranjare.EtichetaScurta("Un bloc foarte lung")'),
    ('ver_342', 'PanouAranjare.VersiuneDinNume("Robot SAP v3.42.xlsm")'),
    ('ver_fl', 'PanouAranjare.VersiuneDinNume("Robot SAP v3.10 fara licenta.xlsm")'),
    ('ver_fara', 'PanouAranjare.VersiuneDinNume("Robot SAP.xlsm")'),
    ('ver_vanzari', 'PanouAranjare.VersiuneDinNume("vanzari.xlsm")'),
    ('lista_dubluri', 'PanouAranjare.ListaBlocuri("Tichet" & Chr(10) & "Tichet" & Chr(10) & "Incarcare fisier")'),
    ('lista_12', 'PanouAranjare.ListaBlocuri(%s)' % ' & Chr(10) & '.join(vb('B%02d' % i) for i in range(1, 13))),
    ('pozitie', 'PanouAranjare.PozitieInBlocuri("Tichet" & Chr(10) & "Tichet" & Chr(10) & "Incarcare" & Chr(10) & "Incarcare"'
                ' & Chr(10) & "Incarcare" & Chr(10) & "Incarcare", 5)'),
    ('pozitie_0', 'PanouAranjare.PozitieInBlocuri("Tichet", 0)'),
    ('umplere_ruleaza', 'PanouAranjare.UmplereBlocuri(7, 4, 2, 4, "ruleaza")'),
    ('umplere_oprit', 'PanouAranjare.UmplereBlocuri(7, 4, 2, 4, "oprit")'),
    ('umplere_gata', 'PanouAranjare.UmplereBlocuri(7, 0, 0, 0, "gata")'),
    ('umplere_pregatit', 'PanouAranjare.UmplereBlocuri(7, 0, 0, 0, "pregatit")'),
    ('rezumat', 'Replace(PanouAranjare.RezumatConfig("S4", "tichete", False, 7, 7), ChrW(183), "|")'),
    ('rezumat_real', 'Replace(PanouAranjare.RezumatConfig("PT", "fisiere", True, 5, 7), ChrW(183), "|")'),
    ('rezumat_tichet', 'Replace(PanouAranjare.RezumatConfig("S4", "tichete", False, 7, 7, "AFC0000190"), ChrW(183), "|")'),
    ('rezumat_open', 'Replace(PanouAranjare.RezumatConfig("S4", "tichete", False, 7, 7, "", True), ChrW(183), "|")'),
    ('scurteaza_lung', 'PanouAranjare.Scurteaza(String(80, "x"), 80, 100, False)'),
    ('scurteaza_scurt', 'PanouAranjare.Scurteaza("AFC0000123", 80, 100, False)'),
    ('lat_lung', 'CStr(PanouAranjare.LatimeText(PanouAranjare.Scurteaza(String(80, "x"), 80, 100, False), 100, False))'),
    ('lat_1', 'CStr(PanouAranjare.LatimeText("PORNESTE", 120, False))'),
    ('lat_2', 'CStr(PanouAranjare.LatimeText("PORNESTE (TEST)", 120, False))'),
    ('lat_bold', 'CStr(PanouAranjare.LatimeText("PORNESTE (TEST)", 120, True))'),
    ('timp_252', 'PanouAranjare.TimpScurs(252)'),
    ('timp_3725', 'PanouAranjare.TimpScurs(3725)'),
    ('optiune', 'PanouAranjare.Optiune("stare=oprit;mod=real", "mod", "test")'),
    ('optiune_lipsa', 'PanouAranjare.Optiune("stare=oprit", "mod", "test")'),
    ('scurteaza_rand_nou', 'PanouAranjare.Scurteaza("Oprit la Pas 3:" & Chr(13) & Chr(10) & "detalii" & Chr(10) & "x", 400, 100, False)'),
    ('taiate_martor', 'Left(PanouAranjare.Aranjeaza(40, 10, "stare=pregatit"), 0) & CStr(PanouAranjare.Taiate())'),
]
for cid, expr in MICI:
    linii.append('    Print #f, "M" & Chr(9) & %s & Chr(9) & %s' % (vb(cid), expr))
linii += ['    Close #f', 'End Sub']

instaleaza({'PanouAranjare': os.path.join(AICI, '..', 'vba', 'PanouAranjare.bas')}, {'TestPanou': '\n'.join(linii) + '\n'})
try:
    r = ruleaza('Standard.TestPanou.Main', secunde=300)
finally:
    curata(['PanouAranjare', 'TestPanou'])

if not os.path.exists(OUT):
    print('NU A RULAT (modulul lipseste sau nu compileaza)', r.stdout[-800:], r.stderr[-800:])
    print('1 TESTE AU ESUAT')
    sys.exit(1)

rez = [l.split('\t') for l in open(OUT, encoding='utf-8', errors='replace').read().splitlines()]
nume_toate = set(next((l[1].split('~') for l in rez if l[0] == 'N'), []))
treapta = {l[1]: l[2] for l in rez if l[0] == 'T'}
aranjari = {l[1]: (l[2] if len(l) > 2 else '') for l in rez if l[0] == 'A'}
mici = {l[1]: (l[2] if len(l) > 2 else '') for l in rez if l[0] == 'M'}
taiate = {l[1]: (l[2] if len(l) > 2 else '') for l in rez if l[0] == 'C'}

verificari = [('fara randul Facturare (v3.46)', not ({'pp_conf_da', 'pp_conf_nu', 'pp_cfg_et_confirmare'} & nume_toate)),
              ('NumeElemente are elementele cerute', {'pp_porneste', 'pp_opreste', 'pp_continua', 'pp_stare_cuvant',
                                                     'pp_cfg_card', 'pp_rezumat', 'pp_banda'} <= nume_toate)]
probleme = {}


def gresit(eticheta, cid):
    probleme.setdefault(eticheta, []).append(cid)


for cid, w, h, tr, st, nume, opt in cazuri:
    if treapta.get(cid) != tr:
        gresit('treapta asteptata (spec 6.1)', cid)
        continue
    elem = [e.split('|') for e in aranjari.get(cid, '').split('~') if e]
    if any(len(e) != 6 or not all(re.fullmatch(r'-?\d+', x) for x in e[1:]) for e in elem):
        gresit('format nume|x|y|w|h|pt10', cid)
        continue
    nume_el = [e[0] for e in elem]
    d = {e[0]: tuple(int(x) for x in e[1:]) for e in elem}
    if len(set(nume_el)) != len(nume_el):
        gresit('fiecare element o singura data', cid)
    if not set(nume_el) <= nume_toate:
        gresit('numele fac parte din NumeElemente', cid)
    if any(ew <= 0 or eh <= 0 or x < 0 or y < 0 or x + ew > w or y + eh > h for x, y, ew, eh, _ in d.values()):
        gresit('totul in zona (extreme_* inclus)', cid)
    # Adauga taie la marginea zonei: o aranjare care nu incape ar trece de verificarea de mai sus fara sa se vada
    if taiate.get(cid) != '0':
        gresit('nimic taiat de marginea zonei', cid)
    if 'pp_opreste' not in d or not ({'pp_porneste', 'pp_continua'} & set(d)):
        gresit('PORNESTE / Continua si OPRESTE la vedere', cid)
    elif any(d[n][3] < 24 for n in ('pp_porneste', 'pp_continua', 'pp_opreste') if n in d):
        gresit('butoanele principale au cel putin 24 pt', cid)
    frunze = [(n, v) for n, v in d.items() if n not in CONTAINERE]
    for (n1, (x1, y1, w1, h1, _)), (n2, (x2, y2, w2, h2, _)) in combinations(frunze, 2):
        if min(x1 + w1, x2 + w2) > max(x1, x2) and min(y1 + h1, y2 + h2) > max(y1, y2):
            gresit('nicio suprapunere', '%s (%s / %s)' % (cid, n1, n2))
            break
    if 'pp_stare_cuvant' in d and d['pp_stare_cuvant'][4] < MIN_STARE[tr]:
        gresit('marimea cuvantului de stare pe treapta', cid)
    if sum(1 for n in d if re.fullmatch(r'pp_seg_\d+', n)) > 10 or sum(1 for n in d if re.fullmatch(r'pp_blk_\d+', n)) > 10:
        gresit('multe_*: maximum 10 segmente si 10 blocuri', cid)
    if tr == 'XS' and ('pp_cfg_card' in d or 'pp_rezumat' in d or 'pp_banda' not in d):
        gresit('XS: banda, fara configurare', cid)
    if 'mod=real' in opt and tr != 'XS' and not {'pp_linie_real', 'pp_avert_real'} <= set(d):
        gresit('Real: linia si avertismentul chihlimbar', cid)
    if st == 'ruleaza' and 'pp_cfg_card' in d and 'pp_cfg_blocata' not in d:
        gresit('in rulare configurarea e blocata', cid)
    if st == 'oprit' and 'pp_continua' not in d:
        gresit('oprit: Continua de la pasul N', cid)
    if 'pp_continua_lista' in d and (';lista=' not in opt or st in ('ruleaza', 'pregatit')):
        gresit('Continua lista doar dupa oprirea unei liste (oprit / gata / stoptest)', cid)
    if cid.endswith('_lista') and st in ('oprit', 'gata') and (w, h) in [t[0] for t in TINTE] and tr in ('L', 'M') \
            and 'pp_continua_lista' not in d:
        gresit('L / M: butonul Continua lista la vedere', cid)
    if 'pp_continua_lista' in d and d['pp_continua_lista'][3] < 22:
        gresit('Continua lista: buton de cel putin 22 pt', cid)
    # v3.80: SENTRY MODE doar pe tichete, langa OPRESTE (acelasi rand), la vedere pe ferestrele masurate (nu XS)
    if 'pp_sentry' in d and ('sursa=tichete' not in opt or tr == 'XS'):
        gresit('SENTRY MODE doar pe tichete, nu pe XS', cid)
    if 'pp_sentry' in d and ('pp_opreste' not in d or d['pp_sentry'][1] != d['pp_opreste'][1] or d['pp_sentry'][3] < 24):
        gresit('SENTRY MODE pe randul lui OPRESTE, de cel putin 24 pt', cid)
    if 'sursa=tichete' in opt and (w, h) in [t[0] for t in TINTE] and tr != 'XS' and 'cfg=strans' in opt \
            and 'pp_sentry' not in d:
        gresit('SENTRY MODE la vedere pe ferestrele masurate (tichete)', cid)
    if 'pp_fis_stare' in d and ('pp_fis_nume' not in d or d['pp_fis_stare'][2] < d['pp_fis_nume'][2]
                                or 'pp_fis_detalii' not in d or d['pp_fis_stare'][1] <= d['pp_fis_detalii'][1]):
        gresit('starea fisierului pe randul ei, cat numele', cid)
    if 'pp_cfg_card' in d and 'pp_cfg_et_fisier' in d:
        if 'sursa=tichete' in opt and not ({'pp_tic_primul', 'pp_tic_ales'} <= set(d) and 'pp_fis_nota' not in d):
            gresit('Tichete: randul Tichet (Primul Open / Ales), fara nota fisierului', cid)
        if 'sursa=tichete' in opt and ('pp_tic_toate' in d) != ('tichet=' not in opt):
            gresit('Toate tichetele apare doar cu Primul Open selectat', cid)
        if 'pp_tic_toate' in d:
            primul, toate = d['pp_tic_primul'], d['pp_tic_toate']
            if toate[1] != primul[1] or toate[0] != primul[0] + primul[2] + 2:
                gresit('Toate tichetele este langa Primul Open', cid)
        if 'sursa=fisiere' in opt and ({'pp_tic_primul', 'pp_tic_ales', 'pp_tic_toate'} & set(d)):
            gresit('Fisiere: fara randul Tichet', cid)
    if cid == '705x693_pregatit_baza' and not ('pp_cfg_card' in d and 'pp_rezumat' not in d and 'pp_recent_card' not in d):
        gresit('M 705x693: configurarea intreaga, fara recente', cid)
    if cid == '702x735_pregatit_baza' and not ('pp_cfg_card' in d and 'pp_rezumat' not in d):
        gresit('M 702x735 (laptop, masurat): configurarea intreaga', cid)
    if cid == '465x393_pregatit_baza' and not ('pp_rezumat' in d and 'pp_cfg_card' not in d):
        gresit('M 465x393: rezumatul configurarii', cid)
    if cid.startswith('945x873_') and nume != 'multe' and 'pp_recent_card' not in d:
        gresit('L 945x873: ultimele fisiere', cid)
    if cid.startswith('705x781_') and nume != 'multe' and 'pp_recent_card' not in d:
        gresit('M inalt (705x781): ultimele fisiere', cid)
    if cid.endswith('_deschis'):
        if tr in ('S', 'SL') and not ('pp_cfg_card' in d and 'pp_inapoi' in d and 'pp_stare_card' not in d):
            gresit('S / SL deschis: configurarea in locul starii, cu Inapoi', cid)
        if tr == 'M' and not ('pp_cfg_card' in d and 'pp_rezumat' not in d):
            gresit('M deschis: configurarea in locul rezumatului', cid)

for et in ['treapta asteptata (spec 6.1)', 'format nume|x|y|w|h|pt10', 'fiecare element o singura data',
           'numele fac parte din NumeElemente', 'totul in zona (extreme_* inclus)',
           'PORNESTE / Continua si OPRESTE la vedere', 'butoanele principale au cel putin 24 pt', 'nicio suprapunere',
           'marimea cuvantului de stare pe treapta', 'multe_*: maximum 10 segmente si 10 blocuri',
           'XS: banda, fara configurare', 'Real: linia si avertismentul chihlimbar', 'in rulare configurarea e blocata',
           'nimic taiat de marginea zonei',
           'Continua lista doar dupa oprirea unei liste (oprit / gata / stoptest)', 'L / M: butonul Continua lista la vedere',
           'Continua lista: buton de cel putin 22 pt',
           'SENTRY MODE doar pe tichete, nu pe XS', 'SENTRY MODE pe randul lui OPRESTE, de cel putin 24 pt',
           'SENTRY MODE la vedere pe ferestrele masurate (tichete)',
           'starea fisierului pe randul ei, cat numele',
           'Tichete: randul Tichet (Primul Open / Ales), fara nota fisierului', 'Fisiere: fara randul Tichet',
           'Toate tichetele apare doar cu Primul Open selectat', 'Toate tichetele este langa Primul Open',
           'oprit: Continua de la pasul N', 'M 705x693: configurarea intreaga, fara recente',
           'M 702x735 (laptop, masurat): configurarea intreaga',
           'M 465x393: rezumatul configurarii', 'L 945x873: ultimele fisiere', 'M inalt (705x781): ultimele fisiere',
           'S / SL deschis: configurarea in locul starii, cu Inapoi', 'M deschis: configurarea in locul rezumatului']:
    verificari.append(('%s (%d cazuri)' % (et, len(cazuri)), et not in probleme))


def num(k):
    try:
        return int(mici.get(k, ''))
    except ValueError:
        return -1


verificari += [
    ('EtichetaScurta pe blocurile livrate', [mici.get(k) for k in ('et_incarcare', 'et_comenzi', 'et_export', 'et_vf04',
                                                                    'et_v21', 'et_inchidere')]
     == ['Incarcare', 'Comenzi', 'Export', 'VF04', 'V.21', 'Inchidere']),
    ('EtichetaScurta: nume necunoscut -> cel mult 9 caractere', 0 < len(mici.get('et_lung', '')) <= 9),
    ('VersiuneDinNume', [mici.get(k) for k in ('ver_342', 'ver_fl', 'ver_fara', 'ver_vanzari')] == ['v3.42', 'v3.10', '', '']),
    ('ListaBlocuri: pasi consecutivi din acelasi bloc = un segment', mici.get('lista_dubluri') == 'Tichet,Incarcare fisier'),
    ('ListaBlocuri: 12 blocuri -> 10 segmente, ultimul +3',
     mici.get('lista_12', '').split(',') == ['B%02d' % i for i in range(1, 10)] + ['+3']),
    ('PozitieInBlocuri: al 5-lea pas = segmentul 2, pasul 3 din 4', mici.get('pozitie') == '2,3,4'),
    ('PozitieInBlocuri: k = 0', mici.get('pozitie_0') == '0,0,0'),
    ('UmplereBlocuri ruleaza', mici.get('umplere_ruleaza') == '100,100,100,50,0,0,0'),
    ('UmplereBlocuri oprit: segmentul curent plin', mici.get('umplere_oprit') == '100,100,100,100,0,0,0'),
    ('UmplereBlocuri gata / pregatit', mici.get('umplere_gata') == ','.join(['100'] * 7)
     and mici.get('umplere_pregatit') == ','.join(['0'] * 7)),
    ('RezumatConfig', mici.get('rezumat') == 'S4 | Tichete | Test | 7/7 blocuri'),
    ('RezumatConfig Real, Fisiere', mici.get('rezumat_real') == 'PT | Fisiere | Real | 5/7 blocuri'),
    ('RezumatConfig cu tichet ales', mici.get('rezumat_tichet') == 'S4 | Tichet AFC0000190 | Test | 7/7 blocuri'),
    ('RezumatConfig cu toate tichetele Open', mici.get('rezumat_open') == 'S4 | Toate Open | Test | 7/7 blocuri'),
    ('scurteaza_lung: se termina cu ... si incape', mici.get('scurteaza_lung', '').endswith('...')
     and 0 < num('lat_lung') <= 80),
    ('scurteaza_scurt: textul scurt ramane la fel', mici.get('scurteaza_scurt') == 'AFC0000123'),
    ('scurteaza_rand_nou: randurile noi devin spatii (un rand)', mici.get('scurteaza_rand_nou') == 'Oprit la Pas 3: detalii x'),
    ('Taiate numara ce iese din zona (martor: fereastra 40x10)', num('taiate_martor') > 0),
    ('LatimeText creste cu textul, bold >= normal', 0 < num('lat_1') < num('lat_2') <= num('lat_bold')),
    ('TimpScurs', mici.get('timp_252') == '04:12' and mici.get('timp_3725') == '1:02:05'),
    ('Optiune', mici.get('optiune') == 'real' and mici.get('optiune_lipsa') == 'test'),
]

esuate = 0
for nume_v, ok in verificari:
    print(('OK    ' if ok else 'ESUAT ') + nume_v)
    if not ok:
        esuate += 1
        for et, ids in probleme.items():
            if nume_v.startswith(et + ' ('):
                print('      ' + '; '.join(ids[:6]) + (' ...' if len(ids) > 6 else ''))
print('TOATE TESTELE AU TRECUT' if esuate == 0 else '%d TESTE AU ESUAT' % esuate)
sys.exit(1 if esuate else 0)
