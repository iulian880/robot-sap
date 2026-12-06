"""Verificari statice pentru foaia Rezultate cu vederile Rezumat / Jurnal (v3.43; doar Python, fara LibreOffice):
fiecare vedere incape pe jumatate de ecran, coloanele de date ale jurnalului raman, filtrul nu ascunde rezumatul,
jurnalul ramane pe un rand, copierea cere randul rezumatului, build-ul citeste latimile din Foi.bas.
Spec: docs/superpowers/specs/2026-11-20-rezultate-comutator-design.md
    python3 tools/test_rezultate_static.py
"""
import os, re, sys

AICI = os.path.dirname(os.path.abspath(__file__))
VBA = os.path.join(os.path.dirname(AICI), 'vba')
LATIME_MAX_PT = 700          # laptopul utilizatorului, 1/2 ecran: ~702 pt (proba v3.41)


def sursa(cale):
    return open(cale, encoding='latin-1').read() if os.path.exists(cale) else ''


FOI = sursa(os.path.join(VBA, 'Foi.bas'))
BUILD = sursa(os.path.join(AICI, 'build_v3.py'))


def corp(text, procedura):
    m = re.search(r'^(?:Public |Private )?(Sub|Function) %s\b.*?^End (Sub|Function)' % re.escape(procedura), text,
                  re.M | re.S | re.I)
    return m.group(0) if m else ''


def constanta(nume):
    m = re.search(r'^(?:Public|Private) Const %s As \w+ = "?([^"\n\']*)"?' % nume, FOI, re.M)
    return m.group(1).strip() if m else None


def latime_pt(caractere):
    """Latimea unei coloane Excel (in caractere ale fontului implicit) in puncte: (w * 7 + 5) px * 0.75."""
    return (caractere * 7 + 5) * 0.75


def fiecare_vedere_incape():
    rele = []
    for nume, cate in (('LATIMI_JURNAL', 6), ('LATIMI_REZUMAT', 8)):
        v = constanta(nume)
        if v is None:
            rele.append(nume + ' lipseste')
            continue
        lat = [float(x) for x in v.split(',')]
        total = sum(latime_pt(w) for w in lat)
        if len(lat) != cate:
            rele.append('%s: %d latimi, trebuie %d' % (nume, len(lat), cate))
        if total > LATIME_MAX_PT:
            rele.append('%s: %.0f pt > %d' % (nume, total, LATIME_MAX_PT))
    return not rele, rele


def datele_jurnalului_raman():
    asteptat = {'RAND_CAP_REZ': '6', 'R_ORA': '1', 'R_SISTEM': '2', 'R_FISIER': '3', 'R_TIP': '4', 'R_NUMAR': '5',
                'R_NR_COL': '6'}
    rele = ['%s = %s (trebuie %s)' % (k, constanta(k), v) for k, v in asteptat.items() if constanta(k) != v]
    return not rele, rele


def rezumatul_nu_e_ascuns_de_filtru():
    c = corp(FOI, 'AplicaVedere')
    if not c:
        return False, ['Foi.AplicaVedere lipseste']
    if 'If ws.FilterMode Then ws.ShowAllData' not in c:
        return False, ['fara ShowAllData sub FilterMode']
    if '.Hidden' not in c or c.index('ShowAllData') > c.index('.Hidden'):
        return False, ['ShowAllData dupa ascunderea coloanelor']
    return True, []


def jurnal_pe_un_rand():
    c = corp(FOI, 'FormateazaRezultate')
    rele = [x for x in ('Columns(R_NUMAR).WrapText = False', 'RowHeight = 15') if x not in c]
    return not rele, rele


def copierea_cere_randul_rezumatului():
    c = corp(FOI, 'CopiazaFacturile')
    if not c:
        return False, ['Foi.CopiazaFacturile lipseste']
    rele = [x for x in ('VedereRezumat(', 'RAND_CAP_REZ + 1', 'UltimulRandRezumat', 'RezultateLogica.FacturiPeRanduri',
                        'Clipboard.Pune') if x not in c]
    return not rele, rele


def build_citeste_latimile():
    rele = [x for x in ('LATIMI_JURNAL', 'LATIMI_REZUMAT', 'CapRezumat') if x not in BUILD]
    if re.search(r"latimi\(ws, \{1: 20, 2: 10, 3: 48", BUILD):
        rele.append('build_v3.py are inca latimile vechi scrise de mana')
    return not rele, rele


FLUX = sursa(os.path.join(VBA, 'Flux.bas'))
IMPORTA = sursa(os.path.join(VBA, 'Importa.bas'))
TEMA = sursa(os.path.join(VBA, 'Tema.bas'))


def filtrul_scos_inainte_de_robot():
    """Robotul gaseste ultimul rand cu End(xlUp), care sub un filtru se opreste la ultimul rand VIZIBIL: filtrul
    (de ex. de la eticheta "de verificat") se scoate la pornirea rularii, inainte de fiecare scriere si la import."""
    rele = []
    if not corp(FOI, 'GolesteFiltrulRezultate'):
        rele.append('Foi.GolesteFiltrulRezultate lipseste')
    if 'Foi.GolesteFiltrulRezultate' not in corp(FLUX, 'RuleazaFlux'):
        rele.append('Flux.RuleazaFlux nu scoate filtrul')
    sc = corp(FLUX, 'ScrieRezultat')
    if 'Foi.GolesteFiltrulRezultate' not in sc or sc.index('Foi.GolesteFiltrulRezultate') > sc.index('End(xlUp)'):
        rele.append('Flux.ScrieRezultat nu scoate filtrul inainte de ultimul rand')
    im = corp(IMPORTA, 'ImportaRanduri')
    for x in ('If wsV.FilterMode Then wsV.ShowAllData', 'If ws.FilterMode Then ws.ShowAllData'):
        if x not in im:
            rele.append('Importa.ImportaRanduri fara: ' + x)
    return not rele, rele


def rezumatul_recalculat_dupa_filtru():
    c = corp(FOI, 'AplicaVedere')
    ok = 'ShowAllData' in c and 'ActualizeazaRezumat' in c and c.index('ActualizeazaRezumat') > c.index('ShowAllData')
    return ok, [] if ok else ['AplicaVedere nu recalculeaza rezumatul dupa ShowAllData']


def rezumatul_fara_erori_la_ore_text():
    c = corp(FOI, 'ActualizeazaRezumat')
    rele = [x for x in ('RezultateLogica.ContoareAzi', 'On Error GoTo Eroare') if x not in c]
    if 'Int(v(r, R_ORA))' in c:
        rele.append('Int(v(r, R_ORA)) pe o ora scrisa ca text da Type mismatch')
    return not rele, rele


def celula_activa_vizibila():
    c = corp(FOI, 'AplicaVedere')
    rele = [x for x in ('ActiveCell', '.Select') if x not in c]
    return not rele, rele


def bara_incape():
    """Bara (6 forme: 5 butoane + eticheta) incape langa capetele de rand (~35 pt) pe 1/2 ecran."""
    w = float(constanta('LATIME_BUTON_REZ') or 0)
    st = float(re.search(r'BARA_STANGA As Single = ([\d.]+)', TEMA).group(1))
    pas = float(re.search(r'BARA_PAS As Single = ([\d.]+)', TEMA).group(1))
    capat = st + 5 * (w + pas) + w
    return capat <= LATIME_MAX_PT - 35, ['bara se termina la %.0f pt' % capat]


def tichet_de_la_descarcare_la_panou():
    tichete = sursa(os.path.join(VBA, 'Tichete.bas'))
    interfata = sursa(os.path.join(VBA, 'Interfata.bas'))
    descarcare = corp(tichete, 'DescarcaFormular')
    deschidere = corp(FLUX, 'DeschideTichet')
    asteptare = corp(FLUX, 'AsteaptaFisierDescarcat')
    statistici = corp(interfata, 'Statistici')
    conditii = {
        'dosar propriu pentru fiecare descarcare': 'MkDir dosar' in descarcare and 'Kill cale' not in descarcare,
        'calea salvata folosita la ASTEAPTA_FISIER': 'mFormularTichet = Tichete.DescarcaFormular' in deschidere
            and 'cale = mFormularTichet' in asteptare,
        'jurnalul scrie proprietarul': 'RezultateLogica.FARA_TICHET' in corp(FLUX, 'ScrieRezultat'),
        'contorul principal foloseste grupul tichetului curent': 'Flux.TichetCurent()' in statistici
            and 'RezultateLogica.RezumatPeFisier(v, 1, cale, tichet)' in statistici,
    }
    probleme = [nume for nume, ok in conditii.items() if not ok]
    return not probleme, probleme


VERIFICARI = [
    ('fiecare_vedere_incape', fiecare_vedere_incape),
    ('datele_jurnalului_raman', datele_jurnalului_raman),
    ('rezumatul_nu_e_ascuns_de_filtru', rezumatul_nu_e_ascuns_de_filtru),
    ('jurnal_pe_un_rand', jurnal_pe_un_rand),
    ('copierea_cere_randul_rezumatului', copierea_cere_randul_rezumatului),
    ('build_citeste_latimile', build_citeste_latimile),
    ('filtrul_scos_inainte_de_robot', filtrul_scos_inainte_de_robot),
    ('rezumatul_recalculat_dupa_filtru', rezumatul_recalculat_dupa_filtru),
    ('rezumatul_fara_erori_la_ore_text', rezumatul_fara_erori_la_ore_text),
    ('celula_activa_vizibila', celula_activa_vizibila),
    ('bara_incape', bara_incape),
    ('tichet_de_la_descarcare_la_panou', tichet_de_la_descarcare_la_panou),
]

if __name__ == '__main__':
    esuate = 0
    for nume, f in VERIFICARI:
        ok, detalii = f()
        print(('OK    ' if ok else 'ESUAT ') + nume + ('' if ok else '   ' + str(detalii)[:300]))
        esuate += 0 if ok else 1
    print('TOATE TESTELE AU TRECUT' if esuate == 0 else '%d TESTE AU ESUAT' % esuate)
    sys.exit(1 if esuate else 0)
