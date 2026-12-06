"""Pasii calibrati ai sistemului S4 (fost S4HANA; din foaia Pasi v2) + blocuri. Sursa unica pentru build_v3.py si EditorPasi.bas."""
import os
import openpyxl

BLOCURI = [(1, 5, 'Incarcare fisier'), (6, 7, 'Creare comenzi'), (8, 20, 'Export comenzi'),
           (21, 37, 'Facturare VF04'), (38, 59, 'Export facturi V.21')]

def bloc_pentru(nr):
    for a, b, nume in BLOCURI:
        if a <= nr <= b:
            return nume
    return 'Altele'

# Pauzele fixe inlocuite cu ASTEAPTA_SCHIMBARE: nr -> (fereastra, titlu, liniste ms, timeout s).
# Valoarea devine "liniste|pauza veche": daca SAP nu schimba nimic vizibil, robotul asteapta
# exact pauza veche, deci nu e niciodata mai strict decat inainte.
OPTIMIZARI = {
    7:  ('SAP', 'Sales Order Creation Tool', 3000, 300),   # dupa Create Sales Order (pas critic: 3 s liniste)
    9:  ('SAP', 'Sales Order Creation Tool', 250, 30),     # meniul contextual (SHIFT+F10)
    17: ('SAP', 'Sales Order Creation Tool', 500, 30),     # intre cele doua F3: al doilea F3 doar dupa ce SAP l-a procesat pe primul
    29: ('POPUP', 'Multiple Selection for SD Document', 400, 30),   # incarcare din clipboard
    32: ('SAP', 'Maintain Billing Due List', 800, 120),    # Display Billing List
    34: ('SAP', 'Maintain Billing Due List', 3000, 300),   # dupa Collective Billing Document (pas critic: 3 s liniste)
    36: ('SAP', 'Maintain Billing Due List', 400, 30),     # intre doua F3
    44: ('SAP', 'Log of Collective Run', 800, 120),        # dupa executia V.21
    46: ('SAP', 'Log of Collective Run', 800, 120),
    48: ('SAP', 'Log of Collective Run', 250, 30),         # meniul contextual (SHIFT+F10)
    56: ('SAP', 'Log of Collective Run', 400, 30),         # intre doua F3
    58: ('SAP', 'Log of Collective Run', 400, 30),
}
# Pasii 15 si 54 (dupa citirea exportului) raman PAUZA 3000: aici ai calibrat dupa 5 rulari esuate,
# iar dupa export robotul nu are o amprenta de dinainte de taste cu care sa compare.

def optimizeaza(p):
    if p['nr'] not in OPTIMIZARI or p['act'] != 'PAUZA':
        return p
    fer, titlu, liniste, timeout = OPTIMIZARI[p['nr']]
    q = dict(p)
    q.update(fer=fer, titlu=titlu, act='ASTEAPTA_SCHIMBARE', val='%d|%s' % (liniste, p['val']), timeout=str(timeout),
             obs='Inainte: PAUZA %s ms. Asteapta cat lucreaza SAP%s' % (p['val'], ('  |  ' + p['obs']) if p['obs'] else ''))
    return q

# Sursa pasilor S4: tabelul curent al utilizatorului (pasi_S4.tsv, 10 coloane ca in foaie).
# Daca lipseste, pasii se reconstruiesc din foaia Pasi v2 + OPTIMIZARI (istoric).
TSV = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'pasi_S4.tsv')
# Blocul Tichet (Process tickets mode) e acelasi la toate sistemele: il pun in fata pasilor fiecaruia.
TICHET_TSV = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'pasi_livrate', 'TICHET.tsv')

def cu_tichet(pasi):
    """Blocul Tichet comun + pasii sistemului, renumerotati 1..n."""
    out = []
    for i, p in enumerate(citeste_tsv(TICHET_TSV) + list(pasi), 1):
        q = dict(p)
        q['nr'] = i
        out.append(q)
    return out

def citeste_tsv(cale):
    pasi = []
    for linie in open(cale, encoding='utf-8'):
        linie = linie.rstrip('\n').rstrip('\r')
        if not linie.strip() or linie.startswith('Nr\t'):
            continue
        f = linie.split('\t')
        f += [''] * (10 - len(f))
        pasi.append(dict(nr=int(f[0]), activ=f[1] or 'DA', bloc=f[2], fer=f[3], titlu=f[4], act=f[5],
                         val=f[6], creeaza=f[7], timeout=f[8], obs=f[9]))
    return pasi

def citeste(cale_xlsm):
    if os.path.exists(TSV):
        return citeste_tsv(TSV)
    return citeste_v2(cale_xlsm)

def citeste_v2(cale_xlsm):
    ws = openpyxl.load_workbook(cale_xlsm)['Pasi']
    pasi = []
    for r in range(2, ws.max_row + 1):
        nr = ws.cell(r, 1).value
        if nr in (None, ''):
            continue
        v = [ws.cell(r, c).value for c in range(1, 9)]
        v = ['' if x is None else str(x) for x in v]
        nr = int(v[0])
        pasi.append(optimizeaza(dict(nr=nr, activ='DA', bloc=bloc_pentru(nr), fer=v[1], titlu=v[2], act=v[3],
                                     val=v[4], creeaza=v[5], timeout=v[6], obs=v[7])))
    return pasi

def vba_str(s):
    return '"' + s.replace('"', '""') + '"'

def linii_vba(pasi):
    out = []
    for p in pasi:
        args = [p['bloc'], p['fer'], p['titlu'], p['act'], p['val'], p['creeaza'], p['timeout'], p['obs']]
        out.append('    P ws, n, ' + ', '.join(vba_str(a) for a in args))
    return '\n'.join(out)

if __name__ == '__main__':
    import sys
    pasi = cu_tichet(citeste(sys.argv[1]))
    tmpl = open(sys.argv[2], encoding='utf-8').read()
    out = tmpl.replace('@@PASI_IMPLICITI@@', linii_vba(pasi))
    for line in out.split('\n'):
        assert len(line) < 1000 and all(ord(ch) < 128 for ch in line), line
    open(sys.argv[3], 'w', encoding='utf-8').write(out)
    print(len(pasi), 'pasi; blocuri:', sorted({p['bloc'] for p in pasi}))
