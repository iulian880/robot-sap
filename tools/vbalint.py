"""Verificari statice pentru reguli VBA pe care LibreOffice nu le impune."""
import re, os, sys
D = sys.argv[1]
mods = {}
std_mods = {}
for f in sorted(os.listdir(D)):
    if f.endswith(('.bas', '.cls')):
        nm = f.rsplit('.', 1)[0]
        mods[nm] = open(os.path.join(D, f), encoding='utf-8').read().replace('\r\n', '\n')
        if f.endswith('.bas'):
            std_mods[nm.lower()] = nm

def join_cont(lines):
    out = []; buf = ''
    for ln in lines:
        s = re.sub(r"'.*$", lambda m: m.group(0) if m.group(0).count('"') % 2 else '', ln) if False else ln
        if buf: buf += ' ' + ln.strip()
        else: buf = ln
        if ln.rstrip().endswith(' _'):
            buf = buf.rstrip()[:-1]; continue
        out.append(buf); buf = ''
    return out

def strip_comment(l):
    q = False
    for i, ch in enumerate(l):
        if ch == '"': q = not q
        elif ch == "'" and not q: return l[:i]
    return l

PROC = re.compile(r'^\s*(Public |Private |Friend )?(Static )?(Sub|Function|Property (Get|Let|Set))\s+(\w+)', re.I)
END = re.compile(r'^\s*End (Sub|Function|Property)\b', re.I)
DECL_MOD = re.compile(r'^\s*(Public|Private|Dim|Global)\s+(Const\s+|Declare\s+|Type\s+|Enum\s+|WithEvents\s+)?(\w+)', re.I)
DECL_API = re.compile(r'^\s*(Public |Private )?Declare\s+(?:PtrSafe\s+)?(?:Sub|Function)\s+(\w+)\b', re.I)
problems = []
glob = set(['True','False','Nothing','Empty','Null','Me'])
modlevel = {}
modprocs = {}
modpub = {}
modpriv = {}
# Limitele editorului VBA din Excel (LibreOffice nu le are): cel mult 24 de continuari " _" intr-o instructiune
# si cel mult 1023 de caractere pe un rand. Peste ele Excel nu incarca modulul ("An error occurred while
# loading ..."), iar compilarea din LibreOffice trece (v3.75, ScriptDiagAprobarePagina avea 40 de continuari).
for m, src in mods.items():
    run = 0
    for nr, ln in enumerate(src.split('\n'), 1):
        if len(ln) > 1023:
            problems.append(f'{m}: randul {nr} are {len(ln)} caractere (Excel primeste cel mult 1023)')
        if ln.rstrip().endswith(' _'):
            run += 1
            if run == 25:
                problems.append(f'{m}: instructiunea de la randul {nr - 24} are peste 24 de continuari " _" '
                                f'(Excel nu incarca modulul); imparte-o in mai multe instructiuni')
        else:
            run = 0
for m, src in mods.items():
    lines = [strip_comment(l) for l in join_cont(src.split('\n'))]
    in_proc = False; seen_proc = False; ml = set(); procs = set(); pub = set(); priv = set()
    in_type = False; in_enum = False; enum_pub = False
    for i, l in enumerate(lines):
        if l.strip().lower().startswith('attribute '): continue
        # "text" &Nume / ) &Nume: & lipit de un nume se poate citi ca sufix de tip (x& = Long); &H.. / &O.. sunt numere
        fara_texte = re.sub(r'"(?:[^"]|"")*"', '""', l.split("'")[0] if '"' not in l else l)
        if re.search(r'(""|\))\s*&(?![HhOo][0-9A-Fa-f])[A-Za-z_]', fara_texte):
            problems.append(f'{m}: & lipit de un nume (pune un spatiu dupa &): {l.strip()[:80]}')
        pm = PROC.match(l)
        if pm:
            in_proc = True; seen_proc = True
            nm = pm.group(5).lower(); ml.add(nm); procs.add(nm)
            if pm.group(1) and pm.group(1).strip().lower() == 'private':
                priv.add(nm)
            else:
                glob.add(nm); pub.add(nm)
            continue
        if END.match(l): in_proc = False; continue
        if not in_proc:
            tm = re.match(r'^\s*(Public |Private )?Type\s+(\w+)', l, re.I)
            if tm:
                in_type = True
                nm = tm.group(2).lower(); ml.add(nm)
                if tm.group(1) and tm.group(1).strip().lower() == 'private': priv.add(nm)
                else: glob.add(nm); pub.add(nm)
                continue
            if re.match(r'^\s*End Type\b', l, re.I): in_type = False; continue
            if in_type: continue
            em = re.match(r'^\s*(Public |Private )?Enum\s+(\w+)', l, re.I)
            if em:
                in_enum = True
                enum_pub = not (em.group(1) and em.group(1).strip().lower() == 'private')
                nm = em.group(2).lower(); ml.add(nm)
                (pub if enum_pub else priv).add(nm)
                if enum_pub: glob.add(nm)
                continue
            if re.match(r'^\s*End Enum\b', l, re.I): in_enum = False; continue
            if in_enum:
                enm = re.match(r'^\s*(\w+)', l)
                if enm:
                    nm = enm.group(1).lower(); ml.add(nm)
                    (pub if enum_pub else priv).add(nm)
                    if enum_pub: glob.add(nm)
                continue
            am_api = DECL_API.match(l)
            if am_api:
                if seen_proc:
                    problems.append(f'{m}: declaratie dupa proceduri: {l.strip()[:80]}')
                nm = am_api.group(2).lower(); ml.add(nm)
                if am_api.group(1) and am_api.group(1).strip().lower() == 'private': priv.add(nm)
                else: glob.add(nm); pub.add(nm)
                continue
            cm = re.match(r'^\s*(Public |Private |Global )?Const\s+(.*)$', l, re.I)
            if cm:
                if seen_proc:
                    problems.append(f'{m}: declaratie dupa proceduri: {l.strip()[:80]}')
                is_pub = bool(cm.group(1) and cm.group(1).strip().lower() in ('public', 'global'))
                for part in re.sub(r'"(?:[^"]|"")*"', '""', cm.group(2)).split(','):
                    pnm = re.match(r'^\s*(\w+)', part)
                    if pnm:
                        nm = pnm.group(1).lower(); ml.add(nm)
                        (pub if is_pub else priv).add(nm)
                        if is_pub: glob.add(nm)
                continue
            dm = DECL_MOD.match(l)
            if dm and l.strip() and not l.strip().lower().startswith('option'):
                if seen_proc:
                    problems.append(f'{m}: declaratie dupa proceduri: {l.strip()[:80]}')
                is_pub = bool(re.match(r'^\s*(Public|Global)\b', l, re.I))
                rest = re.sub(r'^\s*(?:Public|Private|Dim|Global)\s+(?:WithEvents\s+)?', '', l, flags=re.I)
                rest = re.sub(r'\([^)]*\)', '', rest)
                for part in rest.split(','):
                    pnm = re.match(r'^\s*(\w+)', part)
                    if pnm:
                        nm = pnm.group(1).lower(); ml.add(nm)
                        (pub if is_pub else priv).add(nm)
                        if is_pub: glob.add(nm)
    modlevel[m] = ml
    modprocs[m] = procs
    modpub[m.lower()] = pub
    modpriv[m.lower()] = priv
glob |= set(k.lower() for k in mods)
MOD_REF = re.compile(r'\b(' + '|'.join(re.escape(nm) for nm in sorted(std_mods.values())) + r')\.(\w+)', re.I) if std_mods else None

def _is_scalar_decl(part):
    if '(' in part:
        return False
    mt = re.search(r'\bAs\s+(?:New\s+)?(\w+)', part, re.I)
    if not mt:
        return False
    return mt.group(1).lower() not in ('variant', 'object', 'collection', 'dictionary')

def local_mod_shadow_ok(l, mm):
    # membrul nu e al modulului (ex. o variabila obiect locala cu acelasi nume): nu e o problema de semnalat aici
    return mm.group(2).lower() not in modpub.get(mm.group(1).lower(), set()) and mm.group(2).lower() not in modpriv.get(mm.group(1).lower(), set())

# per-procedure checks: duplicate Dim, undeclared assignment targets, shadowed module procedures
for m, src in mods.items():
    lines = [strip_comment(l) for l in join_cont(src.split('\n'))]
    cur = None
    for l in lines:
        pm = PROC.match(l)
        if pm:
            cur = pm.group(5); local = {}; local_scalar = set()
            params = re.search(r'\((.*)\)', l)
            if params:
                for p in params.group(1).split(','):
                    p_clean = p.replace('Optional', '').replace('ByVal', '').replace('ByRef', '').replace('ParamArray', '')
                    w = re.findall(r'(\w+)(?:\(\))?\s+As\b|(\w+)\s*$', p_clean)
                    for a, b in w:
                        nm = (a or b).lower()
                        if nm:
                            local[nm] = 1
                            if _is_scalar_decl(p_clean):
                                local_scalar.add(nm)
            local[cur.lower()] = 1
            continue
        if END.match(l): cur = None; continue
        if cur is None: continue
        dm = re.match(r'^\s*(Dim|Static|Const)\s+(.*)$', l, re.I)
        if dm:
            raw_parts = dm.group(2).split(',')
            rest = re.sub(r'\([^)]*\)', '', dm.group(2))
            for idx_p, part in enumerate(rest.split(',')):
                nm = part.strip().split()[0] if part.strip() else ''
                if nm.lower() in local and nm.lower() != cur.lower():
                    problems.append(f'{m}.{cur}: declarat de doua ori: {nm}')
                local[nm.lower()] = 1
                raw_p = raw_parts[idx_p] if idx_p < len(raw_parts) else part
                if dm.group(1).lower() == 'const' or _is_scalar_decl(raw_p):
                    local_scalar.add(nm.lower())
            continue
        known = lambda n: n.lower() in local or n.lower() in modlevel[m] or n.lower() in glob
        l = re.sub(r'"(?:[^"]|"")*"', '""', l)          # textele dintre ghilimele nu sunt cod
        if MOD_REF:
            for mm in MOD_REF.finditer(l):
                if mm.start() > 0 and l[mm.start() - 1] == '.': continue
                tm, memb = mm.group(1).lower(), mm.group(2).lower()
                if tm in local:
                    # v4.02: o variabila locala cu numele unui modul (de ex. fisier si Fisier.DosarDownloads) ascunde
                    # modulul: Excel nu compileaza procedura ("Invalid qualifier")
                    if local_mod_shadow_ok(l, mm):
                        continue
                    problems.append(f'{m}.{cur}: variabila locala ascunde modulul {std_mods[tm]} folosit aici: {mm.group(1)}.{mm.group(2)}')
                    continue
                if memb not in modpub[tm]:
                    if memb in modpriv[tm]:
                        if tm != m.lower():
                            problems.append(f'{m}.{cur}: membru privat in modulul {std_mods[tm]}: {mm.group(1)}.{mm.group(2)}')
                    else:
                        problems.append(f'{m}.{cur}: membru inexistent in modulul {std_mods[tm]}: {mm.group(1)}.{mm.group(2)}')
        for stmt in re.split(r':(?!=)', l):
            am = re.match(r'^\s*(?:Set\s+|Let\s+)?(\w+)\s*(?:\([^=]*\))?\s*=', stmt)
            if am and not re.match(r'^\s*(If|ElseIf|Case|Do|Loop|While|For|Select|Debug)\b', stmt, re.I):
                n = am.group(1)
                if not known(n): problems.append(f'{m}.{cur}: variabila nedeclarata: {n}')
            fm = re.match(r'^\s*For\s+(?:Each\s+)?(\w+)', stmt, re.I)
            if fm and not known(fm.group(1)): problems.append(f'{m}.{cur}: variabila For nedeclarata: {fm.group(1)}')
            # variabila locala care ascunde o procedura din acelasi modul apelata aici (eroare de compilare in Excel)
            sub_stmt = re.sub(r'^\s*(?:If\b.*?\bThen|Else)\s+', '', stmt, flags=re.I)
            sm = re.match(r'^\s*(?:Call\s+)?(\w+)(?!\s*=)(?!\s*\.)\s+\S', sub_stmt, re.I)
            if sm:
                sn = sm.group(1); sn_l = sn.lower()
                if sn_l in local and sn_l != cur.lower() and sn_l in modprocs[m]:
                    problems.append(f'{m}.{cur}: variabila locala ascunde procedura {sn} apelata aici')
            for cm in re.finditer(r'(?<!\.)\b(\w+)\s*\(', stmt):
                cn = cm.group(1); cn_l = cn.lower()
                if cn_l in local_scalar and cn_l != cur.lower() and cn_l in modprocs[m]:
                    problems.append(f'{m}.{cur}: variabila locala ascunde procedura {cn} apelata cu ()')
# v3.94: dupa "Resume <eticheta>" handlerul "On Error GoTo X" ramane activ. Un Err.Raise in curatenia de la eticheta
# (fara On Error GoTo 0 inainte) sare iar in handler, care face iar Resume: bucla fara sfarsit, Excel "Not Responding"
# (Binder.CampuriCererePdf, v3.91-v3.93, la orice eroare OCR).
for m, src in mods.items():
    lines = [strip_comment(l) for l in join_cont(src.split('\n'))]
    start = None
    for i, l in enumerate(lines):
        if PROC.match(l):
            start = i
            continue
        if start is None:
            continue
        if END.match(l):
            start = None
            continue
        rm = re.match(r'^\s*Resume\s+(\w+)\s*$', l, re.I)
        if not rm or rm.group(1).lower() in ('next', '0'):
            continue
        eticheta = rm.group(1)
        j = start
        while j < len(lines) and not END.match(lines[j]) and not re.match(r'^%s:' % re.escape(eticheta), lines[j], re.I):
            j += 1
        for k in range(j + 1, len(lines)):
            t = lines[k].strip()
            if END.match(lines[k]) or re.match(r'^Exit (Sub|Function|Property)\b', t, re.I) or re.search(r'\bOn Error\b', t, re.I):
                break
            if re.search(r'\bErr\.Raise\b', t, re.I):
                problems.append(f'{m}: Err.Raise dupa "Resume {eticheta}" cu handlerul inca activ (bucla fara sfarsit): '
                                f'pune On Error GoTo 0 inainte: {t[:70]}')
                break
print('\n'.join(problems) if problems else 'nicio problema gasita')
# cod de iesire 1: build_all.sh (set -e) si verifica.sh se opresc la o problema, nu doar o afiseaza
sys.exit(1 if problems else 0)
