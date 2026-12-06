"""Unelte comune pentru testele care ruleaza module VBA in LibreOffice Basic (VBASupport).
Modulele se pun temporar in biblioteca Basic "Standard" a unui profil LibreOffice separat (tools/.lo-profile),
nu in profilul utilizatorului, si se scot la sfarsit. Macro-urile se pornesc direct prin soffice (macro:///),
fara Python UNO: pe macOS, Python-ul din LibreOffice nu poate fi pornit din terminal (Launch Constraint)."""
import os, html, shutil, signal, subprocess

AICI = os.path.dirname(os.path.abspath(__file__))
PROFIL = os.environ.get('LO_PROFILE') or os.path.join(AICI, '.lo-profile')
LIB = os.path.join(PROFIL, 'user', 'basic', 'Standard')
SOFFICE_MAC = '/Applications/LibreOffice.app/Contents/MacOS/soffice'


def soffice():
    """Calea catre soffice: SOFFICE din mediu, apoi PATH, apoi aplicatia din /Applications (macOS)."""
    cale = os.environ.get('SOFFICE') or shutil.which('soffice') or (SOFFICE_MAC if os.path.exists(SOFFICE_MAC) else None)
    if not cale:
        raise SystemExit('LibreOffice lipseste: nu gasesc soffice (seteaza SOFFICE sau instaleaza LibreOffice).')
    return cale


def argumente_soffice():
    return [soffice(), '--headless', '--invisible', '--norestore', '--nologo',
            '-env:UserInstallation=file://' + PROFIL.replace(' ', '%20')]


def pregateste_profil():
    """Creeaza profilul LibreOffice separat la prima folosire."""
    if not os.path.exists(os.path.join(LIB, 'script.xlb')):
        subprocess.run(argumente_soffice() + ['--terminate_after_init'], capture_output=True, text=True, timeout=180)
    if not os.path.exists(os.path.join(LIB, 'script.xlb')):
        raise SystemExit('Nu am putut crea profilul LibreOffice separat in ' + PROFIL)


def xba(name, code):
    return ('<?xml version="1.0" encoding="UTF-8"?>\n'
            '<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">\n'
            '<script:module xmlns:script="http://openoffice.org/2000/script" script:name="%s" '
            'script:language="StarBasic" script:moduleType="normal">' % name + html.escape(code, quote=False) + '</script:module>\n')

def vb(s):
    return '"' + str(s).replace('"', '""') + '"'

def cod_bas(cale):
    """Un modul .bas, gata de pus in LibreOffice (fara Attribute, cu Option VBASupport)."""
    cod = open(cale, encoding='utf-8').read().replace('\r\n', '\n')
    cod = '\n'.join(l for l in cod.split('\n') if not l.startswith('Attribute VB_Name'))
    return 'Option VBASupport 1\n' + cod

def instaleaza(fisiere, coduri):
    """fisiere: nume -> cale .bas; coduri: nume -> cod Basic gata scris."""
    pregateste_profil()
    toate = dict((n, cod_bas(c)) for n, c in fisiere.items())
    toate.update(coduri)
    for n, c in toate.items():
        open(LIB + '/%s.xba' % n, 'w', encoding='utf-8').write(xba(n, c))
    xlb = LIB + '/script.xlb'
    s = open(xlb, encoding='utf-8').read()
    for n in toate:
        if 'library:name="%s"' % n not in s:
            s = s.replace('</library:library>', ' <library:element library:name="%s"/>\n</library:library>' % n)
    open(xlb, 'w', encoding='utf-8').write(s)

def curata(nume):
    xlb = LIB + '/script.xlb'
    s = open(xlb, encoding='utf-8').read()
    for n in nume:
        s = s.replace(' <library:element library:name="%s"/>\n' % n, '')
        if os.path.exists(LIB + '/%s.xba' % n):
            os.remove(LIB + '/%s.xba' % n)
    open(xlb, 'w', encoding='utf-8').write(s)


def ruleaza(tinta, secunde=150):
    """Porneste macro-ul tinta (ex. 'Standard.TestLicenta.Main') in LibreOffice headless, cu profilul separat.
    Intoarce un subprocess.CompletedProcess; la depasirea timpului, returncode 124 (ca `timeout`)."""
    apel = tinta.split('.', 1)[1] if tinta.startswith('Standard.') else tinta
    cod = ('Sub Ruleaza\n    On Error Resume Next\n    %s\n    StarDesktop.terminate()\nEnd Sub\n' % apel)
    instaleaza({}, {'UcRulare': cod})
    cmd = argumente_soffice() + ['macro:///Standard.UcRulare.Ruleaza']
    # Grup de procese propriu: la timeout se opreste si soffice.bin, pornit ca proces copil (pe Linux).
    p = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                         start_new_session=(os.name == 'posix'))
    try:
        out, err = p.communicate(timeout=secunde)
        return subprocess.CompletedProcess(cmd, p.returncode, out, err)
    except subprocess.TimeoutExpired:
        if os.name == 'posix':
            os.killpg(p.pid, signal.SIGKILL)
        else:
            p.kill()
        out, err = p.communicate()
        return subprocess.CompletedProcess(cmd, 124, out or '', err or '')
    finally:
        curata(['UcRulare'])
