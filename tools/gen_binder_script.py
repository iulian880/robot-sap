"""Genereaza vba/BinderScript.bas din tools/binder_spares.py (v3.47): scriptul Python al binder-ului Spares
intra in registru ca text, iar robotul il scrie pe disc cand face binder-ul. NU edita BinderScript.bas de mana."""
import sys

BUCATA = 200

src, dest = sys.argv[1], sys.argv[2]
text = open(src, encoding='utf-8').read().replace('\r\n', '\n')
if any(ord(c) > 127 for c in text):
    sys.exit('binder_spares.py trebuie sa fie ASCII (VBA scrie textul ca ANSI)')
linii = text.split('\n')
if linii and linii[-1] == '':
    linii = linii[:-1]
out = ['Attribute VB_Name = "BinderScript"', "'",
       "' " + '=' * 69,
       "'  ROBOT SAP   (C) 2026 Iulian Petcu. Toate drepturile rezervate.",
       "'  Utilizare permisa doar sub licenta. Vezi fisierul LICENTA.md.",
       "' " + '=' * 69,
       'Option Explicit', '',
       "' GENERAT de tools/gen_binder_script.py din tools/binder_spares.py (v3.47). Nu edita de mana.",
       "' Text() = scriptul Python al binder-ului Spares; Binder.bas il scrie pe disc si il porneste cu py.",
       "' v3.92: textul e impartit in bucati de cel mult %d de randuri (o procedura VBA are o marime limitata)." % BUCATA]
bucati = [linii[i:i + BUCATA] for i in range(0, len(linii), BUCATA)] or [[]]
out += ['Public Function Text() As String',
        '    Text = ' + ' & '.join('Parte%d()' % (i + 1) for i in range(len(bucati))), 'End Function', '']
for i, bucata in enumerate(bucati):
    out += ['Private Function Parte%d() As String' % (i + 1), '    Dim s As String', '']
    for l in bucata:
        out.append('    s = s & "%s" & vbLf' % l.replace('"', '""'))
    out += ['    Parte%d = s' % (i + 1), 'End Function', '']
open(dest, 'w', encoding='latin-1', newline='\n').write('\n'.join(out))
print('scris', dest, len(linii), 'linii')
