"""Scoate din surse apelurile catre blocarea pe calculator (pentru varianta fara licenta).
Folosit doar de build_fara_licenta.sh, care pune sursele la loc la sfarsit."""
import sys, os
d = sys.argv[1]
def edit(nume, vechi, nou):
    p = os.path.join(d, nume)
    s = open(p, encoding='utf-8').read()
    if s.count(vechi) != 1:
        raise SystemExit('strip_licenta: nu gasesc exact o data blocul de scos in ' + nume)
    open(p, 'w', encoding='utf-8').write(s.replace(vechi, nou))
edit('ThisWorkbook.cls', '''    Interfata.Asigura
    If Not Licenta.VerificaLicenta() Then
        Licenta.Deschide
        MsgBox Licenta.MesajBlocat(), vbExclamation, "Robot SAP - licenta"
    End If
    Exit Sub''', '''    Interfata.Asigura
    Exit Sub''')
edit('Flux.bas', '''    pas = "Licenta"
    If Licenta.EsteBlocat() Then Err.Raise ERR_CONFIG, "Flux", Licenta.MesajBlocat()
''', '')
edit('Interfata.bas', '''    lista = lista & vbLf & "Licenta|Licenta.Deschide"
''', '')
print('strip_licenta: 3 blocuri scoase')
