#!/bin/bash
# Varianta fara licenta (fara blocare pe calculator): aceleasi surse, fara modulele
# Licenta / LicentaLogica si fara apelurile lor (Panou, pornire, Flux). Sursele raman neatinse.
set -e
cd "$(dirname "$0")"
BK=$(mktemp -d)
cp ../vba/Interfata.bas ../vba/ThisWorkbook.cls ../vba/Flux.bas "$BK/"
restore() { cp "$BK/Interfata.bas" "$BK/ThisWorkbook.cls" "$BK/Flux.bas" ../vba/; rm -rf "$BK"; rm -f vbaProject_fl.bin; }
trap restore EXIT
python3 strip_licenta.py ../vba
python3 pasi_s4hana.py original_v2.xlsm EditorPasi.tmpl ../vba/EditorPasi.bas
python3 gen_binder_script.py binder_spares.py ../vba/BinderScript.bas
python3 build_bin.py vbaProject_original.bin ../vba vbaProject_fl.bin Fisier,Interfata,Tema,Foi,EditorPasi,Importa,Inregistrare,InterpretorLogica,Interpretor,Capturi,SablonLogica,Sabloane,BrowserLogica,Browser,Tichete,RezultateLogica,Fereastra,PanouAranjare,Pupitru,Sentry,BinderScript,BinderLogica,Binder,Ep1Logica,Ep1,PtPasi,RitmLogica,SapRitm,Energie,Notificari,CutieLogica,CutieNeagra,SapServer Sheet6,Sheet7,Sheet8,Sheet9,Sheet10
python3 vbalint.py ../vba
python3 -I build_v3.py original_v2.xlsm vbaProject_fl.bin "../livrabile/Robot SAP v3.10 fara licenta.xlsm"
