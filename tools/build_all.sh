#!/bin/bash
# Reconstruieste totul din surse: EditorPasi.bas -> vbaProject_v3.bin -> Robot SAP v3.xlsm
set -e
cd "$(dirname "$0")"
python3 pasi_s4hana.py original_v2.xlsm EditorPasi.tmpl ../vba/EditorPasi.bas
python3 gen_binder_script.py binder_spares.py ../vba/BinderScript.bas
python3 build_bin.py vbaProject_original.bin ../vba vbaProject_v3.bin Fisier,Interfata,Tema,Foi,EditorPasi,Importa,Inregistrare,InterpretorLogica,Interpretor,Capturi,SablonLogica,Sabloane,LicentaLogica,Licenta,BrowserLogica,Browser,Tichete,RezultateLogica,Fereastra,PanouAranjare,Pupitru,Sentry,BinderScript,BinderLogica,Binder,Ep1Logica,Ep1,PtPasi,RitmLogica,SapRitm,Energie,Notificari,CutieLogica,CutieNeagra,SapServer Sheet6,Sheet7,Sheet8,Sheet9,Sheet10
python3 vbalint.py ../vba
python3 -I build_v3.py original_v2.xlsm vbaProject_v3.bin "../livrabile/Robot SAP v3.xlsm"
