Attribute VB_Name = "Notificari"
'
' =====================================================================
'  ROBOT SAP   (C) 2026 Iulian Petcu. Toate drepturile rezervate.
'
'  Marca inregistrata si cod-sursa proprietar. Acest modul si intregul
'  proiect sunt protejate de dreptul de autor. Copierea, distribuirea,
'  publicarea, inchirierea, modificarea, traducerea, decompilarea sau
'  reproducerea, integrala sau partiala, prin orice mijloc, precum si
'  orice folosire fara acordul SCRIS si prealabil al autorului sunt
'  STRICT INTERZISE si se urmaresc civil si penal conform legii.
'  Utilizare permisa doar sub licenta. Vezi fisierul LICENTA.md.
'  Contact pentru licentiere: autorul (Iulian Petcu).
' =====================================================================
Option Explicit

' =====================================================================
'  Notificari (v4.01, doar Windows) - cand o lista de tichete se termina
'  sau se opreste si cand SENTRY MODE pune pauza:
'    - Excel clipeste in bara de jos (FlashWindowEx) pana il deschizi; nu
'      ia focusul, deci SAP ramane in fata;
'    - un mail din Outlook catre tine (Config NotificareMail, adresa din
'      NotificareMailCatre sau a ta din Outlook), ca sa-l vezi pe telefon.
'  O problema (Outlook inchis, adresa necunoscuta) ajunge doar in Log:
'  robotul merge mai departe. Fara ferestre de dialog.
' =====================================================================

Private Type FLASHWINFO
    cbSize As Long
    hwnd As LongPtr
    dwFlags As Long
    uCount As Long
    dwTimeout As Long
End Type

Private Declare PtrSafe Function FlashWindowEx Lib "user32" (ByRef pfwi As FLASHWINFO) As Long

Private Const FLASHW_ALL As Long = &H3          ' titlul si butonul din bara de jos
Private Const FLASHW_TIMERNOFG As Long = &HC    ' pana vine fereastra in fata
Private Const OL_MAIL As Long = 0               ' olMailItem
Private Const MAX_SUBIECT As Long = 200
Private Const MAX_CORP As Long = 20000
Private Const PAS_JURNAL As String = "Notificare"

' Clipeste si (Config NotificareMail = DA) trimite mailul. Nu ridica erori.
Public Sub Anunta(ByVal subiect As String, ByVal corp As String)
    On Error Resume Next
    Clipeste
    If Setari.CfgBoolOptional("NotificareMail", True) Then TrimiteMail subiect, corp
    On Error GoTo 0
End Sub

' Butonul Excel din bara de jos clipeste pana deschizi Excel (fara focus).
Public Sub Clipeste()
    Dim fi As FLASHWINFO

    On Error GoTo Gata
    fi.hwnd = Application.hwnd
    fi.cbSize = LenB(fi)
    fi.dwFlags = FLASHW_ALL Or FLASHW_TIMERNOFG
    fi.uCount = 0
    fi.dwTimeout = 0
    FlashWindowEx fi
Gata:
End Sub

' Meniul Unelte: un mail de proba, ca sa vezi ca ajunge (si daca Outlook cere confirmare la trimitere).
Public Sub Proba()
    Dim catre As String

    On Error GoTo Eroare
    If Not Setari.CfgBoolOptional("NotificareMail", True) Then
        MsgBox "Mailurile de notificare sunt oprite (Config NotificareMail = NU). Excel doar clipeste.", vbInformation, "Robot SAP"
        Exit Sub
    End If
    catre = TrimiteMail("Robot SAP: mail de proba", _
                        "Asa arata notificarile Robot SAP: cand o lista de tichete se termina sau se opreste si cand " & _
                        "SENTRY MODE pune pauza." & vbCrLf & vbCrLf & "Trimis la " & Format$(Now, "dd.mm.yyyy hh:nn") & ".")
    If Len(catre) > 0 Then
        MsgBox "Am trimis mailul de proba catre " & catre & "." & vbCrLf & vbCrLf & _
               "Daca Outlook a cerut confirmare la trimitere, spune-mi: in SENTRY MODE fereastra aceea ar opri robotul.", _
               vbInformation, "Robot SAP"
    Else
        MsgBox "Mailul de proba nu a plecat. Motivul e in Log (Notificare).", vbExclamation, "Robot SAP"
    End If
    Exit Sub
Eroare:
    MsgBox "Mailul de proba nu a plecat: " & Err.Description, vbExclamation, "Robot SAP"
End Sub

' Mailul catre tine. Intoarce adresa la care a plecat ("" = nu a plecat; motivul e in Log).
Private Function TrimiteMail(ByVal subiect As String, ByVal corp As String) As String
    Dim ol As Object, m As Object, rc As Object
    Dim catre As String, motiv As String

    On Error GoTo Esec
    Set ol = CreateObject("Outlook.Application")
    catre = Trim$(Setari.CfgOptional("NotificareMailCatre", ""))
    If Len(catre) = 0 Then catre = AdresaMea(ol)
    If Len(catre) = 0 Then
        Err.Raise ERR_CONFIG, "Notificari", "nu stiu adresa ta din Outlook; completeaza Config NotificareMailCatre"
    End If
    Set m = ol.CreateItem(OL_MAIL)
    m.Subject = Left$(subiect, MAX_SUBIECT)
    m.Body = Left$(corp, MAX_CORP)
    Set rc = m.Recipients.Add(catre)
    If Not rc.Resolve Then Err.Raise ERR_CONFIG, "Notificari", "Outlook nu gaseste adresa '" & catre & "'"
    m.Send
    Jurnal.Scrie PAS_JURNAL, "mail trimis catre " & catre & ": " & Left$(subiect, MAX_SUBIECT)
    TrimiteMail = catre
    Exit Function
Esec:
    motiv = Err.Description                     ' inainte de Jurnal.Scrie, care poate goli Err
    On Error Resume Next
    Jurnal.Scrie PAS_JURNAL, "mailul de notificare nu a plecat (" & motiv & "); Excel clipeste in bara de jos"
End Function

' Adresa ta din Outlook: cea SMTP a contului Exchange, altfel adresa contului curent.
Private Function AdresaMea(ByVal ol As Object) As String
    Dim ns As Object, ex As Object
    Dim s As String

    On Error Resume Next
    Set ns = ol.GetNamespace("MAPI")
    Set ex = ns.CurrentUser.AddressEntry.GetExchangeUser
    If Not ex Is Nothing Then s = ex.PrimarySmtpAddress
    If Len(s) = 0 Then s = ns.CurrentUser.Address
    Err.Clear
    On Error GoTo 0
    AdresaMea = Trim$(s)
End Function
