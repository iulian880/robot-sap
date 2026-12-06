Attribute VB_Name = "PtPasi"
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
'  PtPasi - formularele manuale PT cu mai multe materiale (v3.63): PlanPozitii
'  repeta pasii pozitiei (Overview, Item Data) pentru materialele 2..n.
' =====================================================================

' Coloanele suplimentare exista doar in planul din memorie.
Public Const P_RAND_SURSA As Long = 11
Public Const P_POZITIE_PT As Long = 12

' Repeta introducerea pozitiei din Overview si apoi detaliile din Item Data.
' Randurile foii raman editabile ca in fluxul pentru un singur material.
Public Function PlanPozitii(ByRef pasi As Variant, ByVal nrPozitii As Long) As Variant
    Dim primulMaterial As Long, deschide As Long, textFactura As Long, salvare As Long
    Dim r As Long, ultim As Long, poz As Long, dst As Long, n As Long
    Dim act As String, val As String
    Dim plan() As Variant

    If nrPozitii < 2 Then Exit Function
    ultim = UBound(pasi, 1)
    For r = 1 To ultim
        act = UCase$(Trim$(CStr(pasi(r, P_ACT))))
        val = UCase$(Trim$(CStr(pasi(r, P_VAL))))
        If primulMaterial = 0 Then
            If act = "TEXT" And InStr(val, "{F:SNR-NR. [1]") > 0 Then primulMaterial = r
        ElseIf deschide = 0 Then
            If act = "TASTE" And val = "UP F2" Then deschide = r
        ElseIf textFactura = 0 Then
            If act = "TASTE" And val = "CTRL+TAB*5 RIGHT*3 ENTER" Then textFactura = r
        ElseIf UCase$(Trim$(CStr(pasi(r, P_CREEAZA)))) = "COMANDA" Then
            salvare = r
            Exit For
        End If
    Next r
    If salvare = 0 Or textFactura <= deschide + 1 Then Exit Function
    For r = primulMaterial To salvare - 1
        If Len(Trim$(CStr(pasi(r, P_CREEAZA)))) > 0 Then Exit Function
    Next r

    n = ultim + (nrPozitii - 1) * (textFactura - primulMaterial + 1)
    ReDim plan(1 To n, 1 To P_POZITIE_PT)
    AdaugaPasi plan, dst, pasi, 1, primulMaterial - 1
    For poz = 1 To nrPozitii
        AdaugaPasi plan, dst, pasi, primulMaterial, deschide - 1, poz
    Next poz
    AdaugaPasi plan, dst, pasi, deschide, deschide, 1
    plan(dst, P_VAL) = RepetaTasta("UP", nrPozitii) & " F2"
    For poz = 1 To nrPozitii
        If poz > 1 Then
            ' F3 revine la tabel; CTRL+HOME fixeaza primul rand inainte de selectarea pozitiei.
            AdaugaPasi plan, dst, pasi, deschide + 1, deschide + 1, poz
            plan(dst, P_VAL) = "F3"
            AdaugaPasi plan, dst, pasi, deschide, deschide, poz
            plan(dst, P_VAL) = "CTRL+HOME " & RepetaTasta("DOWN", poz - 1) & " F2"
        End If
        AdaugaPasi plan, dst, pasi, deschide + 1, textFactura - 1, poz
        If poz = 1 Then
            AdaugaPasi plan, dst, pasi, textFactura, salvare - 1, poz
        End If
    Next poz
    AdaugaPasi plan, dst, pasi, salvare, ultim
    PlanPozitii = plan
End Function

Private Sub AdaugaPasi(ByRef plan() As Variant, ByRef dst As Long, ByRef pasi As Variant, _
                       ByVal primul As Long, ByVal ultim As Long, Optional ByVal poz As Long = 0)
    Dim r As Long, c As Long, camp As Variant
    Dim val As String

    For r = primul To ultim
        dst = dst + 1
        For c = 1 To NR_COL_PASI
            plan(dst, c) = pasi(r, c)
        Next c
        If Len(Trim$(CStr(pasi(r, P_NR)))) > 0 Then plan(dst, P_NR) = dst
        plan(dst, P_RAND_SURSA) = r
        plan(dst, P_POZITIE_PT) = poz
        If poz > 1 Then
            val = CStr(plan(dst, P_VAL))
            If UCase$(Trim$(CStr(plan(dst, P_ACT)))) = "TASTE" And _
               UCase$(Trim$(val)) = "CTRL+TAB*5 RIGHT*2 ENTER" Then
                If poz = 2 Then
                    val = "CTRL+TAB*5 LEFT*5 ENTER"  ' Texts -> Shipping
                Else
                    ' Din Conditions, primele taste duc la Billing. Inca un LEFT selecteaza Shipping.
                    val = "CTRL+TAB*6 LEFT*2 LEFT ENTER"
                End If
            End If
            For Each camp In Array("SNR-Nr.", "Menge", "Preis pro ME", "Beschreibung der Position")
                val = Replace(val, "{F:" & camp & " [1]", "{F:" & camp & " [" & poz & "]", 1, -1, vbTextCompare)
            Next camp
            plan(dst, P_VAL) = val
        End If
    Next r
End Sub

Private Function RepetaTasta(ByVal tasta As String, ByVal n As Long) As String
    Dim sir As String

    Do While n > 200
        sir = sir & tasta & "*200 "
        n = n - 200
    Loop
    If n > 0 Then sir = sir & tasta & IIf(n > 1, "*" & n, "")
    RepetaTasta = sir
End Function
