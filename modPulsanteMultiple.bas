Attribute VB_Name = "modPulsanteMultiple"
Option Explicit

'=============================================================================
' Modulo  : modPulsanteMultiple  (macro "una tantum", rieseguibile)
' Macro   : AggiungiPulsanteTimbratureMultiple
'
' Aggiunge in ognuno dei 12 fogli mensili il pulsante "Timbrature multiple"
' (macro TimbratureMultiple di Modulo1), nella riga 1 a destra del pulsante
' "Esporta PDF". Se il pulsante esiste gia' viene ricreato (nessun doppione).
' Dopo l'uso il modulo puo' essere rimosso.
'=============================================================================

Public Sub AggiungiPulsanteTimbratureMultiple()
    Dim vMesi As Variant, v As Variant
    Dim ws As Worksheet, b As Object, bRif As Object
    Dim i As Long, nFogli As Long
    Dim dLeft As Double, dTop As Double, dHeight As Double
    Dim eraProtetto As Boolean
    Dim lErrNum As Long, sErrDesc As String, sFoglioErr As String

    vMesi = Array("Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno", _
                  "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre")

    On Error GoTo GestioneErrori
    For Each v In vMesi
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(v))
        On Error GoTo GestioneErrori
        If Not ws Is Nothing Then
            sFoglioErr = ws.Name
            eraProtetto = ws.ProtectContents
            If eraProtetto Then ws.Unprotect

            ' tolgo un eventuale pulsante creato in precedenza e trovo
            ' il pulsante "Esporta PDF" come riferimento per la posizione
            Set bRif = Nothing
            For i = ws.Buttons.Count To 1 Step -1
                Set b = ws.Buttons(i)
                If InStr(1, b.OnAction, "TimbratureMultiple", vbTextCompare) > 0 Then
                    b.Delete
                ElseIf InStr(1, b.OnAction, "EsportaMeseInPDF", vbTextCompare) > 0 Then
                    Set bRif = b
                End If
            Next i

            If Not bRif Is Nothing Then
                dLeft = bRif.Left + bRif.Width + 12
                dTop = bRif.Top
                dHeight = bRif.Height
            Else
                dLeft = ws.Range("I1").Left
                dTop = ws.Range("I1").Top + 2
                dHeight = 24
            End If

            Set b = ws.Buttons.Add(dLeft, dTop, 150, dHeight)
            b.Caption = "Timbrature multiple"
            b.OnAction = "TimbratureMultiple"
            b.Placement = xlMove
            b.PrintObject = False

            If eraProtetto Then ws.Protect
            eraProtetto = False
            nFogli = nFogli + 1
        End If
    Next v
    sFoglioErr = ""

Uscita:
    On Error Resume Next
    If eraProtetto Then ws.Protect
    On Error GoTo 0
    If lErrNum <> 0 Then
        MsgBox "Errore " & lErrNum & ": " & sErrDesc & _
               IIf(Len(sFoglioErr) > 0, vbCrLf & "Foglio: " & sFoglioErr, ""), _
               vbCritical, "Pulsante Timbrature multiple"
    Else
        MsgBox "Pulsante 'Timbrature multiple' aggiunto in " & nFogli & " fogli mensili." & vbCrLf & _
               "Salva il file.", vbInformation, "Pulsante Timbrature multiple"
    End If
    Exit Sub

GestioneErrori:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    Resume Uscita
End Sub
