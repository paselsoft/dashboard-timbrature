Attribute VB_Name = "modMesiVerificati"
Option Explicit

'=============================================================================
' Modulo  : modMesiVerificati  (macro "una tantum", rieseguibile)
' Macro   : AggiungiMesiVerificati
'
' Dashboard, riga 3:  "Mesi verificati:"  es. "1 su 11"
'   - quanti mesi hanno la verifica con il cartellino a "OK" (riepilogo Q27)
'     su quanti mesi dell'anno sono gia' conclusi;
'   - arancione finche' ne mancano, verde quando sono tutti verificati.
' Nei mesi: cella T17 (invisibile) = 1 se la verifica e' "OK".
' Celle di appoggio invisibili in Dashboard: J3 (verificati), K3 (conclusi).
' Va eseguita una volta in OGNI file. Dopo l'uso il modulo puo' essere rimosso.
'=============================================================================

Private Const COL_ARANCIO_FONDO As Long = 10284031   ' RGB(255,235,156)
Private Const COL_ARANCIO_TESTO As Long = 22428      ' RGB(156,87,0)
Private Const COL_VERDE_FONDO As Long = 13561798     ' RGB(198,239,206)
Private Const COL_VERDE_TESTO As Long = 24832        ' RGB(0,97,0)

Private Const F_T17 As String = "=IF($Q$27=""OK"",1,0)"
Private Const F_J3 As String = "=SUM(Gennaio:Dicembre!$T$17)"
Private Const F_K3 As String = "=IF($A$1<YEAR(TODAY()),12,IF($A$1=YEAR(TODAY()),MONTH(TODAY())-1,0))"
Private Const F_I3 As String = "=J3&"" su ""&K3"
Private Const R_ARANCIO As String = "=$J$3<$K$3"
Private Const R_VERDE As String = "=AND($K$3>0,$J$3>=$K$3)"

Public Sub AggiungiMesiVerificati()
    Dim vMesi As Variant, v As Variant
    Dim wsDash As Worksheet, wsImp As Worksheet, ws As Worksheet
    Dim shIniziale As Object
    Dim sArancio As String, sVerde As String
    Dim eraProtetto As Boolean
    Dim bScreenUpd As Boolean, bEvents As Boolean
    Dim lErrNum As Long, sErrDesc As String, sFoglioErr As String

    vMesi = Array("Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno", _
                  "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre")
    Set wsDash = ThisWorkbook.Worksheets("Dashboard")
    Set wsImp = ThisWorkbook.Worksheets("Impostazioni")
    Set shIniziale = ActiveSheet
    bScreenUpd = Application.ScreenUpdating
    bEvents = Application.EnableEvents

    On Error GoTo GestioneErrori
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' regole di colore nella lingua di Excel (cella di appoggio Impostazioni!F2)
    Set ws = wsImp
    sFoglioErr = wsImp.Name
    eraProtetto = wsImp.ProtectContents
    If eraProtetto Then wsImp.Unprotect
    sArancio = FormulaLocale(wsImp, R_ARANCIO)
    sVerde = FormulaLocale(wsImp, R_VERDE)
    If eraProtetto Then wsImp.Protect
    eraProtetto = False

    ' mesi: T17 = 1 se la verifica con il cartellino e' "OK"
    For Each v In vMesi
        Set ws = ThisWorkbook.Worksheets(CStr(v))
        sFoglioErr = ws.Name
        eraProtetto = ws.ProtectContents
        If eraProtetto Then ws.Unprotect
        ws.Range("T17").Formula = F_T17
        ws.Range("T17").NumberFormat = ";;;"
        If eraProtetto Then ws.Protect
        eraProtetto = False
    Next v

    ' Dashboard: H3 / I3 e celle di appoggio J3 / K3
    Set ws = wsDash
    sFoglioErr = wsDash.Name
    eraProtetto = wsDash.ProtectContents
    If eraProtetto Then wsDash.Unprotect
    wsDash.Activate
    With wsDash.Range("H3")
        .Value = "Mesi verificati:"
        .Font.Bold = True
        .HorizontalAlignment = xlRight
    End With
    wsDash.Range("J3").Formula = F_J3
    wsDash.Range("K3").Formula = F_K3
    wsDash.Range("J3:K3").NumberFormat = ";;;"
    With wsDash.Range("I3")
        .Formula = F_I3
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
    End With
    ImpostaRegola wsDash.Range("I3"), sArancio, COL_ARANCIO_FONDO, COL_ARANCIO_TESTO
    ImpostaRegola wsDash.Range("I3"), sVerde, COL_VERDE_FONDO, COL_VERDE_TESTO
    wsDash.Range("A1").Select
    If eraProtetto Then wsDash.Protect
    eraProtetto = False
    sFoglioErr = ""

Uscita:
    On Error Resume Next
    If eraProtetto Then ws.Protect
    If Not shIniziale Is Nothing Then shIniziale.Activate
    Application.EnableEvents = bEvents
    Application.ScreenUpdating = bScreenUpd
    On Error GoTo 0
    If lErrNum <> 0 Then
        MsgBox "Errore " & lErrNum & ": " & sErrDesc & _
               IIf(Len(sFoglioErr) > 0, vbCrLf & "Foglio: " & sFoglioErr, ""), _
               vbCritical, "Mesi verificati"
    Else
        MsgBox "Aggiunto in Dashboard: Mesi verificati = " & wsDash.Range("I3").Text & vbCrLf & _
               "Salva il file.", vbInformation, "Mesi verificati"
    End If
    Exit Sub

GestioneErrori:
    lErrNum = Err.Number
    sErrDesc = Err.Description
    Resume Uscita
End Sub


Private Sub ImpostaRegola(ByVal rng As Range, ByVal sFormula As String, _
                          ByVal lFondo As Long, ByVal lTesto As Long)
    Dim i As Long
    Dim fcs As FormatConditions
    Dim sF As String, sA As String
    rng.Cells(1, 1).Select
    Set fcs = rng.FormatConditions
    For i = fcs.Count To 1 Step -1
        sF = "": sA = ""
        On Error Resume Next
        sA = fcs(i).AppliesTo.Address
        sF = fcs(i).Formula1
        On Error GoTo 0
        If StrComp(sA, rng.Address, vbTextCompare) = 0 And _
           StrComp(Replace(sF, " ", ""), Replace(sFormula, " ", ""), vbTextCompare) = 0 Then
            fcs(i).Delete
        End If
    Next i
    With rng.FormatConditions.Add(Type:=xlExpression, Formula1:=sFormula)
        .Interior.Color = lFondo
        .Font.Color = lTesto
        .Font.Bold = True
        .StopIfTrue = False
    End With
End Sub


Private Function FormulaLocale(ByVal ws As Worksheet, ByVal sFormula As String) As String
    Dim c As Range
    Set c = ws.Range("F2")
    If Len(c.Formula) > 0 Then
        Err.Raise vbObjectError + 1000, , "La cella Impostazioni!F2 deve essere vuota."
    End If
    c.Formula = sFormula
    FormulaLocale = c.FormulaLocal
    c.ClearContents
End Function
