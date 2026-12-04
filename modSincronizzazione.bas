Attribute VB_Name = "modSincronizzazione"
Option Explicit

'=============================================================================
' Modulo  : modSincronizzazione
' Aiuti per usare lo stesso file su piu' computer (ufficio e casa) tramite
' Dropbox, anche quando in ufficio il file si scarica e si ricarica dal sito.
'
'   RegistraSalvataggio -> (Workbook_BeforeSave) ricorda nel file su quale
'                          computer e quando e' stato salvato l'ultima volta;
'                          in Dashboard (H2:I2) si legge "Ultimo salvataggio:
'                          NOME-PC, 03/12/2026 17:42".
'   SegnaSalvataggio    -> (Workbook_AfterSave) annota che in questa sessione
'                          il file e' stato salvato.
'   PromemoriaDropbox   -> (Workbook_BeforeClose) se il file e' stato salvato e
'                          NON si trova in una cartella sincronizzata da Dropbox,
'                          ricorda di caricarlo sul sito e, a richiesta, apre la
'                          cartella del file e il sito di Dropbox.
'   AvvioSincronizzazione -> (all'apertura, da ControlliAvvio) crea la cella in
'                          Dashboard se manca e avvisa se nella cartella c'e'
'                          una "copia in conflitto" creata da Dropbox.
'=============================================================================

' True = alla chiusura ricorda di caricare il file su Dropbox (vedi sopra)
Public Const PROMEMORIA_DROPBOX_ATTIVO As Boolean = True

Private Const NOME_SALVATAGGIO As String = "mpUltimoSalvataggio"
Private mSalvatoInSessione As Boolean


'-----------------------------------------------------------------------------
' Prima di ogni salvataggio: computer, utente e ora nel nome nascosto
'-----------------------------------------------------------------------------
Public Sub RegistraSalvataggio()
    ' (nota: non usare "sPC" come nome: Spc e' una parola riservata di VBA)
    Dim sComputer As String
    On Error Resume Next
    sComputer = Environ$("COMPUTERNAME")
    If Len(sComputer) = 0 Then sComputer = Application.UserName
    ThisWorkbook.Names(NOME_SALVATAGGIO).Delete
    ThisWorkbook.Names.Add Name:=NOME_SALVATAGGIO, _
        RefersTo:="=""" & Replace(sComputer, """", "") & ", " & Format$(Now, "dd/mm/yyyy hh:nn") & """", _
        Visible:=False
End Sub


Public Sub SegnaSalvataggio()
    mSalvatoInSessione = True
End Sub


'-----------------------------------------------------------------------------
' Alla chiusura: promemoria per caricare il file su Dropbox
'-----------------------------------------------------------------------------
Public Sub PromemoriaDropbox()
    On Error Resume Next
    Application.StatusBar = False         ' toglie il messaggio della copia di sicurezza
    If Not PROMEMORIA_DROPBOX_ATTIVO Then Exit Sub
    If Not mSalvatoInSessione Then Exit Sub
    ' file gia' in una cartella sincronizzata da Dropbox: ci pensa l'app
    If InStr(1, ThisWorkbook.FullName, "Dropbox", vbTextCompare) > 0 Then Exit Sub

    If MsgBox("Hai salvato delle modifiche a questo file." & vbCrLf & vbCrLf & _
              "Ricordati di caricarlo su Dropbox, cosi' a casa trovi la versione aggiornata:" & vbCrLf & _
              "  " & ThisWorkbook.Name & vbCrLf & vbCrLf & _
              "Aprire ora la cartella del file e il sito di Dropbox?" & vbCrLf & _
              "(basta trascinare il file nella pagina di Dropbox)", _
              vbQuestion + vbYesNo, "Promemoria Dropbox") = vbYes Then
        Shell "explorer.exe /select,""" & ThisWorkbook.FullName & """", vbNormalFocus
        ThisWorkbook.FollowHyperlink "https://www.dropbox.com/home"
    End If
End Sub


'-----------------------------------------------------------------------------
' All'apertura: cella "Ultimo salvataggio" in Dashboard e copie in conflitto
'-----------------------------------------------------------------------------
Public Sub AvvioSincronizzazione()
    On Error Resume Next
    AssicuraCellaUltimoSalvataggio
    AvvisaCopieInConflitto
End Sub


' Crea (una volta sola) H2:I2 in Dashboard: "Ultimo salvataggio:" e il valore
Private Sub AssicuraCellaUltimoSalvataggio()
    Dim ws As Worksheet, eraProtetto As Boolean
    On Error GoTo Fine
    If ThisWorkbook.ReadOnly Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("Dashboard")
    If CStr(ws.Range("H2").Value) = "Ultimo salvataggio:" Then Exit Sub
    If Len(CStr(ws.Range("H2").Formula)) > 0 Or Len(CStr(ws.Range("I2").Formula)) > 0 Then Exit Sub

    eraProtetto = ws.ProtectContents
    If eraProtetto Then ws.Unprotect
    With ws.Range("H2")
        .Value = "Ultimo salvataggio:"
        .Font.Bold = True
        .HorizontalAlignment = xlRight
    End With
    With ws.Range("I2")
        .Formula = "=IFERROR(" & NOME_SALVATAGGIO & ","""")"
        .HorizontalAlignment = xlLeft
        .Font.Italic = True
    End With
    If eraProtetto Then ws.Protect
    If Len(ValoreNome(NOME_SALVATAGGIO)) = 0 Then RegistraSalvataggio
Fine:
End Sub


' Dropbox, quando lo stesso file viene modificato in due posti, crea una
' copia con "copia in conflitto" / "conflicted copy" nel nome
Private Sub AvvisaCopieInConflitto()
    Dim sCartella As String, sBase As String, sFile As String, sElenco As String
    Dim vModelli As Variant, v As Variant
    On Error Resume Next
    If Len(ThisWorkbook.Path) = 0 Then Exit Sub
    If LCase$(Left$(ThisWorkbook.Path, 4)) = "http" Then Exit Sub
    sCartella = ThisWorkbook.Path & Application.PathSeparator
    sBase = Left$(ThisWorkbook.Name, InStrRev(ThisWorkbook.Name, ".") - 1)
    vModelli = Array("*conflitto*", "*conflicted*", "*conflict*")
    For Each v In vModelli
        sFile = Dir$(sCartella & sBase & CStr(v))
        Do While Len(sFile) > 0
            If InStr(1, sElenco, sFile, vbTextCompare) = 0 Then sElenco = sElenco & vbCrLf & "  - " & sFile
            sFile = Dir$
        Loop
    Next v
    If Len(sElenco) > 0 Then
        MsgBox "Attenzione: nella cartella del file ci sono copie in conflitto create da Dropbox:" & _
               sElenco & vbCrLf & vbCrLf & _
               "Succede quando il file viene modificato su due computer prima che Dropbox abbia " & _
               "sincronizzato. Confronta le copie, tieni quella giusta e cancella le altre.", _
               vbExclamation, "Copie in conflitto"
    End If
End Sub


Private Function ValoreNome(ByVal nome As String) As String
    Dim v As String
    On Error Resume Next
    v = ThisWorkbook.Names(nome).RefersTo
    If Len(v) > 0 Then ValoreNome = Replace(Mid$(v, 3, Len(v) - 3), """""", """")
End Function
