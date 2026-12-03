Attribute VB_Name = "modAggiornamento"
Option Explicit

' ============================================================================
' AGGIORNAMENTO AUTOMATICO DELLE MACRO DA GITHUB (Dashboard Timbrature)
' (adattato dal file delle prenotazioni: stesso funzionamento)
'   ControlliAvvio         -> lanciata da Workbook_Open: avvia il controllo
'   ControllaAggiornamenti -> all'apertura (lanciata da ControlliAvvio): se su GitHub
'                             c'e' una versione nuova, chiede se installarla
'   AggiornaMacro          -> Alt+F8: controllo manuale (dice anche "gia' aggiornato")
'   ReinstallaMacro        -> Alt+F8: reinstalla la versione pubblicata anche se e' la stessa
'                             (per riparare il codice o per provare la finestra)
'
' Su GitHub il file AGGIORNAMENTO.txt elenca la versione pubblicata e i file:
'   versione=01/12/2026
'   note=...
'   modulo=Home.bas                         (il nome del modulo e' in Attribute VB_Name)
'   finestra=frmRicerca|frmRicerca_codice.txt
'   cartella=QuestaCartellaDiLavoro_codice.txt
' Aggiorna SOLO il codice delle macro: dati, formule e formati dei fogli restano
' come sono.
' Come funziona: dopo la conferma questo modulo crea una cartella di lavoro temporanea
' NASCOSTA con una finestra "Aggiornamento macro" e le passa il lavoro, poi finisce.
' La finestra (con elenco dei passaggi e barra di avanzamento) scarica e controlla tutti
' i file (se uno manca non cambia niente), fa la copia di backup, sostituisce il codice
' quando nessuna macro di questo file e' piu' in esecuzione, salva e - con "Riapri il
' file" - chiude e riapre questo file con le macro nuove. Se qualcosa va storto non salva:
' riaprendo torna la versione di prima. Il registro resta nella cartella dei backup.
' Requisito: File > Opzioni > Centro protezione > Impostazioni macro >
' "Considera attendibile l'accesso al modello a oggetti dei progetti VBA".
' Richiede modVersione (VERSIONE_MACRO).
' ============================================================================

Private Const URL_BASE As String = "https://raw.githubusercontent.com/paselsoft/dashboard-timbrature/claude/eager-keller-wuajzy/"
' True = all'apertura controlla se ci sono macro nuove (False = solo a mano: Alt+F8 > AggiornaMacro)
Private Const CONTROLLA_ALL_APERTURA As Boolean = True
Private Const FILE_ELENCO As String = "AGGIORNAMENTO.txt"
Private Const NOME_INSTALLATA As String = "mpVersioneInstallata"    ' nome nascosto: ultima versione installata da qui
Private Const NOME_RIMANDATO As String = "mpAggiornamentoRimandato" ' nome nascosto: "giorno|versione" rimandata con No
Private Const TITOLO As String = "Aggiornamento macro"

' ---------------------------------------------------------------- avvio
' Lanciata da Workbook_Open (con un attimo di ritardo, a file gia' visibile)
Public Sub ControlliAvvio()
    On Error Resume Next
    ' aiuti per ufficio/casa (modSincronizzazione): cella "Ultimo salvataggio"
    ' in Dashboard e avviso delle copie in conflitto di Dropbox
    Application.Run "'" & ThisWorkbook.Name & "'!AvvioSincronizzazione"
    Err.Clear
    ControllaAggiornamenti
End Sub

' All'apertura: silenziosa se non c'e' niente di nuovo o se manca la rete
Public Sub ControllaAggiornamenti()
    On Error Resume Next
    If ThisWorkbook.ReadOnly Then Exit Sub
    If Not CONTROLLA_ALL_APERTURA Then Exit Sub
    If Application.OperatingSystem Like "*Mac*" Then Exit Sub
    verifica False, False
End Sub

' Alt+F8: controllo manuale
Public Sub AggiornaMacro()
    If ThisWorkbook.ReadOnly Then
        MsgBox "Il file e' aperto in sola lettura: l'aggiornamento non si puo' salvare.", vbExclamation, TITOLO
        Exit Sub
    End If
    verifica True, False
End Sub

' Alt+F8: reinstalla la versione pubblicata anche se coincide con quella installata
Public Sub ReinstallaMacro()
    If ThisWorkbook.ReadOnly Then
        MsgBox "Il file e' aperto in sola lettura: l'aggiornamento non si puo' salvare.", vbExclamation, TITOLO
        Exit Sub
    End If
    verifica True, True
End Sub

' ---------------------------------------------------------------- controllo
Private Sub verifica(ByVal manuale As Boolean, ByVal forza As Boolean)
    Dim testo As String, Errore As String, versione As String, note As String, installata As String

    If Not AccessoVBA() Then
        If manuale Then MsgBox "Excel non consente alle macro di aggiornare le macro." & vbLf & vbLf & _
            "Si attiva in: File > Opzioni > Centro protezione > Impostazioni Centro protezione > Impostazioni macro >" & vbLf & _
            """Considera attendibile l'accesso al modello a oggetti dei progetti VBA"".", vbExclamation, TITOLO
        Exit Sub
    End If

    testo = Scarica(URL_BASE & FILE_ELENCO, Errore)
    If Len(Errore) > 0 Then
        If manuale Then MsgBox "Non riesco a leggere gli aggiornamenti da GitHub:" & vbLf & Errore, vbExclamation, TITOLO
        Exit Sub
    End If
    LeggiIntestazione testo, versione, note
    If Len(versione) = 0 Then
        If manuale Then MsgBox "L'elenco degli aggiornamenti su GitHub non e' valido.", vbExclamation, TITOLO
        Exit Sub
    End If

    installata = VersioneInstallata()
    If forza Then
        If MsgBox("Reinstallo le macro della versione pubblicata (" & versione & ")?" & vbLf & _
                  "Versione installata: " & installata & vbLf & vbLf & _
                  "Prima viene fatta una copia di backup del file.", vbQuestion + vbYesNo, TITOLO) = vbNo Then Exit Sub
    Else
        If versione = installata Then
            If manuale Then MsgBox "Le macro sono gia' aggiornate (versione " & installata & ").", vbInformation, TITOLO
            Exit Sub
        End If
        If Not manuale And ValoreNome(NOME_RIMANDATO) = Format$(Date, "yyyy-mm-dd") & "|" & versione Then Exit Sub
        If MsgBox("E' disponibile una nuova versione delle macro." & vbLf & vbLf & _
                  "Installata:  " & installata & vbLf & _
                  "Nuova:        " & versione & vbLf & vbLf & _
                  IIf(Len(note) > 0, note & vbLf & vbLf, "") & _
                  "Aggiorno adesso? Prima viene fatta una copia di backup del file." & vbLf & _
                  "(No = te lo richiede domani)", vbQuestion + vbYesNo, TITOLO) = vbNo Then
            ScriviNome NOME_RIMANDATO, Format$(Date, "yyyy-mm-dd") & "|" & versione
            Exit Sub
        End If
    End If

    AvviaFinestra versione, installata
End Sub

' Crea la cartella di lavoro temporanea nascosta con la finestra e le passa il lavoro
Private Sub AvviaFinestra(ByVal versione As String, ByVal installata As String)
    Dim wb As Workbook, ws As Worksheet, comp As Object, cartella As String, base As String, ext As String, ora As String

    On Error GoTo Errore
    ' percorsi della copia di backup e del registro
    cartella = ThisWorkbook.Path & Application.PathSeparator & "Backup"
    If Right$(cartella, 1) = Application.PathSeparator Then cartella = Left$(cartella, Len(cartella) - 1)
    If Len(Dir$(cartella, vbDirectory)) = 0 Then MkDir cartella
    base = ThisWorkbook.Name
    ext = Mid$(base, InStrRev(base, "."))
    base = Left$(base, InStrRev(base, ".") - 1)
    ora = Format$(Now, "yyyy-mm-dd_hhnn")

    Application.ScreenUpdating = False
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Range("A1:A6").NumberFormat = "@"
    ws.Range("A1").Value = ThisWorkbook.Name
    ws.Range("A2").Value = URL_BASE
    ws.Range("A3").Value = versione
    ws.Range("A4").Value = installata
    ws.Range("A5").Value = cartella & Application.PathSeparator & base & "_PRIMA_AGGIORNAMENTO_" & ora & ext
    ws.Range("A6").Value = cartella & Application.PathSeparator & "Registro_aggiornamento_" & ora & ".txt"

    Set comp = wb.VBProject.VBComponents.Add(1)
    comp.Name = "modAvvia"
    ScriviCodice comp, CodiceModulo()
    Set comp = wb.VBProject.VBComponents.Add(3)
    comp.Name = "frmAgg"
    ScriviCodice comp, CodiceFinestra()

    wb.Windows(1).Visible = False                       ' la cartella temporanea non si vede: si vede solo la finestra
    wb.Saved = True
    ThisWorkbook.Activate
    Application.ScreenUpdating = True
    Application.OnTime Now + TimeSerial(0, 0, 1), "'" & wb.Name & "'!Avvia"
    Exit Sub
Errore:
    Application.ScreenUpdating = True
    MsgBox "Non riesco a preparare l'aggiornamento: " & Err.Description & vbLf & "Non e' stato cambiato niente.", vbExclamation, TITOLO
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
End Sub

Private Sub ScriviCodice(comp As Object, ByVal testo As String)
    With comp.CodeModule
        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
        .AddFromString testo
    End With
End Sub

' ---------------------------------------------------------------- utilita'
Private Sub LeggiIntestazione(ByVal testo As String, ByRef versione As String, ByRef note As String)
    Dim riga As Variant, p As Long
    testo = Replace(Replace(testo, vbCrLf, vbLf), vbCr, vbLf)
    For Each riga In Split(testo, vbLf)
        riga = Trim$(riga)
        p = InStr(riga, "=")
        If p > 1 And Left$(riga, 1) <> "#" Then
            Select Case LCase$(Trim$(Left$(riga, p - 1)))
                Case "versione": versione = Trim$(Mid$(riga, p + 1))
                Case "note": note = Trim$(Mid$(riga, p + 1))
            End Select
        End If
    Next riga
End Sub

Private Function VersioneInstallata() As String
    VersioneInstallata = ValoreNome(NOME_INSTALLATA)
    If Len(VersioneInstallata) = 0 Then VersioneInstallata = VERSIONE_MACRO
End Function

Private Function AccessoVBA() As Boolean
    Dim n As Long
    On Error Resume Next
    n = ThisWorkbook.VBProject.VBComponents.Count
    AccessoVBA = (Err.Number = 0)
End Function

' GET di un indirizzo (senza cache), al massimo 15 secondi per tentativo (niente blocchi se la rete non va):
' prima con le impostazioni di rete di Windows (proxy dell'ufficio), poi con WinHTTP
Private Function Scarica(ByVal url As String, ByRef Errore As String) As String
    Dim http As Object, tentativo As Long, inizio As Single
    url = url & "?t=" & Format$(Now, "yyyymmddhhnnss")
    For tentativo = 1 To 2
        Errore = ""
        Set http = Nothing
        On Error Resume Next
        If tentativo = 1 Then
            Set http = CreateObject("MSXML2.XMLHTTP.6.0")
            http.Open "GET", url, True
            http.setRequestHeader "Cache-Control", "no-cache"
            http.send
            inizio = Timer
            Do While http.readyState <> 4 And Err.Number = 0
                DoEvents
                If Abs(Timer - inizio) > 15 Then
                    http.abort
                    Err.Raise vbObjectError + 1, , "tempo scaduto"
                End If
            Loop
        Else
            Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
            http.SetTimeouts 5000, 5000, 15000, 15000
            http.Open "GET", url, False
            http.setRequestHeader "Cache-Control", "no-cache"
            http.send
        End If
        If Err.Number <> 0 Then
            Errore = Err.Description
        ElseIf http.Status <> 200 Then
            Errore = "risposta " & http.Status
        Else
            Scarica = http.responseText
            Exit Function
        End If
        On Error GoTo 0
    Next tentativo
End Function

Private Function ValoreNome(ByVal nome As String) As String
    Dim v As String
    On Error Resume Next
    v = ThisWorkbook.Names(nome).RefersTo
    If Len(v) > 0 Then ValoreNome = Replace(Mid$(v, 3, Len(v) - 3), """""", """")   ' ="testo"
End Function

Private Sub ScriviNome(ByVal nome As String, ByVal valore As String)
    On Error Resume Next
    ThisWorkbook.Names(nome).Delete
    ThisWorkbook.Names.Add Name:=nome, RefersTo:="=""" & valore & """", Visible:=False
End Sub

' ---------------------------------------------------------------- codice della cartella temporanea
' (generato: modulo che apre la finestra e codice della finestra "Aggiornamento macro")
Private Function CodiceModulo() As String
    Dim s As String
    r s, "Option Explicit"
    r s, "' Cartella di lavoro temporanea (nascosta) dell'aggiornamento macro: apre la finestra."
    r s, "Public Sub Avvia()"
    r s, "    frmAgg.Show"
    r s, "End Sub"
    r s, ""
    CodiceModulo = s
End Function

Private Function CodiceFinestra() As String
    Dim s As String
    r s, "Option Explicit"
    r s, ""
    r s, "' Finestra ""Aggiornamento macro"": scarica i file, fa la copia di backup e sostituisce il codice"
    r s, "' nel file delle timbrature mentre nessuna sua macro e' in esecuzione. Alla fine riapre il file."
    r s, "' I dati arrivano dal foglio nascosto di questa cartella di lavoro temporanea:"
    r s, "' A1 nome del file, A2 indirizzo GitHub, A3 nuova versione, A4 versione installata,"
    r s, "' A5 percorso della copia di backup, A6 percorso del registro."
    r s, ""
    r s, "Private WithEvents btnFine As MSForms.CommandButton"
    r s, "Private lstLog As MSForms.ListBox"
    r s, "Private lblStato As MSForms.Label"
    r s, "Private lblBarra As MSForms.Label"
    r s, "Private wbQ As Workbook"
    r s, "Private mAvviato As Boolean, mInCorso As Boolean, mCambiato As Boolean, mRiuscito As Boolean"
    r s, "Private mRegistro As String, mRegistroTesto As String"
    r s, ""
    r s, "Private Const BLU As Long = 7949855          ' RGB(31, 78, 121)"
    r s, "Private Const BLU_TESTO As Long = 6044182    ' RGB(22, 58, 92)"
    r s, "Private Const GRIGIO As Long = 7562587        ' RGB(91, 101, 115)"
    r s, "Private Const LARGHEZZA_BARRA As Single = 444"
    r s, ""
    r s, "Private Sub UserForm_Initialize()"
    r s, "    Dim ws As Worksheet, lb As MSForms.Label"
    r s, "    Set ws = ThisWorkbook.Worksheets(1)"
    r s, "    Me.Caption = ""Aggiornamento macro"""
    r s, "    Me.Width = 492"
    r s, "    Me.Height = 430"
    r s, "    Me.BackColor = RGB(243, 245, 248)"
    r s, "    Etichetta ""Aggiornamento macro"", 18, 12, 440, 15, True, BLU_TESTO"
    r s, "    Etichetta ""Dalla versione "" & ws.Range(""A4"").Value & "" alla versione "" & ws.Range(""A3"").Value, 18, 36, 440, 10, False, GRIGIO"
    r s, ""
    r s, "    Set lstLog = Me.Controls.Add(""Forms.ListBox.1"", ""lstLog"")"
    r s, "    With lstLog"
    r s, "        .Left = 18: .Top = 60: .Width = LARGHEZZA_BARRA: .Height = 236"
    r s, "        .Font.Name = ""Segoe UI"": .Font.Size = 9"
    r s, "        .SpecialEffect = fmSpecialEffectFlat"
    r s, "        .BorderStyle = fmBorderStyleSingle"
    r s, "        .BorderColor = RGB(201, 211, 223)"
    r s, "    End With"
    r s, ""
    r s, "    Set lb = Etichetta("""", 18, 306, LARGHEZZA_BARRA, 8, False, 0)"
    r s, "    lb.Height = 8: lb.BackStyle = fmBackStyleOpaque: lb.BackColor = RGB(226, 232, 240)"
    r s, "    Set lblBarra = Etichetta("""", 18, 306, 1, 8, False, 0)"
    r s, "    lblBarra.Height = 8: lblBarra.Width = 0: lblBarra.BackStyle = fmBackStyleOpaque: lblBarra.BackColor = BLU"
    r s, ""
    r s, "    Set lblStato = Etichetta(""Preparazione..."", 18, 322, LARGHEZZA_BARRA, 10, True, BLU_TESTO)"
    r s, "    lblStato.Height = 34"
    r s, "    lblStato.WordWrap = True"
    r s, ""
    r s, "    Set btnFine = Me.Controls.Add(""Forms.CommandButton.1"", ""btnFine"")"
    r s, "    With btnFine"
    r s, "        .Left = 18 + LARGHEZZA_BARRA - 160: .Top = 362: .Width = 160: .Height = 30"
    r s, "        .Caption = ""Attendi..."""
    r s, "        .Enabled = False"
    r s, "        .Font.Name = ""Segoe UI"": .Font.Size = 10: .Font.Bold = True"
    r s, "        .BackColor = BLU: .ForeColor = RGB(255, 255, 255)"
    r s, "    End With"
    r s, "End Sub"
    r s, ""
    r s, "Private Function Etichetta(ByVal t As String, ByVal l As Single, ByVal tp As Single, ByVal w As Single, ByVal dimensione As Single, ByVal grassetto As Boolean, ByVal colore As Long) As MSForms.Label"
    r s, "    Dim lb As MSForms.Label"
    r s, "    Set lb = Me.Controls.Add(""Forms.Label.1"")"
    r s, "    lb.Caption = t"
    r s, "    lb.Left = l: lb.Top = tp: lb.Width = w"
    r s, "    lb.Height = dimensione * 1.7 + 4"
    r s, "    lb.Font.Name = ""Segoe UI"""
    r s, "    lb.Font.Size = dimensione"
    r s, "    lb.Font.Bold = grassetto"
    r s, "    lb.ForeColor = colore"
    r s, "    lb.BackStyle = fmBackStyleTransparent"
    r s, "    Set Etichetta = lb"
    r s, "End Function"
    r s, ""
    r s, "' Il lavoro parte appena la finestra e' visibile"
    r s, "Private Sub UserForm_Activate()"
    r s, "    If mAvviato Then Exit Sub"
    r s, "    mAvviato = True"
    r s, "    mInCorso = True"
    r s, "    Esegui"
    r s, "    mInCorso = False"
    r s, "    btnFine.Enabled = True"
    r s, "    If mCambiato Then btnFine.Caption = ""Riapri il file"" Else btnFine.Caption = ""Chiudi"""
    r s, "    SalvaRegistro"
    r s, "End Sub"
    r s, ""
    r s, "Private Sub Esegui()"
    r s, "    Dim ws As Worksheet, base As String, testo As String, errore As String, righe As Collection"
    r s, "    Dim contenuti As New Collection, it As Variant, passo As Long, passi As Long, j As Long, problemi As Long"
    r s, "    Dim versione As String, copia As String"
    r s, ""
    r s, "    On Error GoTo Errore"
    r s, "    Set ws = ThisWorkbook.Worksheets(1)"
    r s, "    Set wbQ = Workbooks(CStr(ws.Range(""A1"").Value))"
    r s, "    base = CStr(ws.Range(""A2"").Value)"
    r s, "    versione = CStr(ws.Range(""A3"").Value)"
    r s, "    copia = CStr(ws.Range(""A5"").Value)"
    r s, "    mRegistro = CStr(ws.Range(""A6"").Value)"
    r s, "    Scrivi ""File: "" & wbQ.FullName"
    r s, ""
    r s, "    ' 1. elenco e file da GitHub (se qualcosa manca non si cambia niente)"
    r s, "    Stato ""Leggo l'elenco degli aggiornamenti..."""
    r s, "    testo = Scarica(base & ""AGGIORNAMENTO.txt"", errore)"
    r s, "    If Len(errore) > 0 Then Fallito ""Non riesco a leggere l'elenco da GitHub ("" & errore & ""). Non e' stato cambiato niente."": Exit Sub"
    r s, "    Set righe = LeggiElenco(testo)"
    r s, "    If righe.Count = 0 Then Fallito ""L'elenco degli aggiornamenti non e' valido. Non e' stato cambiato niente."": Exit Sub"
    r s, "    passi = righe.Count * 2 + 2"
    r s, ""
    r s, "    Stato ""Scarico i file da GitHub..."""
    r s, "    For Each it In righe"
    r s, "        testo = Scarica(base & it(1), errore)"
    r s, "        If Len(errore) = 0 Then"
    r s, "            If it(0) = ""modulo"" Then"
    r s, "                If InStr(testo, ""Attribute VB_Name = """""") = 0 Then errore = ""contenuto non valido"""
    r s, "            ElseIf InStr(testo, ""Option Explicit"") = 0 Then"
    r s, "                errore = ""contenuto non valido"""
    r s, "            End If"
    r s, "        End If"
    r s, "        If Len(errore) > 0 Then Fallito ""Non riesco a scaricare "" & it(1) & "" ("" & errore & ""). Non e' stato cambiato niente."": Exit Sub"
    r s, "        contenuti.Add testo"
    r s, "        Scrivi ""Scaricato:  "" & it(1)"
    r s, "        passo = passo + 1: Avanza passo, passi"
    r s, "    Next it"
    r s, ""
    r s, "    ' 2. copia di backup"
    r s, "    Stato ""Copia di backup del file..."""
    r s, "    wbQ.SaveCopyAs copia"
    r s, "    Scrivi ""Copia di backup: "" & copia"
    r s, "    passo = passo + 1: Avanza passo, passi"
    r s, ""
    r s, "    ' 3. sostituzione del codice"
    r s, "    Stato ""Aggiorno le macro..."""
    r s, "    mCambiato = True"
    r s, "    For Each it In righe"
    r s, "        j = j + 1"
    r s, "        errore = Sostituisci(CStr(it(0)), CStr(it(2)), contenuti(j))"
    r s, "        If Len(errore) = 0 Then"
    r s, "            Scrivi ChrW(10003) & ""  "" & it(1)"
    r s, "        Else"
    r s, "            problemi = problemi + 1"
    r s, "            Scrivi ""ERRORE  "" & it(1) & "": "" & errore"
    r s, "        End If"
    r s, "        passo = passo + 1: Avanza passo, passi"
    r s, "    Next it"
    r s, ""
    r s, "    If problemi > 0 Then"
    r s, "        ' niente salvataggio: riaprendo senza salvare il file resta com'era"
    r s, "        Fallito problemi & IIf(problemi = 1, "" file non aggiornato"", "" file non aggiornati"") & "": il file NON e' stato salvato. "" & _"
    r s, "                ""Premi """"Riapri il file"""": si riapre la versione di prima."""
    r s, "        Exit Sub"
    r s, "    End If"
    r s, ""
    r s, "    ' 4. versione installata e salvataggio"
    r s, "    On Error Resume Next"
    r s, "    wbQ.Names(""mpVersioneInstallata"").Delete"
    r s, "    On Error GoTo Errore"
    r s, "    wbQ.Names.Add Name:=""mpVersioneInstallata"", RefersTo:=""="""""" & versione & """""""", Visible:=False"
    r s, "    Stato ""Salvo il file..."""
    r s, "    Application.EnableEvents = False"
    r s, "    wbQ.Save"
    r s, "    Application.EnableEvents = True"
    r s, "    Scrivi ""File salvato."""
    r s, "    passo = passo + 1: Avanza passo, passi"
    r s, "    mRiuscito = True"
    r s, "    Scrivi ""Aggiornamento completato: "" & righe.Count & "" file, versione "" & versione & ""."""
    r s, "    Stato ""Aggiornamento completato. Premi """"Riapri il file"""" per usare la nuova versione."""
    r s, "    Exit Sub"
    r s, "Errore:"
    r s, "    Application.EnableEvents = True"
    r s, "    If mCambiato Then"
    r s, "        Fallito ""Errore: "" & Err.Description & "". Il file NON e' stato salvato: premi """"Riapri il file"""" per tornare alla versione di prima."""
    r s, "    Else"
    r s, "        Fallito ""Errore: "" & Err.Description & "". Non e' stato cambiato niente."""
    r s, "    End If"
    r s, "End Sub"
    r s, ""
    r s, "' Riapre il file delle timbrature (salvato se l'aggiornamento e' riuscito, com'era prima se no) e chiude questa cartella temporanea"
    r s, "Private Sub btnFine_Click()"
    r s, "    Dim percorso As String, wb As Workbook, riapri As Boolean"
    r s, "    If mInCorso Then Exit Sub"
    r s, "    riapri = mCambiato                                 ' copie locali: dopo Unload le variabili della finestra non valgono piu'"
    r s, "    Set wb = wbQ"
    r s, "    If riapri Then percorso = wb.FullName"
    r s, "    Unload Me"
    r s, "    If riapri Then"
    r s, "        Application.EnableEvents = False"
    r s, "        wb.Close SaveChanges:=False                    ' gia' salvato se l'aggiornamento e' riuscito; se no torna com'era"
    r s, "        Application.EnableEvents = True"
    r s, "        Workbooks.Open percorso"
    r s, "    End If"
    r s, "    ThisWorkbook.Close SaveChanges:=False"
    r s, "End Sub"
    r s, ""
    r s, "' La X della finestra non chiude: si usa il pulsante (che riapre il file o chiude)"
    r s, "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)"
    r s, "    If CloseMode = 0 Then Cancel = True"
    r s, "End Sub"
    r s, ""
    r s, "' ---------------------------------------------------------------- avanzamento"
    r s, "Private Sub Scrivi(ByVal testo As String)"
    r s, "    lstLog.AddItem Format$(Now, ""hh:nn:ss"") & ""   "" & testo"
    r s, "    lstLog.ListIndex = lstLog.ListCount - 1"
    r s, "    mRegistroTesto = mRegistroTesto & Format$(Now, ""hh:nn:ss"") & ""  "" & testo & vbCrLf"
    r s, "    Me.Repaint"
    r s, "    DoEvents"
    r s, "End Sub"
    r s, ""
    r s, "Private Sub Stato(ByVal testo As String)"
    r s, "    lblStato.Caption = testo"
    r s, "    Me.Repaint"
    r s, "    DoEvents"
    r s, "End Sub"
    r s, ""
    r s, "Private Sub Fallito(ByVal testo As String)"
    r s, "    Scrivi ""ERRORE: "" & testo"
    r s, "    lblStato.Caption = testo"
    r s, "    lblStato.ForeColor = RGB(185, 28, 28)"
    r s, "    lblBarra.BackColor = RGB(185, 28, 28)"
    r s, "    Me.Repaint"
    r s, "End Sub"
    r s, ""
    r s, "Private Sub Avanza(ByVal passo As Long, ByVal passi As Long)"
    r s, "    If passi > 0 Then lblBarra.Width = LARGHEZZA_BARRA * passo / passi"
    r s, "    Me.Repaint"
    r s, "    DoEvents"
    r s, "End Sub"
    r s, ""
    r s, "Private Sub SalvaRegistro()"
    r s, "    Dim n As Integer"
    r s, "    On Error Resume Next"
    r s, "    If Len(mRegistro) = 0 Then Exit Sub"
    r s, "    n = FreeFile"
    r s, "    Open mRegistro For Output As #n"
    r s, "    Print #n, ""AGGIORNAMENTO MACRO - "" & Format$(Now, ""dd/mm/yyyy hh:nn"")"
    r s, "    Print #n, mRegistroTesto;"
    r s, "    Close #n"
    r s, "End Sub"
    r s, ""
    r s, "' ---------------------------------------------------------------- codice"
    r s, "' Sostituisce tutto il codice di un componente del file delle timbrature (lo crea se manca)"
    r s, "Private Function Sostituisci(ByVal tipo As String, ByVal nome As String, ByVal testo As String) As String"
    r s, "    Dim comp As Object, cm As Object, p As Long, q As Long"
    r s, "    On Error GoTo Errore"
    r s, "    testo = Replace(Replace(testo, vbCrLf, vbLf), vbCr, vbLf)"
    r s, "    If tipo = ""modulo"" Then"
    r s, "        p = InStr(testo, ""Attribute VB_Name = """""") + Len(""Attribute VB_Name = """""")"
    r s, "        q = InStr(p, testo, """""""")"
    r s, "        nome = Mid$(testo, p, q - p)"
    r s, "        Do While Left$(testo, 10) = ""Attribute """
    r s, "            testo = Mid$(testo, InStr(testo, vbLf) + 1)"
    r s, "        Loop"
    r s, "    ElseIf tipo = ""cartella"" Then"
    r s, "        nome = wbQ.CodeName"
    r s, "    End If"
    r s, "    On Error Resume Next"
    r s, "    Set comp = wbQ.VBProject.VBComponents(nome)"
    r s, "    On Error GoTo Errore"
    r s, "    If comp Is Nothing Then"
    r s, "        If tipo = ""modulo"" Then"
    r s, "            Set comp = wbQ.VBProject.VBComponents.Add(1)"
    r s, "        ElseIf tipo = ""finestra"" Then"
    r s, "            Set comp = wbQ.VBProject.VBComponents.Add(3)"
    r s, "        Else"
    r s, "            Sostituisci = ""componente "" & nome & "" non trovato"""
    r s, "            Exit Function"
    r s, "        End If"
    r s, "        comp.Name = nome"
    r s, "    End If"
    r s, "    Set cm = comp.CodeModule"
    r s, "    If cm.CountOfLines > 0 Then cm.DeleteLines 1, cm.CountOfLines"
    r s, "    cm.AddFromString Replace(testo, vbLf, vbCrLf)"
    r s, "    Exit Function"
    r s, "Errore:"
    r s, "    Sostituisci = Err.Description"
    r s, "End Function"
    r s, ""
    r s, "' Collection di Array(tipo, file, nome componente)"
    r s, "Private Function LeggiElenco(ByVal testo As String) As Collection"
    r s, "    Dim ris As New Collection, riga As Variant, chiave As String, valore As String, p As Long, parti() As String"
    r s, "    testo = Replace(Replace(testo, vbCrLf, vbLf), vbCr, vbLf)"
    r s, "    For Each riga In Split(testo, vbLf)"
    r s, "        riga = Trim$(riga)"
    r s, "        p = InStr(riga, ""="")"
    r s, "        If p > 1 And Left$(riga, 1) <> ""#"" Then"
    r s, "            chiave = LCase$(Trim$(Left$(riga, p - 1)))"
    r s, "            valore = Trim$(Mid$(riga, p + 1))"
    r s, "            Select Case chiave"
    r s, "                Case ""modulo"": ris.Add Array(""modulo"", valore, """")"
    r s, "                Case ""cartella"": ris.Add Array(""cartella"", valore, """")"
    r s, "                Case ""finestra"""
    r s, "                    parti = Split(valore, ""|"")"
    r s, "                    If UBound(parti) = 1 Then ris.Add Array(""finestra"", Trim$(parti(1)), Trim$(parti(0)))"
    r s, "            End Select"
    r s, "        End If"
    r s, "    Next riga"
    r s, "    Set LeggiElenco = ris"
    r s, "End Function"
    r s, ""
    r s, "' GET senza cache, al massimo 15 secondi per tentativo"
    r s, "Private Function Scarica(ByVal url As String, ByRef errore As String) As String"
    r s, "    Dim http As Object, tentativo As Long, inizio As Single"
    r s, "    url = url & ""?t="" & Format$(Now, ""yyyymmddhhnnss"")"
    r s, "    For tentativo = 1 To 2"
    r s, "        errore = """""
    r s, "        Set http = Nothing"
    r s, "        On Error Resume Next"
    r s, "        If tentativo = 1 Then"
    r s, "            Set http = CreateObject(""MSXML2.XMLHTTP.6.0"")"
    r s, "            http.Open ""GET"", url, True"
    r s, "            http.setRequestHeader ""Cache-Control"", ""no-cache"""
    r s, "            http.send"
    r s, "            inizio = Timer"
    r s, "            Do While http.readyState <> 4 And Err.Number = 0"
    r s, "                DoEvents"
    r s, "                If Abs(Timer - inizio) > 15 Then"
    r s, "                    http.abort"
    r s, "                    Err.Raise vbObjectError + 1, , ""tempo scaduto"""
    r s, "                End If"
    r s, "            Loop"
    r s, "        Else"
    r s, "            Set http = CreateObject(""WinHttp.WinHttpRequest.5.1"")"
    r s, "            http.SetTimeouts 5000, 5000, 15000, 15000"
    r s, "            http.Open ""GET"", url, False"
    r s, "            http.setRequestHeader ""Cache-Control"", ""no-cache"""
    r s, "            http.send"
    r s, "        End If"
    r s, "        If Err.Number <> 0 Then"
    r s, "            errore = Err.Description"
    r s, "        ElseIf http.Status <> 200 Then"
    r s, "            errore = ""risposta "" & http.Status"
    r s, "        Else"
    r s, "            Scarica = http.responseText"
    r s, "            Exit Function"
    r s, "        End If"
    r s, "        On Error GoTo 0"
    r s, "    Next tentativo"
    r s, "End Function"
    r s, ""
    CodiceFinestra = s
End Function

Private Sub r(ByRef s As String, ByVal riga As String)
    s = s & riga & vbCrLf
End Sub


