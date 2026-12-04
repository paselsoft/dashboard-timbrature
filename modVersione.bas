Attribute VB_Name = "modVersione"
Option Explicit

' ============================================================================
' VERSIONE DELLE MACRO (Dashboard Timbrature)
' Va aggiornata a ogni nuova pubblicazione su GitHub, insieme ad AGGIORNAMENTO.txt.
' Alt+F8 > InfoVersione: mostra versione e note
' ============================================================================
Public Const VERSIONE_MACRO As String = "04/12/2026 (1)"
Public Const NOTE_VERSIONE As String = "Correzione: errore di sintassi in modSincronizzazione (nome di variabile riservato). Aiuti ufficio/casa: Ultimo salvataggio in Dashboard, promemoria Dropbox alla chiusura, avviso delle copie in conflitto."

Public Sub InfoVersione()
    Dim installata As String, v As String
    On Error Resume Next
    v = ThisWorkbook.Names("mpVersioneInstallata").RefersTo
    If Len(v) > 0 Then installata = Replace(Mid$(v, 3, Len(v) - 3), """""", """")
    On Error GoTo 0
    MsgBox "Versione delle macro: " & IIf(Len(installata) > 0, installata, VERSIONE_MACRO) & _
           vbLf & vbLf & NOTE_VERSIONE, vbInformation, "Versione"
End Sub
