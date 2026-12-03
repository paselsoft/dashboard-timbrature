# Dashboard Timbrature — guida d'uso

## Fogli

| Foglio | A cosa serve |
|---|---|
| **Dashboard** | Riepilogo dell'anno: saldi mensili, residui di ferie e permessi, buoni pasto, grafico. L'anno è in **A1**. In **H4:I4** "Dati aggiornati al" mostra l'ultimo giorno (fino a oggi) con dati inseriti; diventa arancione se è più vecchio di 7 giorni. |
| **Festività** | Festività dell'anno, calcolate da sole (Pasqua compresa). Il patrono è il 1° dicembre. La riga 15 è libera per un'eventuale festività in più. |
| **Impostazioni** | Orario previsto per giorno della settimana, buono pasto, plafond annui, massimo L. 104 al mese, pausa minima. **Si modificano solo le celle gialle.** |
| **Gennaio … Dicembre** | Cartellino del mese: timbrature, assenze, saldo. |

## Inserimento dei dati (fogli mensili)

| Caso | Colonne da compilare |
|---|---|
| Giorno lavorato | Entr 1 / Usc 1 (ed eventualmente Entr 2 / Usc 2), oppure pulsante **Importa** dal portale |
| **Ferie, Ferie anno prec., Malattia, L. 104** (giornata intera) | Solo **Tipo Assenza**. "Assenze" resta vuota: l'orario previsto è coperto in automatico |
| **Art. 23, Art. 25, Art. 34** (permessi a ore) | **Assenze** (ore di permesso) **e** Tipo Assenza. Per l'intera giornata, le ore previste di quel giorno |
| Sabato, domenica, festivi | Nulla (salvo timbrature straordinarie) |

Un giorno senza timbrature e senza assenze conta 0: i giorni futuri non falsano il saldo.

## Ferie dell'anno precedente

Come sul portale, le ferie hanno due tipi:

- **Ferie**: ferie dell'anno in corso (codice portale **FE**);
- **Ferie anno prec.**: ferie dell'anno precedente (codice portale **FEP**). Usa questo tipo nei giorni che il cartellino segna FEP.

In Dashboard la riga "Ferie Anno precedente" conta i giorni "Ferie anno prec.", la riga "Ferie Anno corrente" i giorni "Ferie". Le ferie dell'anno precedente vanno fruite entro la **scadenza** indicata in Impostazioni (righe 28–29, predefinita 30 giugno):

- accanto al residuo compare "da fruire entro il …" (arancione) oppure, dopo la scadenza, "scadute il …" (rosso);
- un giorno "Ferie anno prec." dopo la scadenza, o più giorni del residuo disponibile, è un'anomalia.

A inizio anno **NuovoAnno** riporta solo le ferie non godute dell'anno che si chiude.

## Extrapresenza massima nei giorni senza rientro

Nei giorni **senza rientro** (Entr 2/Usc 2 vuoti) l'extrapresenza oltre il limite di Impostazioni (riga 27, 0:30) non viene conteggiata, come le "Ore non autorizzate" (ONA) del portale. Inserisci sempre l'orario reale: il file taglia da solo l'eccedenza. Il Più(EXT) di quel giorno diventa arancione e il riepilogo del mese mostra le "Ore non autorizzate" (riga 21). Nei giorni con rientro non c'è limite. 0:00 = nessun limite.

## Goduto e pianificato

In Dashboard, per ferie e permessi:

- **Goduto** = giorni/ore fino a oggi;
- **Pianificato** = giorni/ore già inseriti nei giorni futuri (es. ferie di dicembre);
- **Residuo** = Plafond − Goduto − Pianificato (quello che resta da programmare).

## Verifica mensile con il cartellino

Nel riepilogo di ogni mese (righe 23–27) scrivi i tre totali del cartellino del portale: **EXT**, **FLE** e **Buoni pasto**. Se un valore non coincide con quello del file, la cella diventa rossa, l'esito è "diverso" e compare un'anomalia in Dashboard. Con tutti e tre uguali l'esito è "OK" (verde). A inizio anno NuovoAnno svuota questi valori.


In Dashboard, **"Mesi verificati"** (riga 3) mostra quanti mesi conclusi hanno la verifica a "OK" (es. "1 su 11"): arancione finché ne mancano, verde quando sono tutti verificati.
## Importazione dal portale

Il modo più rapido: sul portale apri il cartellino del mese, premi **Ctrl+A** e **Ctrl+C**, poi nel foglio del mese premi **Importa timbrature** e rispondi **Sì** a "Importare dagli appunti?". Dopo l'importazione il testo viene salvato anche nella cartella del file Excel come **MM.Mese.txt** (es. `01.Gennaio.txt`), sostituendo quello eventualmente già presente. Rispondendo **No** puoi ancora scegliere un file .txt.

Prima di scrivere, la macro controlla che il cartellino sia **del mese del foglio**: giorni della settimana, numero di giorni e festivi devono coincidere. Se non coincidono si ferma senza modificare nulla; nei rari casi in cui due mesi hanno lo stesso calendario chiede conferma.

L'importazione compila:

- le **timbrature**: fino a 4 per giorno. Con **più di 4** (es. uscita e rientro per una visita nel pomeriggio) le coppie del pomeriggio vengono accorpate in una sola con lo stesso tempo lavorato: Entr 2 = Usc 2 meno il lavorato del pomeriggio, e gli orari reali vanno in una nota sulla cella Entr 2. Esempio: 07:38 13:38 14:08 14:15 15:55 17:08 → 07:38 13:38 **15:48** 17:08 (pomeriggio 0:07 + 1:13 = 1:20);
- le **assenze**: Ferie, Ferie anno prec. (FEP), Malattia, L. 104 e i permessi a ore (Art. 23, 25, 34) con le ore in "Assenze".

Un giorno già segnato **Ferie anno prec.** resta tale anche se il portale lo indica come Ferie dell'anno. Non cancella orari già presenti se il portale ne ha di meno (file salvato a giornata in corso) e non importa le richieste future (ferie pianificate): queste restano da inserire a mano. Alla fine mostra cosa ha importato e cosa va verificato.

## Aggiornamento automatico delle macro

All'apertura il file controlla su GitHub se c'è una versione più recente delle macro. Se c'è, chiede se installarla: viene fatta una copia di backup, una finestra mostra i passaggi e alla fine **Riapri il file** riapre il file con le macro nuove.

- Aggiorna **solo il codice delle macro**: timbrature, assenze, formule e formati restano come sono. Per avere gli stessi **dati** su più PC il file va copiato (es. Dropbox).
- Requisito, una volta per ogni PC: **File → Opzioni → Centro protezione → Impostazioni Centro protezione → Impostazioni macro → "Considera attendibile l'accesso al modello a oggetti dei progetti VBA"**.
- A mano: Alt+F8 → **AggiornaMacro** (controllo) o **ReinstallaMacro** (reinstalla la stessa versione); **InfoVersione** mostra la versione installata.
- Su Mac e iPad non viene fatto nessun controllo.

## Ufficio e casa: lo stesso file su più computer

Il file con i dati è uno solo: va tenuto su Dropbox. In ufficio, dove non c'è l'app di Dropbox, la mattina si **scarica** dal sito e la sera si **ricarica**.

- **Dashboard, "Ultimo salvataggio" (H2:I2):** nome del computer e ora dell'ultimo salvataggio, es. `PC-UFFICIO, 03/12/2026 17:42`. Aprendo il file a casa si vede subito se è la versione aggiornata.
- **Promemoria alla chiusura:** se hai salvato delle modifiche e il file non è in una cartella di Dropbox (cioè in ufficio), ricorda di caricarlo e, a richiesta, apre la cartella del file e il sito di Dropbox. Si disattiva con `PROMEMORIA_DROPBOX_ATTIVO = False` in `modSincronizzazione`.
- **Copie in conflitto:** all'apertura avvisa se nella cartella c'è una "copia in conflitto" creata da Dropbox (file modificato in due posti).
- Regola d'oro: **mai lo stesso file aperto su due computer** (iPad compreso).

## Protezione dei fogli

Tutti i fogli sono protetti **senza password**. Si possono modificare solo le celle da compilare:

| Foglio | Celle modificabili |
|---|---|
| Mesi | Assenze, Entr/Usc, Tipo Assenza, totali del cartellino (Q24:Q26) |
| Impostazioni | Le celle gialle |
| Dashboard | Residuo anno precedente (C4) e Ferie anno precedente (I7) |
| Festività | La riga libera 15 |

Per una modifica straordinaria (per esempio aggiungere una nota a una cella): **Revisione → Rimuovi protezione foglio**, oppure la macro **SbloccaFogli** per tutti i fogli insieme. Finito, esegui **ProteggiFogli**. Le macro del file gestiscono la protezione da sole.

## Su iPad

Excel per iPad **non esegue le macro**. Si possono inserire timbrature e assenze e vedere saldi, colori e Dashboard. Importazione, PDF, verifica e nuovo anno vanno fatti dal PC.

## Riepilogo delle anomalie

- **Dashboard, "Anomalie nell'anno" (H5:I5):** totale delle anomalie di tutti i mesi: "nessuna" in verde, oppure il numero in rosso.
- **Dashboard, colonna G "Anomalie":** quante anomalie ha ogni mese. Clicca sul nome del mese per andarci.
- **Ogni mese, riepilogo "Anomalie" (riga 19):** il totale del mese.

Sono solo formule: funzionano anche su iPad. Per l'elenco dettagliato (mese, giorno, tipo di problema) usa la macro **VerificaAssenze** dal PC.

## Cosa significano i colori

| Dove | Colore | Significato |
|---|---|---|
| Assenze / Tipo Assenza | Rosso | Ore senza Tipo, oppure permesso a ore senza ore |
| Entr / Usc | Rosso | Orari non in sequenza (es. uscita prima dell'entrata) |
| Usc 1 / Entr 2 | Rosso | Pausa più breve della pausa minima (Impostazioni) |
| Giorno ed Entr/Usc | Giallo | Giorno lavorativo già passato senza timbrature né assenze (dimenticato?) |
| Tipo Assenza e riepilogo L. 104 | Rosso | Giorni di L. 104 oltre il massimo mensile |
| Riga del giorno | Evidenziata | Numero dispari di timbrature, oppure più di 10 ore lavorate (le timbrature dispari dei giorni passati contano anche come anomalia) |
| Dashboard, Residuo | Arancione | Sotto il 20% del plafond |
| Dashboard, Residuo | Rosso | Esaurito (zero o negativo) |

## Macro da usare

| Macro | Dove si avvia | Quando |
|---|---|---|
| **ImportaDaPortaleWeb** | Pulsante nei fogli mensili | Per caricare le timbrature da un file .txt copiato dal portale |
| **EsportaMeseInPDF** | Pulsante nei fogli mensili | PDF del singolo mese (`Timbrature_AAAA_MM_Mese.pdf`) |
| **TimbratureMultiple** | Pulsante "Timbrature multiple" nei fogli mensili | Inserire a mano un giorno con più di 4 timbrature: si scrivono tutte in una casella (es. `7:40 9:40 11:30 13:40 14:10 17:10`) e la macro calcola Entr 2 come l'importazione; poi mostra le interruzioni della giornata e chiede quale è un permesso (Art. 23/25/34), compilando ore e tipo |
| **VerificaAssenze** | Alt+F8 (o un pulsante sulla Dashboard) | Prima di un report: elenca le anomalie di tutto l'anno |
| **EsportaReportPDF** | Pulsante sulla Dashboard | PDF annuale (Dashboard + 12 mesi, una pagina ciascuno). Prima controlla i dati e, se trova anomalie, chiede se esportare comunque |
| **NuovoAnno** | Alt+F8 | **Una volta a inizio gennaio** (vedi sotto) |
| **ProteggiFogli** / **SbloccaFogli** | Alt+F8 | Rimettere / togliere la protezione su tutti i fogli |

All'apertura il file va da solo sul foglio del mese corrente se è dell'anno in corso; un archivio (o un anno futuro) si apre sulla Dashboard.

## Inizio anno (gennaio)

1. Completa le timbrature di dicembre e **salva**.
2. Esegui **NuovoAnno** (Alt+F8) e controlla il riepilogo:
   - saldo orario riportato (tutto, anche negativo);
   - ferie residue dell'anno che si chiude (quelle dell'anno precedente non fruite entro il 30 giugno sono scadute).
3. Conferma. Il file dell'anno concluso **resta invariato come archivio**. Il nuovo anno viene salvato come file nuovo (es. `..._2027.xlsm`) ed è quello aperto.
4. Nel nuovo file apri **Impostazioni** e aggiorna, se cambiano: orario previsto, valore del buono pasto, plafond, massimo L. 104 al mese.
5. Se cambia una festività locale, aggiornala nel foglio **Festività**.

Calendario, Pasqua e intestazioni si aggiornano da soli.

## Moduli VBA

| Modulo | Stato |
|---|---|
| `Modulo1` (ImportaDaPortaleWeb) | Da tenere |
| `Modulo2` (EsportaMeseInPDF) | Da tenere |
| `modExportPDF` (EsportaReportPDF) | Da tenere |
| `modControlliAssenze` (VerificaAssenze) | Da tenere: lo usa anche il PDF annuale per il controllo dei dati |
| `modNuovoAnno` (NuovoAnno) | Da tenere |
| `modProtezione` (ProteggiFogli, SbloccaFogli) | Da tenere |
| `modVersione`, `modAggiornamento`, `modSincronizzazione` | Da tenere (versione, aggiornamento automatico, aiuti ufficio/casa) |
| `modBackup` (copia di sicurezza automatica) | Da tenere |
| `modAggiornaFormule` | **Da rimuovere — non rieseguire**: riscriverebbe l'orario fisso e scollegherebbe Impostazioni |
| `modImpostazioni`, `modAvvisi`, `modPausa`, `modGiorniMancanti`, `modAggiornato`, `modFerieScadenza`, `modRiepilogoAnomalie`, `modFerieFEPeLimite`, `modMenuTipiAssenza`, `modGodutoVerifica`, `modPulsanteMultiple`, `modMesiVerificati` | Già eseguiti: si possono rimuovere |

## Copie di sicurezza automatiche

A ogni salvataggio il file viene copiato nella sottocartella **Backup**, con la data nel nome (`..._AAAA-MM-GG.xlsm`). C'è una copia per giorno, e si tengono le ultime 10 giornate. Per tornare a una versione precedente: apri la copia e usa **File → Salva con nome** al posto del file originale.

## Se qualcosa va storto

- **Backup:** le macro che modificano le formule salvano prima un backup `..._backup_AAAA-MM-GG_hhmmss.xlsm` nella stessa cartella. Se un messaggio dice di chiudere senza salvare, fallo e riapri il backup.
- **OneDrive/SharePoint:** le esportazioni PDF e le macro con backup richiedono che il file sia aperto dalla cartella sincronizzata sul PC, non da un indirizzo web.
- **Importare un modulo `.bas`:** se lo scarichi da GitHub, usa il pulsante *Download raw file*. Tutti i moduli contengono solo caratteri semplici, quindi non si rovinano.
