# Allega File Grandi per Outlook classico (Windows)

Versione "classica" del componente aggiuntivo, come quelli di Seqrite e simili. Funziona in **Outlook classico per Windows** con **qualsiasi account**, anche Aruba, Gmail e gli altri IMAP/POP.

Non funziona nel *nuovo Outlook* né in Outlook sul web: lì resta l'add-in web.

## Cosa fa

- In una nuova mail, nella scheda **Messaggio**, c'è il pulsante **Ottimizza allegati**.
- Nella finestra principale c'è **Invia file grandi**, sia nella scheda **Home** sia in **Componenti aggiuntivi**. Apre una nuova mail e ti fa scegliere i file dal PC. Se stai rispondendo dentro il riquadro di lettura, lavora su quella risposta.

La finestra mostra gli allegati della mail. Puoi aggiungere altri file con **Aggiungi file…** o trascinandoli. Aggiungere da qui è il modo giusto per i file molto grandi, che Outlook rifiuterebbe come allegato normale.

Poi premi **Ottimizza**:

| Tipo | Cosa fa |
|---|---|
| PDF | Ricomprime foto e scansioni, il testo resta selezionabile |
| PDF, compressione forte | Ogni pagina diventa un'immagine (testo non più selezionabile) |
| Immagini (JPG, PNG, BMP) | Ridimensiona (max 1920 px in "Bilanciata") e ricomprime. Un PNG senza trasparenza diventa JPG |
| Word, Excel, PowerPoint | Ricomprime le foto inserite, il file resta dello stesso tipo |
| Testo e dati (CSV, TXT, DWG, TIFF, WAV, vecchi .doc/.xls…) | Li mette in uno ZIP |
| Già compressi (ZIP, RAR, MP4, MP3, HEIC, GIF, WebP…) | Nessuna azione |

Se resta tutto sotto il limite (di default **18 MB**), premi **Allega alla mail** e i file ottimizzati sostituiscono quelli originali.

Se un PDF è più grande del limite, viene **diviso** in base alla dimensione oppure ogni N pagine. I file vengono distribuiti su più mail. Premendo **Allega la parte 1 qui e crea le altre**:
- la mail in cui sei diventa la "(parte 1/N)";
- le altre mail si aprono già pronte, con gli stessi destinatari (anche Cc e Ccn), lo stesso account di invio, l'oggetto con "(parte k/N)" e i loro allegati;
- tu controlli e premi **Invia** su ognuna.

Consiglio: scrivi i destinatari **prima** di premere il pulsante, così le altre mail li avranno già.

Tutto avviene sul PC: nessun file viene caricato su server. Le ultime scelte (qualità, limite, modo di divisione) vengono ricordate.

## Installazione

1. Apri la pagina **Releases** del repository (colonna a destra della pagina principale del repository su GitHub) e scarica `AllegaFileGrandi-Setup.exe` dall'ultima versione.
2. **Chiudi Outlook.**
3. Avvia il file. Windows può mostrare *"Windows ha protetto il PC"*, perché il programma non ha una firma digitale a pagamento: clicca **Ulteriori informazioni** e poi **Esegui comunque**.
4. Segui l'installazione. Non servono diritti di amministratore e l'add-in viene installato solo per il tuo utente.
5. Riapri Outlook.

Per disinstallarlo: *Impostazioni di Windows*, *App*, *Allega File Grandi per Outlook*, *Disinstalla*.

### Se il pulsante non compare

In Outlook vai su *File*, *Opzioni*, *Componenti aggiuntivi*. In basso scegli *Gestisci: Componenti aggiuntivi COM* e premi *Vai…*. Metti la spunta su **Allega File Grandi** e premi OK.

Se la casella c'è ma si toglie da sola, apri la stessa finestra e guarda se l'add-in è sotto *Componenti aggiuntivi disattivati* (in fondo a *Gestisci*): riattivalo da lì.

In caso di errori, il dettaglio è nel file `%TEMP%\AllegaFileGrandi.log`: incolla `%TEMP%` nella barra di Esplora file.

## Come viene creato il file di installazione

Non serve Visual Studio. GitHub lo compila da solo con il file `.github/workflows/outlook-classico.yml`:
- parte ogni volta che cambia qualcosa nella cartella `outlook-classico/`;
- si può avviare anche a mano: scheda **Actions**, poi **Outlook classico** e **Run workflow**;
- al termine il file `AllegaFileGrandi-Setup.exe` è nella pagina **Releases**, e anche in fondo alla pagina dell'esecuzione (*Artifacts*).

## Contenuto della cartella

- `AllegaFileGrandi/` contiene il codice C# (.NET Framework 4.8, già presente in Windows 10 e 11):
  - `Connect.cs`: aggancio a Outlook e pulsanti;
  - `OptimizeForm.cs`: la finestra;
  - `Compressor.cs` e `PdfTools.cs`: compressione e divisione;
  - `OutlookOps.cs`: allegati e creazione delle mail.
- `installer/setup.iss` è lo script di installazione (Inno Setup).

## Librerie usate (tutte con licenza libera)

- [PDFsharp](https://www.pdfsharp.net) 6.2.4 (MIT). **Non aggiornarla**: dalla versione 6.5 la licenza è diventata AGPL.
- [Docnet.Core](https://github.com/GowenGit/docnet) (MIT), con il motore [PDFium](https://pdfium.googlesource.com/pdfium/) (BSD/Apache 2.0), per la compressione forte.
- [Inno Setup](https://jrsoftware.org/isinfo.php) per il programma di installazione.
