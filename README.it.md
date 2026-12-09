# OutlookEmailArchiver

Script PowerShell per spostare email e appuntamenti da una casella Exchange
primaria all'Archivio online di Outlook, organizzandoli per anno.

> Progetto indipendente, non ufficiale e non supportato da Microsoft.
> Lo script sposta gli elementi originali: l'Archivio online non e un backup.

## Funzionalita

- Anteprima predefinita: senza `-Apply` non modifica la casella.
- Conserva gli ultimi `N` anni nella casella primaria (`-KeepYears`).
- Struttura predefinita:

  ```text
  2024
  |- Received
  |- Sent
  `- Calendar
  ```

- Mantiene le sottocartelle di Inbox sotto `Received`.
- Elabora Sent Items e Calendar.
- Esclude le serie ricorrenti del calendario.
- Blocchi configurabili e modalita `-Repeat`.
- Retry, quarantena, riconciliazione e recupero degli elementi problematici.
- Controllo della connettivita Windows, HTTPS e Exchange di Outlook.
- Barra di avanzamento per lotto e, in `-Repeat`, per l'intero ciclo.
- Log JSONL e report CSV senza oggetto, corpo, mittenti o destinatari.

## Requisiti

- Windows.
- Outlook classic configurato per la casella interessata.
- Casella Exchange con Archivio online visibile in Outlook.
- Windows PowerShell 5.1 eseguito nella sessione interattiva dell'utente.
- Outlook completamente chiuso prima dell'avvio.

Non usare new Outlook. Outlook Object Model non e supportato in servizi
Windows o attivita pianificate non interattive.

## Guida all'uso del comando

### 1. Aprire PowerShell nella cartella del progetto

Estrarre lo ZIP, aprire la cartella `OutlookEmailArchiver`, quindi:

1. tenere premuto `Shift` e fare clic destro nello spazio vuoto;
2. scegliere **Apri finestra PowerShell qui**;
3. chiudere completamente Outlook classic.

In alternativa:

```powershell
cd "C:\percorso\OutlookEmailArchiver"
```

### 2. Struttura del comando

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File ".\Invoke-OutlookEmailArchiver.ps1" `
  [parametri dello script]
```

Significato delle opzioni iniziali:

| Opzione | Funzione |
|---|---|
| `powershell.exe` | Avvia Windows PowerShell 5.1 |
| `-STA` | Usa il modello COM richiesto da Outlook |
| `-NoProfile` | Evita interferenze dal profilo PowerShell personale |
| `-ExecutionPolicy RemoteSigned` | Consente lo script nel solo processo avviato, salvo Group Policy |
| `-File` | Indica il percorso dello script da eseguire |
| `` ` `` | Continua il comando sulla riga successiva |

Il carattere backtick `` ` `` deve essere l'ultimo carattere della riga:
non aggiungere spazi dopo di esso. Il comando puo anche essere scritto su
una sola riga.

Se il percorso contiene spazi, racchiuderlo tra virgolette:

```powershell
-File "C:\Scripts Outlook\Invoke-OutlookEmailArchiver.ps1"
```

### 3. Trovare i nomi esatti delle caselle

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File ".\Invoke-OutlookEmailArchiver.ps1" `
  -ListStores
```

Copiare esattamente i valori `DisplayName` della casella primaria e
dell'Archivio online. Verranno usati nei parametri:

```text
-MailboxStoreName
-ArchiveStoreName
```

### 4. Eseguire sempre prima l'anteprima

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File ".\Invoke-OutlookEmailArchiver.ps1" `
  -MailboxStoreName "user@example.com" `
  -ArchiveStoreName "Online Archive - user@example.com" `
  -KeepYears 2
```

Senza `-Apply`:

- non vengono create cartelle;
- non vengono spostati elementi;
- viene prodotto un CSV con il piano;
- vengono mostrati i conteggi per anno, categoria e cartella.

### 5. Abilitare gli spostamenti

`-Apply` e l'interruttore che abilita le modifiche reali:

```powershell
-Apply -MaxItems 5
```

Eseguire prima un lotto di cinque elementi, verificarli nell'Archivio online,
quindi aumentare gradualmente `-MaxItems`.

### 6. Eseguire automaticamente piu blocchi

```powershell
-Apply -Repeat -MaxItems 100 -RepeatPauseSeconds 60
```

Con `-Repeat` lo script:

1. elabora un blocco;
2. chiude Outlook;
3. attende la pausa configurata;
4. riapre Outlook in modo nascosto;
5. ricalcola gli elementi mancanti;
6. continua fino al completamento o a una condizione di arresto sicuro.

Se `-MaxItems` non viene indicato, `-Repeat` usa 500 elementi per blocco.

### 7. Scegliere quanti anni conservare

```powershell
-KeepYears 2
```

L'anno corrente e sempre incluso. Per esempio, nel 2026:

| Valore | Rimangono nella casella primaria |
|---:|---|
| `1` | 2026 |
| `2` | 2025-2026 |
| `3` | 2024-2026 |

Gli anni precedenti, a partire da `-StartYear`, diventano candidati per
l'archiviazione.

### 8. Comando completo consigliato

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File ".\Invoke-OutlookEmailArchiver.ps1" `
  -MailboxStoreName "user@example.com" `
  -ArchiveStoreName "Online Archive - user@example.com" `
  -StartYear 2022 `
  -KeepYears 2 `
  -Apply `
  -Repeat `
  -MaxItems 100 `
  -RepeatPauseSeconds 60
```

### 9. Interrompere l'esecuzione

Il metodo preferito e aprire Outlook: lo script rileva l'interfaccia e si
ferma al successivo punto sicuro. In alternativa usare `Ctrl+C` nel
terminale e attendere la conclusione della chiamata Move corrente.

Non terminare forzatamente `OUTLOOK.EXE` durante uno spostamento.

## Avvio rapido

### 1. Elencare gli store

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File .\Invoke-OutlookEmailArchiver.ps1 -ListStores
```

### 2. Anteprima

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File .\Invoke-OutlookEmailArchiver.ps1 `
  -MailboxStoreName "user@example.com" `
  -ArchiveStoreName "Online Archive - user@example.com" `
  -KeepYears 2
```

### 3. Primo lotto di prova

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File .\Invoke-OutlookEmailArchiver.ps1 `
  -MailboxStoreName "user@example.com" `
  -ArchiveStoreName "Online Archive - user@example.com" `
  -KeepYears 2 -Apply -MaxItems 5
```

Verificare manualmente sorgente e destinazione prima di aumentare il lotto.

### 4. Elaborazione automatica a blocchi

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File .\Invoke-OutlookEmailArchiver.ps1 `
  -MailboxStoreName "user@example.com" `
  -ArchiveStoreName "Online Archive - user@example.com" `
  -KeepYears 2 -Apply -Repeat `
  -MaxItems 100 -RepeatPauseSeconds 60
```

## Parametri principali

| Parametro | Predefinito | Significato |
|---|---:|---|
| `-Apply` | disabilitato | Abilita le modifiche reali |
| `-StartYear` | `2022` | Primo anno considerabile |
| `-KeepYears` | `2` | Anni recenti da lasciare nella primaria |
| `-MaxItems` | `50` | Elementi per blocco; `500` con `-Repeat` se omesso |
| `-Repeat` | disabilitato | Ripete i blocchi fino al termine |
| `-RepeatPauseSeconds` | `10` | Pausa fra i blocchi |
| `-JanuaryOnly` | disabilitato | Esegue solo nel mese di gennaio |
| `-ReceivedFolderName` | `Received` | Nome destinazione ricevute |
| `-SentFolderName` | `Sent` | Nome destinazione inviate |
| `-CalendarFolderName` | `Calendar` | Nome destinazione calendario |
| `-ExchangeEndpoint` | Outlook Online | Endpoint HTTPS per il probe |
| `-StateDirectory` | LocalAppData | Directory per stato, log e report |
| `-MaxMoveAttempts` | `3` | Tentativi immediati per item |
| `-RetryBaseDelaySeconds` | `5` | Base della pausa fra retry |
| `-OutlookShutdownTimeoutSeconds` | `180` | Attesa chiusura Outlook |
| `-ConnectivityStartupTimeoutSeconds` | `60` | Attesa rete a inizio blocco |
| `-ConnectivityFailureTimeoutSeconds` | `30` | Attesa rete dopo errore |

Per l'elenco completo:

```powershell
.\Invoke-OutlookEmailArchiver.ps1 -Help
```

## Regola degli anni

Nel 2026:

- `-KeepYears 1`: conserva il 2026 e archivia fino al 2025.
- `-KeepYears 2`: conserva 2025-2026 e archivia fino al 2024.
- `-KeepYears 3`: conserva 2024-2026 e archivia fino al 2023.

Il limite viene ricalcolato usando l'anno corrente del computer.

## File generati

Per impostazione predefinita:

```text
%LOCALAPPDATA%\OutlookEmailArchiver
```

La directory contiene:

- `*.jsonl`: log strutturati.
- `*-preview.csv`: anteprime.
- `pending-move*.json`: audit e quarantene.
- `archive.lock`: protezione da esecuzioni concorrenti.

Questi file possono contenere EntryID, StoreID e nomi di cartelle. Non
pubblicarli e non inserirli nel repository.

## Sicurezza operativa

- Eseguire sempre prima l'anteprima.
- Iniziare con `-Apply -MaxItems 5`.
- Non forzare la chiusura di Outlook durante una chiamata Move.
- Collegare il computer all'alimentazione.
- Disabilitare temporaneamente la sospensione per elaborazioni lunghe.
- Usare lotti piccoli se Exchange applica throttling.

## Automazione

L'approccio piu sicuro e un collegamento nella cartella `shell:startup`,
eseguito mentre l'utente e connesso. Non configurare l'attivita come
esecuzione non interattiva.

## Test

I test puri non richiedono Outlook:

```powershell
Invoke-Pester .\tests
```

I test live con Outlook e una mailbox reale non vengono eseguiti in CI.

## Licenza

MIT. Vedere [LICENSE](LICENSE).

