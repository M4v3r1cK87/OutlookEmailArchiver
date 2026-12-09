# OutlookEmailArchiver

PowerShell script that moves mail and calendar items from a primary Exchange
mailbox to the Outlook Online Archive, grouped by calendar year.

> Independent, unofficial project. It is not supported by Microsoft.
> The script moves original items. Online Archive is not a backup.

## Features

- Preview by default: without `-Apply`, no mailbox data is changed.
- Keeps the latest `N` years in the primary mailbox (`-KeepYears`).
- Default destination structure:

  ```text
  2024
  |- Received
  |- Sent
  `- Calendar
  ```

- Preserves Inbox subfolders below `Received`.
- Processes Sent Items and the default Calendar.
- Intentionally skips recurring calendar series.
- Configurable batches and automatic `-Repeat` mode.
- Retries, quarantine, reconciliation, and final recovery for problem items.
- Windows, HTTPS, and Outlook Exchange connectivity checks.
- Per-batch progress and total Repeat progress with ETA.
- JSONL logs and CSV reports without subject, body, sender, or recipients.

## Requirements

- Windows.
- Classic Outlook configured for the mailbox.
- An Exchange mailbox with Online Archive visible in the Outlook profile.
- Windows PowerShell 5.1 running in the interactive user session.
- Outlook must be fully closed before starting.

Do not use new Outlook. Outlook Object Model is not supported in Windows
services or unattended scheduled tasks.

## Command usage guide

### 1. Open PowerShell in the project folder

Extract the ZIP and open the `OutlookEmailArchiver` folder, then:

1. hold `Shift` and right-click an empty area;
2. select **Open PowerShell window here**;
3. fully close classic Outlook.

Alternatively:

```powershell
cd "C:\path\to\OutlookEmailArchiver"
```

### 2. Command structure

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File ".\Invoke-OutlookEmailArchiver.ps1" `
  [script parameters]
```

Launcher options:

| Option | Purpose |
|---|---|
| `powershell.exe` | Starts Windows PowerShell 5.1 |
| `-STA` | Uses the COM apartment model required by Outlook |
| `-NoProfile` | Prevents interference from the personal PowerShell profile |
| `-ExecutionPolicy RemoteSigned` | Allows the script in this process unless blocked by Group Policy |
| `-File` | Specifies the script to execute |
| `` ` `` | Continues the command on the next line |

The backtick `` ` `` must be the final character on the line. Do not add
spaces after it. The entire command can also be written on one line.

Quote paths that contain spaces:

```powershell
-File "C:\Outlook Scripts\Invoke-OutlookEmailArchiver.ps1"
```

### 3. Discover the exact mailbox store names

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File ".\Invoke-OutlookEmailArchiver.ps1" `
  -ListStores
```

Copy the exact `DisplayName` values for the primary mailbox and Online
Archive. Use them with:

```text
-MailboxStoreName
-ArchiveStoreName
```

### 4. Always run a preview first

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File ".\Invoke-OutlookEmailArchiver.ps1" `
  -MailboxStoreName "user@example.com" `
  -ArchiveStoreName "Online Archive - user@example.com" `
  -KeepYears 2
```

Without `-Apply`:

- no folders are created;
- no items are moved;
- a CSV plan is generated;
- counts are shown by year, category, and folder.

### 5. Enable real moves

`-Apply` explicitly enables mailbox changes:

```powershell
-Apply -MaxItems 5
```

Start with five items, verify them in Online Archive, and only then increase
`-MaxItems`.

### 6. Run multiple batches automatically

```powershell
-Apply -Repeat -MaxItems 100 -RepeatPauseSeconds 60
```

With `-Repeat`, the script:

1. processes one batch;
2. closes Outlook;
3. waits for the configured pause;
4. starts Outlook hidden;
5. recalculates the remaining items;
6. continues until completion or a safe stop condition.

If `-MaxItems` is omitted, `-Repeat` uses 500 items per batch.

### 7. Choose how many years to keep

```powershell
-KeepYears 2
```

The current year is always included. For example, in 2026:

| Value | Kept in the primary mailbox |
|---:|---|
| `1` | 2026 |
| `2` | 2025-2026 |
| `3` | 2024-2026 |

Older years, starting from `-StartYear`, become archive candidates.

### 8. Recommended complete command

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

### 9. Stop the script safely

The preferred method is to open Outlook. The script detects the user
interface and stops at the next safe point.

Alternatively, press `Ctrl+C` in the terminal and wait for the current Move
call to return.

Do not force-terminate `OUTLOOK.EXE` during a move.

## Quick start

### List stores

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File .\Invoke-OutlookEmailArchiver.ps1 -ListStores
```

### Preview

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File .\Invoke-OutlookEmailArchiver.ps1 `
  -MailboxStoreName "user@example.com" `
  -ArchiveStoreName "Online Archive - user@example.com" `
  -KeepYears 2
```

### Five-item pilot

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File .\Invoke-OutlookEmailArchiver.ps1 `
  -MailboxStoreName "user@example.com" `
  -ArchiveStoreName "Online Archive - user@example.com" `
  -KeepYears 2 -Apply -MaxItems 5
```

Verify source and destination before increasing the batch size.

### Automatic batch processing

```powershell
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned `
  -File .\Invoke-OutlookEmailArchiver.ps1 `
  -MailboxStoreName "user@example.com" `
  -ArchiveStoreName "Online Archive - user@example.com" `
  -KeepYears 2 -Apply -Repeat `
  -MaxItems 100 -RepeatPauseSeconds 60
```

## Main parameters

| Parameter | Default | Meaning |
|---|---:|---|
| `-Apply` | disabled | Enables real mailbox changes |
| `-StartYear` | `2022` | Earliest year considered |
| `-KeepYears` | `2` | Recent years kept in the primary mailbox |
| `-MaxItems` | `50` | Items per batch; `500` in Repeat when omitted |
| `-Repeat` | disabled | Repeats batches until completion |
| `-RepeatPauseSeconds` | `10` | Pause between batches |
| `-JanuaryOnly` | disabled | Runs only in January |
| `-ReceivedFolderName` | `Received` | Destination name for received items |
| `-SentFolderName` | `Sent` | Destination name for sent items |
| `-CalendarFolderName` | `Calendar` | Destination name for calendar items |
| `-ExchangeEndpoint` | Outlook Online | HTTPS endpoint used by the connectivity probe |
| `-StateDirectory` | LocalAppData | State, log, and report directory |
| `-MaxMoveAttempts` | `3` | Immediate attempts per item |
| `-RetryBaseDelaySeconds` | `5` | Base retry delay |
| `-OutlookShutdownTimeoutSeconds` | `180` | Outlook shutdown timeout |
| `-ConnectivityStartupTimeoutSeconds` | `60` | Startup connectivity timeout |
| `-ConnectivityFailureTimeoutSeconds` | `30` | Connectivity timeout after a Move error |

For complete built-in help:

```powershell
.\Invoke-OutlookEmailArchiver.ps1 -Help
```

## Year retention rule

In 2026:

- `-KeepYears 1`: keeps 2026 and archives through 2025.
- `-KeepYears 2`: keeps 2025-2026 and archives through 2024.
- `-KeepYears 3`: keeps 2024-2026 and archives through 2023.

The cutoff is recalculated from the computer's current year.

## Generated files

Default location:

```text
%LOCALAPPDATA%\OutlookEmailArchiver
```

The directory can contain:

- `*.jsonl`: structured logs;
- `*-preview.csv`: preview plans;
- `pending-move*.json`: audit and quarantine records;
- `archive.lock`: concurrent-run protection.

These files can contain EntryID, StoreID, and folder names. Never publish or
commit them.

## Operational safety

- Always run preview first.
- Start with `-Apply -MaxItems 5`.
- Do not force-close Outlook during a Move call.
- Connect the computer to power.
- Temporarily disable sleep for long runs.
- Use smaller batches if Exchange applies throttling.

## Automation

The safest option is a shortcut in `shell:startup`, executed while the user
is signed in. Do not configure this script as an unattended task.

## Tests

Pure tests do not require Outlook:

```powershell
Invoke-Pester .\tests
```

CI does not run live tests against Outlook or a real mailbox.

## License

MIT. See [LICENSE](LICENSE).
