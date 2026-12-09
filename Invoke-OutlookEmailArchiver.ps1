<#
.SYNOPSIS
Archives classic Outlook mail and calendar items by year without paid
components.

.DESCRIPTION
Version 1.0.0. Uses Outlook Object Model. Without -Apply, the script only
creates a preview: it does not create folders or move items.

The script refuses to start while Outlook is already running. It starts a
hidden Outlook instance in the interactive user session and stops between
items if the Outlook user interface is opened.

In 2026, the default settings archive 2022-2024 and keep 2025-2026. Received
items use ReceivedTime, sent items use SentOn, and calendar items use End.
Recurring calendar series remain in the primary calendar. Inbox subfolders
are preserved below the configured received destination.

.PARAMETER Help
Displays built-in help without opening Outlook or accessing the mailbox.

.PARAMETER ListStores
Lists exact store names configured in the Outlook profile. No items are moved.
Outlook must be closed.

.PARAMETER MailboxStoreName
Exact display name of the source Exchange mailbox, obtained with -ListStores.

.PARAMETER ArchiveStoreName
Exact display name of the destination Online Archive, obtained with
-ListStores.

.PARAMETER Apply
Enables folder creation and real moves. Without this switch, the script only
creates a preview, log, and CSV report.

.PARAMETER StartYear
Earliest year the script can consider. Default: 2022.

.PARAMETER KeepYears
Number of recent years to keep in the primary mailbox, including the current
year. Default: 2. In 2026, 1 keeps 2026; 2 keeps 2025-2026; 3 keeps
2024-2026.

.PARAMETER MaxItems
Maximum number of items per batch. Default: 50 for a single run. With -Repeat,
the default becomes 500 when MaxItems is not explicitly provided.

.PARAMETER JanuaryOnly
Runs only during January. In other months, exits without opening Outlook.

.PARAMETER Repeat
Automatically repeats batches until no candidates remain. Closes and reopens
Outlook between batches. Requires -Apply. Runs one final recovery phase for
skipped items and displays batch and total progress with ETA.

.PARAMETER RepeatPauseSeconds
Pause between Outlook shutdown and the next batch in Repeat mode.
Default: 10 seconds. This is not a timeout.

.PARAMETER SkipPending
Explicitly archives a previous pending-move.json as skipped, excludes that item
from the current cycle, and continues. The file is renamed and retained for
audit. Repeat mode enables this behavior automatically.

.PARAMETER ReceivedFolderName
Destination folder name for received items. Default: Received.

.PARAMETER SentFolderName
Destination folder name for sent items. Default: Sent.

.PARAMETER CalendarFolderName
Destination folder name for calendar items. Default: Calendar.

.PARAMETER ExchangeEndpoint
HTTPS endpoint used only to test Exchange reachability.
Default: https://outlook.office365.com/.

.PARAMETER StateDirectory
Directory for logs, reports, lock files, and quarantine records. When empty,
uses %LOCALAPPDATA%\OutlookEmailArchiver.

.PARAMETER MaxMoveAttempts
Maximum immediate Move attempts per item. Default: 3.

.PARAMETER RetryBaseDelaySeconds
Base retry delay multiplied by the attempt number. Default: 5 seconds.

.PARAMETER OutlookShutdownTimeoutSeconds
Maximum wait for Outlook to close between batches. Default: 180 seconds.

.PARAMETER ConnectivityStartupTimeoutSeconds
Maximum wait for Windows network and Exchange at batch startup.
Default: 60 seconds.

.PARAMETER ConnectivityFailureTimeoutSeconds
Maximum connectivity recheck after a Move error. Default: 30 seconds.

.EXAMPLE
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned -File .\Invoke-OutlookEmailArchiver.ps1 -ListStores

.EXAMPLE
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned -File .\Invoke-OutlookEmailArchiver.ps1 `
  -MailboxStoreName "Primary mailbox" -ArchiveStoreName "Online Archive - User"

.EXAMPLE
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned -File .\Invoke-OutlookEmailArchiver.ps1 `
  -MailboxStoreName "Primary mailbox" -ArchiveStoreName "Online Archive - User" `
  -Apply -MaxItems 5

.EXAMPLE
powershell.exe -STA -NoProfile -ExecutionPolicy RemoteSigned -File .\Invoke-OutlookEmailArchiver.ps1 `
  -MailboxStoreName "Primary mailbox" -ArchiveStoreName "Online Archive - User" `
  -KeepYears 2 -Apply -Repeat

.NOTES
Requirements:
- Windows and configured classic Outlook.
- Online Archive visible in the Outlook profile.
- Execution in the same user's interactive session.
- Outlook fully closed before startup.

Outlook Object Model is unsuitable for Windows services and unattended
scheduled tasks:
https://learn.microsoft.com/microsoft-365-apps/outlook/user-interface/oom-unsuitable-in-windows-service

Runtime files are stored by default in:
%LOCALAPPDATA%\OutlookEmailArchiver

Logs never contain subject, body, sender, recipients, or attachment names.
They can contain EntryID, StoreID, folder names, and operational metadata.

Before using -Apply:
1. Run -ListStores.
2. Run preview and compare counts with Outlook.
3. Run a five-item pilot.
4. Verify source and destination manually.

Failed Move calls are retried. Safe failures are skipped for the current
cycle. Ambiguous failures are quarantined and do not block later items. A
zero-progress batch stops Repeat and final recovery.

Before every batch and after a Move failure, the script verifies Windows
network availability, the configured HTTPS endpoint, and Outlook Exchange
connection state. Connectivity loss stops the cycle without skipping the
current item.

This script moves original items. Online Archive is not a backup. Existing
Exchange retention policies are not changed and can affect behavior.
#>
#requires -Version 5.1
[CmdletBinding()]
param(
    [switch]$Help,
    [switch]$ListStores,
    [string]$MailboxStoreName = '',
    [string]$ArchiveStoreName = '',
    [switch]$Apply,
    [ValidateRange(1900, 9998)]
    [int]$StartYear = 2022,
    [ValidateRange(1, 100)]
    [int]$KeepYears = 2,
    [ValidateRange(1, 10000)]
    [int]$MaxItems = 50,
    [switch]$JanuaryOnly,
    [switch]$Repeat,
    [ValidateRange(0, 300)]
    [int]$RepeatPauseSeconds = 10,
    [switch]$SkipPending,
    [ValidateNotNullOrEmpty()]
    [string]$ReceivedFolderName = 'Received',
    [ValidateNotNullOrEmpty()]
    [string]$SentFolderName = 'Sent',
    [ValidateNotNullOrEmpty()]
    [string]$CalendarFolderName = 'Calendar',
    [ValidateNotNullOrEmpty()]
    [string]$ExchangeEndpoint = 'https://outlook.office365.com/',
    [string]$StateDirectory = '',
    [ValidateRange(1, 10)]
    [int]$MaxMoveAttempts = 3,
    [ValidateRange(0, 300)]
    [int]$RetryBaseDelaySeconds = 5,
    [ValidateRange(10, 1800)]
    [int]$OutlookShutdownTimeoutSeconds = 180,
    [ValidateRange(1, 300)]
    [int]$ConnectivityStartupTimeoutSeconds = 60,
    [ValidateRange(1, 300)]
    [int]$ConnectivityFailureTimeoutSeconds = 30
)

if ($Repeat -and -not $PSBoundParameters.ContainsKey('MaxItems')) {
    $MaxItems = 500
}

function Release-ComObject {
    param([object]$Value)

    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Value)
    }
}

function Get-OutlookProcessCount {
    $processes = [Diagnostics.Process]::GetProcessesByName('OUTLOOK')
    try {
        $processes.Count
    }
    finally {
        foreach ($process in $processes) {
            $process.Dispose()
        }
    }
}

function Test-ExchangeConnectivity {
    param(
        [object]$Namespace,
        [string]$Endpoint
    )

    $networkAvailable = [Net.NetworkInformation.NetworkInterface]::GetIsNetworkAvailable()
    $exchangeMode = -1
    try {
        $exchangeMode = [int]$Namespace.ExchangeConnectionMode
    }
    catch {
        $exchangeMode = -1
    }
    $exchangeConnected = $exchangeMode -in @(500, 600, 700, 800)

    $endpointReachable = $false
    $response = $null
    try {
        $request = [Net.WebRequest]::Create($Endpoint)
        $request.Method = 'HEAD'
        $request.Timeout = 8000
        $request.AllowAutoRedirect = $false
        $response = $request.GetResponse()
        $endpointReachable = $true
    }
    catch [Net.WebException] {
        $endpointReachable = $null -ne $_.Exception.Response
    }
    finally {
        if ($null -ne $response) {
            $response.Close()
        }
    }

    $reason = 'Connected'
    if (-not $networkAvailable) {
        $reason = 'WindowsNetworkUnavailable'
    }
    elseif (-not $endpointReachable) {
        $reason = 'ExchangeEndpointUnreachable'
    }
    elseif (-not $exchangeConnected) {
        $reason = "OutlookExchangeMode$exchangeMode"
    }

    [pscustomobject]@{
        IsAvailable = $networkAvailable -and $endpointReachable -and $exchangeConnected
        Reason = $reason
        ExchangeMode = $exchangeMode
        NetworkAvailable = $networkAvailable
        EndpointReachable = $endpointReachable
        Endpoint = $Endpoint
    }
}

function Wait-ExchangeConnectivity {
    param(
        [object]$Namespace,
        [string]$Endpoint,
        [ValidateRange(1, 300)]
        [int]$TimeoutSeconds = 60,
        [ValidateRange(1, 60)]
        [int]$PollSeconds = 5
    )

    $timer = [Diagnostics.Stopwatch]::StartNew()
    do {
        $status = Test-ExchangeConnectivity $Namespace $Endpoint
        if ($status.IsAvailable) {
            return $status
        }
        if ($timer.Elapsed.TotalSeconds -ge $TimeoutSeconds) {
            return $status
        }
        Start-Sleep -Seconds $PollSeconds
    }
    while ($true)
}

function Wait-OutlookProcessExit {
    param([ValidateRange(1, 1800)][int]$TimeoutSeconds = 180)

    $timer = [Diagnostics.Stopwatch]::StartNew()
    while ((Get-OutlookProcessCount) -gt 0) {
        if ($timer.Elapsed.TotalSeconds -ge $TimeoutSeconds) {
            throw "Outlook did not close within $TimeoutSeconds seconds. The cycle was stopped."
        }
        Start-Sleep -Seconds 1
    }
}

function Test-OutlookUserVisible {
    param([object]$Application)

    $explorer = $null
    $inspector = $null
    try {
        $explorer = $Application.ActiveExplorer()
        $inspector = $Application.ActiveInspector()
        ($null -ne $explorer) -or ($null -ne $inspector)
    }
    catch [Runtime.InteropServices.COMException] {
        $false
    }
    finally {
        Release-ComObject $inspector
        Release-ComObject $explorer
    }
}

function Get-ArchiveYears {
    param([datetime]$Today, [int]$FirstYear, [int]$YearsToKeep)

    for ($year = $FirstYear; $year -le $Today.Year - $YearsToKeep; $year++) {
        $year
    }
}

function Get-KeepYearsLabel {
    param([datetime]$Today, [int]$YearsToKeep)

    if ($YearsToKeep -eq 1) {
        "The primary mailbox keeps $($Today.Year) (1 year)."
    }
    else {
        $firstYearKept = $Today.Year - $YearsToKeep + 1
        "The primary mailbox keeps years $firstYearKept through $($Today.Year) ($YearsToKeep years)."
    }
}

function Get-YearBounds {
    param([int]$Year)

    [pscustomobject]@{
        Start = [datetime]::new($Year, 1, 1)
        End = [datetime]::new($Year + 1, 1, 1)
    }
}

function Get-DateSpec {
    param([ValidateSet('Received', 'Sent', 'Calendar')][string]$Category)

    switch ($Category) {
        'Received' {
            @{
                Property = 'ReceivedTime'
                Schema = 'http://schemas.microsoft.com/mapi/proptag/0x0E060040'
            }
        }
        'Sent' {
            @{
                Property = 'SentOn'
                Schema = 'http://schemas.microsoft.com/mapi/proptag/0x00390040'
            }
        }
        'Calendar' {
            @{
                Property = 'End'
                Schema = 'http://schemas.microsoft.com/mapi/id/{00062002-0000-0000-C000-000000000046}/820E0040'
            }
        }
    }
}

function ConvertTo-DaslDateLiteral {
    param([datetime]$LocalDate)

    $LocalDate.ToUniversalTime().ToString('g', [Globalization.CultureInfo]::CurrentCulture)
}

function Get-YearFilter {
    param([string]$Category, [int]$Year)

    $spec = Get-DateSpec $Category
    $bounds = Get-YearBounds $Year
    $startUtc = ConvertTo-DaslDateLiteral $bounds.Start
    $endUtc = ConvertTo-DaslDateLiteral $bounds.End
    '@SQL="{0}" >= ''{1}'' AND "{0}" < ''{2}''' -f $spec.Schema, $startUtc, $endUtc
}

function Get-ItemDate {
    param([object]$Item, [string]$Category)

    $spec = Get-DateSpec $Category
    $property = $spec.Property
    try {
        $date = $Item.$property
        if ($date -is [datetime]) {
            return $date
        }
    }
    catch [Management.Automation.PropertyNotFoundException] {
    }
    catch [Runtime.InteropServices.COMException] {
    }

    $propertyAccessor = $null
    try {
        $propertyAccessor = $Item.PropertyAccessor
        $utcDate = $propertyAccessor.GetProperty($spec.Schema)
        if ($utcDate -isnot [datetime]) {
            throw "MAPI date property '$($spec.Schema)' is not a valid date."
        }
        $propertyAccessor.UTCToLocalTime($utcDate)
    }
    catch {
        $messageClass = 'sconosciuta'
        try {
            $messageClass = [string]$Item.MessageClass
        }
        catch {
        }
        throw "Cannot read $property from a $messageClass item. $($_.Exception.Message)"
    }
    finally {
        Release-ComObject $propertyAccessor
    }
}

function Get-ItemMoveDiagnostics {
    param([object]$Item)

    $diagnostics = [ordered]@{}
    foreach ($property in @(
        'MessageClass', 'Size', 'DownloadState', 'BodyFormat',
        'Sensitivity', 'Permission'
    )) {
        try {
            $diagnostics[$property] = $Item.$property
        }
        catch [Management.Automation.PropertyNotFoundException] {
            $diagnostics[$property] = $null
        }
        catch [Runtime.InteropServices.COMException] {
            $diagnostics[$property] = $null
        }
    }

    $attachments = $null
    $attachment = $null
    $attachmentTypes = [Collections.Generic.List[int]]::new()
    $attachmentTotalBytes = 0L
    try {
        $attachments = $Item.Attachments
        $diagnostics['AttachmentCount'] = $attachments.Count
        for ($i = 1; $i -le $attachments.Count; $i++) {
            $attachment = $attachments.Item($i)
            try {
                $attachmentTypes.Add([int]$attachment.Type)
                try {
                    $attachmentTotalBytes += [long]$attachment.Size
                }
                catch [Runtime.InteropServices.COMException] {
                }
            }
            finally {
                Release-ComObject $attachment
                $attachment = $null
            }
        }
    }
    catch [Management.Automation.PropertyNotFoundException] {
        $diagnostics['AttachmentCount'] = $null
    }
    catch [Runtime.InteropServices.COMException] {
        $diagnostics['AttachmentCount'] = $null
    }
    finally {
        Release-ComObject $attachment
        Release-ComObject $attachments
    }
    $diagnostics['AttachmentTypes'] = @($attachmentTypes)
    $diagnostics['AttachmentTotalBytes'] = $attachmentTotalBytes
    $diagnostics
}

function Get-FolderItemCount {
    param([object]$Folder)

    $propertyAccessor = $null
    try {
        $propertyAccessor = $Folder.PropertyAccessor
        [int]$propertyAccessor.GetProperty(
            'http://schemas.microsoft.com/mapi/proptag/0x36020003'
        )
    }
    catch {
        throw "Cannot read the MAPI item count for folder '$($Folder.Name)'. $($_.Exception.Message)"
    }
    finally {
        Release-ComObject $propertyAccessor
    }
}

function Test-DateInYear {
    param([datetime]$Date, [int]$Year)

    $bounds = Get-YearBounds $Year
    $Date -ge $bounds.Start -and $Date -lt $bounds.End
}

function Write-ArchiveLog {
    param([string]$Path, [string]$Event, [hashtable]$Data = @{})

    $record = @{ Time = (Get-Date).ToString('o'); Event = $Event }
    foreach ($key in $Data.Keys) {
        $record[$key] = $Data[$key]
    }
    $json = ConvertTo-Json -InputObject $record -Depth 6 -Compress
    Add-Content -LiteralPath $Path -Value $json -Encoding UTF8 -ErrorAction Stop
}

function Format-Duration {
    param([double]$Seconds)

    $roundedSeconds = [Math]::Max(0, [Math]::Round($Seconds))
    $duration = [TimeSpan]::FromSeconds($roundedSeconds)
    if ($duration.Days -gt 0) {
        '{0}g {1:00}:{2:00}:{3:00}' -f $duration.Days, $duration.Hours,
            $duration.Minutes, $duration.Seconds
    }
    else {
        '{0:00}:{1:00}:{2:00}' -f [int]$duration.TotalHours,
            $duration.Minutes, $duration.Seconds
    }
}

function Complete-ArchiveProgress {
    param([string]$RunMode)

    Write-Progress -Id 1 -Activity 'Current batch' -Completed
    if ($RunMode -eq 'Repeat') {
        Write-Progress -Id 2 -Activity 'Repeat total' -Completed
    }
}

function Find-Store {
    param([object]$Namespace, [string]$DisplayName)

    $stores = $Namespace.Stores
    $match = $null
    $matchCount = 0
    try {
        for ($i = 1; $i -le $stores.Count; $i++) {
            $store = $stores.Item($i)
            if ([string]::Equals($store.DisplayName, $DisplayName, [StringComparison]::OrdinalIgnoreCase)) {
                $matchCount++
                if ($null -eq $match) {
                    $match = $store
                }
                else {
                    Release-ComObject $store
                }
            }
            else {
                Release-ComObject $store
            }
        }
    }
    finally {
        Release-ComObject $stores
    }
    if ($matchCount -ne 1) {
        Release-ComObject $match
        throw "Mailbox or archive name is missing or ambiguous: '$DisplayName'. Run -ListStores."
    }
    $match
}

function Get-InboxJobs {
    param(
        [object]$Folder,
        [string[]]$Segments = @(),
        [string]$LogPath,
        [string]$DestinationName
    )

    if ($Folder.DefaultItemType -eq 0) {
        [pscustomobject]@{
            Folder = $Folder
            Category = 'Received'
            DestinationName = $DestinationName
            Segments = $Segments
        }
    }
    else {
        Write-Warning "Non-mail folder skipped: $($Folder.FolderPath)"
        Write-ArchiveLog $LogPath 'NonMailFolderSkipped' @{ Folder = $Folder.FolderPath }
    }

    $children = $Folder.Folders
    for ($i = 1; $i -le $children.Count; $i++) {
        $child = $children.Item($i)
        Get-InboxJobs -Folder $child `
            -Segments (@($Segments) + @([string]$child.Name)) `
            -LogPath $LogPath -DestinationName $DestinationName
    }
    Release-ComObject $children
}

function Get-CandidateSnapshot {
    param(
        [object]$Job,
        [int]$Year,
        [ValidateRange(0, 10000)]
        [int]$IdLimit,
        [object]$SkipEntryIds,
        [object]$SkippedRecords
    )

    $ids = [Collections.Generic.List[string]]::new()
    $candidateCount = 0
    $recurringSkipped = 0
    $items = $Job.Folder.Items
    $restricted = $null
    try {
        if ($Job.Category -eq 'Calendar') {
            $items.IncludeRecurrences = $false
        }
        $restricted = $items.Restrict((Get-YearFilter $Job.Category $Year))
        if ($Job.Category -eq 'Calendar') {
            for ($i = $restricted.Count; $i -ge 1; $i--) {
                $item = $restricted.Item($i)
                try {
                    if ($null -ne $SkipEntryIds -and
                        $SkipEntryIds.Contains([string]$item.EntryID)) {
                        continue
                    }
                    if ($item.IsRecurring) {
                        $recurringSkipped++
                    }
                    else {
                        $candidateCount++
                        if ($ids.Count -lt $IdLimit) {
                            $date = Get-ItemDate $item $Job.Category
                            if ($date -isnot [datetime] -or -not (Test-DateInYear $date $Year)) {
                                throw "Inconsistent date filter in $($Job.Folder.FolderPath), year $Year."
                            }
                            $ids.Add([string]$item.EntryID)
                        }
                    }
                }
                finally {
                    Release-ComObject $item
                }
            }
        }
        else {
            $skippedInSnapshot = 0
            if ($null -ne $SkippedRecords) {
                foreach ($record in $SkippedRecords) {
                    if ($record.Year -eq $Year -and
                        $record.Category -eq $Job.Category -and
                        (Test-SameEntryId $record.SourceFolderID $Job.Folder.EntryID)) {
                        $skippedInSnapshot++
                    }
                }
            }
            $candidateCount = [Math]::Max(0, $restricted.Count - $skippedInSnapshot)
            for ($i = $restricted.Count; $i -ge 1 -and $ids.Count -lt $IdLimit; $i--) {
                $item = $restricted.Item($i)
                try {
                    if ($null -ne $SkipEntryIds -and
                        $SkipEntryIds.Contains([string]$item.EntryID)) {
                        continue
                    }
                    $date = Get-ItemDate $item $Job.Category
                    if ($date -isnot [datetime] -or -not (Test-DateInYear $date $Year)) {
                        throw "Inconsistent date filter in $($Job.Folder.FolderPath), year $Year."
                    }
                    $ids.Add([string]$item.EntryID)
                }
                finally {
                    Release-ComObject $item
                }
            }
        }
    }
    finally {
        Release-ComObject $restricted
        Release-ComObject $items
    }

    [pscustomobject]@{
        Year = $Year
        Category = $Job.Category
        DestinationName = $Job.DestinationName
        SourceFolder = $Job.Folder
        SourcePath = $Job.Folder.FolderPath
        Segments = $Job.Segments
        EntryIds = $ids
        Count = $candidateCount
        RecurringSkipped = $recurringSkipped
        Destination = (
            @([string]$Year, [string]$Job.DestinationName) +
            @($Job.Segments)
        ) -join '\'
    }
}

function Find-ChildFolder {
    param([object]$Parent, [string]$Name)

    $folders = $Parent.Folders
    $found = $null
    $matches = 0
    try {
        for ($i = 1; $i -le $folders.Count; $i++) {
            $folder = $folders.Item($i)
            if ([string]::Equals($folder.Name, $Name, [StringComparison]::OrdinalIgnoreCase)) {
                $matches++
                if ($null -eq $found) {
                    $found = $folder
                }
                else {
                    Release-ComObject $folder
                }
            }
            else {
                Release-ComObject $folder
            }
        }
    }
    finally {
        Release-ComObject $folders
    }
    if ($matches -gt 1) {
        Release-ComObject $found
        throw "Ambiguous folder name in the archive: '$Name'."
    }
    $found
}

function Get-ArchiveTarget {
    param(
        [object]$Root,
        [object]$Snapshot,
        [switch]$Create
    )

    $current = $Root
    $segments =
        @([string]$Snapshot.Year, [string]$Snapshot.DestinationName) +
        @($Snapshot.Segments)
    for ($i = 0; $i -lt $segments.Count; $i++) {
        $expectedType = 0
        if ($i -eq 1 -and $Snapshot.Category -eq 'Calendar') {
            $expectedType = 1
        }
        $next = Find-ChildFolder $current $segments[$i]
        if ($null -eq $next) {
            if (-not $Create) {
                return $null
            }
            $folders = $current.Folders
            try {
                if ($expectedType -eq 1) {
                    $next = $folders.Add($segments[$i], 9)
                }
                else {
                    $next = $folders.Add($segments[$i])
                }
            }
            finally {
                Release-ComObject $folders
            }
        }
        if ($next.DefaultItemType -ne $expectedType) {
            throw "Incompatible archive folder type: $($Snapshot.Destination)."
        }
        if ($current -ne $Root) {
            Release-ComObject $current
        }
        $current = $next
    }
    $current
}

function Test-SameEntryId {
    param([string]$First, [string]$Second)

    [string]::Equals($First, $Second, [StringComparison]::OrdinalIgnoreCase)
}

function Write-PendingMove {
    param([string]$Path, [hashtable]$Data)

    $temporaryPath = "$Path.$PID.tmp"
    $json = ConvertTo-Json -InputObject $Data -Depth 5
    [IO.File]::WriteAllText($temporaryPath, $json, [Text.UTF8Encoding]::new($false))
    [IO.File]::Move($temporaryPath, $Path)
}

function Move-PendingToQuarantine {
    param([string]$Path, [string]$Reason)

    $directory = Split-Path -Parent $Path
    $destination = Join-Path $directory (
        'pending-move-{0}-{1}.json' -f $Reason,
        (Get-Date).ToString('yyyyMMdd-HHmmss-fff')
    )
    Move-Item -LiteralPath $Path -Destination $destination -ErrorAction Stop
    $destination
}

function Invoke-VerifiedMove {
    param(
        [object]$Application,
        [object]$Namespace,
        [object]$SourceStore,
        [object]$ArchiveStore,
        [object]$Snapshot,
        [object]$Target,
        [string]$EntryId,
        [string]$PendingPath,
        [string]$LogPath,
        [string]$ExchangeEndpoint,
        [ValidateRange(1, 300)]
        [int]$ConnectivityFailureTimeoutSeconds,
        [ValidateRange(0, 300)]
        [int]$RetryBaseDelaySeconds,
        [ValidateRange(1, 10)]
        [int]$Attempt = 1,
        [ValidateRange(1, 10)]
        [int]$MaxAttempts = 3
    )

    if (Test-OutlookUserVisible $Application) {
        return [pscustomobject]@{ Status = 'StopForOutlook'; ElapsedSeconds = 0.0 }
    }
    if (Test-Path -LiteralPath $PendingPath) {
        throw "A previous move requires review: $PendingPath."
    }

    $item = $null
    $parent = $null
    $moved = $null
    $movedParent = $null
    $sourceCheck = $null
    $itemDiagnostics = $null
    $timer = [Diagnostics.Stopwatch]::StartNew()
    try {
        $item = $Namespace.GetItemFromID($EntryId, $SourceStore.StoreID)
        $parent = $item.Parent
        if (-not (Test-SameEntryId $parent.EntryID $Snapshot.SourceFolder.EntryID) -or
            -not (Test-SameEntryId $parent.StoreID $SourceStore.StoreID)) {
            Write-ArchiveLog $LogPath 'CandidateChangedFolder' @{
                EntryID = $EntryId
                ExpectedFolder = $Snapshot.SourcePath
            }
            $timer.Stop()
            return [pscustomobject]@{
                Status = 'SkippedChanged'
                ElapsedSeconds = [Math]::Round($timer.Elapsed.TotalSeconds, 2)
            }
        }

        $date = Get-ItemDate $item $Snapshot.Category
        if ($date -isnot [datetime] -or -not (Test-DateInYear $date $Snapshot.Year) -or
            ($Snapshot.Category -eq 'Calendar' -and $item.IsRecurring)) {
            Write-ArchiveLog $LogPath 'CandidateChangedDate' @{
                EntryID = $EntryId
                Year = $Snapshot.Year
                Category = $Snapshot.Category
            }
            $timer.Stop()
            return [pscustomobject]@{
                Status = 'SkippedChanged'
                ElapsedSeconds = [Math]::Round($timer.Elapsed.TotalSeconds, 2)
            }
        }
        if (Test-OutlookUserVisible $Application) {
            $timer.Stop()
            return [pscustomobject]@{
                Status = 'StopForOutlook'
                ElapsedSeconds = [Math]::Round($timer.Elapsed.TotalSeconds, 2)
            }
        }

        $destinationCountBefore = Get-FolderItemCount $Target

        $pending = @{
            Time = (Get-Date).ToString('o')
            SourceStoreID = $SourceStore.StoreID
            SourceFolderID = $Snapshot.SourceFolder.EntryID
            SourceEntryID = $item.EntryID
            DestinationStoreID = $ArchiveStore.StoreID
            DestinationFolderID = $Target.EntryID
            Destination = $Snapshot.Destination
            Category = $Snapshot.Category
            Year = $Snapshot.Year
            ItemDate = $date.ToString('o')
            DestinationCountBefore = $destinationCountBefore
        }
        Write-PendingMove $PendingPath $pending
        try {
            $moved = $item.Move($Target)
        }
        catch {
            $moveException = $_.Exception.GetBaseException()
            if ($moveException -isnot [Runtime.InteropServices.COMException]) {
                throw
            }
            $itemDiagnostics = Get-ItemMoveDiagnostics $item
            $connectivity = Wait-ExchangeConnectivity `
                -Namespace $Namespace -Endpoint $ExchangeEndpoint `
                -TimeoutSeconds $ConnectivityFailureTimeoutSeconds `
                -PollSeconds 5
            if (-not $connectivity.IsAvailable) {
                $timer.Stop()
                $elapsedSeconds = [Math]::Round($timer.Elapsed.TotalSeconds, 2)
                $networkPendingPath = Move-PendingToQuarantine $PendingPath 'network'
                Write-ArchiveLog $LogPath 'ConnectivityLost' @{
                    SourceEntryID = $pending.SourceEntryID
                    Destination = $Snapshot.Destination
                    Error = $moveException.Message
                    HResult = ('0x{0:X8}' -f $moveException.HResult)
                    Reason = $connectivity.Reason
                    ExchangeMode = $connectivity.ExchangeMode
                    PendingAudit = $networkPendingPath
                    Diagnostics = $itemDiagnostics
                }
                return [pscustomobject]@{
                    Status = 'StopForConnectivity'
                    ElapsedSeconds = $elapsedSeconds
                    Reason = $connectivity.Reason
                    HResult = ('0x{0:X8}' -f $moveException.HResult)
                    PendingAudit = $networkPendingPath
                }
            }
            $sourceStillExists = $false
            try {
                $sourceCheck = $Namespace.GetItemFromID(
                    $pending.SourceEntryID, $pending.SourceStoreID
                )
                $sourceStillExists = $null -ne $sourceCheck
            }
            catch {
                $sourceException = $_.Exception.GetBaseException()
                if ($sourceException -isnot [Runtime.InteropServices.COMException]) {
                    throw
                }
                $sourceStillExists = $false
            }
            finally {
                Release-ComObject $sourceCheck
                $sourceCheck = $null
            }

            $destinationCountAfter = Get-FolderItemCount $Target

            if ($sourceStillExists -and
                $destinationCountAfter -eq $destinationCountBefore) {
                $timer.Stop()
                $elapsedSeconds = [Math]::Round($timer.Elapsed.TotalSeconds, 2)
                if ($Attempt -lt $MaxAttempts) {
                    Write-ArchiveLog $LogPath 'MoveRetry' @{
                        SourceEntryID = $pending.SourceEntryID
                        Destination = $Snapshot.Destination
                        Error = $moveException.Message
                        HResult = ('0x{0:X8}' -f $moveException.HResult)
                        Attempt = $Attempt
                        NextAttempt = $Attempt + 1
                        Diagnostics = $itemDiagnostics
                    }
                    Remove-Item -LiteralPath $PendingPath -ErrorAction Stop
                    Release-ComObject $parent
                    $parent = $null
                    Release-ComObject $item
                    $item = $null
                    $retryDelay = $RetryBaseDelaySeconds * $Attempt
                    Write-Warning (
                        'Move failed. Attempt {0}/{1} starts in {2}s -> {3}' -f `
                        ($Attempt + 1), $MaxAttempts, $retryDelay,
                        $Snapshot.Destination
                    )
                    Start-Sleep -Seconds $retryDelay
                    return Invoke-VerifiedMove -Application $Application `
                        -Namespace $Namespace -SourceStore $SourceStore `
                        -ArchiveStore $ArchiveStore -Snapshot $Snapshot `
                        -Target $Target -EntryId $EntryId `
                        -PendingPath $PendingPath -LogPath $LogPath `
                        -ExchangeEndpoint $ExchangeEndpoint `
                        -ConnectivityFailureTimeoutSeconds `
                            $ConnectivityFailureTimeoutSeconds `
                        -RetryBaseDelaySeconds $RetryBaseDelaySeconds `
                        -Attempt ($Attempt + 1) -MaxAttempts $MaxAttempts
                }
                Write-ArchiveLog $LogPath 'MoveSkipped' @{
                    SourceEntryID = $pending.SourceEntryID
                    Destination = $Snapshot.Destination
                    Error = $moveException.Message
                    HResult = ('0x{0:X8}' -f $moveException.HResult)
                    Attempts = $Attempt
                    ElapsedSeconds = $elapsedSeconds
                    Diagnostics = $itemDiagnostics
                }
                Remove-Item -LiteralPath $PendingPath -ErrorAction Stop
                return [pscustomobject]@{
                    Status = 'SkippedMoveError'
                    ElapsedSeconds = $elapsedSeconds
                    Error = $moveException.Message
                    HResult = ('0x{0:X8}' -f $moveException.HResult)
                }
            }

            $timer.Stop()
            $elapsedSeconds = [Math]::Round($timer.Elapsed.TotalSeconds, 2)
            if (-not $sourceStillExists -and
                $destinationCountAfter -eq ($destinationCountBefore + 1)) {
                Write-ArchiveLog $LogPath 'MoveSucceededInferred' @{
                    SourceEntryID = $pending.SourceEntryID
                    Destination = $Snapshot.Destination
                    Error = $moveException.Message
                    HResult = ('0x{0:X8}' -f $moveException.HResult)
                    DestinationCountBefore = $destinationCountBefore
                    DestinationCountAfter = $destinationCountAfter
                    ElapsedSeconds = $elapsedSeconds
                    Diagnostics = $itemDiagnostics
                }
                Remove-Item -LiteralPath $PendingPath -ErrorAction Stop
                return [pscustomobject]@{
                    Status = 'Moved'
                    Inferred = $true
                    ElapsedSeconds = $elapsedSeconds
                    HResult = ('0x{0:X8}' -f $moveException.HResult)
                }
            }

            $quarantinePath = Move-PendingToQuarantine $PendingPath 'ambiguous'
            Write-ArchiveLog $LogPath 'MoveSkippedAmbiguous' @{
                SourceEntryID = $pending.SourceEntryID
                Destination = $Snapshot.Destination
                Error = $moveException.Message
                HResult = ('0x{0:X8}' -f $moveException.HResult)
                SourceStillExists = $sourceStillExists
                DestinationCountBefore = $destinationCountBefore
                DestinationCountAfter = $destinationCountAfter
                QuarantinePath = $quarantinePath
                ElapsedSeconds = $elapsedSeconds
                Diagnostics = $itemDiagnostics
            }
            return [pscustomobject]@{
                Status = 'SkippedMoveAmbiguous'
                ElapsedSeconds = $elapsedSeconds
                Error = $moveException.Message
                HResult = ('0x{0:X8}' -f $moveException.HResult)
                QuarantinePath = $quarantinePath
            }
        }
        $movedParent = $moved.Parent
        if (-not (Test-SameEntryId $movedParent.EntryID $Target.EntryID) -or
            -not (Test-SameEntryId $movedParent.StoreID $ArchiveStore.StoreID)) {
            $itemDiagnostics = Get-ItemMoveDiagnostics $moved
            $timer.Stop()
            $elapsedSeconds = [Math]::Round($timer.Elapsed.TotalSeconds, 2)
            $quarantinePath = Move-PendingToQuarantine $PendingPath 'verification'
            Write-ArchiveLog $LogPath 'MoveSkippedAmbiguous' @{
                SourceEntryID = $pending.SourceEntryID
                Destination = $Snapshot.Destination
                Error = 'Move result could not be verified'
                HResult = 'VerificationFailed'
                QuarantinePath = $quarantinePath
                ElapsedSeconds = $elapsedSeconds
                Diagnostics = $itemDiagnostics
            }
            return [pscustomobject]@{
                Status = 'SkippedMoveAmbiguous'
                ElapsedSeconds = $elapsedSeconds
                Error = 'Move result could not be verified'
                HResult = 'VerificationFailed'
                QuarantinePath = $quarantinePath
            }
        }
        $timer.Stop()
        $elapsedSeconds = [Math]::Round($timer.Elapsed.TotalSeconds, 2)
        Write-ArchiveLog $LogPath 'MoveSucceeded' @{
            SourceEntryID = $pending.SourceEntryID
            NewEntryID = $moved.EntryID
            Destination = $Snapshot.Destination
            ElapsedSeconds = $elapsedSeconds
        }
        Remove-Item -LiteralPath $PendingPath -ErrorAction Stop
        [pscustomobject]@{
            Status = 'Moved'
            ElapsedSeconds = $elapsedSeconds
        }
    }
    finally {
        if ($timer.IsRunning) {
            $timer.Stop()
        }
        Release-ComObject $movedParent
        Release-ComObject $moved
        Release-ComObject $sourceCheck
        Release-ComObject $parent
        Release-ComObject $item
    }
}

function Invoke-OutlookEmailArchiverCore {
    param(
        [switch]$ListStores,
        [string]$MailboxStoreName,
        [string]$ArchiveStoreName,
        [switch]$Apply,
        [int]$StartYear,
        [int]$KeepYears,
        [int]$MaxItems,
        [switch]$JanuaryOnly,
        [switch]$SuppressPlan,
        [object]$SkipEntryIds,
        [object]$SkippedRecords,
        [object]$CycleStats,
        [switch]$SkipPending,
        [ValidateSet('Single', 'Repeat', 'Recovery')]
        [string]$RunMode = 'Single',
        [int]$RunBlockNumber = 1,
        [int]$RepeatPauseSecondsForEta = 0,
        [string]$ReceivedFolderName,
        [string]$SentFolderName,
        [string]$CalendarFolderName,
        [string]$ExchangeEndpoint,
        [string]$StateDirectory,
        [int]$MaxMoveAttempts,
        [int]$RetryBaseDelaySeconds,
        [int]$ConnectivityStartupTimeoutSeconds,
        [int]$ConnectivityFailureTimeoutSeconds
    )

    Set-StrictMode -Version 2.0
    $ErrorActionPreference = 'Stop'
    $setupTimer = [Diagnostics.Stopwatch]::StartNew()
    if ($null -eq $SkipEntryIds) {
        $SkipEntryIds = [Collections.Generic.HashSet[string]]::new(
            [StringComparer]::OrdinalIgnoreCase
        )
    }
    if ($null -eq $SkippedRecords) {
        $SkippedRecords = [Collections.Generic.List[object]]::new()
    }
    if ($null -eq $CycleStats) {
        $CycleStats = [pscustomobject]@{
            Moved = 0
            Skipped = 0
            LastBlockMoved = 0
            LastBlockSkipped = 0
        }
    }
    if ($null -eq $CycleStats.PSObject.Properties['LastBlockMoved']) {
        $CycleStats | Add-Member NoteProperty LastBlockMoved 0
    }
    if ($null -eq $CycleStats.PSObject.Properties['LastBlockSkipped']) {
        $CycleStats | Add-Member NoteProperty LastBlockSkipped 0
    }
    $CycleStats.LastBlockMoved = 0
    $CycleStats.LastBlockSkipped = 0
    if ($JanuaryOnly -and (Get-Date).Month -ne 1) {
        Write-Host "Current month is not January. No action was taken."
        return 0
    }
    if ($Apply -and $ListStores) {
        throw "-Apply cannot be combined with -ListStores."
    }
    if (-not $ListStores -and
        ([string]::IsNullOrWhiteSpace($MailboxStoreName) -or
         [string]::IsNullOrWhiteSpace($ArchiveStoreName))) {
        throw "Specify -MailboxStoreName and -ArchiveStoreName; run -ListStores first."
    }
    if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
        throw "Start Windows PowerShell with -STA."
    }
    if ((Get-OutlookProcessCount) -gt 0) {
        throw "Outlook is already running. Close it completely and try again."
    }

    $application = $null
    $namespace = $null
    $sourceStore = $null
    $archiveStore = $null
    $archiveRoot = $null
    $lock = $null
    $logPath = $null
    $leaveOutlookRunning = $false
    try {
        if ([string]::IsNullOrWhiteSpace($StateDirectory)) {
            $localData = [Environment]::GetFolderPath(
                [Environment+SpecialFolder]::LocalApplicationData
            )
            if ([string]::IsNullOrWhiteSpace($localData)) {
                throw "LocalApplicationData is unavailable."
            }
            $StateDirectory = Join-Path $localData 'OutlookEmailArchiver'
        }
        else {
            $StateDirectory = [IO.Path]::GetFullPath($StateDirectory)
        }
        [void][IO.Directory]::CreateDirectory($StateDirectory)
        try {
            $lock = [IO.File]::Open(
                (Join-Path $StateDirectory 'archive.lock'),
                'OpenOrCreate', 'ReadWrite', 'None'
            )
        }
        catch {
            throw "Another script instance is already running."
        }
        $pendingPath = Join-Path $StateDirectory 'pending-move.json'
        $runName = '{0}-{1}' -f (Get-Date).ToString('yyyyMMdd-HHmmss-fff'), $PID
        $logPath = Join-Path $StateDirectory "$runName.jsonl"
        Write-Host "Script version: 1.0.0"
        Write-Host "Local log: $logPath"
        if ($Apply -and (Test-Path -LiteralPath $pendingPath)) {
            if (-not $SkipPending) {
                throw "A previous operation requires review: $pendingPath. Use -SkipPending to retain it as skipped and continue."
            }
            $pendingState = Get-Content -LiteralPath $pendingPath -Raw |
                ConvertFrom-Json -ErrorAction Stop
            if ([string]::IsNullOrWhiteSpace([string]$pendingState.SourceEntryID) -or
                [string]::IsNullOrWhiteSpace([string]$pendingState.SourceFolderID) -or
                $null -eq $pendingState.Year -or
                [string]::IsNullOrWhiteSpace([string]$pendingState.Category)) {
                throw "pending-move.json is invalid and cannot be archived automatically."
            }
            if ($SkipEntryIds.Add([string]$pendingState.SourceEntryID)) {
                $SkippedRecords.Add([pscustomobject]@{
                    EntryID = [string]$pendingState.SourceEntryID
                    SourceFolderID = [string]$pendingState.SourceFolderID
                    Year = [int]$pendingState.Year
                    Category = [string]$pendingState.Category
                    Destination = [string]$pendingState.Destination
                    HResult = 'PreviousPending'
                })
                $CycleStats.Skipped++
            }
            $archivedPendingPath = Join-Path $StateDirectory (
                'pending-move-skipped-{0}.json' -f (Get-Date).ToString('yyyyMMdd-HHmmss-fff')
            )
            Move-Item -LiteralPath $pendingPath -Destination $archivedPendingPath -ErrorAction Stop
            Write-ArchiveLog $logPath 'PendingSkipped' @{
                SourceEntryID = [string]$pendingState.SourceEntryID
                Destination = [string]$pendingState.Destination
                ArchivedPending = $archivedPendingPath
            }
            Write-Warning "Previous pending record archived as skipped: $archivedPendingPath"
        }

        $application = New-Object -ComObject Outlook.Application
        $namespace = $application.GetNamespace('MAPI')
        if (Test-OutlookUserVisible $application) {
            $leaveOutlookRunning = $true
            throw "Outlook opened a window during startup. Close it and try again."
        }

        if ($ListStores) {
            $stores = $namespace.Stores
            try {
                $summary = [Collections.Generic.List[object]]::new()
                for ($i = 1; $i -le $stores.Count; $i++) {
                    $store = $stores.Item($i)
                    $root = $null
                    try {
                        $root = $store.GetRootFolder()
                        $summary.Add([pscustomobject]@{
                            DisplayName = $store.DisplayName
                            ExchangeStoreType = $store.ExchangeStoreType
                            IsDataFileStore = $store.IsDataFileStore
                            RootPath = $root.FolderPath
                        })
                    }
                    finally {
                        Release-ComObject $root
                        Release-ComObject $store
                    }
                }
                $summary | Format-Table -AutoSize | Out-Host
            }
            finally {
                Release-ComObject $stores
            }
            return 0
        }

        $sourceStore = Find-Store $namespace $MailboxStoreName
        $archiveStore = Find-Store $namespace $ArchiveStoreName
        if ($sourceStore.ExchangeStoreType -ne 0) {
            throw "The selected source is not a primary Exchange mailbox."
        }
        if ($archiveStore.ExchangeStoreType -notin @(1, 4) -or $archiveStore.IsDataFileStore) {
            throw "The selected destination does not appear to be an Exchange Online Archive."
        }
        if (Test-SameEntryId $sourceStore.StoreID $archiveStore.StoreID) {
            throw "Source and destination are the same store."
        }
        $archiveRoot = $archiveStore.GetRootFolder()
        Write-Host "Source: $($sourceStore.DisplayName)"
        Write-Host "Archive: $($archiveStore.DisplayName)"

        $today = Get-Date
        $years = @(Get-ArchiveYears $today $StartYear $KeepYears)
        Write-Host (Get-KeepYearsLabel $today $KeepYears)
        Write-ArchiveLog $logPath 'RunStarted' @{
            Version = '1.0.0'
            Apply = [bool]$Apply
            Source = $sourceStore.DisplayName
            Archive = $archiveStore.DisplayName
            KeepYears = $KeepYears
            MaxItems = $MaxItems
            ReceivedFolderName = $ReceivedFolderName
            SentFolderName = $SentFolderName
            CalendarFolderName = $CalendarFolderName
            ExchangeEndpoint = $ExchangeEndpoint
            MaxMoveAttempts = $MaxMoveAttempts
            RetryBaseDelaySeconds = $RetryBaseDelaySeconds
            TimeZone = [TimeZoneInfo]::Local.Id
            RunMode = $RunMode
            RunBlockNumber = $RunBlockNumber
        }
        if ($Apply) {
            $connectivity = Wait-ExchangeConnectivity `
                -Namespace $namespace -Endpoint $ExchangeEndpoint `
                -TimeoutSeconds $ConnectivityStartupTimeoutSeconds `
                -PollSeconds 5
            if (-not $connectivity.IsAvailable) {
                Write-ArchiveLog $logPath 'ConnectivityUnavailable' @{
                    Reason = $connectivity.Reason
                    ExchangeMode = $connectivity.ExchangeMode
                }
                Write-Warning (
                    'Network or Exchange is unavailable ({0}). No items were skipped; retry when connectivity is stable.' -f `
                    $connectivity.Reason
                )
                return 5
            }
        }

        $inbox = $sourceStore.GetDefaultFolder(6)
        $sent = $sourceStore.GetDefaultFolder(5)
        $calendar = $sourceStore.GetDefaultFolder(9)
        if ($null -eq $inbox -or $null -eq $sent -or $null -eq $calendar) {
            throw "A required default folder is unavailable."
        }
        if ($sent.DefaultItemType -ne 0 -or $calendar.DefaultItemType -ne 1) {
            throw "The Sent Items or Calendar default folder type is invalid."
        }
        $jobs = @(
            Get-InboxJobs -Folder $inbox -LogPath $logPath `
                -DestinationName $ReceivedFolderName
        )
        $jobs += @(
            [pscustomobject]@{
                Folder = $sent
                Category = 'Sent'
                DestinationName = $SentFolderName
                Segments = @()
            }
            [pscustomobject]@{
                Folder = $calendar
                Category = 'Calendar'
                DestinationName = $CalendarFolderName
                Segments = @()
            }
        )

        $plan = [Collections.Generic.List[object]]::new()
        $remainingIds = 0
        if ($Apply) {
            $remainingIds = $MaxItems
        }
        foreach ($year in $years) {
            foreach ($job in $jobs) {
                $idLimit = 0
                if ($Apply -and $remainingIds -gt 0) {
                    $idLimit = $remainingIds
                }
                $snapshot = Get-CandidateSnapshot $job $year $idLimit `
                    $SkipEntryIds $SkippedRecords
                $plan.Add($snapshot)
                $remainingIds -= $snapshot.EntryIds.Count
            }
        }

        $summary = @($plan | ForEach-Object {
            [pscustomobject]@{
                Year = $_.Year
                Category = $_.Category
                Source = $_.SourcePath
                Destination = $_.Destination
                Count = $_.Count
                RecurringSkipped = $_.RecurringSkipped
            }
        })
        $csvPath = Join-Path $StateDirectory "$runName-preview.csv"
        $summary | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8
        if (-not $SuppressPlan) {
            $groupedSummary = @(
                $summary | Group-Object Year, Category | ForEach-Object {
                    [pscustomobject]@{
                        Year = $_.Group[0].Year
                        Category = $_.Group[0].Category
                        Candidates = [int]((
                            $_.Group | Measure-Object Count -Sum
                        ).Sum)
                        RecurringSkipped = [int]((
                            $_.Group | Measure-Object RecurringSkipped -Sum
                        ).Sum)
                    }
                }
            )
            Write-Host ""
            Write-Host "CANDIDATE SUMMARY BY YEAR AND CATEGORY"
            $groupedSummary |
                Where-Object {
                    $_.Candidates -gt 0 -or $_.RecurringSkipped -gt 0
                } |
                Sort-Object Year, Category |
                Format-Table Year, Category, Candidates, RecurringSkipped `
                    -AutoSize | Out-Host
            Write-Host "FOLDER DETAILS"
            $summary | Where-Object { $_.Count -gt 0 -or $_.RecurringSkipped -gt 0 } |
                Format-Table Year, Category, Destination, Count, RecurringSkipped -AutoSize | Out-Host
        }
        $totalCandidates = [int](($summary | Measure-Object -Property Count -Sum).Sum)
        Write-Host "Candidates: $totalCandidates. Report: $csvPath"

        if (-not $Apply) {
            Write-ArchiveLog $logPath 'PreviewCompleted' @{
                Candidates = $totalCandidates
                Report = $csvPath
            }
            Write-Host "PREVIEW ONLY: no folders were created and no items were moved."
            return 0
        }

        $timedMoveCount = 0
        $totalTimedSeconds = 0.0
        $batchTarget = [Math]::Min($totalCandidates, $MaxItems)
        $setupSeconds = $setupTimer.Elapsed.TotalSeconds
        $repeatProcessedBeforeBlock =
            [int]$CycleStats.Moved + [int]$CycleStats.Skipped
        $repeatTarget = $repeatProcessedBeforeBlock + $totalCandidates
        if ($RunMode -eq 'Repeat') {
            Write-Host "Mode: REPEAT | batch $RunBlockNumber | maximum $MaxItems items."
            Write-Host "Items remaining at batch start: $totalCandidates."
        }
        elseif ($RunMode -eq 'Recovery') {
            Write-Host "Mode: RECOVERY | batch $RunBlockNumber."
        }
        else {
            Write-Host "Mode: SINGLE."
        }
        Write-Host "Current batch: $batchTarget items."

        $movedCount = 0
        $skippedCount = 0
        $stoppedForOutlook = $false
        $stoppedForConnectivity = $false
        $connectivityReason = ''
        foreach ($snapshot in $plan) {
            if ($snapshot.EntryIds.Count -eq 0) {
                continue
            }
            if (Test-OutlookUserVisible $application) {
                $stoppedForOutlook = $true
                break
            }
            $target = Get-ArchiveTarget $archiveRoot $snapshot -Create
            try {
                foreach ($entryId in $snapshot.EntryIds) {
                    $result = Invoke-VerifiedMove $application $namespace $sourceStore $archiveStore `
                        $snapshot $target $entryId $pendingPath $logPath `
                        -ExchangeEndpoint $ExchangeEndpoint `
                        -ConnectivityFailureTimeoutSeconds `
                            $ConnectivityFailureTimeoutSeconds `
                        -RetryBaseDelaySeconds $RetryBaseDelaySeconds `
                        -MaxAttempts $MaxMoveAttempts
                    if ($result.Status -eq 'StopForOutlook') {
                        $stoppedForOutlook = $true
                        break
                    }
                    if ($result.Status -eq 'StopForConnectivity') {
                        $stoppedForConnectivity = $true
                        $connectivityReason = [string]$result.Reason
                        break
                    }
                    if ($result.Status -eq 'Moved') {
                        $movedCount++
                        $CycleStats.Moved++
                        $CycleStats.LastBlockMoved++
                        $timedMoveCount++
                        $totalTimedSeconds += [double]$result.ElapsedSeconds
                    }
                    else {
                        $skippedCount++
                        $CycleStats.Skipped++
                        $CycleStats.LastBlockSkipped++
                        if ($result.Status -like 'SkippedMove*' -and
                            $SkipEntryIds.Add([string]$entryId)) {
                            $SkippedRecords.Add([pscustomobject]@{
                                EntryID = [string]$entryId
                                SourceFolderID = [string]$snapshot.SourceFolder.EntryID
                                Year = [int]$snapshot.Year
                                Category = [string]$snapshot.Category
                                Destination = [string]$snapshot.Destination
                                HResult = [string]$result.HResult
                            })
                        }
                    }

                    $processedCount = $movedCount + $skippedCount
                    $averageSeconds = 0.0
                    if ($timedMoveCount -gt 0) {
                        $averageSeconds = $totalTimedSeconds / $timedMoveCount
                    }
                    $remainingBatch = [Math]::Max(0, $batchTarget - $processedCount)
                    $batchPercent = 100.0
                    if ($batchTarget -gt 0) {
                        $batchPercent = 100.0 * $processedCount / $batchTarget
                    }
                    $remainingBatchSeconds = $averageSeconds * $remainingBatch
                    $batchEta = (Get-Date).AddSeconds($remainingBatchSeconds)
                    $batchStatus =
                        'Batch {0}/{1} ({2:N1}%) | Remaining {3} | Time left {4} | ETA {5:HH:mm:ss}' -f `
                        $processedCount, $batchTarget, $batchPercent,
                        $remainingBatch,
                        (Format-Duration $remainingBatchSeconds), $batchEta
                    $batchOperation =
                        'Last item {0:N2}s | Live average {1:N2}s' -f `
                        $result.ElapsedSeconds, $averageSeconds
                    $batchActivity = 'Outlook archiving - current batch'
                    if ($RunMode -eq 'Repeat') {
                        $batchActivity =
                            "Outlook archiving [REPEAT - batch $RunBlockNumber]"
                    }
                    elseif ($RunMode -eq 'Recovery') {
                        $batchActivity = "Recovery batch [$RunBlockNumber]"
                    }
                    Write-Progress -Id 1 -Activity $batchActivity `
                        -Status $batchStatus `
                        -CurrentOperation $batchOperation `
                        -PercentComplete ([Math]::Min(
                            100, [Math]::Max(0, $batchPercent)
                        ))

                    if ($RunMode -eq 'Repeat') {
                        $repeatProcessed =
                            [int]$CycleStats.Moved + [int]$CycleStats.Skipped
                        $repeatRemaining = [Math]::Max(
                            0, $repeatTarget - $repeatProcessed
                        )
                        $repeatPercent = 100.0
                        if ($repeatTarget -gt 0) {
                            $repeatPercent =
                                100.0 * $repeatProcessed / $repeatTarget
                        }
                        $futureBlocks = [Math]::Ceiling(
                            [Math]::Max(0, $repeatRemaining - $remainingBatch) /
                            [double]$MaxItems
                        )
                        $etaAverageSeconds = $averageSeconds
                        if ($etaAverageSeconds -le 0) {
                            $etaAverageSeconds = [double]$result.ElapsedSeconds
                        }
                        $repeatRemainingSeconds =
                            ($etaAverageSeconds * $repeatRemaining) +
                            ($futureBlocks * (
                                $setupSeconds + $RepeatPauseSecondsForEta
                            ))
                        $repeatEta = (Get-Date).AddSeconds(
                            $repeatRemainingSeconds
                        )
                        $repeatStatus =
                            'Total {0}/{1} ({2:N1}%) | Remaining {3} | Time left {4} | ETA {5:dd/MM HH:mm}' -f `
                            $repeatProcessed, $repeatTarget, $repeatPercent,
                            $repeatRemaining,
                            (Format-Duration $repeatRemainingSeconds),
                            $repeatEta
                        $repeatOperation =
                            'Live average {0:N2}s | Estimated future batches {1:N0}' -f `
                            $etaAverageSeconds, $futureBlocks
                        Write-Progress -Id 2 -Activity 'Repeat total' `
                            -Status $repeatStatus `
                            -CurrentOperation $repeatOperation `
                            -PercentComplete ([Math]::Min(
                                100, [Math]::Max(0, $repeatPercent)
                            ))
                    }

                    if ($result.Status -eq 'Moved') {
                        $inferred = $null -ne $result.PSObject.Properties['Inferred'] -and
                            $result.Inferred
                        if ($inferred) {
                            Write-Warning (
                                'Processed {0}/{1}: move inferred in {2:N2}s -> {3} ({4})' -f `
                                $processedCount, $batchTarget,
                                $result.ElapsedSeconds, $snapshot.Destination,
                                $result.HResult
                            )
                        }
                        else {
                            Write-Host (
                                'Processed {0}/{1} in {2:N2}s -> {3}' -f `
                                $processedCount, $batchTarget,
                                $result.ElapsedSeconds,
                                $snapshot.Destination
                            )
                        }
                    }
                    elseif ($result.Status -eq 'SkippedMoveError') {
                        Write-Warning (
                            'Processed {0}/{1}: skipped in {2:N2}s -> {3} ({4}); excluded from later cycle batches.' -f `
                            $processedCount, $batchTarget, $result.ElapsedSeconds,
                            $snapshot.Destination, $result.HResult
                        )
                    }
                    elseif ($result.Status -eq 'SkippedMoveAmbiguous') {
                        Write-Warning (
                            'Processed {0}/{1}: ambiguously skipped in {2:N2}s -> {3} ({4}); quarantine: {5}' -f `
                            $processedCount, $batchTarget, $result.ElapsedSeconds,
                            $snapshot.Destination, $result.HResult,
                            $result.QuarantinePath
                        )
                    }
                    else {
                        Write-Warning 'Item changed and was skipped.'
                    }
                }
            }
            finally {
                Release-ComObject $target
            }
            if ($stoppedForOutlook) {
                break
            }
            if ($stoppedForConnectivity) {
                break
            }
        }

        if ($stoppedForConnectivity) {
            Complete-ArchiveProgress $RunMode
            Write-ArchiveLog $logPath 'StoppedForConnectivity' @{
                Moved = $movedCount
                Skipped = $skippedCount
                Reason = $connectivityReason
            }
            Write-Warning (
                'Network or Exchange is unavailable ({0}). The cycle stops without skipping more items.' -f `
                $connectivityReason
            )
            return 5
        }

        if ($stoppedForOutlook) {
            Complete-ArchiveProgress $RunMode
            $leaveOutlookRunning = $true
            Write-ArchiveLog $logPath 'StoppedForOutlook' @{
                Moved = $movedCount
                Skipped = $skippedCount
            }
            Write-Warning "Outlook was opened. The batch stops and Outlook remains running."
            return 3
        }

        $complete = ($totalCandidates -le ($movedCount + $skippedCount))
        Complete-ArchiveProgress $RunMode
        $finalAverageSeconds = 0.0
        if ($timedMoveCount -gt 0) {
            $finalAverageSeconds = $totalTimedSeconds / $timedMoveCount
        }
        $repeatRemaining = $null
        $repeatRemainingSeconds = $null
        $repeatEta = $null
        $repeatProcessed = $null
        $repeatPercent = $null
        if ($RunMode -eq 'Repeat') {
            $repeatProcessed =
                [int]$CycleStats.Moved + [int]$CycleStats.Skipped
            $repeatRemaining = [Math]::Max(
                0, $repeatTarget - $repeatProcessed
            )
            $repeatPercent = 100.0
            if ($repeatTarget -gt 0) {
                $repeatPercent = 100.0 * $repeatProcessed / $repeatTarget
            }
            $futureBlocks = [Math]::Ceiling(
                $repeatRemaining / [double]$MaxItems
            )
            $repeatRemainingSeconds =
                ($finalAverageSeconds * $repeatRemaining) +
                ($futureBlocks * ($setupSeconds + $RepeatPauseSecondsForEta))
            $repeatEta = (Get-Date).AddSeconds($repeatRemainingSeconds)
        }
        Write-ArchiveLog $logPath 'RunFinished' @{
            Moved = $movedCount
            Skipped = $skippedCount
            Candidates = $totalCandidates
            Complete = $complete
            BatchTarget = $batchTarget
            BatchProcessed = $movedCount + $skippedCount
            TimedMoves = $timedMoveCount
            AverageSeconds = [Math]::Round($finalAverageSeconds, 3)
            RepeatRemaining = $repeatRemaining
            RepeatTarget = if ($RunMode -eq 'Repeat') { $repeatTarget } else { $null }
            RepeatProcessed = $repeatProcessed
            RepeatPercent = $repeatPercent
            RepeatRemainingSeconds = $repeatRemainingSeconds
            RepeatEstimatedFinish = if ($null -ne $repeatEta) {
                $repeatEta.ToString('o')
            } else {
                $null
            }
        }
        Write-Host (
            'BATCH RESULT: {0}/{1} processed = {2} moved + {3} skipped.' -f `
            ($movedCount + $skippedCount), $batchTarget,
            $movedCount, $skippedCount
        )
        Write-Host ('Batch live average: {0:N2}s.' -f $finalAverageSeconds)
        if ($RunMode -eq 'Repeat') {
            Write-Host (
                'REPEAT ESTIMATE: {0:N0}/{1:N0} processed ({2:N1}%) | remaining {3:N0} | time left {4} | ETA {5:dd/MM/yyyy HH:mm}' -f `
                $repeatProcessed, $repeatTarget, $repeatPercent,
                $repeatRemaining, (Format-Duration $repeatRemainingSeconds),
                $repeatEta
            )
        }
        if (-not $complete) {
            Write-Host "LIMITED BATCH: more items remain. Run again with Outlook closed."
            return 2
        }
        Write-Host "All candidates for this run were processed."
        0
    }
    catch {
        if ($null -ne $logPath) {
            $exception = $_.Exception.GetBaseException()
            Write-ArchiveLog $logPath 'RunFailed' @{
                Error = $exception.Message
                HResult = ('0x{0:X8}' -f $exception.HResult)
                Line = $_.InvocationInfo.ScriptLineNumber
            }
        }
        throw
    }
    finally {
        try {
            if ($null -ne $application) {
                $visible = $false
                try {
                    $visible = Test-OutlookUserVisible $application
                }
                catch {
                    $visible = $true
                }
                if (-not $leaveOutlookRunning -and -not $visible) {
                    $application.Quit()
                }
            }
        }
        finally {
            Release-ComObject $archiveRoot
            Release-ComObject $archiveStore
            Release-ComObject $sourceStore
            Release-ComObject $namespace
            Release-ComObject $application
            if ($null -ne $lock) {
                $lock.Dispose()
            }
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
        }
    }
}

function Invoke-ArchiveEntryPoint {
    param(
        [switch]$ListStores,
        [string]$MailboxStoreName,
        [string]$ArchiveStoreName,
        [switch]$Apply,
        [int]$StartYear,
        [int]$KeepYears,
        [int]$MaxItems,
        [switch]$JanuaryOnly,
        [switch]$Repeat,
        [int]$RepeatPauseSeconds,
        [switch]$SkipPending,
        [string]$ReceivedFolderName,
        [string]$SentFolderName,
        [string]$CalendarFolderName,
        [string]$ExchangeEndpoint,
        [string]$StateDirectory,
        [int]$MaxMoveAttempts,
        [int]$RetryBaseDelaySeconds,
        [int]$OutlookShutdownTimeoutSeconds,
        [int]$ConnectivityStartupTimeoutSeconds,
        [int]$ConnectivityFailureTimeoutSeconds
    )

    if ($Repeat -and -not $Apply) {
        throw "-Repeat requires -Apply."
    }
    if ($Repeat -and $ListStores) {
        throw "-Repeat cannot be combined with -ListStores."
    }
    $destinationNames = @(
        $ReceivedFolderName, $SentFolderName, $CalendarFolderName
    )
    foreach ($destinationName in $destinationNames) {
        if ($destinationName.Contains('\')) {
            throw "Destination folder names cannot contain '\\'."
        }
    }
    $uniqueDestinationNames = @(
        $destinationNames |
            ForEach-Object { $_.ToUpperInvariant() } |
            Sort-Object -Unique
    )
    if ($uniqueDestinationNames.Count -ne 3) {
        throw "ReceivedFolderName, SentFolderName, and CalendarFolderName must be distinct."
    }
    try {
        $endpointUri = [uri]$ExchangeEndpoint
    }
    catch {
        throw "ExchangeEndpoint is not a valid URI: '$ExchangeEndpoint'."
    }
    if (-not $endpointUri.IsAbsoluteUri -or $endpointUri.Scheme -ne 'https') {
        throw "ExchangeEndpoint must be an absolute HTTPS URI."
    }

    $skipEntryIds = [Collections.Generic.HashSet[string]]::new(
        [StringComparer]::OrdinalIgnoreCase
    )
    $skippedRecords = [Collections.Generic.List[object]]::new()
    $cycleStats = [pscustomobject]@{
        Moved = 0
        Skipped = 0
        LastBlockMoved = 0
        LastBlockSkipped = 0
    }
    $normalRunMode = 'Single'
    if ($Repeat) {
        $normalRunMode = 'Repeat'
    }
    $blockNumber = 0
    $stoppedForNoProgress = $false
    do {
        $blockNumber++
        if ($Repeat) {
            Write-Host ""
            Write-Host "========== BATCH $blockNumber (maximum $MaxItems items) =========="
        }
        $exitCode = Invoke-OutlookEmailArchiverCore -ListStores:$ListStores `
            -MailboxStoreName $MailboxStoreName -ArchiveStoreName $ArchiveStoreName `
            -Apply:$Apply -StartYear $StartYear -KeepYears $KeepYears -MaxItems $MaxItems `
            -JanuaryOnly:$JanuaryOnly -SuppressPlan:($Repeat -and $blockNumber -gt 1) `
            -SkipEntryIds $skipEntryIds -SkippedRecords $skippedRecords `
            -CycleStats $cycleStats -SkipPending:($SkipPending -or $Repeat) `
            -RunMode $normalRunMode -RunBlockNumber $blockNumber `
            -RepeatPauseSecondsForEta $RepeatPauseSeconds `
            -ReceivedFolderName $ReceivedFolderName `
            -SentFolderName $SentFolderName `
            -CalendarFolderName $CalendarFolderName `
            -ExchangeEndpoint $ExchangeEndpoint `
            -StateDirectory $StateDirectory `
            -MaxMoveAttempts $MaxMoveAttempts `
            -RetryBaseDelaySeconds $RetryBaseDelaySeconds `
            -ConnectivityStartupTimeoutSeconds `
                $ConnectivityStartupTimeoutSeconds `
            -ConnectivityFailureTimeoutSeconds `
                $ConnectivityFailureTimeoutSeconds

        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()

        if ($Repeat -and $Apply -and
            $cycleStats.LastBlockMoved -eq 0 -and
            $cycleStats.LastBlockSkipped -gt 0) {
            $stoppedForNoProgress = $true
            $exitCode = 0
            Write-Warning (
                'CIRCUIT BREAKER: the last batch moved 0 items and skipped {0}. No additional batch or automatic recovery will run.' -f `
                $cycleStats.LastBlockSkipped
            )
            break
        }

        if (-not $Repeat -or $exitCode -ne 2) {
            break
        }

        Write-Host "Batch $blockNumber completed. Waiting for Outlook to close."
        Wait-OutlookProcessExit `
            -TimeoutSeconds $OutlookShutdownTimeoutSeconds
        if ($RepeatPauseSeconds -gt 0) {
            Write-Host "Pausing $RepeatPauseSeconds seconds before the next batch."
            Start-Sleep -Seconds $RepeatPauseSeconds
        }
    }
    while ($true)

    if ($Repeat -and $Apply -and $exitCode -eq 0 -and
        -not $stoppedForNoProgress -and
        $skippedRecords.Count -gt 0) {
        $recoverableCount = $skippedRecords.Count
        Write-Host ""
        Write-Host "========== RECOVERY OF $recoverableCount SKIPPED ITEMS =========="
        Wait-OutlookProcessExit `
            -TimeoutSeconds $OutlookShutdownTimeoutSeconds
        if ($RepeatPauseSeconds -gt 0) {
            Start-Sleep -Seconds $RepeatPauseSeconds
        }

        $recoverySkipEntryIds = [Collections.Generic.HashSet[string]]::new(
            [StringComparer]::OrdinalIgnoreCase
        )
        $recoverySkippedRecords = [Collections.Generic.List[object]]::new()
        $recoveryStats = [pscustomobject]@{
            Moved = 0
            Skipped = 0
            LastBlockMoved = 0
            LastBlockSkipped = 0
        }
        $recoveryBlock = 0
        do {
            $recoveryBlock++
            Write-Host "---------- RECOVERY BATCH $recoveryBlock ----------"
            $recoveryExitCode = Invoke-OutlookEmailArchiverCore `
                -MailboxStoreName $MailboxStoreName `
                -ArchiveStoreName $ArchiveStoreName -Apply `
                -StartYear $StartYear -KeepYears $KeepYears `
                -MaxItems ([Math]::Min($MaxItems, $recoverableCount)) `
                -JanuaryOnly:$JanuaryOnly -SuppressPlan `
                -SkipEntryIds $recoverySkipEntryIds `
                -SkippedRecords $recoverySkippedRecords `
                -CycleStats $recoveryStats -SkipPending `
                -RunMode 'Recovery' -RunBlockNumber $recoveryBlock `
                -RepeatPauseSecondsForEta $RepeatPauseSeconds `
                -ReceivedFolderName $ReceivedFolderName `
                -SentFolderName $SentFolderName `
                -CalendarFolderName $CalendarFolderName `
                -ExchangeEndpoint $ExchangeEndpoint `
                -StateDirectory $StateDirectory `
                -MaxMoveAttempts $MaxMoveAttempts `
                -RetryBaseDelaySeconds $RetryBaseDelaySeconds `
                -ConnectivityStartupTimeoutSeconds `
                    $ConnectivityStartupTimeoutSeconds `
                -ConnectivityFailureTimeoutSeconds `
                    $ConnectivityFailureTimeoutSeconds

            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()

            if ($recoveryStats.LastBlockMoved -eq 0 -and
                $recoveryStats.LastBlockSkipped -gt 0) {
                $recoveryExitCode = 0
                Write-Warning (
                    'RECOVERY STOPPED: the batch recovered 0 items and {0} remain skipped.' -f `
                    $recoveryStats.LastBlockSkipped
                )
                break
            }

            if ($recoveryExitCode -ne 2) {
                break
            }
            Wait-OutlookProcessExit `
                -TimeoutSeconds $OutlookShutdownTimeoutSeconds
            if ($RepeatPauseSeconds -gt 0) {
                Start-Sleep -Seconds $RepeatPauseSeconds
            }
        }
        while ($true)

        $cycleStats.Moved += $recoveryStats.Moved
        $cycleStats.Skipped = [Math]::Max(
            0, $cycleStats.Skipped - $recoveryStats.Moved
        )
        Write-Host (
            'RECOVERY RESULT: {0}/{1} recovered, {2} still skipped.' -f `
            $recoveryStats.Moved, $recoverableCount,
            ($recoverableCount - $recoveryStats.Moved)
        )
        if ($recoveryExitCode -ne 0) {
            $exitCode = $recoveryExitCode
        }
    }

    if ($Repeat -and $exitCode -eq 0 -and -not $stoppedForNoProgress) {
        Write-Host "Cycle completed after $blockNumber batches."
    }
    elseif ($Repeat -and $stoppedForNoProgress) {
        Write-Warning (
            'Cycle stopped for lack of progress after {0} batches.' -f `
            $blockNumber
        )
    }
    if ($Repeat -and $Apply) {
        Write-Host (
            'CYCLE RESULT: {0} processed = {1} moved + {2} skipped, across {3} batches.' -f `
            ($cycleStats.Moved + $cycleStats.Skipped),
            $cycleStats.Moved, $cycleStats.Skipped, $blockNumber
        )
    }
    $exitCode
}

if ($MyInvocation.InvocationName -ne '.') {
    try {
        if ($Help -or $PSBoundParameters.Count -eq 0) {
            Get-Help -Name $MyInvocation.MyCommand.Path -Detailed
            exit 0
        }
        $exitCode = Invoke-ArchiveEntryPoint -ListStores:$ListStores `
            -MailboxStoreName $MailboxStoreName -ArchiveStoreName $ArchiveStoreName `
            -Apply:$Apply -StartYear $StartYear -KeepYears $KeepYears -MaxItems $MaxItems `
            -JanuaryOnly:$JanuaryOnly -Repeat:$Repeat `
            -RepeatPauseSeconds $RepeatPauseSeconds -SkipPending:$SkipPending `
            -ReceivedFolderName $ReceivedFolderName `
            -SentFolderName $SentFolderName `
            -CalendarFolderName $CalendarFolderName `
            -ExchangeEndpoint $ExchangeEndpoint `
            -StateDirectory $StateDirectory `
            -MaxMoveAttempts $MaxMoveAttempts `
            -RetryBaseDelaySeconds $RetryBaseDelaySeconds `
            -OutlookShutdownTimeoutSeconds `
                $OutlookShutdownTimeoutSeconds `
            -ConnectivityStartupTimeoutSeconds `
                $ConnectivityStartupTimeoutSeconds `
            -ConnectivityFailureTimeoutSeconds `
                $ConnectivityFailureTimeoutSeconds
        exit $exitCode
    }
    catch {
        Write-Error -ErrorRecord $_ -ErrorAction Continue
        exit 1
    }
}
