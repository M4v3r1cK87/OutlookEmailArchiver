Describe 'Archive year calculation' {
    BeforeAll {
        . (Join-Path $PSScriptRoot '..\Invoke-OutlookEmailArchiver.ps1')
    }

    It 'keeps one year' {
        $actual = @(Get-ArchiveYears ([datetime]'2026-12-09') 2022 1) -join ','
        if ($actual -ne '2022,2023,2024,2025') {
            throw "Unexpected years: $actual"
        }
    }

    It 'keeps two years' {
        $actual = @(Get-ArchiveYears ([datetime]'2026-12-09') 2022 2) -join ','
        if ($actual -ne '2022,2023,2024') {
            throw "Unexpected years: $actual"
        }
    }

    It 'keeps three years' {
        $actual = @(Get-ArchiveYears ([datetime]'2026-12-09') 2022 3) -join ','
        if ($actual -ne '2022,2023') {
            throw "Unexpected years: $actual"
        }
    }
}

Describe 'Date filters' {
    BeforeAll {
        . (Join-Path $PSScriptRoot '..\Invoke-OutlookEmailArchiver.ps1')
    }

    It 'uses the HTTP MAPI namespace required by Outlook' {
        $actual = (Get-DateSpec Received).Schema
        if ($actual -ne 'http://schemas.microsoft.com/mapi/proptag/0x0E060040') {
            throw "Unexpected schema: $actual"
        }
    }

    It 'uses an exclusive upper year boundary' {
        $filter = Get-YearFilter Received 2024
        if ($filter -notmatch ' >= ' -or
            $filter -notmatch ' < ' -or
            $filter -match ' <= ') {
            throw "Unexpected filter: $filter"
        }
    }
}

Describe 'Formatting and privacy' {
    BeforeAll {
        $scriptPath = Join-Path $PSScriptRoot '..\Invoke-OutlookEmailArchiver.ps1'
        . $scriptPath
    }

    It 'formats durations longer than one day' {
        $actual = Format-Duration 90061
        if ($actual -ne '1g 01:01:01') {
            throw "Unexpected duration: $actual"
        }
    }

    It 'contains no personal mailbox or absolute user path literals' {
        $content = Get-Content $scriptPath -Raw
        if ($content -match '(?i)\b[\w.%+-]+@[\w.-]+\.[a-z]{2,}\b' -or
            $content -match '(?i)[a-z]:\\users\\') {
            throw 'Personal mailbox or absolute user path found.'
        }
    }
}

Describe 'Built-in help' {
    BeforeAll {
        $scriptPath = Join-Path $PSScriptRoot '..\Invoke-OutlookEmailArchiver.ps1'
    }

    It 'documents public configuration parameters' {
        $help = Get-Help $scriptPath -Full | Out-String
        foreach ($name in @(
            'ReceivedFolderName', 'ExchangeEndpoint',
            'StateDirectory', 'MaxMoveAttempts'
        )) {
            if ($help -notmatch $name) {
                throw "Help does not document $name."
            }
        }
    }
}

