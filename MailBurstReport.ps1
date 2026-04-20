<#
.AUTHOR 
Humayun Hasimler
www.hmyn.net

.SYNOPSIS
Detects repeated email bursts in Exchange message tracking logs.

.DESCRIPTION
This script analyzes Exchange Message Tracking Logs within a configurable
time window and identifies repeated email patterns based on:

- Sender
- Normalized Subject

It is useful for detecting:
- bulk mail bursts
- repeated automated notifications
- misconfigured applications
- potential spam or mail loop patterns

If the number of messages for the same Sender + Subject combination
reaches the configured threshold, the script exports the result to a CSV file.

.NOTES
Author: Public / Generic Version
Compatibility: PowerShell 5.1+
Requirements:
- Exchange Management Shell or Exchange cmdlets available
- Permissions to run Get-MessageTrackingLog

.EXAMPLE
.\MailBurstReport.ps1

Runs the script with default values:
- Window: last 24 hours
- Threshold: 20 messages
- EventId: RECEIVE
- Output: C:\Reports

.EXAMPLE
.\MailBurstReport.ps1 -WindowMinutes 60 -Threshold 10 -EventId RECEIVE

Checks the last 60 minutes and reports repeated incoming messages
where the same sender + subject appears at least 10 times.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [int]$WindowMinutes = 1440,

    [Parameter(Mandatory = $false)]
    [int]$Threshold = 20,

    [Parameter(Mandatory = $false)]
    [string]$OutDir = "C:\Reports",

    [Parameter(Mandatory = $false)]
    [string]$BaseName = "MailBurstReport",

    [Parameter(Mandatory = $false)]
    [ValidateSet("RECEIVE","SEND","DELIVER")]
    [string]$EventId = "RECEIVE",

    [Parameter(Mandatory = $false)]
    [string[]]$ExcludeSenderDomains = @("internal.local")
)

function Normalize-Subject {
    <#
    .SYNOPSIS
    Normalizes the message subject for grouping.

    .DESCRIPTION
    Removes common reply/forward prefixes such as:
    - RE:
    - FW:
    - FWD:

    Also compresses duplicate whitespace so that subject-based grouping
    becomes more consistent.

    .PARAMETER Subject
    The original subject text from the message tracking log.

    .OUTPUTS
    System.String

    .EXAMPLE
    Normalize-Subject -Subject "RE:   FW: Server Alert"
    Returns: "Server Alert"
    #>
    param(
        [Parameter(Mandatory = $false)]
        [string]$Subject
    )

    if ([string]::IsNullOrWhiteSpace($Subject)) {
        return "(no subject)"
    }

    $normalized = $Subject.Trim()

    while ($normalized -match '^(RE|FW|FWD)\s*:\s*') {
        $normalized = ($normalized -replace '^(RE|FW|FWD)\s*:\s*', '').Trim()
    }

    $normalized = ($normalized -replace '\s+', ' ').Trim()

    if ([string]::IsNullOrWhiteSpace($normalized)) {
        return "(no subject)"
    }

    return $normalized
}

function Is-ExcludedSender {
    <#
    .SYNOPSIS
    Checks whether a sender should be excluded.

    .DESCRIPTION
    Compares the sender address against a list of excluded sender domains.
    If the sender ends with one of the configured domains, it is ignored.

    This is useful to filter:
    - internal relay domains
    - trusted internal systems
    - known automated platforms

    .PARAMETER Sender
    The sender value from the tracking log.

    .PARAMETER Domains
    List of sender domains to exclude.

    .OUTPUTS
    System.Boolean

    .EXAMPLE
    Is-ExcludedSender -Sender "alert@internal.local" -Domains @("internal.local")
    Returns: True
    #>
    param(
        [Parameter(Mandatory = $false)]
        [object]$Sender,

        [Parameter(Mandatory = $true)]
        [string[]]$Domains
    )

    if ($null -eq $Sender) {
        return $true
    }

    $senderText = $Sender.ToString().ToLower().Trim()

    if ([string]::IsNullOrWhiteSpace($senderText)) {
        return $true
    }

    foreach ($domainItem in $Domains) {
        if ([string]::IsNullOrWhiteSpace($domainItem)) {
            continue
        }

        $domain = $domainItem.ToLower().Trim()

        if ($senderText -like "*@$domain") {
            return $true
        }
    }

    return $false
}

function New-OutputDirectory {
    <#
    .SYNOPSIS
    Ensures the output directory exists.

    .DESCRIPTION
    Creates the output directory if it does not already exist.

    .PARAMETER Path
    The directory path to validate or create.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if (-not (Test-Path -Path $Path)) {
        New-Item -Path $Path -ItemType Directory -Force | Out-Null
    }
}

try {
    # Define time range
    $endTime   = Get-Date
    $startTime = $endTime.AddMinutes(-1 * $WindowMinutes)

    # Build output file name
    $runStamp = $endTime.ToString("yyyy-MM-dd_HHmmss")
    $outCsv   = Join-Path $OutDir ("{0}_{1}.csv" -f $BaseName, $runStamp)

    # Ensure output folder exists
    New-OutputDirectory -Path $OutDir

    Write-Verbose "Querying message tracking logs from $startTime to $endTime"
    Write-Verbose "Using EventId: $EventId"

    # Read Exchange message tracking logs
    $logs = Get-MessageTrackingLog `
        -Start $startTime `
        -End $endTime `
        -EventId $EventId `
        -ResultSize Unlimited `
        -ErrorAction Stop

    # Filter excluded sender domains
    $filteredLogs = $logs | Where-Object {
        -not (Is-ExcludedSender -Sender $_.Sender -Domains $ExcludeSenderDomains)
    }

    # Group by Sender + Normalized Subject
    $bursts = $filteredLogs | ForEach-Object {
        $senderValue = $_.Sender

        if ($null -eq $senderValue -or [string]::IsNullOrWhiteSpace($senderValue.ToString())) {
            $senderValue = "(unknown)"
        }

        [PSCustomObject]@{
            Sender  = $senderValue.ToString()
            Subject = Normalize-Subject -Subject $_.MessageSubject
        }
    } | Group-Object -Property Sender, Subject |
        Where-Object { $_.Count -ge $Threshold } |
        Sort-Object -Property Count -Descending

    # Exit silently if no burst is found
    if ($null -eq $bursts -or $bursts.Count -eq 0) {
        Write-Verbose "No burst pattern detected."
        exit 0
    }

    # Build report rows
    $rows = foreach ($burst in $bursts) {
        [PSCustomObject]@{
            ReportTime      = $endTime.ToString("yyyy-MM-dd HH:mm:ss")
            WindowStart     = $startTime.ToString("yyyy-MM-dd HH:mm:ss")
            WindowEnd       = $endTime.ToString("yyyy-MM-dd HH:mm:ss")
            EventId         = $EventId
            Threshold       = $Threshold
            Count           = $burst.Count
            Sender          = $burst.Group[0].Sender
            Subject         = $burst.Group[0].Subject
            ExcludedDomains = ($ExcludeSenderDomains -join ",")
        }
    }

    # Export report
    $rows | Export-Csv -Path $outCsv -NoTypeInformation -Encoding UTF8

    Write-Verbose "Report written to: $outCsv"
}
catch {
    Write-Error "Mail burst report failed: $($_.Exception.Message)"
    exit 1
}