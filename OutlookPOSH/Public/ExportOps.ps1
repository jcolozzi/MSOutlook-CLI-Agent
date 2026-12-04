# ── Export Operations ────────────────────────────────────────────────────────

function Export-OutlookItem {
    <#
    .SYNOPSIS
        Saves a single Outlook item to a file in the specified format.
    .PARAMETER EntryID
        The EntryID of the item to export.
    .PARAMETER DestinationPath
        Full file path for the exported item.
    .PARAMETER Format
        Export format (default 'msg').
    .PARAMETER AsJson
        Emit output as a compressed JSON string instead of a PSCustomObject.
    .EXAMPLE
        Export-OutlookItem -EntryID '000000...' -DestinationPath 'C:\Export\mail.msg'
    .EXAMPLE
        Export-OutlookItem -EntryID '000000...' -DestinationPath 'C:\Export\mail.html' -Format html
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param(
        [string]$EntryID,
        [string]$DestinationPath,
        [ValidateSet('txt','rtf','msg','msgUnicode','html','mhtml','template','iCal','vCal','vCard')]
        [string]$Format = 'msg',
        [switch]$AsJson
    )

    if ([string]::IsNullOrWhiteSpace($EntryID))         { throw 'Export-OutlookItem: -EntryID is required.' }
    if ([string]::IsNullOrWhiteSpace($DestinationPath))  { throw 'Export-OutlookItem: -DestinationPath is required.' }

    $destDir = Split-Path -Path $DestinationPath -Parent
    if (-not (Test-Path -LiteralPath $destDir)) { throw "Export-OutlookItem: destination directory '$destDir' does not exist." }

    $app  = Connect-OutlookSession
    $ns   = $script:OutlookSession.Namespace
    $item = $ns.GetItemFromID($EntryID)

    $formatValue = Resolve-EnumValue -Map $script:OL_SAVE_AS_TYPE -Key $Format -EnumName 'SaveAsType'

    $subj = ConvertTo-OutlookSafeValue $item.Subject
    if (-not $PSCmdlet.ShouldProcess("$subj -> $DestinationPath", "Export item as $Format")) { return }

    $item.SaveAs($DestinationPath, $formatValue)

    $result = @{
        entryID         = ConvertTo-OutlookSafeValue $item.EntryID
        subject         = $subj
        format          = $Format
        destinationPath = $DestinationPath
    }
    Format-OutlookOutput -Data $result -AsJson:$AsJson
}

function Export-OutlookCalendar {
    <#
    .SYNOPSIS
        Exports calendar appointments in a date range to ICS files.
    .PARAMETER Start
        Start of the date range.
    .PARAMETER End
        End of the date range.
    .PARAMETER DestinationPath
        Folder path where ICS files will be saved.
    .PARAMETER AsJson
        Emit output as a compressed JSON string instead of a PSCustomObject.
    .EXAMPLE
        Export-OutlookCalendar -Start '2026-05-01' -End '2026-05-31' -DestinationPath 'C:\Export\Cal'
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param(
        [datetime]$Start,
        [datetime]$End,
        [string]$DestinationPath,
        [switch]$AsJson
    )

    if ($Start -eq [datetime]::MinValue)                 { throw 'Export-OutlookCalendar: -Start is required.' }
    if ($End   -eq [datetime]::MinValue)                 { throw 'Export-OutlookCalendar: -End is required.' }
    if ([string]::IsNullOrWhiteSpace($DestinationPath))  { throw 'Export-OutlookCalendar: -DestinationPath is required.' }
    if (-not (Test-Path -LiteralPath $DestinationPath))  { throw "Export-OutlookCalendar: destination folder '$DestinationPath' does not exist." }

    $app = Connect-OutlookSession
    $ns  = $script:OutlookSession.Namespace
    $folder = $ns.GetDefaultFolder(9)  # olFolderCalendar

    $items = $folder.Items
    $items.IncludeRecurrences = $true
    $items.Sort('[Start]')

    $startStr = $Start.ToString('MM/dd/yyyy HH:mm')
    $endStr   = $End.ToString('MM/dd/yyyy HH:mm')
    $filter   = "[Start] >= '$startStr' AND [End] <= '$endStr'"
    $filtered = $items.Restrict($filter)

    if (-not $PSCmdlet.ShouldProcess("$($Start.ToString('yyyy-MM-dd')) to $($End.ToString('yyyy-MM-dd'))", 'Export calendar items to ICS')) { return }

    $exported = @()
    $count    = 0
    $iCalType = $script:OL_SAVE_AS_TYPE['iCal']  # 8

    foreach ($item in $filtered) {
        try {
            $safeName = ($item.Subject -replace '[\\/:*?"<>|]', '_')
            if ([string]::IsNullOrWhiteSpace($safeName)) { $safeName = "appointment_$count" }
            $filePath = Join-Path $DestinationPath "$safeName.ics"

            # Avoid overwriting — append index if needed
            if (Test-Path -LiteralPath $filePath) {
                $filePath = Join-Path $DestinationPath "${safeName}_$count.ics"
            }

            $item.SaveAs($filePath, $iCalType)
            $exported += $filePath
            $count++
        } catch {
            Write-Verbose "Skipped calendar item: $_"
        }
    }

    $result = @{
        exportedCount   = $count
        destinationPath = $DestinationPath
        files           = $exported
    }
    Format-OutlookOutput -Data $result -AsJson:$AsJson
}

function Export-OutlookContacts {
    <#
    .SYNOPSIS
        Exports contacts to VCF (vCard) files.
    .PARAMETER DestinationPath
        Folder path where VCF files will be saved.
    .PARAMETER MaxItems
        Maximum contacts to export (default 100).
    .PARAMETER AsJson
        Emit output as a compressed JSON string instead of a PSCustomObject.
    .EXAMPLE
        Export-OutlookContacts -DestinationPath 'C:\Export\Contacts'
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param(
        [string]$DestinationPath,
        [int]$MaxItems = 100,
        [switch]$AsJson
    )

    if ([string]::IsNullOrWhiteSpace($DestinationPath)) { throw 'Export-OutlookContacts: -DestinationPath is required.' }
    if (-not (Test-Path -LiteralPath $DestinationPath)) { throw "Export-OutlookContacts: destination folder '$DestinationPath' does not exist." }

    $app = Connect-OutlookSession
    $ns  = $script:OutlookSession.Namespace
    $folder = $ns.GetDefaultFolder(10)  # olFolderContacts

    if (-not $PSCmdlet.ShouldProcess($DestinationPath, 'Export contacts to VCF')) { return }

    $vCardType = $script:OL_SAVE_AS_TYPE['vCard']  # 6
    $exported  = @()
    $count     = 0

    foreach ($item in $folder.Items) {
        if ($count -ge $MaxItems) { break }
        try {
            # Only export ContactItem (class 40)
            if ($item.Class -ne 40) { continue }

            $safeName = ($item.FullName -replace '[\\/:*?"<>|]', '_')
            if ([string]::IsNullOrWhiteSpace($safeName)) { $safeName = "contact_$count" }
            $filePath = Join-Path $DestinationPath "$safeName.vcf"

            if (Test-Path -LiteralPath $filePath) {
                $filePath = Join-Path $DestinationPath "${safeName}_$count.vcf"
            }

            $item.SaveAs($filePath, $vCardType)
            $exported += $filePath
            $count++
        } catch {
            Write-Verbose "Skipped contact: $_"
        }
    }

    $result = @{
        exportedCount   = $count
        destinationPath = $DestinationPath
        files           = $exported
    }
    Format-OutlookOutput -Data $result -AsJson:$AsJson
}

function Export-OutlookFolderItems {
    <#
    .SYNOPSIS
        Batch exports items from a folder to individual files.
    .PARAMETER FolderType
        Default folder type (e.g. inbox, sentMail).
    .PARAMETER FolderPath
        Full folder path. Takes precedence over -FolderType.
    .PARAMETER DestinationPath
        Folder path where files will be saved.
    .PARAMETER Format
        Export format (default 'msg').
    .PARAMETER MaxItems
        Maximum items to export (default 100).
    .PARAMETER AsJson
        Emit output as a compressed JSON string instead of a PSCustomObject.
    .EXAMPLE
        Export-OutlookFolderItems -FolderType inbox -DestinationPath 'C:\Export\Inbox'
    .EXAMPLE
        Export-OutlookFolderItems -FolderPath '\\Mailbox\Archive' -DestinationPath 'C:\Export' -Format html -MaxItems 50
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param(
        [string]$FolderType,
        [string]$FolderPath,
        [string]$DestinationPath,
        [ValidateSet('txt','rtf','msg','msgUnicode','html','mhtml','template','iCal','vCal','vCard')]
        [string]$Format = 'msg',
        [int]$MaxItems = 100,
        [switch]$AsJson
    )

    if ([string]::IsNullOrWhiteSpace($DestinationPath)) { throw 'Export-OutlookFolderItems: -DestinationPath is required.' }
    if (-not (Test-Path -LiteralPath $DestinationPath)) { throw "Export-OutlookFolderItems: destination folder '$DestinationPath' does not exist." }
    if ([string]::IsNullOrWhiteSpace($FolderType) -and [string]::IsNullOrWhiteSpace($FolderPath)) {
        throw 'Export-OutlookFolderItems: supply either -FolderType or -FolderPath.'
    }

    $app = Connect-OutlookSession

    if (-not [string]::IsNullOrWhiteSpace($FolderPath)) {
        $folder = Resolve-OutlookFolder -FolderPath $FolderPath
    } else {
        $folder = Resolve-OutlookFolder -FolderType $FolderType
    }

    $formatValue = Resolve-EnumValue -Map $script:OL_SAVE_AS_TYPE -Key $Format -EnumName 'SaveAsType'
    $folderName  = $folder.Name

    if (-not $PSCmdlet.ShouldProcess("$folderName (up to $MaxItems items)", "Export as $Format to $DestinationPath")) { return }

    $exported = @()
    $count    = 0

    foreach ($item in $folder.Items) {
        if ($count -ge $MaxItems) { break }
        try {
            $subj = try { $item.Subject } catch { "item_$count" }
            $safeName = ($subj -replace '[\\/:*?"<>|]', '_')
            if ([string]::IsNullOrWhiteSpace($safeName)) { $safeName = "item_$count" }
            $ext      = if ($Format -eq 'msgUnicode') { 'msg' } else { $Format }
            $filePath = Join-Path $DestinationPath "$safeName.$ext"

            if (Test-Path -LiteralPath $filePath) {
                $filePath = Join-Path $DestinationPath "${safeName}_$count.$ext"
            }

            $item.SaveAs($filePath, $formatValue)
            $exported += $filePath
            $count++
        } catch {
            Write-Verbose "Skipped item: $_"
        }
    }

    $result = @{
        folder          = $folderName
        exportedCount   = $count
        format          = $Format
        destinationPath = $DestinationPath
        files           = $exported
    }
    Format-OutlookOutput -Data $result -AsJson:$AsJson
}

function Export-OutlookHighConfidenceActionItems {
    <#
    .SYNOPSIS
        Exports a markdown report of high-confidence personal action items from email.
    .PARAMETER Start
        Start of the date window. If omitted with -End, defaults to the previous full calendar week.
    .PARAMETER End
        End of the date window. If omitted with -Start, defaults to the previous full calendar week.
    .PARAMETER DestinationPath
        Full file path for the markdown report. Defaults to "email-action-items-last-week-high-confidence.md" in the current directory.
    .PARAMETER MaxItems
        Maximum number of messages to scan per folder (default 500).
    .PARAMETER IncludeSentCommitments
        Include first-person commitments from Sent Mail (default $true).
    .PARAMETER AsJson
        Emit output as a compressed JSON string instead of a PSCustomObject.
    .EXAMPLE
        Export-OutlookHighConfidenceActionItems
    .EXAMPLE
        Export-OutlookHighConfidenceActionItems -Start '2026-05-11' -End '2026-05-18' -DestinationPath 'C:\Reports\actions.md' -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Low')]
    param(
        [datetime]$Start,
        [datetime]$End,
        [string]$DestinationPath,
        [int]$MaxItems = 500,
        [bool]$IncludeSentCommitments = $true,
        [switch]$AsJson
    )

    $hasStart = $PSBoundParameters.ContainsKey('Start')
    $hasEnd = $PSBoundParameters.ContainsKey('End')

    if (-not $hasStart -and -not $hasEnd) {
        $today = Get-Date
        $startThisWeek = $today.Date.AddDays(-(([int]$today.DayOfWeek + 6) % 7))
        $Start = $startThisWeek.AddDays(-7)
        $End = $startThisWeek
    } elseif ($hasStart -xor $hasEnd) {
        throw 'Export-OutlookHighConfidenceActionItems: supply both -Start and -End, or neither.'
    }

    if ($Start -ge $End) {
        throw 'Export-OutlookHighConfidenceActionItems: -Start must be earlier than -End.'
    }

    if ([string]::IsNullOrWhiteSpace($DestinationPath)) {
        $DestinationPath = Join-Path (Get-Location).Path 'email-action-items-last-week-high-confidence.md'
    }

    $destinationDir = Split-Path -Path $DestinationPath -Parent
    if ([string]::IsNullOrWhiteSpace($destinationDir) -or -not (Test-Path -LiteralPath $destinationDir)) {
        throw "Export-OutlookHighConfidenceActionItems: destination directory '$destinationDir' does not exist."
    }

    Connect-OutlookSession | Out-Null

    function Split-ActionSentences {
        param([string]$BodyText)

        if ([string]::IsNullOrWhiteSpace($BodyText)) { return @() }

        $normalized = $BodyText -replace "`r", ' '
        $parts = [regex]::Split($normalized, '(?<=[.!?])\s+|`n+')

        $clean = New-Object System.Collections.Generic.List[string]
        foreach ($part in $parts) {
            $line = ($part -replace '\s+', ' ').Trim(' ', '.', ';', ':')
            $line = $line -replace '^[\*\-]+\s*', ''
            $line = $line -replace '(?i)<mailto:[^>]+>', ''
            $line = $line -replace '(?i)<[^>]*@[^>]*>', ''

            if ($line -match '(?i)subject:') {
                $actionStart = [regex]::Match($line, '(?i)(please\b|can you\b|could you\b|would you\b|need you to\b|when you have an opportunity\b)')
                if ($actionStart.Success) {
                    $line = $line.Substring($actionStart.Index)
                }
            }

            $line = $line -replace '(?i)^hi\s+[^,]+,\s*', ''
            $line = $line -replace '(?i)^john\s*[\-,:]*\s*', ''
            $line = $line -replace '(?i)^looks good,?\s*just a couple things:\s*\*?\s*', ''

            $line = ($line -replace '\s+', ' ').Trim(' ', '.', ';', ':')
            if ($line.Length -gt 0) {
                $line = $line.Substring(0, 1).ToUpper() + $line.Substring(1)
            }

            if ($line.Length -lt 18 -or $line.Length -gt 220) { continue }
            if ($line -match '(?i)^(from|sent|to|cc|subject):') { continue }
            if ($line -match '(?i)^\S+@\S+\.\S+') { continue }
            if ($line -match '(?i)^https?://') { continue }
            if ($line -match '(?i)(if you received this transmission in error|please do not reply|this email and any attachments|unsubscribe|copyright|all rights reserved|not monitored)') { continue }

            $clean.Add($line)
        }

        return @($clean)
    }

    function Test-LowSignalMessage {
        param(
            [string]$SenderName,
            [string]$SenderEmail,
            [string]$Subject
        )

        $blob = (([string]$SenderName) + ' ' + ([string]$SenderEmail) + ' ' + ([string]$Subject)).ToLowerInvariant()
        return ($blob -match '(noreply|no-reply|do not reply|system alert|alerts?|newsletter|marketing|bot|corporate data warehouse|maintenance|all-hands|all staff|webinar|learning expiration|notification|monitor tracks|no pii|automated|usaccess|eaas|yellow day|red day|reminder)')
    }

    $askRegex = '(?i)(\bcan you\b|\bcould you\b|\bwould you\b|\bneed you to\b|\bplease\s+(approve|review|sign|send|share|provide|submit|help|check|confirm|reply|respond|add|remove|update|complete|fill|forward|let me know)\b|\bwhen you have an opportunity\b)'
    $directedRegex = '(?i)(\bjohn\b|\byou\b|\byour\b)'
    $commitRegex = '(?i)(\bi will\b|\bi''ll\b|\bi need to\b|\bi have to\b|\bi can\s+(submit|send|review|approve|sign|coordinate|follow up|check|complete|help|log in|request|share|update|set up|schedule|provide|do)\b|\bi''ll\s+(submit|send|review|approve|sign|coordinate|follow up|check|complete|help|log in|request|share|update|set up|schedule|provide|do)\b)'

    $inboxSummaries = @(Find-OutlookMailByDate -After $Start -Before $End -FolderType 'inbox' -MaxItems $MaxItems)
    $sentSummaries = @()
    if ($IncludeSentCommitments) {
        $sentSummaries = @(Find-OutlookMailByDate -After $Start -Before $End -FolderType 'sentMail' -MaxItems $MaxItems)
    }

    $assignedRaw = New-Object System.Collections.Generic.List[object]
    $commitRaw = New-Object System.Collections.Generic.List[object]

    foreach ($summary in $inboxSummaries) {
        if ([string]::IsNullOrWhiteSpace([string]$summary.entryID)) { continue }

        try {
            $mailRecord = Get-OutlookMailItem -EntryID ([string]$summary.entryID)
        } catch {
            continue
        }

        if (Test-LowSignalMessage -SenderName ([string]$mailRecord.senderName) -SenderEmail ([string]$mailRecord.senderEmail) -Subject ([string]$mailRecord.subject)) {
            continue
        }

        $sentences = Split-ActionSentences -BodyText ([string]$mailRecord.body)
        $addedForMessage = 0

        foreach ($sentence in $sentences) {
            if ($sentence -notmatch $askRegex) { continue }
            if ($sentence -notmatch $directedRegex) { continue }
            if ($sentence -match '(?i)(please do not reply|for more info|join us|webinar|all-staff|maintenance|alert)') { continue }
            if ($sentence -match '(?i)^(please let me know if you have any questions!?|please let me know if you have questions!?|if you have any questions,? please|please send your questions)') { continue }

            $receivedAt = $Start
            try {
                if (-not [string]::IsNullOrWhiteSpace([string]$mailRecord.receivedTime)) {
                    $receivedAt = [datetime]$mailRecord.receivedTime
                }
            } catch { }

            $assignedRaw.Add([pscustomobject]@{
                Action = $sentence
                Subject = [string]$mailRecord.subject
                Sender = [string]$mailRecord.senderName
                Date = $receivedAt
            })

            $addedForMessage++
            if ($addedForMessage -ge 2) { break }
        }
    }

    if ($IncludeSentCommitments) {
        foreach ($summary in $sentSummaries) {
            if ([string]::IsNullOrWhiteSpace([string]$summary.entryID)) { continue }

            try {
                $mailRecord = Get-OutlookMailItem -EntryID ([string]$summary.entryID)
            } catch {
                continue
            }

            if (Test-LowSignalMessage -SenderName ([string]$mailRecord.senderName) -SenderEmail ([string]$mailRecord.senderEmail) -Subject ([string]$mailRecord.subject)) {
                continue
            }

            $sentences = Split-ActionSentences -BodyText ([string]$mailRecord.body)
            $addedForMessage = 0

            foreach ($sentence in $sentences) {
                if ($sentence -notmatch $commitRegex) { continue }
                if ($sentence -match '(?i)(let me know|i heard there may be|i think|i''m not sure)') { continue }

                $sentOn = $Start
                try {
                    if (-not [string]::IsNullOrWhiteSpace([string]$mailRecord.sentOn)) {
                        $sentOn = [datetime]$mailRecord.sentOn
                    }
                } catch { }

                $commitRaw.Add([pscustomobject]@{
                    Action = $sentence
                    Subject = [string]$mailRecord.subject
                    Date = $sentOn
                })

                $addedForMessage++
                if ($addedForMessage -ge 2) { break }
            }
        }
    }

    $assignedFinal = @(
        $assignedRaw |
        Group-Object Action |
        ForEach-Object {
            $first = $_.Group | Sort-Object Date | Select-Object -First 1
            [pscustomobject]@{
                Action = [string]$first.Action
                Subject = [string]$first.Subject
                Sender = [string]$first.Sender
                Date = [datetime]$first.Date
                Mentions = [int]$_.Count
            }
        } |
        Sort-Object Date
    )

    $commitFinal = @(
        $commitRaw |
        Group-Object Action |
        ForEach-Object {
            $first = $_.Group | Sort-Object Date | Select-Object -First 1
            [pscustomobject]@{
                Action = [string]$first.Action
                Subject = [string]$first.Subject
                Date = [datetime]$first.Date
                Mentions = [int]$_.Count
            }
        } |
        Sort-Object Date
    )

    $reportLines = New-Object System.Collections.Generic.List[string]
    $reportLines.Add('# High-Confidence Personal Action Items from Email (Last Week)')
    $reportLines.Add('')
    $reportLines.Add('- Date range: ' + $Start.ToString('yyyy-MM-dd') + ' to ' + $End.AddSeconds(-1).ToString('yyyy-MM-dd'))
    $reportLines.Add('- Generated: ' + (Get-Date -Format 'yyyy-MM-dd HH:mm'))
    $reportLines.Add('- Scope: Personal, high-confidence items only')
    $reportLines.Add('- Inbox messages scanned: ' + $inboxSummaries.Count)
    $reportLines.Add('- Sent messages scanned: ' + $sentSummaries.Count)
    $reportLines.Add('- Assigned to me items: ' + $assignedFinal.Count)
    $reportLines.Add('- My commitment items: ' + $commitFinal.Count)
    $reportLines.Add('- Filtering: direct asks to you and first-person commitments, excluding system/announcement traffic')
    $reportLines.Add('')

    $reportLines.Add('## Assigned to Me (Inbox)')
    $reportLines.Add('')
    if ($assignedFinal.Count -eq 0) {
        $reportLines.Add('No high-confidence direct assignments were detected.')
    } else {
        $index = 1
        foreach ($actionRecord in $assignedFinal) {
            $reportLines.Add($index.ToString() + '. ' + $actionRecord.Action)
            $reportLines.Add('   - Source: ' + $actionRecord.Subject)
            $reportLines.Add('   - From: ' + $actionRecord.Sender + ' | Date: ' + ([datetime]$actionRecord.Date).ToString('yyyy-MM-dd HH:mm'))
            if ([int]$actionRecord.Mentions -gt 1) {
                $reportLines.Add('   - Mention count: ' + [int]$actionRecord.Mentions)
            }
            $index++
        }
    }

    $reportLines.Add('')
    $reportLines.Add('## My Commitments (Sent Mail)')
    $reportLines.Add('')
    if (-not $IncludeSentCommitments) {
        $reportLines.Add('Sent commitments were not included for this run.')
    } elseif ($commitFinal.Count -eq 0) {
        $reportLines.Add('No high-confidence personal commitments were detected.')
    } else {
        $index = 1
        foreach ($actionRecord in $commitFinal) {
            $reportLines.Add($index.ToString() + '. ' + $actionRecord.Action)
            $reportLines.Add('   - Source: ' + $actionRecord.Subject)
            $reportLines.Add('   - From: Me | Date: ' + ([datetime]$actionRecord.Date).ToString('yyyy-MM-dd HH:mm'))
            if ([int]$actionRecord.Mentions -gt 1) {
                $reportLines.Add('   - Mention count: ' + [int]$actionRecord.Mentions)
            }
            $index++
        }
    }

    $fileWritten = $false
    if ($PSCmdlet.ShouldProcess($DestinationPath, 'Write high-confidence action item report')) {
        Set-Content -Path $DestinationPath -Value $reportLines -Encoding UTF8
        $fileWritten = $true
    }

    $result = @{
        destinationPath = $DestinationPath
        fileWritten = $fileWritten
        start = $Start.ToString('o')
        end = $End.ToString('o')
        inboxScanned = $inboxSummaries.Count
        sentScanned = $sentSummaries.Count
        assignedToMeCount = $assignedFinal.Count
        myCommitmentCount = $commitFinal.Count
        includeSentCommitments = $IncludeSentCommitments
    }

    Format-OutlookOutput -Data $result -AsJson:$AsJson
}
