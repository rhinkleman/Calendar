# Export-CalendarToICS.ps1
# Exports M365 Outlook calendar (next 30 days) to ICS in OneDrive folder
# Handles recurring events via RRULE

$OneDrivePath = "G:\My Drive"
$OutputFileName = "my-calendar.ics"
$OutputPath = Join-Path $OneDrivePath $OutputFileName
$DaysAhead = 30
$LogFile = Join-Path $OneDrivePath "calendar-export.log"

function Write-Log {
    param([string]$Message)
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $entry = "[$timestamp] $Message"
    Write-Host $entry
    Add-Content -Path $LogFile -Value $entry
}

function Escape-ICSText {
    param([string]$Text)
    $Text = $Text -replace "\\", "\\"
    $Text = $Text -replace ";", "\;"
    $Text = $Text -replace ",", "\,"
    $Text = $Text -replace "[\r\n]+", "\n"
    return $Text
}

function Get-RRULE {
    param($pattern)
    # olRecursDaily=0, olRecursWeekly=1, olRecursMonthly=2, olRecursMonthNth=3, olRecursYearly=4, olRecursYearNth=5
    $freq = switch ($pattern.RecurrenceType) {
        0 { "DAILY" }
        1 { "WEEKLY" }
        2 { "MONTHLY" }
        3 { "MONTHLY" }
        4 { "YEARLY" }
        5 { "YEARLY" }
        default { "DAILY" }
    }

    $rrule = "FREQ=" + $freq

    # Interval
    if ($pattern.Interval -gt 1) {
        $rrule += ";INTERVAL=" + $pattern.Interval
    }

    # Day of week for weekly recurrence
    # DayOfWeekMask: Su=1,Mo=2,Tu=4,We=8,Th=16,Fr=32,Sa=64
    if ($pattern.RecurrenceType -eq 1) {
        $days = @()
        $mask = $pattern.DayOfWeekMask
        if ($mask -band 1)  { $days += "SU" }
        if ($mask -band 2)  { $days += "MO" }
        if ($mask -band 4)  { $days += "TU" }
        if ($mask -band 8)  { $days += "WE" }
        if ($mask -band 16) { $days += "TH" }
        if ($mask -band 32) { $days += "FR" }
        if ($mask -band 64) { $days += "SA" }
        if ($days.Count -gt 0) {
            $rrule += ";BYDAY=" + ($days -join ",")
        }
    }

    # Monthly by day of month
    if ($pattern.RecurrenceType -eq 2) {
        $rrule += ";BYMONTHDAY=" + $pattern.DayOfMonth
    }

    # End condition
    # NoEndDate property: if true, no end
    if (-not $pattern.NoEndDate) {
        if ($pattern.Occurrences -gt 0) {
            $rrule += ";COUNT=" + $pattern.Occurrences
        } elseif ($pattern.PatternEndDate -ne $null) {
            $until = $pattern.PatternEndDate.ToUniversalTime().ToString("yyyyMMddTHHmmssZ")
            $rrule += ";UNTIL=" + $until
        }
    }

    return "RRULE:" + $rrule
}

try {
    Write-Log "Starting calendar export..."

    $outlook = New-Object -ComObject Outlook.Application
    $namespace = $outlook.GetNamespace("MAPI")

    # Find store with items
    $calFolder = $null
    foreach ($store in $namespace.Stores) {
        try {
            $cal = $store.GetDefaultFolder(9)
            if ($cal.Items.Count -gt 0) {
                $calFolder = $cal
                Write-Log ("Using store: " + $store.DisplayName + " (" + $cal.Items.Count + " items)")
                break
            }
        } catch {}
    }

    if ($null -eq $calFolder) {
        Write-Log "ERROR: No calendar with items found. Is Outlook fully synced?"
        exit 1
    }

    $startDate = (Get-Date).Date
    $endDate = $startDate.AddDays($DaysAhead)

    Write-Log ("Range: " + $startDate.ToString("yyyy-MM-dd") + " to " + $endDate.ToString("yyyy-MM-dd"))

    $icsLines = [System.Collections.Generic.List[string]]::new()
    $icsLines.Add("BEGIN:VCALENDAR")
    $icsLines.Add("VERSION:2.0")
    $icsLines.Add("PRODID:-//Export-CalendarToICS//EN")
    $icsLines.Add("CALSCALE:GREGORIAN")
    $icsLines.Add("METHOD:PUBLISH")
    $icsLines.Add("X-WR-CALNAME:Ryan Hinkleman")
    $icsLines.Add("X-WR-TIMEZONE:America/Detroit")

    $count = 0
    $skippedRecurring = 0

    # Two passes:
    # Pass 1 - non-recurring events via Restrict filter
    # Pass 2 - recurring master events (written once with RRULE)

    # --- PASS 1: Non-recurring events in window ---
    $items = $calFolder.Items
    $items.Sort("[Start]")
    $items.IncludeRecurrences = $true
    $filter = "[Start] >= '" + $startDate.ToString("MM/dd/yyyy HH:mm") + "' AND [Start] <= '" + $endDate.ToString("MM/dd/yyyy HH:mm") + "' AND [IsRecurring] = False"
    $filtered = $items.Restrict($filter)

    foreach ($appt in $filtered) {
        try {
            $icsLines.Add("BEGIN:VEVENT")
            $uid = ""
            try { $uid = $appt.GlobalAppointmentID } catch {}
            if (-not $uid) { try { $uid = $appt.EntryID } catch {} }
            if (-not $uid) { $uid = [guid]::NewGuid().ToString() }
            $icsLines.Add("UID:" + $uid)
            $icsLines.Add("DTSTAMP:" + (Get-Date).ToUniversalTime().ToString("yyyyMMddTHHmmssZ"))
            if ($appt.AllDayEvent) {
                $icsLines.Add("DTSTART;VALUE=DATE:" + $appt.Start.ToString("yyyyMMdd"))
                $icsLines.Add("DTEND;VALUE=DATE:" + $appt.End.ToString("yyyyMMdd"))
            } else {
                $icsLines.Add("DTSTART:" + $appt.Start.ToUniversalTime().ToString("yyyyMMddTHHmmssZ"))
                $icsLines.Add("DTEND:" + $appt.End.ToUniversalTime().ToString("yyyyMMddTHHmmssZ"))
            }
            $icsLines.Add("SUMMARY:" + (Escape-ICSText $appt.Subject))
            if ($appt.Location) { $icsLines.Add("LOCATION:" + (Escape-ICSText $appt.Location)) }
            if ($appt.BusyStatus -eq 0) { $icsLines.Add("TRANSP:TRANSPARENT") } else { $icsLines.Add("TRANSP:OPAQUE") }
            $icsLines.Add("END:VEVENT")
            $count++
        } catch {
            Write-Log ("Skipped non-recurring item: " + $_.Exception.Message)
        }
    }

    # --- PASS 2: Recurring master events ---
    # Get all items without IncludeRecurrences to get master records
    $allItems = $calFolder.Items
    $allItems.Sort("[Start]")
    # No IncludeRecurrences here - we want master appointments only
    $recurringFilter = "[IsRecurring] = True"
    $recurringItems = $allItems.Restrict($recurringFilter)

    # Track UIDs already written to avoid duplicates
    $writtenUIDs = @{}

    foreach ($appt in $recurringItems) {
        try {
            $uid = ""
            try { $uid = $appt.GlobalAppointmentID } catch {}
            if (-not $uid) { try { $uid = $appt.EntryID } catch {} }
            if (-not $uid) { $uid = [guid]::NewGuid().ToString() }

            # Skip if already written
            if ($writtenUIDs.ContainsKey($uid)) { continue }

            # Check if this recurring series has any occurrence in our window
            $rp = $appt.GetRecurrencePattern()
            $hasOccurrence = $false
            try {
                # Try to get an occurrence in the window
                $testOcc = $rp.GetOccurrence($appt.Start)
                # Check if series end is after our start
                if ($rp.NoEndDate -or $rp.PatternEndDate -ge $startDate) {
                    $hasOccurrence = $true
                }
            } catch {
                # If we can't get occurrence, check dates manually
                if ($rp.NoEndDate -or $rp.PatternEndDate -ge $startDate) {
                    $hasOccurrence = $true
                }
            }

            if (-not $hasOccurrence) { continue }

            $icsLines.Add("BEGIN:VEVENT")
            $icsLines.Add("UID:" + $uid)
            $icsLines.Add("DTSTAMP:" + (Get-Date).ToUniversalTime().ToString("yyyyMMddTHHmmssZ"))

            if ($appt.AllDayEvent) {
                $icsLines.Add("DTSTART;VALUE=DATE:" + $appt.Start.ToString("yyyyMMdd"))
                $icsLines.Add("DTEND;VALUE=DATE:" + $appt.End.ToString("yyyyMMdd"))
            } else {
                $icsLines.Add("DTSTART:" + $appt.Start.ToUniversalTime().ToString("yyyyMMddTHHmmssZ"))
                $icsLines.Add("DTEND:" + $appt.End.ToUniversalTime().ToString("yyyyMMddTHHmmssZ"))
            }

            $icsLines.Add("SUMMARY:" + (Escape-ICSText $appt.Subject))
            if ($appt.Location) { $icsLines.Add("LOCATION:" + (Escape-ICSText $appt.Location)) }
            if ($appt.BusyStatus -eq 0) { $icsLines.Add("TRANSP:TRANSPARENT") } else { $icsLines.Add("TRANSP:OPAQUE") }

            # Write RRULE
            try {
                $rrule = Get-RRULE $rp
                $icsLines.Add($rrule)
            } catch {
                Write-Log ("Could not get RRULE for: " + $appt.Subject + " - " + $_.Exception.Message)
            }

            $icsLines.Add("END:VEVENT")
            $writtenUIDs[$uid] = $true
            $count++
        } catch {
            Write-Log ("Skipped recurring item: " + $_.Exception.Message)
            $skippedRecurring++
        }
    }

    $icsLines.Add("END:VCALENDAR")

    $icsContent = [string]::Join("`r`n", $icsLines)
    [System.IO.File]::WriteAllText($OutputPath, $icsContent, [System.Text.Encoding]::UTF8)

    Write-Log ("Done - " + $count + " events written (" + $skippedRecurring + " recurring skipped) to " + $OutputPath)

} catch {
    Write-Log ("ERROR: " + $_.Exception.Message)
    exit 1
} finally {
    if ($null -ne $recurringItems) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($recurringItems) | Out-Null } catch {} }
    if ($null -ne $allItems)       { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($allItems) | Out-Null } catch {} }
    if ($null -ne $filtered)       { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($filtered) | Out-Null } catch {} }
    if ($null -ne $items)          { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($items) | Out-Null } catch {} }
    if ($null -ne $calFolder)      { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($calFolder) | Out-Null } catch {} }
    if ($null -ne $namespace)      { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($namespace) | Out-Null } catch {} }
    if ($null -ne $outlook)        { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null } catch {} }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}