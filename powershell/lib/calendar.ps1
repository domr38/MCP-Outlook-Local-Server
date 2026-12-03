# ---------------------------------------------------------------------------
# calendar.ps1 - Lecture et creation d'evenements
# ---------------------------------------------------------------------------

function Convert-OlAppointment {
    param($Appointment)
    return [pscustomobject]@{
        subject           = (Get-OlString   $Appointment 'Subject')
        start             = (Get-OlDateIso  $Appointment @('Start'))
        end               = (Get-OlDateIso  $Appointment @('End'))
        location          = (Get-OlString   $Appointment 'Location')
        organizer         = (Get-OlString   $Appointment 'Organizer')
        requiredAttendees = (Get-OlString   $Appointment 'RequiredAttendees')
        optionalAttendees = (Get-OlString   $Appointment 'OptionalAttendees')
        isAllDay          = [bool](Get-OlProp $Appointment 'AllDayEvent' $false)
        isRecurring       = [bool](Get-OlProp $Appointment 'IsRecurring' $false)
        entryId           = (Get-OlString   $Appointment 'EntryID')
    }
}

<#
  Parcourt un calendrier deja restreint et projette les rendez-vous.
#>
function Get-OlAppointmentPage {
    param($Calendar, [string]$Filter, [datetime]$Start, [datetime]$End, [int]$Top, [int]$MaxScan = 5000)

    $items = $Calendar.Items

    # Ordre verifie : Sort ascendant, PUIS IncludeRecurrences, PUIS Restrict.
    # Aucun tri apres Restrict (il casserait l'expansion des recurrences).
    try { $items.Sort('[Start]') } catch {
        Write-Log "Sort [Start] refuse : $($_.Exception.Message)"
    }
    try { $items.IncludeRecurrences = $true } catch {
        Write-Log "IncludeRecurrences refuse : $($_.Exception.Message)"
    }

    $restrictApplied = $false
    try {
        $items = $items.Restrict($Filter)
        $restrictApplied = $true
    } catch {
        Write-Log "Restrict calendrier refuse, filtrage cote script : $($_.Exception.Message)"
    }

    $results = New-Object System.Collections.Generic.List[object]
    $scanned = 0
    $scanLimitReached = $false

    $item = $null
    try { $item = $items.GetFirst() } catch { $item = $null }

    while ($null -ne $item) {
        $scanned++
        try {
            $cls = Get-OlString $item 'MessageClass'
            if ($cls.StartsWith('IPM.Appointment')) {
                $keep = $true
                # Garde-fou : meme avec Restrict, on verifie le chevauchement.
                # Un filtre accepte mais mal interprete ne doit pas produire
                # de resultats faux sans que personne ne le voie.
                $st = Get-OlProp $item 'Start' $null
                $en = Get-OlProp $item 'End'   $null
                if (($st -is [datetime]) -and ($en -is [datetime])) {
                    if ($st -gt $End -or $en -lt $Start) { $keep = $false }
                } else {
                    $keep = $false
                }
                if ($keep) { $results.Add((Convert-OlAppointment $item)) }
            }
        } catch { }

        if ($results.Count -ge $Top) { break }
        if ($scanned -ge $MaxScan) { $scanLimitReached = $true; break }

        try { $item = $items.GetNext() } catch { $item = $null }
    }

    return [pscustomobject]@{
        Items            = $results
        Scanned          = $scanned
        ScanLimitReached = $scanLimitReached
        RestrictApplied  = $restrictApplied
    }
}

function Invoke-OlListEvents {
    param($Payload, $Context)

    $startIso = Get-ArgString $Payload 'start'
    $endIso   = Get-ArgString $Payload 'end'
    $top      = Get-ArgInt    $Payload 'top' 50 1 500

    $start = ConvertFrom-IsoDate $startIso 'start'
    $end   = ConvertFrom-IsoDate $endIso   'end'
    if ($end -lt $start) {
        Throw-OlError 'INVALID_ARGUMENT' "'end' est anterieur a 'start'."
    }

    $calendar = Get-OlDefaultFolder $Context 'calendar'

    # Chevauchement, et non 'debut dans la plage' : un evenement commence la
    # veille et toujours en cours est pertinent.
    #
    # Le format de date attendu par Restrict depend de la machine : on tente
    # la locale Windows (verifiee sur fr-FR) puis le format US invariant.
    $attempts = @(
        [pscustomobject]@{ Label = 'locale';    Start = (ConvertTo-OlFilterDate $start);          End = (ConvertTo-OlFilterDate $end) },
        [pscustomobject]@{ Label = 'invariant'; Start = (ConvertTo-OlFilterDateInvariant $start); End = (ConvertTo-OlFilterDateInvariant $end) }
    )

    $page = $null
    $usedFormat = 'aucun'
    foreach ($attempt in $attempts) {
        $filter = "[Start] <= '" + $attempt.End + "' AND [End] >= '" + $attempt.Start + "'"
        $candidate = Get-OlAppointmentPage -Calendar $calendar -Filter $filter -Start $start -End $end -Top $top
        if ($null -eq $page) { $page = $candidate; $usedFormat = $attempt.Label }
        if ($candidate.Items.Count -gt 0) { $page = $candidate; $usedFormat = $attempt.Label; break }
        Write-Log "aucun resultat avec le format de date '$($attempt.Label)'"
    }

    return [pscustomobject]@{
        start            = $start.ToString('o')
        end              = $end.ToString('o')
        profile          = $Context.ProfileLabel
        count            = $page.Items.Count
        requested        = $top
        scanned          = $page.Scanned
        scanLimitReached = $page.ScanLimitReached
        serverSideFilter = $page.RestrictApplied
        dateFormatUsed   = $usedFormat
        items            = $page.Items
    }
}

function Invoke-OlCreateEvent {
    param($Payload, $Context)

    $subject = Get-ArgString $Payload 'subject'
    if ([string]::IsNullOrWhiteSpace($subject)) {
        Throw-OlError 'INVALID_ARGUMENT' "Le parametre 'subject' est requis."
    }

    $start     = ConvertFrom-IsoDate (Get-ArgString $Payload 'start') 'start'
    $end       = ConvertFrom-IsoDate (Get-ArgString $Payload 'end')   'end'
    if ($end -le $start) {
        Throw-OlError 'INVALID_ARGUMENT' "'end' doit etre posterieur a 'start'."
    }

    $location  = Get-ArgString $Payload 'location' ''
    $body      = Get-ArgString $Payload 'body' ''
    $asMeeting = Get-ArgBool   $Payload 'asMeeting' $true
    $attendees = Get-ArgArray  $Payload 'requiredAttendees'

    if ($null -eq $location) { $location = '' }
    if ($null -eq $body)     { $body = '' }

    # Avec un profil cible, creer l'element dans le calendrier de ce store,
    # sinon CreateItem le place dans le calendrier par defaut.
    $appt = $null
    $calendarPath = ''
    if ($null -ne $Context.Store) {
        try {
            $calendar = Get-OlDefaultFolder $Context 'calendar'
            $appt = $calendar.Items.Add('IPM.Appointment')
            $calendarPath = Get-OlString $calendar 'FolderPath'
        } catch {
            Write-Log "creation dans le calendrier cible impossible, repli sur le calendrier par defaut : $($_.Exception.Message)"
            $appt = $null
        }
    }
    if ($null -eq $appt) {
        try {
            $appt = $Context.App.CreateItem(1)   # olAppointmentItem
        } catch {
            Throw-OlError 'COM_ERROR' "Creation de l'evenement impossible." $_.Exception.Message
        }
    }

    $appt.Subject  = $subject
    $appt.Start    = $start
    $appt.End      = $end
    $appt.Location = $location
    $appt.Body     = $body

    $invited = New-Object System.Collections.Generic.List[string]
    $isMeeting = ($asMeeting -and $attendees.Count -gt 0)
    if ($isMeeting) {
        foreach ($addr in $attendees) {
            $a = [string]$addr
            if ([string]::IsNullOrWhiteSpace($a)) { continue }
            try {
                $rec = $appt.Recipients.Add($a)
                $rec.Type = 1   # olRequired
                $invited.Add($a)
            } catch {
                Write-Log "destinataire '$a' refuse : $($_.Exception.Message)"
            }
        }
        try { $appt.MeetingStatus = 1 } catch { }   # olMeeting
    }

    if ($isMeeting -and $invited.Count -gt 0) {
        try {
            $appt.Send()
        } catch {
            Throw-OlError 'SEND_FAILED' "Invitations refusees par Outlook." $_.Exception.Message
        }
        return [pscustomobject]@{
            action       = 'meeting'
            message      = 'Reunion creee et invitations envoyees.'
            subject      = $subject
            start        = $start.ToString('o')
            end          = $end.ToString('o')
            profile      = $Context.ProfileLabel
            calendarPath = $calendarPath
            attendees    = $invited
        }
    }

    $appt.Save()
    return [pscustomobject]@{
        action       = 'appointment'
        message      = 'Rendez-vous cree dans le calendrier.'
        subject      = $subject
        start        = $start.ToString('o')
        end          = $end.ToString('o')
        profile      = $Context.ProfileLabel
        calendarPath = $calendarPath
        entryId      = (Get-OlString $appt 'EntryID')
        attendees    = $invited
    }
}
