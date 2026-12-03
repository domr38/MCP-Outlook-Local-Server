# ---------------------------------------------------------------------------
# mail.ps1 - Lecture et envoi de courriers
# ---------------------------------------------------------------------------

# Borne de securite : nombre maximum d'items parcourus quand un filtre doit
# etre applique cote script. La reponse indique si la borne a ete atteinte,
# au lieu de tronquer silencieusement comme l'ancienne implementation.
$script:OlMaxScan = 5000

function Get-OlSenderAddress {
    param($Mail)
    $addr = Get-OlString $Mail 'SenderEmailAddress'
    $type = Get-OlString $Mail 'SenderEmailAddressType'
    if ($type -eq 'EX') {
        try {
            $user = $Mail.Sender.GetExchangeUser()
            if ($null -ne $user) {
                $smtp = Get-OlString $user 'PrimarySmtpAddress'
                if (-not [string]::IsNullOrWhiteSpace($smtp)) { return $smtp }
            }
        } catch { }
    }
    return $addr
}

function Convert-OlMailItem {
    param(
        $Mail,
        [string]$Subject,
        [string]$SenderName,
        [string]$SenderAddress,
        [string]$FolderPath = '',
        [string]$StoreName  = '',
        [int]$PreviewLength = 280
    )

    $preview = Get-OlString $Mail 'Body'
    if ($preview.Length -gt $PreviewLength) { $preview = $preview.Substring(0, $PreviewLength) }

    $attachments = 0
    try { $attachments = [int]$Mail.Attachments.Count } catch { $attachments = 0 }

    $result = [ordered]@{
        subject        = $Subject
        sender         = $SenderName
        from           = $SenderAddress
        receivedTime   = (Get-OlDateIso $Mail @('ReceivedTime', 'SentOn', 'CreationTime'))
        to             = (Get-OlString $Mail 'To')
        cc             = (Get-OlString $Mail 'CC')
        hasAttachments = ($attachments -gt 0)
        entryId        = (Get-OlString $Mail 'EntryID')
        bodyPreview    = $preview
        isUnread       = [bool](Get-OlProp $Mail 'UnRead' $false)
    }
    if ($FolderPath) { $result['folder'] = $FolderPath }
    if ($StoreName)  { $result['store']  = $StoreName }

    return [pscustomobject]$result
}

function Test-OlItemsUsable {
    param($Items)
    try {
        $null = $Items.GetFirst()
        return $true
    } catch {
        return $false
    }
}

function Get-OlDaslEscaped {
    param([string]$Value)
    # Les jokers LIKE (% et _) ne peuvent pas etre echappes de facon portable :
    # on renonce au filtre serveur dans ce cas et on filtre cote script.
    if ($Value -match '[%_]') { return $null }
    return $Value.Replace("'", "''")
}

<#
  Applique les filtres au niveau d'Outlook quand c'est possible (Restrict),
  et signale ce qui reste a filtrer cote script.

  C'est le gain principal face a l'ancienne boucle sur Items.Item(i) :
  Outlook reduit la collection en interne au lieu d'un aller-retour COM
  par message.
#>
function Get-OlFilteredMailItems {
    param(
        $Folder,
        [bool]$UnreadOnly  = $false,
        [string]$Query     = $null,
        [string]$FromSender = $null,
        [bool]$Descending  = $true
    )

    $items    = $Folder.Items
    $applied  = New-Object System.Collections.Generic.List[string]
    $residual = [ordered]@{ query = $Query; fromSender = $FromSender; unreadOnly = $UnreadOnly }

    if ($UnreadOnly) {
        try {
            $restricted = $items.Restrict('[UnRead] = True')
            if (Test-OlItemsUsable $restricted) {
                $items = $restricted
                $residual['unreadOnly'] = $false
                $applied.Add('unread')
            }
        } catch {
            Write-Log "Restrict [UnRead] refuse : $($_.Exception.Message)"
        }
    }

    foreach ($pair in @(
        @{ Name = 'query';      Value = $Query;      Fields = @('urn:schemas:httpmail:subject', 'urn:schemas:httpmail:fromname', 'urn:schemas:httpmail:fromemail') },
        @{ Name = 'fromSender'; Value = $FromSender; Fields = @('urn:schemas:httpmail:fromname', 'urn:schemas:httpmail:fromemail') }
    )) {
        if ([string]::IsNullOrWhiteSpace($pair.Value)) { continue }
        $escaped = Get-OlDaslEscaped ([string]$pair.Value)
        if ($null -eq $escaped) { continue }

        $clauses = @($pair.Fields | ForEach-Object { '"' + $_ + '" LIKE ' + "'%$escaped%'" })
        $filter  = '@SQL=(' + ($clauses -join ' OR ') + ')'
        try {
            $restricted = $items.Restrict($filter)
            if (Test-OlItemsUsable $restricted) {
                $items = $restricted
                $residual[$pair.Name] = $null
                $applied.Add($pair.Name)
            }
        } catch {
            Write-Log "Restrict DASL refuse pour $($pair.Name) : $($_.Exception.Message)"
        }
    }

    # Le tri doit etre (re)applique apres Restrict : Restrict renvoie une
    # nouvelle collection qui ne conserve pas l'ordre.
    try { $items.Sort('[ReceivedTime]', $Descending) } catch {
        Write-Log "Sort [ReceivedTime] refuse : $($_.Exception.Message)"
    }

    return [pscustomobject]@{
        Items            = $items
        AppliedByOutlook = $applied
        Query            = $residual['query']
        FromSender       = $residual['fromSender']
        UnreadOnly       = [bool]$residual['unreadOnly']
    }
}

function Get-OlMailProjection {
    param(
        $Items,
        [int]$Max,
        [string]$Query      = $null,
        [string]$FromSender = $null,
        [bool]$UnreadOnly   = $false,
        [string]$FolderPath = '',
        [string]$StoreName  = '',
        [int]$PreviewLength = 280,
        [int]$MaxScan       = 0
    )

    if ($MaxScan -le 0) { $MaxScan = $script:OlMaxScan }
    $results = New-Object System.Collections.Generic.List[object]
    $q = if ([string]::IsNullOrWhiteSpace($Query))      { $null } else { $Query.ToLowerInvariant() }
    $f = if ([string]::IsNullOrWhiteSpace($FromSender)) { $null } else { $FromSender.ToLowerInvariant() }

    $scanned = 0
    $scanLimitReached = $false

    $item = $null
    try { $item = $Items.GetFirst() } catch { $item = $null }

    while ($null -ne $item) {
        $scanned++
        try {
            $cls = Get-OlString $item 'MessageClass'
            if ($cls.StartsWith('IPM.Note')) {
                $keep = $true
                if ($keep -and $UnreadOnly) {
                    if ([bool](Get-OlProp $item 'UnRead' $false) -ne $true) { $keep = $false }
                }

                $subject = ''; $senderName = ''; $senderAddr = ''
                if ($keep) {
                    $subject    = Get-OlString $item 'Subject'
                    $senderName = Get-OlString $item 'SenderName'
                    $senderAddr = Get-OlSenderAddress $item
                }

                if ($keep -and $f) {
                    $hay = ($senderName + "`n" + $senderAddr).ToLowerInvariant()
                    if (-not $hay.Contains($f)) { $keep = $false }
                }
                if ($keep -and $q) {
                    $hay = ($subject + "`n" + $senderName + "`n" + $senderAddr).ToLowerInvariant()
                    if (-not $hay.Contains($q)) { $keep = $false }
                }

                if ($keep) {
                    $results.Add((Convert-OlMailItem -Mail $item -Subject $subject `
                        -SenderName $senderName -SenderAddress $senderAddr `
                        -FolderPath $FolderPath -StoreName $StoreName -PreviewLength $PreviewLength))
                }
            }
        } catch {
            # un item illisible (corrompu, en cours de synchro) ne doit pas
            # interrompre la collecte
        }

        if ($results.Count -ge $Max) { break }
        if ($scanned -ge $MaxScan) { $scanLimitReached = $true; break }

        try { $item = $Items.GetNext() } catch { $item = $null }
    }

    return [pscustomobject]@{
        Items            = $results
        Scanned          = $scanned
        ScanLimitReached = $scanLimitReached
    }
}

# --- Actions ---------------------------------------------------------------

function Invoke-OlListEmails {
    param($Payload, $Context)

    $folderKind = Get-ArgString $Payload 'folder' 'inbox'
    $top        = Get-ArgInt    $Payload 'top' 20 1 200
    $query      = Get-ArgString $Payload 'query'
    $fromSender = Get-ArgString $Payload 'fromSender'
    $unreadOnly = Get-ArgBool   $Payload 'unreadOnly' $false

    if ($folderKind -eq 'calendar') {
        Throw-OlError 'INVALID_ARGUMENT' "Utilisez list_events pour le calendrier."
    }

    $folder   = Get-OlDefaultFolder $Context $folderKind
    $filtered = Get-OlFilteredMailItems -Folder $folder -UnreadOnly $unreadOnly -Query $query -FromSender $fromSender
    $proj     = Get-OlMailProjection -Items $filtered.Items -Max $top `
                    -Query $filtered.Query -FromSender $filtered.FromSender -UnreadOnly $filtered.UnreadOnly

    return [pscustomobject]@{
        folder           = $folderKind
        folderPath       = (Get-OlString $folder 'FolderPath')
        profile          = $Context.ProfileLabel
        count            = $proj.Items.Count
        requested        = $top
        scanned          = $proj.Scanned
        scanLimitReached = $proj.ScanLimitReached
        filters          = [pscustomobject]@{
            unreadOnly       = $unreadOnly
            fromSender       = $fromSender
            query            = $query
            appliedByOutlook = @($filtered.AppliedByOutlook)
        }
        items            = $proj.Items
    }
}

function Invoke-OlListEmailsByPath {
    param($Payload, $Context)

    $folderPath = Get-ArgString $Payload 'folderPath'
    if ([string]::IsNullOrWhiteSpace($folderPath)) {
        Throw-OlError 'INVALID_ARGUMENT' "Le parametre 'folderPath' est requis."
    }
    $top        = Get-ArgInt    $Payload 'top' 20 1 200
    $unreadOnly = Get-ArgBool   $Payload 'unreadOnly' $false
    $sortOrder  = Get-ArgString $Payload 'sortOrder' 'newest_first'

    $folder = Find-OlFolderByPath -Context $Context -TargetPath $folderPath
    if ($null -eq $folder) {
        Throw-OlError 'FOLDER_NOT_FOUND' "Dossier introuvable : '$folderPath'. Utilisez list_folders pour voir les chemins disponibles."
    }

    $descending = ($sortOrder -ne 'oldest_first')
    $filtered = Get-OlFilteredMailItems -Folder $folder -UnreadOnly $unreadOnly -Descending $descending
    $proj     = Get-OlMailProjection -Items $filtered.Items -Max $top -UnreadOnly $filtered.UnreadOnly

    return [pscustomobject]@{
        folder           = $folderPath
        folderPath       = (Get-OlString $folder 'FolderPath')
        profile          = $Context.ProfileLabel
        sortOrder        = $sortOrder
        count            = $proj.Items.Count
        requested        = $top
        scanned          = $proj.Scanned
        scanLimitReached = $proj.ScanLimitReached
        filters          = [pscustomobject]@{
            unreadOnly       = $unreadOnly
            appliedByOutlook = @($filtered.AppliedByOutlook)
        }
        items            = $proj.Items
    }
}

function Invoke-OlScanUnreadEmails {
    param($Payload, $Context)

    $maxResults = Get-ArgInt $Payload 'maxResults' 50 1 500
    $results    = New-Object System.Collections.Generic.List[object]
    $visited    = New-Object System.Collections.Generic.List[string]

    $stores = Get-StoreInventory $Context.Namespace
    if ($null -ne $Context.Store) {
        $targetId = Get-OlString $Context.Store 'StoreID'
        $filteredStores = @($stores | Where-Object { $_.StoreID -eq $targetId })
        if ($filteredStores.Count -gt 0) { $stores = $filteredStores }
    }

    foreach ($entry in $stores) {
        if ($results.Count -ge $maxResults) { break }
        try {
            $root = $entry.Store.GetRootFolder()
            Search-OlUnreadRecursive -Folder $root -FolderPath $entry.DisplayName `
                -StoreName $entry.DisplayName -Results $results -MaxResults $maxResults -Visited $visited -Depth 0
        } catch {
            Write-Log "scan du store '$($entry.DisplayName)' impossible : $($_.Exception.Message)"
        }
    }

    return [pscustomobject]@{
        unreadEmails    = $results
        count           = $results.Count
        profileUsed     = $Context.ProfileLabel
        foldersScanned  = $visited.Count
        maxResults      = $maxResults
        limitReached    = ($results.Count -ge $maxResults)
    }
}

function Search-OlUnreadRecursive {
    param(
        $Folder,
        [string]$FolderPath,
        [string]$StoreName,
        $Results,
        [int]$MaxResults,
        $Visited,
        [int]$Depth
    )

    if ($Depth -gt 12) { return }
    if ($Results.Count -ge $MaxResults) { return }
    $Visited.Add($FolderPath)

    # UnReadItemCount permet d'ignorer d'emblee les dossiers sans non-lus :
    # l'ancienne version ouvrait chaque item de chaque dossier.
    $unreadCount = Get-OlInt $Folder 'UnReadItemCount' 0
    if ($unreadCount -gt 0) {
        try {
            $filtered = Get-OlFilteredMailItems -Folder $Folder -UnreadOnly $true
            $remaining = $MaxResults - $Results.Count
            $proj = Get-OlMailProjection -Items $filtered.Items -Max $remaining `
                        -UnreadOnly $filtered.UnreadOnly -FolderPath $FolderPath -StoreName $StoreName -PreviewLength 150
            foreach ($item in $proj.Items) {
                if ($Results.Count -ge $MaxResults) { break }
                $Results.Add($item)
            }
        } catch {
            Write-Log "lecture des non-lus de '$FolderPath' impossible : $($_.Exception.Message)"
        }
    }

    try {
        $subCount = [int]$Folder.Folders.Count
        for ($i = 1; $i -le $subCount; $i++) {
            if ($Results.Count -ge $MaxResults) { break }
            try {
                $sub = $Folder.Folders.Item($i)
                $subName = Get-OlString $sub 'Name'
                Search-OlUnreadRecursive -Folder $sub -FolderPath "$FolderPath/$subName" `
                    -StoreName $StoreName -Results $Results -MaxResults $MaxResults -Visited $Visited -Depth ($Depth + 1)
            } catch { }
        }
    } catch { }
}

function Invoke-OlSendEmail {
    param($Payload, $Context)

    $to      = Get-ArgString $Payload 'to'
    $subject = Get-ArgString $Payload 'subject'
    if ([string]::IsNullOrWhiteSpace($to))      { Throw-OlError 'INVALID_ARGUMENT' "Le parametre 'to' est requis." }
    if ($null -eq $subject)                     { $subject = '' }

    $cc          = Get-ArgString $Payload 'cc'
    $bcc         = Get-ArgString $Payload 'bcc'
    $body        = Get-ArgString $Payload 'body' ''
    $html        = Get-ArgBool   $Payload 'html' $false
    $draft       = Get-ArgBool   $Payload 'draft' $false
    $attachments = Get-ArgArray  $Payload 'attachments'

    if ($null -eq $body) { $body = '' }

    $mail = $null
    try {
        $mail = $Context.App.CreateItem(0)   # olMailItem
    } catch {
        Throw-OlError 'COM_ERROR' "Creation du message impossible." $_.Exception.Message
    }

    $mail.To = $to
    if ($cc)  { $mail.CC  = $cc }
    if ($bcc) { $mail.BCC = $bcc }
    $mail.Subject = $subject
    if ($html) { $mail.HTMLBody = $body } else { $mail.Body = $body }

    # Envoi depuis le compte demande : c'est ici que 'profile' prend
    # reellement effet (l'ancien Logon() n'avait aucun effet).
    if ($null -ne $Context.Account) {
        try { $mail.SendUsingAccount = $Context.Account } catch {
            Write-Log "SendUsingAccount refuse pour '$($Context.ProfileLabel)' : $($_.Exception.Message)"
        }
    }

    $attached = New-Object System.Collections.Generic.List[string]
    $skipped  = New-Object System.Collections.Generic.List[object]
    foreach ($path in $attachments) {
        $p = [string]$path
        if ([string]::IsNullOrWhiteSpace($p)) { continue }
        if (-not (Test-Path -LiteralPath $p -PathType Leaf)) {
            $skipped.Add([pscustomobject]@{ path = $p; reason = 'fichier introuvable' })
            continue
        }
        try {
            $full = (Resolve-Path -LiteralPath $p).Path
            [void]$mail.Attachments.Add($full)
            $attached.Add($full)
        } catch {
            $skipped.Add([pscustomobject]@{ path = $p; reason = $_.Exception.Message })
        }
    }

    if ($draft) {
        $mail.Save()
        return [pscustomobject]@{
            action      = 'draft'
            message     = 'Brouillon enregistre dans Outlook.'
            entryId     = (Get-OlString $mail 'EntryID')
            account     = $Context.ProfileLabel
            to          = $to
            subject     = $subject
            attached    = $attached
            skipped     = $skipped
        }
    }

    try {
        $mail.Send()
    } catch {
        Throw-OlError 'SEND_FAILED' "Envoi refuse par Outlook." $_.Exception.Message
    }

    return [pscustomobject]@{
        action   = 'sent'
        message  = 'Email envoye via Outlook.'
        account  = $Context.ProfileLabel
        to       = $to
        subject  = $subject
        attached = $attached
        skipped  = $skipped
    }
}
