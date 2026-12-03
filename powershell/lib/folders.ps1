# ---------------------------------------------------------------------------
# folders.ps1 - Comptes, stores et arborescence de dossiers
# ---------------------------------------------------------------------------

function Invoke-OlListAccounts {
    param($Payload, $Context)

    $stores   = Get-StoreInventory   $Context.Namespace
    $accounts = Get-AccountInventory $Context.Namespace

    $storeList = New-Object System.Collections.Generic.List[object]
    foreach ($s in $stores) {
        $storeList.Add([pscustomobject]@{
            displayName       = $s.DisplayName
            filePath          = $s.FilePath
            storeId           = $s.StoreID
            isOpen            = $s.IsOpen
            exchangeStoreType = $s.ExchangeStoreType
        })
    }

    $accountList = New-Object System.Collections.Generic.List[object]
    foreach ($a in $accounts) {
        $deliveryStore = ''
        try {
            $ds = $a.Account.DeliveryStore
            if ($null -ne $ds) { $deliveryStore = Get-OlString $ds 'DisplayName' }
        } catch { }
        $accountList.Add([pscustomobject]@{
            displayName   = $a.DisplayName
            smtpAddress   = $a.SmtpAddress
            userName      = $a.UserName
            accountType   = $a.AccountType
            deliveryStore = $deliveryStore
        })
    }

    return [pscustomobject]@{
        # 'accounts' conserve la forme historique (liste des stores) pour ne
        # pas casser les appelants existants.
        accounts        = $storeList
        count           = $storeList.Count
        outlookAccounts = $accountList
        accountCount    = $accountList.Count
        hint            = "Le parametre 'profile' accepte une adresse SMTP de outlookAccounts ou un displayName de accounts."
    }
}

function Get-OlFolderTree {
    param(
        $ParentFolder,
        [string]$Path,
        $Folders,
        [int]$Depth
    )

    if ($Depth -gt 12) { return }

    try {
        $count = [int]$ParentFolder.Folders.Count
    } catch {
        return
    }

    for ($i = 1; $i -le $count; $i++) {
        try {
            $folder   = $ParentFolder.Folders.Item($i)
            $name     = Get-OlString $folder 'Name'
            $fullPath = if ($Path) { "$Path/$name" } else { $name }

            $totalItems = 0
            try { $totalItems = [int]$folder.Items.Count } catch { $totalItems = 0 }

            $Folders.Add([pscustomobject]@{
                name            = $name
                path            = $fullPath
                totalItems      = $totalItems
                unreadItems     = (Get-OlInt $folder 'UnReadItemCount' 0)
                defaultItemType = (Get-OlInt $folder 'DefaultItemType' 0)
                entryId         = (Get-OlString $folder 'EntryID')
            })

            Get-OlFolderTree -ParentFolder $folder -Path $fullPath -Folders $Folders -Depth ($Depth + 1)
        } catch {
            Write-Log "dossier #$i sous '$Path' illisible : $($_.Exception.Message)"
        }
    }
}

function Invoke-OlListFolders {
    param($Payload, $Context)

    $all    = New-Object System.Collections.Generic.List[object]
    $stores = Get-StoreInventory $Context.Namespace

    if ($null -ne $Context.Store) {
        $targetId = Get-OlString $Context.Store 'StoreID'
        $scoped = @($stores | Where-Object { $_.StoreID -eq $targetId })
        if ($scoped.Count -gt 0) { $stores = $scoped }
    }

    foreach ($entry in $stores) {
        try {
            $root = $entry.Store.GetRootFolder()
            Get-OlFolderTree -ParentFolder $root -Path $entry.DisplayName -Folders $all -Depth 0
        } catch {
            Write-Log "arborescence du store '$($entry.DisplayName)' illisible : $($_.Exception.Message)"
        }
    }

    return [pscustomobject]@{
        folders          = $all
        totalFolders     = $all.Count
        profile          = $Context.ProfileLabel
        foldersWithUnread = @($all | Where-Object { $_.unreadItems -gt 0 })
    }
}

<#
  Resout un chemin de la forme "<store>/<dossier>/<sous-dossier>".
  Tolere les separateurs '/' et '\' et ignore la casse.
#>
function Find-OlFolderByPath {
    param($Context, [string]$TargetPath)

    $normalized = $TargetPath.Replace('\', '/').Trim('/')
    if ([string]::IsNullOrWhiteSpace($normalized)) { return $null }

    $stores = Get-StoreInventory $Context.Namespace
    foreach ($entry in $stores) {
        $storeName = $entry.DisplayName
        if ([string]::IsNullOrWhiteSpace($storeName)) { continue }

        if (-not $normalized.StartsWith($storeName, [System.StringComparison]::OrdinalIgnoreCase)) { continue }

        $remaining = $normalized.Substring($storeName.Length).Trim('/')
        $current = $null
        try { $current = $entry.Store.GetRootFolder() } catch { continue }
        if ([string]::IsNullOrWhiteSpace($remaining)) { return $current }

        $parts = $remaining.Split('/') | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
        $ok = $true
        foreach ($part in $parts) {
            $found = $null
            try {
                $subCount = [int]$current.Folders.Count
                for ($i = 1; $i -le $subCount; $i++) {
                    try {
                        $sub = $current.Folders.Item($i)
                        if ((Get-OlString $sub 'Name') -eq $part) { $found = $sub; break }
                    } catch { }
                }
                if ($null -eq $found) {
                    # second passage, insensible a la casse
                    for ($i = 1; $i -le $subCount; $i++) {
                        try {
                            $sub = $current.Folders.Item($i)
                            if ((Get-OlString $sub 'Name').Equals($part, [System.StringComparison]::OrdinalIgnoreCase)) { $found = $sub; break }
                        } catch { }
                    }
                }
            } catch { }

            if ($null -eq $found) { $ok = $false; break }
            $current = $found
        }

        if ($ok) { return $current }
    }

    return $null
}
