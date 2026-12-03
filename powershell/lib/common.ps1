# ---------------------------------------------------------------------------
# common.ps1 - Helpers partagés : I/O JSON, erreurs typées, accès COM Outlook
# ---------------------------------------------------------------------------

$script:OlFolderIds = @{
    inbox    = 6
    sent     = 5
    drafts   = 16
    calendar = 9
}

# --- Entrée / sortie JSON ---------------------------------------------------

function Read-StdinJson {
    $raw = ''
    try {
        $stdin  = [Console]::OpenStandardInput()
        $reader = New-Object System.IO.StreamReader($stdin, (New-Object System.Text.UTF8Encoding $false))
        $raw    = $reader.ReadToEnd()
    } catch {
        $raw = ''
    }
    if ([string]::IsNullOrWhiteSpace($raw)) { return $null }
    try {
        return ($raw | ConvertFrom-Json)
    } catch {
        Throw-OlError 'INVALID_PAYLOAD' "Payload JSON illisible sur stdin." $_.Exception.Message
    }
}

function Write-Envelope {
    param([hashtable]$Payload)
    $json  = $Payload | ConvertTo-Json -Depth 10 -Compress
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    $out   = [Console]::OpenStandardOutput()
    $out.Write($bytes, 0, $bytes.Length)
    $out.Flush()
}

function Write-Ok {
    param($Data)
    Write-Envelope -Payload @{ ok = $true; data = $Data }
}

function Write-Fail {
    param([string]$Code, [string]$Message, $Detail = $null)
    Write-Envelope -Payload @{ ok = $false; error = @{ code = $Code; message = $Message; detail = $Detail } }
}

function Write-Log {
    param([string]$Message)
    [Console]::Error.WriteLine("[outlook.ps1] $Message")
}

# --- Erreurs typées --------------------------------------------------------

function Throw-OlError {
    param([string]$Code, [string]$Message, $Detail = $null)
    $ex = New-Object System.Exception $Message
    $ex.Data['olCode']   = $Code
    $ex.Data['olDetail'] = $Detail
    throw $ex
}

# --- Lecture des arguments -------------------------------------------------

function Get-Arg {
    param($Payload, [string]$Name, $Default = $null)
    if ($null -eq $Payload) { return $Default }
    $prop = $Payload.PSObject.Properties[$Name]
    if ($null -eq $prop) { return $Default }
    $value = $prop.Value
    if ($null -eq $value) { return $Default }
    if (($value -is [string]) -and [string]::IsNullOrWhiteSpace($value)) { return $Default }
    return $value
}

function Get-ArgBool {
    param($Payload, [string]$Name, [bool]$Default = $false)
    $v = Get-Arg $Payload $Name $null
    if ($null -eq $v) { return $Default }
    if ($v -is [bool]) { return $v }
    return ([string]$v -match '^(?i:true|1|yes|oui)$')
}

function Get-ArgInt {
    param($Payload, [string]$Name, [int]$Default, [int]$Min = 1, [int]$Max = [int]::MaxValue)
    $v = Get-Arg $Payload $Name $null
    if ($null -eq $v) { return $Default }
    $parsed = 0
    if (-not [int]::TryParse([string]$v, [ref]$parsed)) { return $Default }
    if ($parsed -lt $Min) { return $Min }
    if ($parsed -gt $Max) { return $Max }
    return $parsed
}

function Get-ArgString {
    param($Payload, [string]$Name, [string]$Default = $null)
    $v = Get-Arg $Payload $Name $Default
    if ($null -eq $v) { return $null }
    return ([string]$v)
}

function Get-ArgArray {
    param($Payload, [string]$Name)
    $list = New-Object System.Collections.Generic.List[object]
    $v = Get-Arg $Payload $Name $null
    if ($null -eq $v) { return $list }
    if ($v -is [string]) { $list.Add($v); return $list }
    foreach ($entry in @($v)) { if ($null -ne $entry) { $list.Add($entry) } }
    return $list
}

# --- Dates -----------------------------------------------------------------

<#
  Format de date des filtres Restrict.

  Verifie sur une machine fr-FR avec Outlook 16 : Outlook attend le format
  court de la LOCALE WINDOWS ('26/11/2026 18:04'), pas un format US. Avec
  'MM/dd/yyyy hh:mm tt' le filtre est accepte sans erreur mais renvoie des
  resultats faux ou vides -- c'est silencieux, donc pernicieux.

  La variante invariante reste disponible comme second essai pour les
  configurations qui, elles, attendent le format US.
#>
function ConvertTo-OlFilterDate {
    param([datetime]$Value)
    return $Value.ToString('g', [System.Globalization.CultureInfo]::CurrentCulture)
}

function ConvertTo-OlFilterDateInvariant {
    param([datetime]$Value)
    return $Value.ToString('MM/dd/yyyy hh:mm tt', [System.Globalization.CultureInfo]::InvariantCulture)
}

function ConvertFrom-IsoDate {
    param([string]$Value, [string]$FieldName)
    if ([string]::IsNullOrWhiteSpace($Value)) {
        Throw-OlError 'INVALID_ARGUMENT' "Le parametre '$FieldName' est requis (date ISO 8601)."
    }
    $parsed = [datetime]::MinValue
    $ok = [datetime]::TryParse(
        $Value,
        [System.Globalization.CultureInfo]::InvariantCulture,
        [System.Globalization.DateTimeStyles]::RoundtripKind,
        [ref]$parsed)
    if (-not $ok) {
        Throw-OlError 'INVALID_ARGUMENT' "Date invalide pour '$FieldName' : '$Value' (format ISO 8601 attendu)."
    }
    if ($parsed.Kind -eq [System.DateTimeKind]::Utc) { return $parsed.ToLocalTime() }
    return $parsed
}

function ConvertTo-IsoString {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [datetime]) {
        if ($Value -le [datetime]::MinValue) { return '' }
        return $Value.ToString('o')
    }
    return ''
}

# --- Accès sûr aux propriétés COM -----------------------------------------

function Get-OlProp {
    param($Item, [string]$Name, $Default = $null)
    try {
        $v = $Item.$Name
        if ($null -eq $v) { return $Default }
        return $v
    } catch {
        return $Default
    }
}

function Get-OlString {
    param($Item, [string]$Name)
    $v = Get-OlProp $Item $Name ''
    if ($null -eq $v) { return '' }
    return ([string]$v)
}

function Get-OlInt {
    param($Item, [string]$Name, [int]$Default = 0)
    $v = Get-OlProp $Item $Name $null
    if ($null -eq $v) { return $Default }
    try { return [int]$v } catch { return $Default }
}

function Get-OlDateIso {
    param($Item, [string[]]$Names)
    foreach ($name in $Names) {
        $v = Get-OlProp $Item $name $null
        $iso = ConvertTo-IsoString $v
        if (-not [string]::IsNullOrEmpty($iso)) { return $iso }
    }
    return ''
}

# --- Résolution du profil / compte ----------------------------------------

function Get-OutlookApplication {
    try {
        return (New-Object -ComObject Outlook.Application)
    } catch {
        Throw-OlError 'OUTLOOK_NOT_AVAILABLE' `
            "Impossible d'ouvrir Outlook via COM. Verifiez qu'Outlook (bureau) est installe et qu'un profil est configure." `
            $_.Exception.Message
    }
}

function Get-StoreInventory {
    param($Namespace)
    $stores = New-Object System.Collections.Generic.List[object]
    try {
        $count = [int]$Namespace.Stores.Count
        for ($i = 1; $i -le $count; $i++) {
            try {
                $store = $Namespace.Stores.Item($i)
                $stores.Add([pscustomobject]@{
                    Index             = $i
                    Store             = $store
                    DisplayName       = (Get-OlString $store 'DisplayName')
                    FilePath          = (Get-OlString $store 'FilePath')
                    StoreID           = (Get-OlString $store 'StoreID')
                    IsOpen            = [bool](Get-OlProp $store 'IsOpen' $false)
                    ExchangeStoreType = (Get-OlInt $store 'ExchangeStoreType' 0)
                })
            } catch {
                Write-Log "store #$i illisible : $($_.Exception.Message)"
            }
        }
    } catch {
        Write-Log "enumeration des stores impossible : $($_.Exception.Message)"
    }
    return $stores
}

function Get-AccountInventory {
    param($Namespace)
    $accounts = New-Object System.Collections.Generic.List[object]
    try {
        $count = [int]$Namespace.Accounts.Count
        for ($i = 1; $i -le $count; $i++) {
            try {
                $acc = $Namespace.Accounts.Item($i)
                $accounts.Add([pscustomobject]@{
                    Index        = $i
                    Account      = $acc
                    DisplayName  = (Get-OlString $acc 'DisplayName')
                    SmtpAddress  = (Get-OlString $acc 'SmtpAddress')
                    UserName     = (Get-OlString $acc 'UserName')
                    AccountType  = (Get-OlInt $acc 'AccountType' -1)
                })
            } catch {
                Write-Log "compte #$i illisible : $($_.Exception.Message)"
            }
        }
    } catch {
        Write-Log "enumeration des comptes impossible : $($_.Exception.Message)"
    }
    return $accounts
}

function Test-OlMatch {
    param([string]$Candidate, [string]$Needle)
    if ([string]::IsNullOrWhiteSpace($Candidate)) { return 0 }
    $c = $Candidate.Trim().ToLowerInvariant()
    if ($c -eq $Needle) { return 2 }
    if ($c.Contains($Needle)) { return 1 }
    return 0
}

<#
  Resout le contexte Outlook pour un 'profile' donne.

  Remplace l'ancien Namespace.Logon($profile), sans effet des lors qu'Outlook
  tourne deja : on resout desormais un compte (pour l'envoi) et un store
  (pour la lecture des dossiers). Un profil introuvable est une erreur
  explicite, pas un repli silencieux sur le profil par defaut.
#>
function Resolve-OutlookContext {
    param([string]$ProfileName)

    $app = Get-OutlookApplication
    try {
        $ns = $app.GetNamespace('MAPI')
    } catch {
        Throw-OlError 'OUTLOOK_NOT_AVAILABLE' "Namespace MAPI inaccessible." $_.Exception.Message
    }

    $ctx = [pscustomobject]@{
        App          = $app
        Namespace    = $ns
        Store        = $null
        Account      = $null
        ProfileLabel = 'profil par defaut'
        ProfileInput = $ProfileName
    }

    if ([string]::IsNullOrWhiteSpace($ProfileName)) { return $ctx }

    $needle   = $ProfileName.Trim().ToLowerInvariant()
    $accounts = Get-AccountInventory $ns
    $stores   = Get-StoreInventory $ns

    $bestAccount = $null; $bestAccountScore = 0
    foreach ($acc in $accounts) {
        $score = [Math]::Max([Math]::Max(
            (Test-OlMatch $acc.SmtpAddress $needle),
            (Test-OlMatch $acc.DisplayName $needle)),
            (Test-OlMatch $acc.UserName    $needle))
        if ($score -gt $bestAccountScore) { $bestAccountScore = $score; $bestAccount = $acc }
    }

    $bestStore = $null; $bestStoreScore = 0
    foreach ($st in $stores) {
        $score = [Math]::Max(
            (Test-OlMatch $st.DisplayName $needle),
            (Test-OlMatch $st.FilePath    $needle))
        if ($score -gt $bestStoreScore) { $bestStoreScore = $score; $bestStore = $st }
    }

    if ($bestAccountScore -eq 0 -and $bestStoreScore -eq 0) {
        $detail = [pscustomobject]@{
            requestedProfile = $ProfileName
            availableAccounts = @($accounts | ForEach-Object { $_.SmtpAddress } | Where-Object { $_ })
            availableStores   = @($stores   | ForEach-Object { $_.DisplayName } | Where-Object { $_ })
        }
        Throw-OlError 'PROFILE_NOT_FOUND' `
            "Profil Outlook introuvable : '$ProfileName'. Utilisez list_accounts pour voir les comptes disponibles." `
            $detail
    }

    if ($bestAccount) {
        $ctx.Account = $bestAccount.Account
        $ctx.ProfileLabel = if ($bestAccount.SmtpAddress) { $bestAccount.SmtpAddress } else { $bestAccount.DisplayName }
        # Le store de livraison du compte est le bon point d'entree pour lire
        # les dossiers de ce compte precis.
        try {
            $delivery = $bestAccount.Account.DeliveryStore
            if ($null -ne $delivery) { $ctx.Store = $delivery }
        } catch {
            Write-Log "DeliveryStore indisponible pour '$($ctx.ProfileLabel)'"
        }
    }

    if ($null -eq $ctx.Store -and $bestStore) {
        $ctx.Store = $bestStore.Store
        if (-not $ctx.Account) { $ctx.ProfileLabel = $bestStore.DisplayName }
    }

    if ($null -eq $ctx.Store -and $null -eq $ctx.Account) {
        Throw-OlError 'PROFILE_NOT_FOUND' "Profil '$ProfileName' reconnu mais ni compte ni store exploitable." $null
    }

    return $ctx
}

function Get-OlDefaultFolder {
    param($Context, [string]$FolderKind)

    if (-not $script:OlFolderIds.ContainsKey($FolderKind)) {
        Throw-OlError 'INVALID_ARGUMENT' "Dossier inconnu : '$FolderKind' (attendu : inbox, sent, drafts, calendar)."
    }
    $folderId = $script:OlFolderIds[$FolderKind]

    if ($null -ne $Context.Store) {
        try {
            $folder = $Context.Store.GetDefaultFolder($folderId)
            if ($null -ne $folder) { return $folder }
        } catch {
            Write-Log "GetDefaultFolder($folderId) indisponible sur le store cible, repli sur le profil par defaut"
        }
    }

    try {
        return $Context.Namespace.GetDefaultFolder($folderId)
    } catch {
        Throw-OlError 'FOLDER_NOT_FOUND' "Dossier par defaut '$FolderKind' inaccessible." $_.Exception.Message
    }
}

function Release-OlContext {
    param($Context)
    if ($null -eq $Context) { return }
    foreach ($name in @('Account', 'Store', 'Namespace', 'App')) {
        try {
            $obj = $Context.$name
            if ($null -ne $obj -and [System.Runtime.InteropServices.Marshal]::IsComObject($obj)) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj)
            }
        } catch { }
    }
}
