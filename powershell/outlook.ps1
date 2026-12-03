<#
    outlook.ps1 - Couche COM Outlook du serveur MCP

    Contrat avec Node (src/outlook-ps.js) :
      - appel    : powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass
                     -File outlook.ps1 -Action <action>
      - entree   : un objet JSON sur stdin (jamais en argument de ligne de
                   commande : pas de limite de 8191 caracteres, pas de quoting,
                   pas d'interpolation de valeur utilisateur dans du code PS)
      - sortie   : une seule ligne JSON UTF-8 sur stdout
                     { "ok": true,  "data": ... }
                     { "ok": false, "error": { "code", "message", "detail" } }
      - journal  : tout le verbeux part sur stderr, jamais sur stdout
      - exit code: 0 meme en cas d'erreur metier (l'erreur est une donnee) ;
                   un code != 0 signale un echec de l'hote PowerShell lui-meme

    Test manuel :
      '{"folder":"inbox","top":3}' | powershell -NoProfile -File .\outlook.ps1 -Action list_emails
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Action
)

$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'lib\common.ps1')
. (Join-Path $PSScriptRoot 'lib\folders.ps1')
. (Join-Path $PSScriptRoot 'lib\mail.ps1')
. (Join-Path $PSScriptRoot 'lib\calendar.ps1')

# Actions ne necessitant pas de resolution de profil
$script:OlContextFreeActions = @('ping')

$context = $null
try {
    $payload = Read-StdinJson

    if ($Action -eq 'ping') {
        $app = Get-OutlookApplication
        $ns  = $app.GetNamespace('MAPI')
        $defaultStore = ''
        try { $defaultStore = Get-OlString $ns.DefaultStore 'DisplayName' } catch { }
        Write-Ok ([pscustomobject]@{
            ok             = $true
            outlookVersion = (Get-OlString $app 'Version')
            defaultStore   = $defaultStore
            psVersion      = $PSVersionTable.PSVersion.ToString()
        })
        exit 0
    }

    $profileName = Get-ArgString $payload 'profile'
    $context = Resolve-OutlookContext -ProfileName $profileName

    switch ($Action) {
        'list_emails'         { $data = Invoke-OlListEmails       -Payload $payload -Context $context }
        'list_emails_by_path' { $data = Invoke-OlListEmailsByPath -Payload $payload -Context $context }
        'scan_unread_emails'  { $data = Invoke-OlScanUnreadEmails -Payload $payload -Context $context }
        'send_email'          { $data = Invoke-OlSendEmail        -Payload $payload -Context $context }
        'list_events'         { $data = Invoke-OlListEvents       -Payload $payload -Context $context }
        'create_event'        { $data = Invoke-OlCreateEvent      -Payload $payload -Context $context }
        'list_accounts'       { $data = Invoke-OlListAccounts     -Payload $payload -Context $context }
        'list_folders'        { $data = Invoke-OlListFolders      -Payload $payload -Context $context }
        default {
            Throw-OlError 'UNKNOWN_ACTION' "Action inconnue : '$Action'."
        }
    }

    Write-Ok $data
    exit 0
}
catch {
    $err     = $_
    $code    = 'COM_ERROR'
    $detail  = $null
    $message = if ($err.Exception) { $err.Exception.Message } else { [string]$err }

    try {
        if ($err.Exception -and $err.Exception.Data -and $err.Exception.Data['olCode']) {
            $code   = [string]$err.Exception.Data['olCode']
            $detail = $err.Exception.Data['olDetail']
        }
    } catch { }

    if ($null -eq $detail) {
        try { $detail = $err.ScriptStackTrace } catch { $detail = $null }
    }

    Write-Log "$code : $message"
    Write-Fail $code $message $detail
    exit 0
}
finally {
    Release-OlContext $context
}
