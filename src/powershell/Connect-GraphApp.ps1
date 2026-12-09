<#
.SYNOPSIS
    Connects to Microsoft Graph using app-only (client credentials) auth,
    and sets up an audit log helper used by the other scripts.

.DESCRIPTION
    Reads tenantId / clientId / clientSecret from config/config.json.
    Requires: Install-Module Microsoft.Graph -Scope CurrentUser
#>

function Connect-GraphApp {
    $configPath = Join-Path $PSScriptRoot "..\..\config\config.json"
    if (-not (Test-Path $configPath)) {
        throw "Missing $configPath. Copy config.example.json to config.json and fill it in."
    }

    $config = Get-Content $configPath | ConvertFrom-Json

    $secureSecret = ConvertTo-SecureString $config.clientSecret -AsPlainText -Force
    $credential = New-Object System.Management.Automation.PSCredential($config.clientId, $secureSecret)

    Connect-MgGraph -TenantId $config.tenantId -ClientSecretCredential $credential -NoWelcome

    Set-GraphRetryPolicy -Config $config

    return $config
}

function Set-GraphRetryPolicy {
    <#
    .SYNOPSIS
        Configures the Graph SDK's built-in retry handler from config.json.

    .DESCRIPTION
        Unlike the Python client, the Microsoft Graph PowerShell SDK already
        retries 429/503/504 responses itself (honoring Retry-After). Its
        defaults are 3 retries with a 3-second delay, which can run out
        during bulk onboarding. This raises them to match the Python side.

        Config keys (both optional):
          maxRetries         shared with the Python client; the SDK caps it at 10
          retryDelaySeconds  base delay between retries; the SDK caps it at 180
    #>
    param([Parameter(Mandatory)] $Config)

    $maxRetries = if ($null -ne $Config.maxRetries) { [int]$Config.maxRetries } else { 5 }
    $retryDelay = if ($null -ne $Config.retryDelaySeconds) { [int]$Config.retryDelaySeconds } else { 3 }

    # Clamp to the SDK's allowed ranges instead of letting it throw on bad config.
    $maxRetries = [Math]::Min([Math]::Max($maxRetries, 0), 10)
    $retryDelay = [Math]::Min([Math]::Max($retryDelay, 1), 180)

    Set-MgRequestContext -MaxRetry $maxRetries -RetryDelay $retryDelay | Out-Null
    Write-Verbose "Graph retry policy: up to $maxRetries retries, $retryDelay s base delay"
}

function Write-AuditLog {
    param(
        [Parameter(Mandatory)] [string]$Action,
        [Parameter(Mandatory)] [string]$Target,
        [Parameter(Mandatory)] [string]$Outcome,
        [string]$LogPath = (Join-Path $PSScriptRoot "..\..\logs\audit.log")
    )

    $logDir = Split-Path $LogPath -Parent
    if (-not (Test-Path $logDir)) {
        New-Item -ItemType Directory -Path $logDir -Force | Out-Null
    }

    $entry = "{0} | {1} | target={2} | outcome={3}" -f (Get-Date -Format "o"), $Action, $Target, $Outcome
    Add-Content -Path $LogPath -Value $entry
    Write-Host $entry
}
