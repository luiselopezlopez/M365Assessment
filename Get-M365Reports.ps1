<#
.SYNOPSIS
    Descarga todos los reportes de uso de M365 disponibles en Microsoft Graph API.

.DESCRIPTION
    Este script solicita login interactivo al usuario (cuenta de administrador del tenant)
    a través del módulo oficial Microsoft.Graph.Authentication (Connect-MgGraph).
    Si el módulo no está instalado se ofrece instalarlo automáticamente.
    Por defecto, fuerza displayConcealedNames=true para que los reportes oculten
    la identidad real de usuarios (nombres cifrados/anonimizados) y descarga
    todos los reportes de uso de M365 como archivos CSV.

    Categorías cubiertas:
      - Microsoft 365 Activations
      - Microsoft 365 Active Users
      - Microsoft 365 Apps Usage
      - Microsoft 365 Groups Activity
      - Microsoft Teams Device Usage
      - Microsoft Teams Team Activity
      - Microsoft Teams User Activity
      - Outlook Activity
      - Outlook App Usage
      - Outlook Mailbox Usage
      - OneDrive Activity
      - OneDrive Usage
      - SharePoint Activity
      - SharePoint Site Usage
      - Skype for Business Activity
      - Skype for Business Device Usage
      - Skype for Business Organizer Activity
      - Skype for Business Participant Activity
      - Skype for Business Peer-to-Peer Activity
      - Viva Engage (Yammer) Activity
      - Viva Engage (Yammer) Device Usage
      - Viva Engage (Yammer) Groups Activity

        Permisos delegados necesarios en la cuenta del administrador:
            - Reports.Read.All
            - ReportSettings.ReadWrite.All  (necesario para aplicar/restaurar displayConcealedNames)

    El login se realiza mediante el módulo Microsoft.Graph.Authentication.
    Si la organización requiere MFA, el flujo de autenticación lo gestionará
    automáticamente a través de un navegador o Device Code Flow.

.PARAMETER TenantId
    ID del tenant de Azure AD (GUID o nombre de dominio, p. ej. contoso.onmicrosoft.com).
    Si se omite, Connect-MgGraph intentará detectar el tenant del usuario logado.

.PARAMETER Period
    Período de agregación del reporte. Valores válidos: D7, D30, D90, D180.
    Por defecto: D30.

.PARAMETER OutputPath
    Directorio de destino para los archivos CSV descargados.
    Por defecto: .\M365Reports_<fecha>.

.PARAMETER ConcealNames
    Controla si los reportes deben ocultar identidades de usuario.
    Por defecto: $true.
    - $true  => displayConcealedNames=true (nombres ocultos/anonimizados)
    - $false => displayConcealedNames=false (nombres reales)

.PARAMETER SetDisplayConcealedNames
    Compatibilidad con versiones anteriores.
    Si se especifica, equivale a -ConcealNames:$true.

.EXAMPLE
    # Login interactivo (abre el navegador)
    .\Get-M365Reports.ps1 -TenantId "contoso.onmicrosoft.com"

.EXAMPLE
    # Con todas las opciones
    .\Get-M365Reports.ps1 `
        -TenantId   "contoso.onmicrosoft.com" `
        -Period      D7 `
        -OutputPath  "C:\Informes" `
        -SetDisplayConcealedNames

.NOTES
    Referencia API: https://learn.microsoft.com/en-us/graph/api/resources/report?view=graph-rest-1.0
#>

[CmdletBinding()]
param(
    [Parameter()]
    [string]$TenantId = '',

    [Parameter()]
    [ValidateSet('D7', 'D30', 'D90', 'D180')]
    [string]$Period = 'D30',

    [Parameter()]
    [string]$OutputPath = '',

    [Parameter()]
    [bool]$ConcealNames = $true,

    [Parameter()]
    [switch]$SetDisplayConcealedNames
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'   # suprime los Write-Progress de Invoke-MgGraphRequest

# ─────────────────────────────────────────────────────────────────────────────
# Módulo Microsoft.Graph.Authentication  (instalar si falta)
# ─────────────────────────────────────────────────────────────────────────────

if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
    Write-Host 'El módulo Microsoft.Graph.Authentication no está instalado.' -ForegroundColor Yellow
    $install = Read-Host '  ¿Instalar ahora para el usuario actual? [S/N]'
    if ($install -match '^[Ss]') {
        Write-Host '  Instalando...' -ForegroundColor Yellow
        Install-Module -Name Microsoft.Graph.Authentication `
            -Scope CurrentUser -Repository PSGallery -Force -AllowClobber
        Write-Host '  Módulo instalado.' -ForegroundColor Green
    } else {
        throw 'El módulo Microsoft.Graph.Authentication es necesario. Abortando.'
    }
}
Import-Module Microsoft.Graph.Authentication -ErrorAction Stop

# ─────────────────────────────────────────────────────────────────────────────
# Funciones auxiliares  (todas usan Invoke-MgGraphRequest internamente)
# ─────────────────────────────────────────────────────────────────────────────

function Invoke-GraphPatch {
    <#.SYNOPSIS Ejecuta un PATCH en Microsoft Graph vía SDK.#>
    param([string]$Uri, [hashtable]$Body)
    Invoke-MgGraphRequest -Uri $Uri -Method PATCH `
        -Body ($Body | ConvertTo-Json) -ContentType 'application/json' | Out-Null
}

function Get-GraphResource {
    <#.SYNOPSIS Ejecuta un GET en Microsoft Graph y devuelve el objeto JSON.#>
    param([string]$Uri)
    return Invoke-MgGraphRequest -Uri $Uri -Method GET -OutputType PSObject
}

function Save-GraphReport {
    <#
    .SYNOPSIS
        Descarga un reporte de Graph API (sigue el 302 al blob pre-autenticado)
        y guarda el contenido CSV en disco usando el SDK de Graph.
    #>
    param([string]$ReportUri, [string]$OutputFile)
    Invoke-MgGraphRequest -Uri $ReportUri -Method GET -OutputFilePath $OutputFile
}

# ─────────────────────────────────────────────────────────────────────────────
# Definición de reportes
# Columns: Category | Name | Endpoint | NeedsPeriod
#   {P} se reemplaza por el valor del parámetro -Period
# ─────────────────────────────────────────────────────────────────────────────

$reports = @(

    # ── Microsoft 365 Activations ─────────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getoffice365activationsuserdetail
    [pscustomobject]@{
        Category    = 'M365_Activations'
        Name        = 'ActivationsUserDetail'
        Endpoint    = '/reports/getOffice365ActivationsUserDetail'
        NeedsPeriod = $false
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getoffice365activationcounts
    [pscustomobject]@{
        Category    = 'M365_Activations'
        Name        = 'ActivationCounts'
        Endpoint    = '/reports/getOffice365ActivationCounts'
        NeedsPeriod = $false
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getoffice365activationsusercounts
    [pscustomobject]@{
        Category    = 'M365_Activations'
        Name        = 'ActivationsUserCounts'
        Endpoint    = '/reports/getOffice365ActivationsUserCounts'
        NeedsPeriod = $false
    }

    # ── Microsoft 365 Active Users ────────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getoffice365activeuserdetail
    [pscustomobject]@{
        Category    = 'M365_ActiveUsers'
        Name        = 'ActiveUserDetail'
        Endpoint    = "/reports/getOffice365ActiveUserDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getoffice365activeusercounts
    [pscustomobject]@{
        Category    = 'M365_ActiveUsers'
        Name        = 'ActiveUserCounts'
        Endpoint    = "/reports/getOffice365ActiveUserCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getoffice365servicesusercounts
    [pscustomobject]@{
        Category    = 'M365_ActiveUsers'
        Name        = 'ServicesUserCounts'
        Endpoint    = "/reports/getOffice365ServicesUserCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Microsoft 365 Apps Usage ──────────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getm365appuserdetail
    [pscustomobject]@{
        Category    = 'M365_AppsUsage'
        Name        = 'M365AppUserDetail'
        Endpoint    = "/reports/getM365AppUserDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getm365appusercounts
    [pscustomobject]@{
        Category    = 'M365_AppsUsage'
        Name        = 'M365AppUserCounts'
        Endpoint    = "/reports/getM365AppUserCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getm365appplatformusercounts
    [pscustomobject]@{
        Category    = 'M365_AppsUsage'
        Name        = 'M365AppPlatformUserCounts'
        Endpoint    = "/reports/getM365AppPlatformUserCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Microsoft 365 Groups Activity ─────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getoffice365groupsactivitydetail
    [pscustomobject]@{
        Category    = 'M365_Groups'
        Name        = 'GroupsActivityDetail'
        Endpoint    = "/reports/getOffice365GroupsActivityDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getoffice365groupsactivitycounts
    [pscustomobject]@{
        Category    = 'M365_Groups'
        Name        = 'GroupsActivityCounts'
        Endpoint    = "/reports/getOffice365GroupsActivityCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getoffice365groupsactivitygroupcounts
    [pscustomobject]@{
        Category    = 'M365_Groups'
        Name        = 'GroupsActivityGroupCounts'
        Endpoint    = "/reports/getOffice365GroupsActivityGroupCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getoffice365groupsactivitystorage
    [pscustomobject]@{
        Category    = 'M365_Groups'
        Name        = 'GroupsActivityStorage'
        Endpoint    = "/reports/getOffice365GroupsActivityStorage(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getoffice365groupsactivityfilecounts
    [pscustomobject]@{
        Category    = 'M365_Groups'
        Name        = 'GroupsActivityFileCounts'
        Endpoint    = "/reports/getOffice365GroupsActivityFileCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Microsoft Teams Device Usage ──────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getteamsdeviceusageuserdetail
    [pscustomobject]@{
        Category    = 'Teams_DeviceUsage'
        Name        = 'TeamsDeviceUsageUserDetail'
        Endpoint    = "/reports/getTeamsDeviceUsageUserDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getteamsdeviceusagedistributionusercounts
    [pscustomobject]@{
        Category    = 'Teams_DeviceUsage'
        Name        = 'TeamsDeviceUsageDistributionUserCounts'
        Endpoint    = "/reports/getTeamsDeviceUsageDistributionUserCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getteamsdeviceusageusercounts
    [pscustomobject]@{
        Category    = 'Teams_DeviceUsage'
        Name        = 'TeamsDeviceUsageUserCounts'
        Endpoint    = "/reports/getTeamsDeviceUsageUserCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Microsoft Teams Team Activity ─────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getteamsteamactivitydetail
    [pscustomobject]@{
        Category    = 'Teams_TeamActivity'
        Name        = 'TeamsTeamActivityDetail'
        Endpoint    = "/reports/getTeamsTeamActivityDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getteamsteamactivitycounts
    [pscustomobject]@{
        Category    = 'Teams_TeamActivity'
        Name        = 'TeamsTeamActivityCounts'
        Endpoint    = "/reports/getTeamsTeamActivityCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getteamsteamactivitydistributioncounts
    [pscustomobject]@{
        Category    = 'Teams_TeamActivity'
        Name        = 'TeamsTeamActivityDistributionCounts'
        Endpoint    = "/reports/getTeamsTeamActivityDistributionCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getteamsteamcounts
    [pscustomobject]@{
        Category    = 'Teams_TeamActivity'
        Name        = 'TeamsTeamCounts'
        Endpoint    = "/reports/getTeamsTeamCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Microsoft Teams User Activity ─────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getteamsuseractivityuserdetail
    [pscustomobject]@{
        Category    = 'Teams_UserActivity'
        Name        = 'TeamsUserActivityUserDetail'
        Endpoint    = "/reports/getTeamsUserActivityUserDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getteamsuseractivitycounts
    [pscustomobject]@{
        Category    = 'Teams_UserActivity'
        Name        = 'TeamsUserActivityCounts'
        Endpoint    = "/reports/getTeamsUserActivityCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getteamsuseractivityusercounts
    [pscustomobject]@{
        Category    = 'Teams_UserActivity'
        Name        = 'TeamsUserActivityUserCounts'
        Endpoint    = "/reports/getTeamsUserActivityUserCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Outlook Activity ──────────────────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getemailactivityuserdetail
    [pscustomobject]@{
        Category    = 'Outlook_Activity'
        Name        = 'EmailActivityUserDetail'
        Endpoint    = "/reports/getEmailActivityUserDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getemailactivitycounts
    [pscustomobject]@{
        Category    = 'Outlook_Activity'
        Name        = 'EmailActivityCounts'
        Endpoint    = "/reports/getEmailActivityCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getemailactivityusercounts
    [pscustomobject]@{
        Category    = 'Outlook_Activity'
        Name        = 'EmailActivityUserCounts'
        Endpoint    = "/reports/getEmailActivityUserCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Outlook App Usage ─────────────────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getemailappusageuserdetail
    [pscustomobject]@{
        Category    = 'Outlook_AppUsage'
        Name        = 'EmailAppUsageUserDetail'
        Endpoint    = "/reports/getEmailAppUsageUserDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getemailappusageappsusercounts
    [pscustomobject]@{
        Category    = 'Outlook_AppUsage'
        Name        = 'EmailAppUsageAppsUserCounts'
        Endpoint    = "/reports/getEmailAppUsageAppsUserCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getemailappusageusercounts
    [pscustomobject]@{
        Category    = 'Outlook_AppUsage'
        Name        = 'EmailAppUsageUserCounts'
        Endpoint    = "/reports/getEmailAppUsageUserCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getemailappusageversionsusercounts
    [pscustomobject]@{
        Category    = 'Outlook_AppUsage'
        Name        = 'EmailAppUsageVersionsUserCounts'
        Endpoint    = "/reports/getEmailAppUsageVersionsUserCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Outlook Mailbox Usage ─────────────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getmailboxusagedetail
    [pscustomobject]@{
        Category    = 'Outlook_Mailbox'
        Name        = 'MailboxUsageDetail'
        Endpoint    = "/reports/getMailboxUsageDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getmailboxusagemailboxcounts
    [pscustomobject]@{
        Category    = 'Outlook_Mailbox'
        Name        = 'MailboxUsageMailboxCounts'
        Endpoint    = "/reports/getMailboxUsageMailboxCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getmailboxusagequotastatusmailboxcounts
    [pscustomobject]@{
        Category    = 'Outlook_Mailbox'
        Name        = 'MailboxUsageQuotaStatusMailboxCounts'
        Endpoint    = "/reports/getMailboxUsageQuotaStatusMailboxCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getmailboxusagestorage
    [pscustomobject]@{
        Category    = 'Outlook_Mailbox'
        Name        = 'MailboxUsageStorage'
        Endpoint    = "/reports/getMailboxUsageStorage(period='{P}')"
        NeedsPeriod = $true
    }

    # ── OneDrive Activity ─────────────────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getonedriveactivityuserdetail
    [pscustomobject]@{
        Category    = 'OneDrive_Activity'
        Name        = 'OneDriveActivityUserDetail'
        Endpoint    = "/reports/getOneDriveActivityUserDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getonedriveactivityusercounts
    [pscustomobject]@{
        Category    = 'OneDrive_Activity'
        Name        = 'OneDriveActivityUserCounts'
        Endpoint    = "/reports/getOneDriveActivityUserCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getonedriveactivityfilecounts
    [pscustomobject]@{
        Category    = 'OneDrive_Activity'
        Name        = 'OneDriveActivityFileCounts'
        Endpoint    = "/reports/getOneDriveActivityFileCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── OneDrive Usage ────────────────────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getonedriveusageaccountdetail
    [pscustomobject]@{
        Category    = 'OneDrive_Usage'
        Name        = 'OneDriveUsageAccountDetail'
        Endpoint    = "/reports/getOneDriveUsageAccountDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getonedriveusageaccountcounts
    [pscustomobject]@{
        Category    = 'OneDrive_Usage'
        Name        = 'OneDriveUsageAccountCounts'
        Endpoint    = "/reports/getOneDriveUsageAccountCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getonedriveusagefilecounts
    [pscustomobject]@{
        Category    = 'OneDrive_Usage'
        Name        = 'OneDriveUsageFileCounts'
        Endpoint    = "/reports/getOneDriveUsageFileCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getonedriveusagestorage
    [pscustomobject]@{
        Category    = 'OneDrive_Usage'
        Name        = 'OneDriveUsageStorage'
        Endpoint    = "/reports/getOneDriveUsageStorage(period='{P}')"
        NeedsPeriod = $true
    }

    # ── SharePoint Activity ───────────────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getsharepointactivityuserdetail
    [pscustomobject]@{
        Category    = 'SharePoint_Activity'
        Name        = 'SharePointActivityUserDetail'
        Endpoint    = "/reports/getSharePointActivityUserDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getsharepointactivityfilecounts
    [pscustomobject]@{
        Category    = 'SharePoint_Activity'
        Name        = 'SharePointActivityFileCounts'
        Endpoint    = "/reports/getSharePointActivityFileCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getsharepointactivityusercounts
    [pscustomobject]@{
        Category    = 'SharePoint_Activity'
        Name        = 'SharePointActivityUserCounts'
        Endpoint    = "/reports/getSharePointActivityUserCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getsharepointactivitypages
    [pscustomobject]@{
        Category    = 'SharePoint_Activity'
        Name        = 'SharePointActivityPages'
        Endpoint    = "/reports/getSharePointActivityPages(period='{P}')"
        NeedsPeriod = $true
    }

    # ── SharePoint Site Usage ─────────────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getsharepointsiteusagedetail
    [pscustomobject]@{
        Category    = 'SharePoint_SiteUsage'
        Name        = 'SharePointSiteUsageDetail'
        Endpoint    = "/reports/getSharePointSiteUsageDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getsharepointsiteusagefilecounts
    [pscustomobject]@{
        Category    = 'SharePoint_SiteUsage'
        Name        = 'SharePointSiteUsageFileCounts'
        Endpoint    = "/reports/getSharePointSiteUsageFileCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getsharepointsiteusagesitecounts
    [pscustomobject]@{
        Category    = 'SharePoint_SiteUsage'
        Name        = 'SharePointSiteUsageSiteCounts'
        Endpoint    = "/reports/getSharePointSiteUsageSiteCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getsharepointsiteusagestorage
    [pscustomobject]@{
        Category    = 'SharePoint_SiteUsage'
        Name        = 'SharePointSiteUsageStorage'
        Endpoint    = "/reports/getSharePointSiteUsageStorage(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getsharepointsiteusagepages
    [pscustomobject]@{
        Category    = 'SharePoint_SiteUsage'
        Name        = 'SharePointSiteUsagePages'
        Endpoint    = "/reports/getSharePointSiteUsagePages(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Skype for Business Activity ───────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinessactivityuserdetail
    [pscustomobject]@{
        Category    = 'SfB_Activity'
        Name        = 'SfBActivityUserDetail'
        Endpoint    = "/reports/getSkypeForBusinessActivityUserDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinessactivitycounts
    [pscustomobject]@{
        Category    = 'SfB_Activity'
        Name        = 'SfBActivityCounts'
        Endpoint    = "/reports/getSkypeForBusinessActivityCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinessactivityusercounts
    [pscustomobject]@{
        Category    = 'SfB_Activity'
        Name        = 'SfBActivityUserCounts'
        Endpoint    = "/reports/getSkypeForBusinessActivityUserCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Skype for Business Device Usage ───────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinessdeviceusageuserdetail
    [pscustomobject]@{
        Category    = 'SfB_DeviceUsage'
        Name        = 'SfBDeviceUsageUserDetail'
        Endpoint    = "/reports/getSkypeForBusinessDeviceUsageUserDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinessdeviceusagedistributionusercounts
    [pscustomobject]@{
        Category    = 'SfB_DeviceUsage'
        Name        = 'SfBDeviceUsageDistributionUserCounts'
        Endpoint    = "/reports/getSkypeForBusinessDeviceUsageDistributionUserCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinessdeviceusageusercounts
    [pscustomobject]@{
        Category    = 'SfB_DeviceUsage'
        Name        = 'SfBDeviceUsageUserCounts'
        Endpoint    = "/reports/getSkypeForBusinessDeviceUsageUserCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Skype for Business Organizer Activity ─────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinessorganizeractivitycounts
    [pscustomobject]@{
        Category    = 'SfB_Organizer'
        Name        = 'SfBOrganizerActivityCounts'
        Endpoint    = "/reports/getSkypeForBusinessOrganizerActivityCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinessorganizeractivityusercounts
    [pscustomobject]@{
        Category    = 'SfB_Organizer'
        Name        = 'SfBOrganizerActivityUserCounts'
        Endpoint    = "/reports/getSkypeForBusinessOrganizerActivityUserCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinessorganizeractivityminutecounts
    [pscustomobject]@{
        Category    = 'SfB_Organizer'
        Name        = 'SfBOrganizerActivityMinuteCounts'
        Endpoint    = "/reports/getSkypeForBusinessOrganizerActivityMinuteCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Skype for Business Participant Activity ────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinessparticipantactivitycounts
    [pscustomobject]@{
        Category    = 'SfB_Participant'
        Name        = 'SfBParticipantActivityCounts'
        Endpoint    = "/reports/getSkypeForBusinessParticipantActivityCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinessparticipantactivityusercounts
    [pscustomobject]@{
        Category    = 'SfB_Participant'
        Name        = 'SfBParticipantActivityUserCounts'
        Endpoint    = "/reports/getSkypeForBusinessParticipantActivityUserCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinessparticipantactivityminutecounts
    [pscustomobject]@{
        Category    = 'SfB_Participant'
        Name        = 'SfBParticipantActivityMinuteCounts'
        Endpoint    = "/reports/getSkypeForBusinessParticipantActivityMinuteCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Skype for Business Peer-to-Peer Activity ──────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinesspeertopeeractivitycounts
    [pscustomobject]@{
        Category    = 'SfB_P2P'
        Name        = 'SfBP2PActivityCounts'
        Endpoint    = "/reports/getSkypeForBusinessPeerToPeerActivityCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinesspeertopeeractivityusercounts
    [pscustomobject]@{
        Category    = 'SfB_P2P'
        Name        = 'SfBP2PActivityUserCounts'
        Endpoint    = "/reports/getSkypeForBusinessPeerToPeerActivityUserCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getskypeforbusinesspeertopeeractivityminutecounts
    [pscustomobject]@{
        Category    = 'SfB_P2P'
        Name        = 'SfBP2PActivityMinuteCounts'
        Endpoint    = "/reports/getSkypeForBusinessPeerToPeerActivityMinuteCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Viva Engage (Yammer) Activity ─────────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getyammeractivityuserdetail
    [pscustomobject]@{
        Category    = 'VivaEngage_Activity'
        Name        = 'YammerActivityUserDetail'
        Endpoint    = "/reports/getYammerActivityUserDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getyammeractivitycounts
    [pscustomobject]@{
        Category    = 'VivaEngage_Activity'
        Name        = 'YammerActivityCounts'
        Endpoint    = "/reports/getYammerActivityCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getyammeractivityusercounts
    [pscustomobject]@{
        Category    = 'VivaEngage_Activity'
        Name        = 'YammerActivityUserCounts'
        Endpoint    = "/reports/getYammerActivityUserCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Viva Engage (Yammer) Device Usage ─────────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getyammerdeviceusageuserdetail
    [pscustomobject]@{
        Category    = 'VivaEngage_DeviceUsage'
        Name        = 'YammerDeviceUsageUserDetail'
        Endpoint    = "/reports/getYammerDeviceUsageUserDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getyammerdeviceusagedistributionusercounts
    [pscustomobject]@{
        Category    = 'VivaEngage_DeviceUsage'
        Name        = 'YammerDeviceUsageDistributionUserCounts'
        Endpoint    = "/reports/getYammerDeviceUsageDistributionUserCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getyammerdeviceusageusercounts
    [pscustomobject]@{
        Category    = 'VivaEngage_DeviceUsage'
        Name        = 'YammerDeviceUsageUserCounts'
        Endpoint    = "/reports/getYammerDeviceUsageUserCounts(period='{P}')"
        NeedsPeriod = $true
    }

    # ── Viva Engage (Yammer) Groups Activity ──────────────────────────────
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getyammergroupsactivitydetail
    [pscustomobject]@{
        Category    = 'VivaEngage_Groups'
        Name        = 'YammerGroupsActivityDetail'
        Endpoint    = "/reports/getYammerGroupsActivityDetail(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getyammergroupsactivitygroupcounts
    [pscustomobject]@{
        Category    = 'VivaEngage_Groups'
        Name        = 'YammerGroupsActivityGroupCounts'
        Endpoint    = "/reports/getYammerGroupsActivityGroupCounts(period='{P}')"
        NeedsPeriod = $true
    }
    # https://learn.microsoft.com/en-us/graph/api/reportroot-getyammergroupsactivitycounts
    [pscustomobject]@{
        Category    = 'VivaEngage_Groups'
        Name        = 'YammerGroupsActivityCounts'
        Endpoint    = "/reports/getYammerGroupsActivityCounts(period='{P}')"
        NeedsPeriod = $true
    }
)

# ─────────────────────────────────────────────────────────────────────────────
# Inicialización
# ─────────────────────────────────────────────────────────────────────────────

# Directorio de salida por defecto incluye la fecha de ejecución
if ([string]::IsNullOrEmpty($OutputPath)) {
    $OutputPath = ".\M365Reports_$(Get-Date -Format 'yyyyMMdd_HHmmss')"
}
$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if (-not (Test-Path $OutputPath)) {
    New-Item -ItemType Directory -Path $OutputPath | Out-Null
}

Write-Host ''
Write-Host '═══════════════════════════════════════════════════════' -ForegroundColor Cyan
Write-Host '   M365 Usage Reports Downloader — Microsoft Graph API ' -ForegroundColor Cyan
Write-Host '═══════════════════════════════════════════════════════' -ForegroundColor Cyan
Write-Host "  Tenant  : $(if ($TenantId) { $TenantId } else { '(detectar automáticamente)' })"
Write-Host "  Periodo : $Period"
Write-Host "  Salida  : $OutputPath"
Write-Host ''

# ─────────────────────────────────────────────────────────────────────────────
# Autenticación interactiva
# ─────────────────────────────────────────────────────────────────────────────

# Compatibilidad: el switch histórico ahora fuerza ocultamiento.
if ($SetDisplayConcealedNames) {
    $ConcealNames = $true
}

$scopes = [System.Collections.Generic.List[string]]@('Reports.Read.All')
$scopes.Add('ReportSettings.ReadWrite.All')

Write-Host 'Iniciando login interactivo en Microsoft Graph...' -ForegroundColor Yellow
Write-Host '  (Se abrirá el navegador o se mostrará un Device Code si no hay pantalla disponible)'

$connectParams = @{ Scopes = $scopes; NoWelcome = $true }
if ($TenantId) { $connectParams['TenantId'] = $TenantId }

Connect-MgGraph @connectParams

$ctx = Get-MgContext
Write-Host "  Sesión iniciada como: $($ctx.Account)" -ForegroundColor Green
Write-Host "  Tenant: $($ctx.TenantId)"
Write-Host ''

$baseUrl = 'https://graph.microsoft.com/v1.0'

# ─────────────────────────────────────────────────────────────────────────────
# Configurar displayConcealedNames (por defecto = true para ocultar nombres)
# ─────────────────────────────────────────────────────────────────────────────

$originalConcealment = $null

Write-Host 'Leyendo ajuste actual de adminReportSettings...' -ForegroundColor Yellow
try {
    $currentSettings      = Get-GraphResource -Uri "$baseUrl/admin/reportSettings"
    $originalConcealment  = $currentSettings.displayConcealedNames
    Write-Host "  displayConcealedNames actual = $originalConcealment"
}
catch {
    Write-Warning "No se pudo leer adminReportSettings: $_"
}

Write-Host "Aplicando displayConcealedNames = $ConcealNames..." -ForegroundColor Yellow
try {
    Invoke-GraphPatch `
        -Uri  "$baseUrl/admin/reportSettings" `
        -Body @{ displayConcealedNames = $ConcealNames }

    if ($ConcealNames) {
        Write-Host '  Configuración aplicada: los reportes ocultarán identidades de usuario.' -ForegroundColor Green
    }
    else {
        Write-Host '  Configuración aplicada: los reportes mostrarán nombres reales.' -ForegroundColor Green
    }
}
catch {
    Write-Warning "No se pudo actualizar adminReportSettings: $_`n  Verifica el permiso ReportSettings.ReadWrite.All."
}
Write-Host ''

# ─────────────────────────────────────────────────────────────────────────────
# Descarga de reportes
# ─────────────────────────────────────────────────────────────────────────────

$totalReports   = $reports.Count
$downloadedCount = 0
$failedReports  = [System.Collections.Generic.List[pscustomobject]]::new()
$currentCategory = ''

Write-Host "Descargando $totalReports reportes (período=$Period)..." -ForegroundColor Cyan

foreach ($report in $reports) {

    # Encabezado de categoría
    if ($report.Category -ne $currentCategory) {
        $currentCategory = $report.Category
        Write-Host ''
        Write-Host "  [$currentCategory]" -ForegroundColor Yellow
    }

    # Construir URL final sustituyendo {P} por el período elegido
    $endpoint = if ($report.NeedsPeriod) {
        $report.Endpoint -replace '\{P\}', $Period
    } else {
        $report.Endpoint
    }

    $periodSuffix = if ($report.NeedsPeriod) { "_$Period" } else { '' }
    $outputFile   = Join-Path $OutputPath "$($report.Category)_$($report.Name)$periodSuffix.csv"
    $uri          = "$baseUrl$endpoint"

    Write-Host "    Descargando $($report.Name)..." -NoNewline

    try {
        Save-GraphReport -ReportUri $uri -OutputFile $outputFile
        $size = (Get-Item $outputFile).Length
        Write-Host " OK  ($([math]::Round($size/1KB,1)) KB)" -ForegroundColor Green
        $downloadedCount++
    }
    catch {
        Write-Host " ERROR" -ForegroundColor Red
        Write-Host "      $_" -ForegroundColor DarkRed
        $failedReports.Add([pscustomobject]@{
            Categoria = $report.Category
            Reporte   = $report.Name
            Endpoint  = $endpoint
            Error     = $_.Exception.Message
        })
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# Restaurar ajuste original (si se modificó)
# ─────────────────────────────────────────────────────────────────────────────

if ($null -ne $originalConcealment) {
    Write-Host ''
    Write-Host "Restaurando displayConcealedNames = $originalConcealment..." -ForegroundColor Yellow
    try {
        Invoke-GraphPatch `
            -Uri  "$baseUrl/admin/reportSettings" `
            -Body @{ displayConcealedNames = $originalConcealment }
        Write-Host '  Configuración restaurada.' -ForegroundColor Green
    }
    catch {
        Write-Warning "No se pudo restaurar adminReportSettings: $_"
    }
}

# ─────────────────────────────────────────────────────────────────────────────
# Licencias del tenant  (GET /subscribedSkus)
# https://learn.microsoft.com/en-us/graph/api/subscribedsku-list?view=graph-rest-1.0
# ─────────────────────────────────────────────────────────────────────────────

Write-Host ''
Write-Host '  [Licencias_Tenant]' -ForegroundColor Yellow
Write-Host "    Descargando SubscribedSkus..." -NoNewline

$licensesOk = $false
try {
    $skusResponse = Get-GraphResource -Uri "$baseUrl/subscribedSkus"
    $skuRows = foreach ($sku in $skusResponse.value) {
        [pscustomobject]@{
            'SKU Part Number'       = $sku.skuPartNumber
            'SKU Id'                = $sku.skuId
            'Capability Status'     = $sku.capabilityStatus
            'Applies To'            = $sku.appliesTo
            'Total (Enabled)'       = $sku.prepaidUnits.enabled
            'Total (Warning)'       = $sku.prepaidUnits.warning
            'Total (Suspended)'     = $sku.prepaidUnits.suspended
            'Total (Locked Out)'    = $sku.prepaidUnits.lockedOut
            'Assigned (Consumed)'   = $sku.consumedUnits
            'Available'             = $sku.prepaidUnits.enabled - $sku.consumedUnits
        }
    }

    $licensesFile = Join-Path $OutputPath 'Licencias_Tenant_SubscribedSkus.csv'
    $skuRows | Export-Csv -Path $licensesFile -NoTypeInformation -Encoding UTF8
    $size = (Get-Item $licensesFile).Length
    Write-Host " OK  ($([math]::Round($size/1KB,1)) KB — $($skuRows.Count) SKUs)" -ForegroundColor Green
    $licensesOk = $true
}
catch {
    Write-Host " ERROR" -ForegroundColor Red
    Write-Host "      $_" -ForegroundColor DarkRed
}

Disconnect-MgGraph | Out-Null
Write-Host ''
Write-Host 'Sesión cerrada.' -ForegroundColor DarkGray

# ─────────────────────────────────────────────────────────────────────────────
# Resumen
# ─────────────────────────────────────────────────────────────────────────────

Write-Host ''
Write-Host '═══════════════════════════════════════════════════════' -ForegroundColor Cyan
Write-Host '   RESUMEN' -ForegroundColor Cyan
Write-Host '═══════════════════════════════════════════════════════' -ForegroundColor Cyan
Write-Host "  Descargados : $downloadedCount / $totalReports"
Write-Host "  Fallidos    : $($failedReports.Count)"
Write-Host "  Directorio  : $OutputPath"

if ($failedReports.Count -gt 0) {
    Write-Host ''
    Write-Host '  Reportes con error:' -ForegroundColor Red
    $failedReports | Format-Table -AutoSize -Property Categoria, Reporte, Error
}

Write-Host ''
