<#
.SYNOPSIS
    Deploys the SharePoint Poll solution files to SharePoint On-Premises.

.DESCRIPTION
    This script uploads the Poll solution files (JS, CSS, templates) to a SharePoint
    document library. Compatible with SharePoint On-Premises 2019 and SE.

.PARAMETER SiteUrl
    The URL of the SharePoint site.

.PARAMETER LibraryName
    The name of the document library where files will be uploaded. Default: "Site Assets"

.PARAMETER FolderName
    The folder name within the library. Default: "SP OnPremPoll"

.PARAMETER SourcePath
    Path to the local folder containing the solution files.

.EXAMPLE
    .\Deploy-PollAssets.ps1 -SiteUrl "https://sharepoint.contoso.com/sites/intranet" -SourcePath "C:\SP OnPremPoll"

.NOTES
    Author: SP OnPrem
    Version: 1.0.0
    Requires: PnP.PowerShell or SharePointPnPPowerShell2019
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SiteUrl,
    
    [Parameter(Mandatory = $false)]
    [string]$LibraryName = "Site Assets",
    
    [Parameter(Mandatory = $false)]
    [string]$FolderName = "SP OnPremPoll",
    
    [Parameter(Mandatory = $false)]
    [string]$SourcePath = $PSScriptRoot + "\.."
)

$ErrorActionPreference = "Stop"

function Write-Log {
    param(
        [string]$Message,
        [string]$Level = "INFO"
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $color = switch ($Level) {
        "INFO" { "White" }
        "SUCCESS" { "Green" }
        "WARNING" { "Yellow" }
        "ERROR" { "Red" }
        default { "White" }
    }
    Write-Host "[$timestamp] [$Level] $Message" -ForegroundColor $color
}

function Ensure-Folder {
    param(
        [string]$Library,
        [string]$FolderPath
    )
    
    try {
        $folder = Get-PnPFolder -Url "$Library/$FolderPath" -ErrorAction SilentlyContinue
        if ($null -eq $folder) {
            Write-Log "Creating folder: $FolderPath"
            Add-PnPFolder -Name $FolderPath -Folder $Library | Out-Null
        }
    }
    catch {
        Write-Log "Creating folder: $FolderPath"
        Add-PnPFolder -Name $FolderPath -Folder $Library | Out-Null
    }
}

try {
    Write-Log "=========================================="
    Write-Log "SharePoint Poll Solution - Asset Deployment"
    Write-Log "=========================================="
    Write-Log "Target Site: $SiteUrl"
    Write-Log "Target Library: $LibraryName"
    Write-Log "Target Folder: $FolderName"
    Write-Log "Source Path: $SourcePath"
    
    # Validate source path
    if (-not (Test-Path $SourcePath)) {
        throw "Source path does not exist: $SourcePath"
    }
    
    # Connect to SharePoint
    Write-Log "Connecting to SharePoint..."
    Connect-PnPOnline -Url $SiteUrl -CurrentCredentials
    Write-Log "Connected successfully" -Level "SUCCESS"
    
    # Ensure main folder exists
    Ensure-Folder -Library $LibraryName -FolderPath $FolderName
    
    # Create subfolders
    $subfolders = @("js", "css", "templates")
    foreach ($subfolder in $subfolders) {
        Ensure-Folder -Library $LibraryName -FolderPath "$FolderName/$subfolder"
    }
    
    # Upload files
    Write-Log ""
    Write-Log "--- Uploading Files ---"
    
    # Upload JS files
    $jsPath = Join-Path $SourcePath "js"
    if (Test-Path $jsPath) {
        Get-ChildItem -Path $jsPath -Filter "*.js" | ForEach-Object {
            Write-Log "Uploading: js/$($_.Name)"
            Add-PnPFile -Path $_.FullName -Folder "$LibraryName/$FolderName/js" -ErrorAction Stop | Out-Null
        }
        Write-Log "JS files uploaded" -Level "SUCCESS"
    }
    
    # Upload CSS files
    $cssPath = Join-Path $SourcePath "css"
    if (Test-Path $cssPath) {
        Get-ChildItem -Path $cssPath -Filter "*.css" | ForEach-Object {
            Write-Log "Uploading: css/$($_.Name)"
            Add-PnPFile -Path $_.FullName -Folder "$LibraryName/$FolderName/css" -ErrorAction Stop | Out-Null
        }
        Write-Log "CSS files uploaded" -Level "SUCCESS"
    }
    
    # Upload template files
    $templatesPath = Join-Path $SourcePath "templates"
    if (Test-Path $templatesPath) {
        Get-ChildItem -Path $templatesPath -Filter "*.html" | ForEach-Object {
            Write-Log "Uploading: templates/$($_.Name)"
            Add-PnPFile -Path $_.FullName -Folder "$LibraryName/$FolderName/templates" -ErrorAction Stop | Out-Null
        }
        Write-Log "Template files uploaded" -Level "SUCCESS"
    }
    
    # Upload index.html
    $indexPath = Join-Path $SourcePath "index.html"
    if (Test-Path $indexPath) {
        Write-Log "Uploading: index.html"
        Add-PnPFile -Path $indexPath -Folder "$LibraryName/$FolderName" -ErrorAction Stop | Out-Null
        Write-Log "Index file uploaded" -Level "SUCCESS"
    }
    
    Write-Log ""
    Write-Log "=========================================="
    Write-Log "Deployment completed successfully!" -Level "SUCCESS"
    Write-Log "=========================================="
    Write-Log ""
    Write-Log "Asset URLs:"
    Write-Log "  Base: ~sitecollection/$LibraryName/$FolderName/"
    Write-Log "  JS:   ~sitecollection/$LibraryName/$FolderName/js/"
    Write-Log "  CSS:  ~sitecollection/$LibraryName/$FolderName/css/"
}
catch {
    Write-Log "Deployment failed: $($_.Exception.Message)" -Level "ERROR"
    throw
}
finally {
    Disconnect-PnPOnline -ErrorAction SilentlyContinue
}
