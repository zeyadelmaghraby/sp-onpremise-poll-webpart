<#
.SYNOPSIS
    Creates Poll Questions and Poll Answers lists for SharePoint On-Premises 2019 / Subscription Edition.

.DESCRIPTION
    This script provisions the required SharePoint lists for the SharePoint Poll solution.
    Compatible with SharePoint On-Premises 2019 and SharePoint Subscription Edition.
    Uses SharePoint PnP PowerShell module.

.PARAMETER SiteUrl
    The URL of the SharePoint site where lists will be created.

.PARAMETER Credential
    Optional PSCredential object for authentication. If not provided, you will be prompted.

.EXAMPLE
    .\Create-PollLists.ps1 -SiteUrl "https://sharepoint.contoso.com/sites/intranet"

.EXAMPLE
    $cred = Get-Credential
    .\Create-PollLists.ps1 -SiteUrl "https://sharepoint.contoso.com/sites/intranet" -Credential $cred

.NOTES
    Author: SP OnPrem
    Version: 1.0.0
    Requires: PnP.PowerShell module (for SP On-Prem use SharePointPnPPowerShell2019)
    
    Install PnP PowerShell for SharePoint 2019:
    Install-Module SharePointPnPPowerShell2019 -AllowClobber
    
    Install PnP PowerShell for SharePoint SE:
    Install-Module PnP.PowerShell -AllowClobber
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SiteUrl,
    
    [Parameter(Mandatory = $false)]
    [PSCredential]$Credential
)

# Script configuration
$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

# List configuration
$PollQuestionsListName = "PollQuestions"
$PollQuestionsListTitle = "Poll Questions"
$PollAnswersListName = "PollAnswers"
$PollAnswersListTitle = "Poll Answers"

# Field definitions for Poll Questions
$PollQuestionsFields = @(
    @{
        InternalName = "Question"
        DisplayName = "Question"
        Type = "Note"
        Required = $true
        Description = "The poll question text"
    },
    @{
        InternalName = "Option1"
        DisplayName = "Option 1"
        Type = "Text"
        Required = $true
        Description = "First answer option"
    },
    @{
        InternalName = "Option2"
        DisplayName = "Option 2"
        Type = "Text"
        Required = $true
        Description = "Second answer option"
    },
    @{
        InternalName = "Option3"
        DisplayName = "Option 3"
        Type = "Text"
        Required = $false
        Description = "Third answer option (optional)"
    },
    @{
        InternalName = "Option4"
        DisplayName = "Option 4"
        Type = "Text"
        Required = $false
        Description = "Fourth answer option (optional)"
    },
    @{
        InternalName = "IsQuestionActive"
        DisplayName = "Is Active"
        Type = "Boolean"
        Required = $false
        DefaultValue = "1"
        Description = "Whether the poll question is active"
    }
)

# Field definitions for Poll Answers
$PollAnswersFields = @(
    @{
        InternalName = "UserEmail"
        DisplayName = "User Email"
        Type = "Text"
        Required = $true
        Description = "Email of the user who voted"
    },
    @{
        InternalName = "Option"
        DisplayName = "Selected Option"
        Type = "Choice"
        Required = $true
        Choices = @("Option1", "Option2", "Option3", "Option4")
        Description = "The option selected by the user"
    }
)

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

function Test-ListExists {
    param(
        [string]$ListName
    )
    try {
        $list = Get-PnPList -Identity $ListName -ErrorAction SilentlyContinue
        return $null -ne $list
    }
    catch {
        return $false
    }
}

function New-PollList {
    param(
        [string]$ListName,
        [string]$ListTitle,
        [array]$Fields
    )
    
    Write-Log "Creating list: $ListTitle ($ListName)"
    
    # Check if list already exists
    if (Test-ListExists -ListName $ListName) {
        Write-Log "List '$ListTitle' already exists. Skipping creation." -Level "WARNING"
        return
    }
    
    # Create the list
    $list = New-PnPList -Title $ListTitle -Url "Lists/$ListName" -Template GenericList -OnQuickLaunch
    Write-Log "List '$ListTitle' created successfully" -Level "SUCCESS"
    
    # Add fields to the list
    foreach ($field in $Fields) {
        Write-Log "Adding field: $($field.DisplayName)"
        
        try {
            switch ($field.Type) {
                "Text" {
                    Add-PnPField -List $ListName -InternalName $field.InternalName -DisplayName $field.DisplayName -Type Text -Required:$field.Required
                }
                "Note" {
                    Add-PnPField -List $ListName -InternalName $field.InternalName -DisplayName $field.DisplayName -Type Note -Required:$field.Required
                }
                "Boolean" {
                    $fieldXml = "<Field Type='Boolean' DisplayName='$($field.DisplayName)' Name='$($field.InternalName)' Required='$($field.Required.ToString().ToUpper())'><Default>$($field.DefaultValue)</Default></Field>"
                    Add-PnPFieldFromXml -List $ListName -FieldXml $fieldXml
                }
                "Choice" {
                    Add-PnPField -List $ListName -InternalName $field.InternalName -DisplayName $field.DisplayName -Type Choice -Required:$field.Required -Choices $field.Choices
                }
            }
            Write-Log "Field '$($field.DisplayName)' added successfully" -Level "SUCCESS"
        }
        catch {
            Write-Log "Error adding field '$($field.DisplayName)': $($_.Exception.Message)" -Level "ERROR"
        }
    }
    
    # Update the default view to include new fields
    Write-Log "Updating default view..."
    $viewFields = @("LinkTitle") + ($Fields | ForEach-Object { $_.InternalName })
    $view = Get-PnPView -List $ListName -Identity "All Items"
    Set-PnPView -List $ListName -Identity $view.Id -Fields $viewFields
    Write-Log "Default view updated" -Level "SUCCESS"
}

function Set-ListPermissions {
    param(
        [string]$ListName,
        [string]$ListTitle
    )
    
    Write-Log "Configuring permissions for: $ListTitle"
    
    try {
        # Break permission inheritance
        Set-PnPList -Identity $ListName -BreakRoleInheritance -CopyRoleAssignments
        
        # Note: Additional permission configuration can be done here
        # For example, granting specific groups read/contribute access
        
        Write-Log "Permissions configured for '$ListTitle'" -Level "SUCCESS"
    }
    catch {
        Write-Log "Error configuring permissions for '$ListTitle': $($_.Exception.Message)" -Level "WARNING"
    }
}

# Main execution
try {
    Write-Log "=========================================="
    Write-Log "SharePoint Poll Solution - List Provisioning"
    Write-Log "=========================================="
    Write-Log "Target Site: $SiteUrl"
    
    # Connect to SharePoint
    Write-Log "Connecting to SharePoint..."
    if ($Credential) {
        Connect-PnPOnline -Url $SiteUrl -Credentials $Credential
    }
    else {
        # For SharePoint On-Premises with Windows Auth
        Connect-PnPOnline -Url $SiteUrl -CurrentCredentials
    }
    Write-Log "Connected successfully" -Level "SUCCESS"
    
    # Create Poll Questions list
    Write-Log ""
    Write-Log "--- Creating Poll Questions List ---"
    New-PollList -ListName $PollQuestionsListName -ListTitle $PollQuestionsListTitle -Fields $PollQuestionsFields
    
    # Create Poll Answers list
    Write-Log ""
    Write-Log "--- Creating Poll Answers List ---"
    New-PollList -ListName $PollAnswersListName -ListTitle $PollAnswersListTitle -Fields $PollAnswersFields
    
    # Configure permissions (optional - uncomment if needed)
    # Write-Log ""
    # Write-Log "--- Configuring Permissions ---"
    # Set-ListPermissions -ListName $PollQuestionsListName -ListTitle $PollQuestionsListTitle
    # Set-ListPermissions -ListName $PollAnswersListName -ListTitle $PollAnswersListTitle
    
    Write-Log ""
    Write-Log "=========================================="
    Write-Log "List provisioning completed successfully!" -Level "SUCCESS"
    Write-Log "=========================================="
    Write-Log ""
    Write-Log "Next steps:"
    Write-Log "1. Upload the SP OnPremPoll folder to Site Assets"
    Write-Log "2. Add a Script Editor or Content Editor Web Part"
    Write-Log "3. Configure the web part with the appropriate snippet"
    Write-Log "4. Create poll questions in the '$PollQuestionsListTitle' list"
}
catch {
    Write-Log "Script execution failed: $($_.Exception.Message)" -Level "ERROR"
    throw
}
finally {
    # Disconnect from SharePoint
    Disconnect-PnPOnline -ErrorAction SilentlyContinue
}
