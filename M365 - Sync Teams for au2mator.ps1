#########
# au2mator PS Services
# Type: Background Task (Sync Script, no au2mator Service / no Question parameters)
#
# Title: M365 - Sync Teams for au2mator
#        Reads all Microsoft Teams (Teams, Channels, Members) with the Graph API and writes them
#        to the au2mator help (staging) database. Called by the TEAMS services after a change
#        (& $TeamsSyncScript) or as scheduled task.
#
# v 1.0 Initial Release
# v 2.0 Migrated to Code Template V 2.0 (a2m_ variables, KeyVault/Stored/Other authentication, log levels, log cleanup)
#       Request specific template parts (param block, au2mator Hook, Mail, Return value) are not used, because this is no service
# v 2.1 Bugfixes: member role read from the function parameter, log texts
#
# Init Release: 18.05.2020
# Last Update: 07.12.2026
# Code Template V 2.0
#
# URL: https://www.au2mator.com/Microsoft-teams/?utm_source=github&utm_medium=social&utm_campaign=M365_SyncTeams&utm_content=PS1
# Github: https://github.com/au2mator/TEAMS-Sync-Teams-for-au2mator
#################

#region BasicVariables
#region BasicVariables_LogSettings
### Log Settings
[string]$a2m_LogPath = "C:\_SCOworkingDir\TFS\PS-Services\M365 - Sync Teams for au2mator\LOGS" #used when LogLocation is Local or Hybrid
[string]$a2m_LogfileName = "Sync Teams for au2mator" #Logfile Name
[string]$a2m_LogLocation = "Hybrid" #Azure, Hybrid, Local
[string]$a2m_LogLevel = "DEBUG" #DEBUG, INFO, WARNING, ERROR # for INFO and DEBUG enable Verbose Mode in AA Runbook Settings
[int]$a2m_LogDeleteAfterDays = 30 #Delete Logfiles older than x days when LogLocation is Local or Hybrid
### Log Settings
#endregion BasicVariables_LogSettings



#region BasicVariables_Authentication
### Authentication
# https://click.au2mator.com/PSCreds/?utm_source=github&utm_medium=social&utm_campaign=PS_Template&utm_content=PS1
[string]$a2m_Authentication = "Stored" #KeyVault, Stored, Other (Stored = Credential Store with Import-CliXml, like in the previous versions)

### KeyVault Settings
if ($a2m_Authentication -eq "KeyVault") {
    $global:a2m_AZKeyVaultResponse = $null #do not Change
    [string]$a2m_AZKeyVaultName = "AA-Prod-au2matorInternal" #your KeyVault Name
    [string]$a2m_AZKeyVaultEnvironment = "Cloud" #Hybrid, Cloud
    [string]$a2m_AZKeyVaultEnvironmentHybrid = "AzureVM" #AzureArc, AzureVM
}

## Stored
if ($a2m_Authentication -eq "Stored") {
    [string]$a2m_CredentialStorePath = "C:\_SCOworkingDir\TFS\PS-Services\CredentialStore" 
}

## Other


### Authentication
#endregion BasicVariables_Authentication

#endregion BasicVariables


#region Functions
function Write-au2matorLog {
    [CmdletBinding()]
    param
    (
        [ValidateSet('DEBUG', 'INFO', 'WARNING', 'ERROR')]
        [string]$Type,
        [string]$Text
    )

    if ($a2m_LogLevel -eq "DEBUG" -and ($Type -eq "DEBUG" -or $Type -eq "INFO" -or $Type -eq "WARNING" -or $Type -eq "ERROR")) {
        $Logging = $true
    }
    elseif ($a2m_LogLevel -eq "INFO" -and ($Type -eq "INFO" -or $Type -eq "WARNING" -or $Type -eq "ERROR")) {
        $Logging = $true
    }
    elseif ($a2m_LogLevel -eq "WARNING" -and ($Type -eq "WARNING" -or $Type -eq "ERROR")) {
        $Logging = $true
    }
    elseif ($a2m_LogLevel -eq "ERROR" -and $Type -eq "ERROR") {
        $Logging = $true
    }
    else {
        $Logging = $false
    }



    if ($Logging) {
        # Set logging path
        if (($a2m_LogLocation -eq "Local" -or $a2m_LogLocation -eq "Hybrid")) {
            if (!(Test-Path -Path $a2m_LogPath)) {
                try {
                    $null = New-Item -Path $a2m_LogPath -ItemType Directory
                }
                catch {
                    #Write-Verbose ("Path: ""{0}"" couldn't be created." -f $a2m_LogPath)
                }
            }
            else {
            }
            [string]$logFile = '{0}\{1}_{2}.log' -f $a2m_LogPath, $(Get-Date -Format 'yyyyMMdd'), $a2m_LogfileName
            $logEntry = '{0}: <{1}> <{2}> <{3}> {4}' -f $(Get-Date -Format dd.MM.yyyy-HH:mm:ss), $Type, $RequestId, $Service, $Text
            Out-File -FilePath $logFile -Append -InputObject $logEntry -Encoding utf8
        }
        if (($a2m_LogLocation -eq "Hybrid" -or $a2m_LogLocation -eq "Azure")) {
            $logEntry = '{0}: <{1}> {2}' -f $(Get-Date -Format yyyyMMdd_HHmmss), $Type, $Text

            switch ($Type) {
                INFO { Write-Verbose $logEntry }
                WARNING { Write-Warning $logEntry }
                ERROR { Write-Error $logEntry }
                DEBUG { Write-Verbose $logEntry }
                Default { Write-Verbose $logEntry }
            }
        }
    }
}

function Get-AZKeyVaultSecret {
    param (
        [string]$SecretName
    )   

    $ResourceURL = "https://vault.azure.net/&api-version=2021-02-01"

    #Here we check if the global variable is set. If it is not, we authenticate and get the token from the endpoint
    if ($null -eq $global:a2m_AZKeyVaultResponse) {
        #Write-au2matorLog -Type DEBUG  -Text "Getting KeyVault Token"
        if ($a2m_AZKeyVaultEnvironment -eq "Hybrid") {
            if ($a2m_AZKeyVaultEnvironmentHybrid -eq "AzureArc") {
                $endpoint = "http://localhost:40342/metadata/identity/oauth2/token?resource=$ResourceURL" #Azure Arc
               
                try { Invoke-WebRequest -Method GET -Uri $endpoint -Headers @{Metadata = 'True' } -UseBasicParsing } 
                catch { $wwwAuthHeader = $_.Exception.Response.Headers["WWW-Authenticate"] }

                if ($wwwAuthHeader -match "Basic realm=.+") {         
                    $secretFile = ($wwwAuthHeader -split "Basic realm=")[1]     
                } 
                $secret = cat -Raw $secretFile 
                $global:a2m_AZKeyVaultResponse = [System.Text.Encoding]::Default.GetString((Invoke-WebRequest -Method GET -Uri $endpoint -Headers  @{Metadata = 'True'; Authorization = "Basic $secret" } -UseBasicParsing).RawContentStream.ToArray()) | ConvertFrom-Json
            }
            elseif ($a2m_AZKeyVaultEnvironmentHybrid -eq "AzureVM") {
                $endpoint = "http://169.254.169.254/metadata/identity/oauth2/token?resource=$ResourceURL" #AzureVM
                $global:a2m_AZKeyVaultResponse = [System.Text.Encoding]::Default.GetString((Invoke-WebRequest -Method GET -Uri $endpoint -Headers @{Metadata = 'True' } -UseBasicParsing).RawContentStream.ToArray()) | ConvertFrom-Json
            }
        }
        else {
            $global:a2m_AZKeyVaultResponse = [System.Text.Encoding]::Default.GetString((Invoke-WebRequest -UseBasicParsing -Uri "$($env:IDENTITY_ENDPOINT)?resource=$resourceURL" -Method 'GET' -Headers @{'X-IDENTITY-HEADER' = "$env:IDENTITY_HEADER"; 'Metadata' = 'True' }).RawContentStream.ToArray()) | ConvertFrom-Json
        }
    }
    else {
        #Token is already set, do nothing        
    }

    $token = $global:a2m_AZKeyVaultResponse.access_token
    $Return = Invoke-RestMethod -Uri "https://$($a2m_AZKeyVaultName).vault.azure.net/secrets/$($SecretName)?api-version=7.4" -Method GET -Headers @{Authorization = "Bearer $($token)" }
    return $return.value
}
#endregion Functions

#region CustomVariables
# Service specific settings
$Modules = @("SQLserver") #$Modules = @("ActiveDirectory", "SharePointPnPPowerShellOnline")

## au2mator help (staging) Database
$StagingDatabase = "au2matorHelp"
$StagingServer = "AVMSRV002"

## Microsoft Graph API (App Registration for Microsoft Teams)
# https://click.au2mator.com/PSCreds/?utm_source=github&utm_medium=social&utm_campaign=PS_Template&utm_content=PS1
if ($a2m_Authentication -eq "KeyVault") {
    Write-au2matorLog -Type DEBUG -Text "Graph API: Authentication is KeyVault"
    $clientId = Get-AZKeyVaultSecret -SecretName "TeamsGraphAPI-clientID" #Change with your KeyVault Secret
    $clientSecret = Get-AZKeyVaultSecret -SecretName "TeamsGraphAPI-Clientsecret" #Change with your KeyVault Secret
    $tenantName = Get-AZKeyVaultSecret -SecretName "TeamsGraphAPI-tenantName" #Change with your KeyVault Secret
}

if ($a2m_Authentication -eq "Stored") {
    Write-au2matorLog -Type DEBUG -Text "Graph API: Authentication is Stored"
    $GraphAPICred_File = "TeamsCreds.xml"
    $GraphAPICred = Import-CliXml -Path (Get-ChildItem -Path $a2m_CredentialStorePath -Filter $GraphAPICred_File).FullName
    $clientId = $GraphAPICred.clientId
    $clientSecret = $GraphAPICred.clientSecret
    $tenantName = $GraphAPICred.tenantName
}

if ($a2m_Authentication -eq "Other") {
    Write-au2matorLog -Type DEBUG -Text "Graph API: Authentication is Other"
    $clientId = Get-AutomationVariable -Name "TeamsGraphAPI-clientID" #Change with your Automation Variable
    $clientSecret = Get-AutomationVariable -Name "TeamsGraphAPI-Clientsecret" #Change with your Automation Variable
    $tenantName = Get-AutomationVariable -Name "TeamsGraphAPI-tenantName" #Change with your Automation Variable
}
#endregion CustomVariables

#region CustomFunctions
Function Sync-Table_TeamsList ($Object) {
    $Object | add-member -NotePropertyName Status -NotePropertyValue "1"
    # Check if Table exists
    $TableName = "Teams-TeamsList"

    if ((Read-SqlTableData  -ServerInstance $StagingServer -DatabaseName $StagingDatabase -SchemaName 'dbo' -TableName $TableName -ErrorAction SilentlyContinue).count -eq 0) {
        $Object | select-Object -Property ID, Displayname, Visibility, MailNickName, Description, Status    | Write-SQLTableData -Serverinstance $StagingServer -DatabaseName $StagingDatabase -TableName "Teams-TeamsList" -SchemaName "dbo" -Force
    }



    $QueryCheck = "Select ID from [$TableName] where ID = '$($Object.ID)'"
    $QueryUpdate = "USE [$StagingDatabase]
    GO

    UPDATE [dbo].[$TableName]
    SET [ID] = '$($Object.ID)'
        ,[DisplayName] = '$($Object.DisplayName)'
        ,[Visibility] = '$($Object.Visibility)'
        ,[MailNickName] = '$($Object.MailNickName)'
        ,[Description] = '$($Object.Description)'
        ,[Status] = '$($Object.Status)'
    WHERE ID = '$($Object.ID)'
    GO"




    if (Invoke-Sqlcmd -ServerInstance $StagingServer -Database $StagingDatabase -Query $QueryCheck) {
        # Update
        Invoke-Sqlcmd -ServerInstance $StagingServer -Database $StagingDatabase -Query $QueryUpdate

    }
    else {
        #Insert
        $Object | select-Object -Property ID, Displayname, Visibility, MailNickName, Description, Status     | Write-SQLTableData -Serverinstance $StagingServer -DatabaseName $StagingDatabase -TableName "Teams-TeamsList" -SchemaName "dbo"
    }

}

Function Sync-Table_ChannelList ($Object, $TeamID) {
    $Object | add-member -NotePropertyName TeamID -NotePropertyValue $TeamID
    $Object | add-member -NotePropertyName Status -NotePropertyValue "1"

    # Check if Table exists
    $TableName = "Teams-ChannelList"

    if ((Read-SqlTableData  -ServerInstance $StagingServer -DatabaseName $StagingDatabase -SchemaName 'dbo' -TableName $TableName -ErrorAction SilentlyContinue).count -eq 0) {

        $Object | select-Object -Property ID, Displayname, Description, TeamID, Status  | Write-SQLTableData -Serverinstance $StagingServer -DatabaseName $StagingDatabase -TableName $TableName -SchemaName "dbo" -Force
    }


    $QueryCheck = "Select ID from [$TableName] where ID = '$($Object.ID)'"
    $QueryUpdate = "USE [$StagingDatabase]
    GO

    UPDATE [dbo].[$TableName]
    SET [ID] = '$($Object.id)'
        ,[DisplayName] = '$($Object.DisplayName)'
        ,[Description] = '$($Object.Description)'
        ,[TeamID] = '$($TeamID)'
        ,[Status] = '$($Object.Status)'
    WHERE ID = '$($Object.id)'
    GO"

    if (Invoke-Sqlcmd -ServerInstance $StagingServer -Database $StagingDatabase -Query $QueryCheck) {
        # Update
        Invoke-Sqlcmd -ServerInstance $StagingServer -Database $StagingDatabase -Query $QueryUpdate

    }
    else {
        #Insert

        $Object | select-Object -Property ID, Displayname, Description, TeamID, Status  | Write-SQLTableData -Serverinstance $StagingServer -DatabaseName $StagingDatabase -TableName $TableName -SchemaName "dbo"
    }

}


Function Sync-Table_MemberList ($Object, $TeamID) {
    $Object | add-member -NotePropertyName TeamID -NotePropertyValue $TeamID
    $Object | add-member -NotePropertyName Status -NotePropertyValue "1"
    # Fix v2.1: use the function parameter instead of $Member from the caller scope
    if ($Object.roles -eq "Owner")
    { $Object | add-member -NotePropertyName Role -NotePropertyValue "Owner" }
    else {
        $Object | add-member -NotePropertyName Role -NotePropertyValue "Member"
    }
    # Check if Table exists
    $TableName = "Teams-MemberList"

    if ((Read-SqlTableData  -ServerInstance $StagingServer -DatabaseName $StagingDatabase -SchemaName 'dbo' -TableName $TableName -ErrorAction SilentlyContinue).count -eq 0) {

        $Object | select-Object -Property UserID, email, displayName, Role, TeamID, Status  | Write-SQLTableData -Serverinstance $StagingServer -DatabaseName $StagingDatabase -TableName $TableName -SchemaName "dbo" -Force
    }


    $QueryCheck = "Select UserID from [$TableName] where UserID = '$($Object.UserID)'"
    $QueryUpdate = "USE [$StagingDatabase]
    GO

    UPDATE [dbo].[$TableName]
    SET [UserID] = '$($Object.UserID)'
        ,[email] = '$($Object.email)'
        ,[displayName] = '$($Object.displayName)'
        ,[Role] = '$($Object.Role)'
        ,[TeamID] = '$($TeamID)'
        ,[Status] = '$($Object.Status)'
    WHERE UserID = '$($Object.UserID)'
    GO"

    if (Invoke-Sqlcmd -ServerInstance $StagingServer -Database $StagingDatabase -Query $QueryCheck) {
        # Update
        Invoke-Sqlcmd -ServerInstance $StagingServer -Database $StagingDatabase -Query $QueryUpdate

    }
    else {
        #Insert

        $Object | select-Object -Property UserID, email, displayName, Role, TeamID, Status  | Write-SQLTableData -Serverinstance $StagingServer -DatabaseName $StagingDatabase -TableName $TableName -SchemaName "dbo" -Force
    }

}

Function Reset-Deleted ($TableName) {
    $QueryDeleted = "USE [$StagingDatabase]
    GO

    UPDATE [dbo].[$TableName]
    SET [Status] = '0'
    GO"

    Invoke-Sqlcmd -ServerInstance $StagingServer -Database $StagingDatabase -Query $QueryDeleted



}
#endregion CustomFunctions


#region Script
Write-au2matorLog -Type DEBUG -Text "Start Script"

#region Script_Prerequisites
# Install and import the Modules from $Modules
foreach ($Module in $Modules) {
    if (-not (Get-Module -ListAvailable -Name $Module)) {
        Write-au2matorLog -Type DEBUG -Text "Module is not installed, try to install: $Module"
        try { Install-Module $Module -Force -Confirm:$false }
        catch {
            try {
                [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
                Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force
                Install-Module $Module -Force -Confirm:$false
            }
            catch {
                Write-au2matorLog -Type ERROR -Text "could not install module: $Module, Error: $($_.Exception.Message)"
            }
        }
    }
    Write-au2matorLog -Type DEBUG -Text "Import Module: $Module"
    Import-Module $Module
}
#endregion Script_Prerequisites

#region Script_CustomCode
Write-au2matorLog -Type DEBUG -Text "Start Custom Code"

# Make Sure Database exists
Write-au2matorLog -Type INFO -Text "Make sure Database exists"
try {
    Get-SqlDatabase -Name $StagingDatabase -ServerInstance $StagingServer -ErrorAction Stop
}
catch {
    $sql = "
    CREATE DATABASE $StagingDatabase
    "
    Invoke-SqlCmd -ServerInstance $StagingServer -Query $sql

}


# create variable with SQL to execute
Write-au2matorLog -Type INFO -Text "Connect to Microsoft Teams"

try {
    Write-au2matorLog -Type INFO -Text "Try to connect to Microsoft Teams"

    $tokenBody = @{
        Grant_Type    = "client_credentials"
        Scope         = "https://graph.microsoft.com/.default"
        Client_Id     = $clientId
        Client_Secret = $clientSecret
    }

    $tokenResponse = Invoke-RestMethod -Uri "https://login.microsoftonline.com/$TenantName/oauth2/v2.0/token" -Method POST -Body $tokenBody

    $headers = @{
        "Authorization" = "Bearer $($tokenResponse.access_token)"
        "Content-type"  = "application/json"
    }


    try {
        $URL = "https://graph.microsoft.com/beta/groups?`$filter=resourceProvisioningOptions/Any(x:x eq 'Team')"
        $AllTeams = (Invoke-RestMethod -Headers $headers -Uri $URL -Method GET).value

        Reset-Deleted -TableName "Teams-TeamsList"
        Reset-Deleted -TableName "Teams-ChannelList"
        Reset-Deleted -TableName "Teams-MemberList"
        foreach ($Team in $AllTeams) {
            # Fix v2.1: log text (stray bracket)
            Write-au2matorLog -Type INFO -Text "Working with Teams: $($Team.DisplayName)"
            Sync-Table_TeamsList -Object $Team


            # Take care about Channels
            $URL = "https://graph.microsoft.com/v1.0/teams/$($Team.id)/channels"

            $AllChannels = (Invoke-RestMethod -Headers $headers -Uri $URL -Method GET).value
            foreach ($Channel in $AllChannels) {
                # Fix v2.1: log text (stray bracket)
                Write-au2matorLog -Type INFO -Text "Working with Channel: $($Channel.DisplayName)"
                Sync-Table_ChannelList -Object $Channel -TeamID $Team.ID
            }

            $URL = "https://graph.microsoft.com/v1.0/teams/$($Team.id)/members"
            $AllMembers = (Invoke-RestMethod -Headers $headers -Uri $URL -Method GET).value
            foreach ($Member in $AllMembers) {
                # Fix v2.1: log text (members have no .User property, stray bracket)
                Write-au2matorLog -Type INFO -Text "Working with User: $($Member.displayName)"
                Sync-Table_MemberList -Object $Member -TeamID $Team.ID
            }

        }
    }
    catch {
        # v 2.0: the previous version swallowed this error silently, now it is logged (no change in the flow)
        Write-au2matorLog -Type ERROR -Text "Error on syncing Teams, Error: $($_.Exception.Message)"
    }

}
catch {
    Write-au2matorLog -Type ERROR -Text "Error on connecting to Microsoft Teams, Error: $($_.Exception.Message)"

}
#endregion Script_CustomCode

#endregion Script

#region Return
Write-au2matorLog -Type DEBUG -Text "Sync finished"

#region Cleanup
#Clean Logs (runs before the return value is sent)
if ($a2m_LogLocation -eq "Hybrid" -or $a2m_LogLocation -eq "Local") {
    Write-au2matorLog -Type DEBUG -Text "Clean Log Files"
    $limit = (Get-Date).AddDays(-$a2m_LogDeleteAfterDays)
    Get-ChildItem -Path $a2m_LogPath -Filter "*$a2m_LogfileName.log" -ErrorAction SilentlyContinue | Where-Object { !$_.PSIsContainer -and $_.CreationTime -lt $limit } | Remove-Item -Force -ErrorAction SilentlyContinue
}
#endregion Cleanup
#endregion Return
