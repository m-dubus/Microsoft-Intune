<#
.SYNOPSIS
    Automates the lifecycle management of Intune Windows Driver Update profiles, Entra ID pilot groups, and associated Teams communities based on device models and deployment targets.
 
.DESCRIPTION
    This script performs an end-to-end management of Windows Driver Update policies in Microsoft Intune.
    It executes the following operations in parallel to ensure performance:
    
    1. Data Gathering: Fetches devices from Intune, Azure AD, and On-Premise Active Directory (via LDAP), along with User and Group information.
    2. Inventory & Mapping: Merges data sources to identify "Primary" devices, VIP users, and Department info.
    3. Pilot Calculation: Calculates the required number of pilot devices per hardware model based on the provided percentage ($PilotPourcentage).
    4. Lifecycle Management:
       - Creates or Deletes Windows Driver Update Profiles (Pilot/Production) based on the allowed manufacturers and minimum device count ($MinAllowed).
       - Manages Entra ID Groups dynamically or statically for each model/ring.
       - Automatically populates Pilot groups by prioritizing specific users (e.g., Teams Community members) and removing inactive devices.
    5. Community Synchronization: Syncs all pilot devices into a master Pilot Community Group and manages membership in a specific Microsoft Teams channel.
    6. Reporting: Exports the actions taken and the status of rings to GridView artifacts.

.INPUTS
    Required PowerShell modules:
        'Microsoft.Graph.Authentication',
        'Microsoft.Graph.Groups',
        'Microsoft.Graph.Users',
        'Microsoft.Graph.DeviceManagement',
        'Microsoft.Graph.Identity.DirectoryManagement',
        'Microsoft.PowerShell.ThreadJob'
        ActiveDirectory (on the execution server for the ‘ActiveDirectory’ job in the “Prod” environment)

    Required PowerShell modules:
        Microsoft.Graph.Identity.DirectoryManagement
        ActiveDirectory (Required only for 'Prod' environment execution)

    Input parameters:
    [string]$Environment
        (Required) Specifies the target environment ('Prod' or 'Lab'). 
        Determine script behavior
        
    [string[]]$ManufacturerAllowed
        (Required) List of manufacturers to target (e.g., "Dell", "HP").
        
    [int]$MinAllowed
        (Required) Minimum number of devices required to create a Pilot ring for a specific model.

    [string]$UserVip
        (Required) Display Name of the Entra ID group containing VIP users (excluded from Pilot).
        
    [string]$PilotCommunity
        (Required) Display Name of the master Entra ID Pilot group to maintain.
        
    [string]$TeamsCommunity
        (Required) Display Name of the Teams Channel group to maintain.

    [string]$ManageTeams
        (Required) "Yes" or "No". Enables the synchronization of the Teams Community group.

    [int]$PilotPourcentage
        (Required) Target percentage (1-100) of devices to include in the Pilot phase per model.

.OUTPUTS
    The script generates Three reports
     + A final report of devices all devices with actions taken [$intuneAzureMergedDevicesWithActions]
       - DeviceName
       - ITSGeneric2
       - Manufacturer
       - Model
       - EmailAddress
       - UserDepartment
       - UserType
       - DeviceCommunity
       - ActionTaken (indicates “Added to Pilot”, “Removed from Pilot”, or “none”)
    + Driver Update ring overview with below values [$DriverUpdateRing]
         - deviceCount
         - Manufacturer
         - Model
         - PilotDisplayName
         - ProductionDisplayName
         - PilotStatus
         - ProductionStatus
    + Pilot required by each model [$RequiredPilotperModel]with below values
        - Model
        - Total devices
        - Pilot devices 
        - Pilot Goal
        - Difference

   
   The script will also 
    -  Create Intune Driver update ring with following naming convention Device - [Manufacturer] - [Model] - Driver Update - [PILOT/ PRODUCTION]
    -  Create and maintain Entra ID Group with folliwng naming conventio Intune-Driver Management-[Manufacturer]-[Model]-[PILOT/ PRODUCTION]
    -  Link  Intune Driver update ring to Entra ID Group
    -  Populate and maitain a main Entra ID group for Driver Management used as Pilot phase for Windows autopatch intune-Driver Management-Pilot
    -  Populate and maitain a main Entra ID group used as teams Community WUFB_Pilot_Channel



.EXAMPLE
    .\intune-Manage-PilotCommunity.ps1  -Environment "Prod" `
                              -ManufacturerAllowed "Dell","HP","Lenovo" 
                              -MinAllowed 10 `
                              -UserVIP "-VIP-Users" `
                              -PilotCommunity "Driver-Pilot-Community" `
                              -TeamsCommunity "Driver-Pilot-Teams" `
                              -ManageTeams "Yes" `
                              -PilotPourcentage 10     ` 
                             
                    
    This example runs the script on the Production environment. 
    It will target Dell , HP , Lenovo manufacturers with at least 10 devices.
    It will ensure that users contains into this EntraID Group VIP-Users will not be part of Pilot community 
    Also it will populate/ Maintain the community Driver-Pilot-Community.
    At this end it will maintain Driver-Pilot-Teams community 
    

.LINK

    
.NOTES
    - 2025-10 - First Release : Moïse DUBUS - CAPGEMINI. 
    - 2025-11 - Update : Moïse DUBUS - CAPGEMINI
                + using start-threadjob instead of start-job (best efficiency)
                + add  Remove-Variable to lower ram consuption
                + Add selective import Microsoft Graph module
                + Bug correction 
.DEV Notes

#>

#region [INITIALIZATION]

    #Global Parameter
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$True, HelpMessage="Enter environment ( Prod / Lab) ")]
        [ValidateSet("Prod", "Lab")] # Defines the only allowed values
        [string]$Environment,
    
        [Parameter(Mandatory=$True, HelpMessage="Enter amout of devices to allow wave Creation ( 10, 20 , 100...)")]
        [INT]$MinAllowed,

        [Parameter(Mandatory=$True, HelpMessage="Enter Manufacturer Allowed? ")]
        [string[]]$ManufacturerAllowed,

        [Parameter(Mandatory=$True, HelpMessage="Enter VIP users Entra ID Group? ")] # to change in false
        #[ValidateSet("Read", "Write", "FullControl")] # Defines the only allowed values
        [string]$userVip,
        
        [Parameter(Mandatory=$True, HelpMessage="Enter Pilot community? ")] #to change in fasle
        [string]$PilotCommunity,

        [Parameter(Mandatory=$True, HelpMessage="Enter Teams Channel community? ")] #to change in fasle
        [string]$TeamsCommunity,

        [Parameter(Mandatory=$True, HelpMessage="Manage Teams ")] #to change in fasle
        [ValidateSet("Yes", "No")] # Defines the only allowed values
        [string]$ManageTeams,

        [Parameter(Mandatory=$True, HelpMessage="Enter minimum % of pilot ")] #to change in fasle
        [INT]$PilotPourcentage
        
    )

    $maximumfunctioncount=32768 

    # === Microsoft Graph connection (OIDC via AzureCLI task) ===

    # 0) Ensure Microsoft.Graph module
    Write-output "[>] Checking and installing the required MS Graph modules and others"
    $requiredModules = @(
        'Microsoft.Graph.Authentication',
        'Microsoft.Graph.Groups',
        'Microsoft.Graph.Users',
        'Microsoft.Graph.DeviceManagement',
        'Microsoft.Graph.Identity.DirectoryManagement',
        'Microsoft.PowerShell.ThreadJob'
    )

    try
    {
        foreach ($module in $requiredModules) 
        {
            if (-not (Get-Module -ListAvailable -Name $module)) 
            {
                Write-Warning "Modul $module not found. Installing"
                Install-Module -Name $module -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
                Write-output " - $module is installed."
            }
        
            Import-Module -Name $module -ErrorAction Stop
            Write-output " [i] $module imported."
        }
        Write-output "[✔] All MS Graph modules are loaded and ready."
    }
    catch 
    {
        Write-Error "[X]Critical error during module installation or import."
        Write-Error "$_"
        exit 1 
    }
     
    
    # 1) Get a Graph access token from az, forcing the correct tenant
    Write-output "[>] Requesting Microsoft Graph access token from Azure CLI..."
    $tokJson = az account get-access-token `
    --resource-type ms-graph `
    --tenant $env:tenantId `
    --output json 2>$null

    if ([string]::IsNullOrWhiteSpace($tokJson)) {
        Write-output "Fallback: using explicit resource URL (older az cli)."
        $tokJson = az account get-access-token `
        --resource https://graph.microsoft.com `
        --tenant $env:tenantId `
        --output json
    }

    $tokObj = $tokJson | ConvertFrom-Json
    $Token  = ($tokObj.accessToken).Trim()

    # 2) Quick sanity checks (format + audience)
    if (-not ($Token -match '^[A-Za-z0-9\-_]+\.[A-Za-z0-9\-_]+\.[A-Za-z0-9\-_]+$')) {
        Write-Error "The token retrieved from az is not a well-formed JWT."
        exit 1
    }

    function Decode-Base64Url([string]$s) {
        $s = $s.Replace('-', '+').Replace('_', '/')
        switch ($s.Length % 4) { 2 {$s += '=='}; 3 {$s += '='} }
        [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($s))
    }

    $jwtParts   = $Token.Split('.')
    $payloadRaw = Decode-Base64Url $jwtParts[1]
    $payload    = $payloadRaw | ConvertFrom-Json

    # Normalize audience to tolerate trailing slash
    $aud = ($payload.aud).TrimEnd('/')
    if ($aud -ne "https://graph.microsoft.com") {
        Write-Error "Invalid audience in access token. Expected 'https://graph.microsoft.com' but got '$($payload.aud)'."
        exit 1
    }

    # 3) Connect-MgGraph: some versions require SecureString, others accept plain string.
    #    Try plain string first (newer modules). If that fails, fall back to SecureString.

    try {
        Write-output "[>] Connecting to Microsoft Graph (plain string token)..."
        Connect-MgGraph -AccessToken $Token -NoWelcome
    } catch {
        Write-output "[X] Plain string path failed on this agent. Retrying with SecureString..."
        $SecToken = $Token | ConvertTo-SecureString -AsPlainText -Force
        Connect-MgGraph -AccessToken $SecToken -NoWelcome
    }

    Write-output "[✔] Connect-MgGraph Done!"
    #>
#endregion

#region [FUNCTIONS]
    #Windows Update For Business ring
    Function create-DriverRing
    {
        [CmdletBinding()]
        param (
            [Parameter(Mandatory = $true, HelpMessage = "Enter the device manufacturer")]
            [string]$Manufacturer,

            [Parameter(Mandatory = $True, HelpMessage = "Enter the device model")]
            [string]$model,

            [Parameter(Mandatory = $True, HelpMessage = "Enter the stage ")]
            [ValidateSet("Pilot", "Production")]
            [string]$stage,

            [Parameter(Mandatory = $True, HelpMessage = "Select approval method")]
            [ValidateSet("automatic", "manual")]
            [string]$Method,

            [Parameter(Mandatory = $True, HelpMessage = "Select environment")]
            [ValidateSet("Prod", "LAB")]
            [string]$environment,

            [Parameter(Mandatory = $false, HelpMessage = "Select deployment deferral if needed")]
            [int]$deploymentDeferralInDays
        )

        
        $DisplayName = "Device - $Manufacturer - $model - Driver Update - $stage"
    
        $driverRingID = $null

        $uriGet = "https://graph.microsoft.com/beta/deviceManagement/windowsDriverUpdateProfiles"
    
        $allProfiles = Invoke-MgGraphRequest -Method GET -Uri $uriGet
    
        $existingProfile = $allProfiles.value | Where-Object { $_.displayName -eq $DisplayName }

        if ($existingProfile)
        {
            $driverRingID = $existingProfile.id
        }
        Else
        {
            $date = Get-Date -Format "yyyy-MM-dd"
        
            $body = @{
                "@odata.type" = "#microsoft.graph.windowsDriverUpdateProfile"
                displayName   = $DisplayName
                description   = "Created by Intune - Driver Management Script on $date"
                approvalType  = $Method
            }
        
            if ($Method -eq "automatic")
            {
                $body.Add("deploymentDeferralInDays", $deploymentDeferralInDays)
            }

            Switch ($environment)
            {
                "PROD" { $body.Add("roleScopeTagIds", @("8")) }
                "LAB"  { $body.Add("roleScopeTagIds", @("9")) }
            }

            $uriPost = "https://graph.microsoft.com/beta/deviceManagement/windowsDriverUpdateProfiles"
        
            try 
            {
                $newProfile = Invoke-MgGraphRequest -Method POST -Uri $uriPost -Body $body
                $driverRingID = $newProfile.id
            }
            catch 
            {
            }
        }
    
        return $driverRingID
    } 
    
    Function get-DriverRingAssignment
    {
        param (
        [Parameter(Mandatory=$true, HelpMessage="Select Windows driver update profile id")]
        [string]$windowsDriverUpdateProfileId 
        )

        try {
                
                $uri = "https://graph.microsoft.com/beta/deviceManagement/windowsDriverUpdateProfiles/$windowsDriverUpdateProfileId/assignments/"

                $result = Invoke-MgGraphRequest -Uri $uri -Method GET
 
                If($result)
                {
                    $GroupID = ($result).Value.ID.split("_")[1]
                }
            }
        catch 
        {
                    
        }
        return $GroupID
    }    

    Function set-DriverUpdateProfileAssignment 
    {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory = $true)]
            [string]$WindowsUpdateProfileID,

            [Parameter(Mandatory = $true)]
            [string]$EntraIDGroupId,

            [Parameter(Mandatory = $false)]
            [string]$AssignmentFilterId
        )

        $uri = "https://graph.microsoft.com/beta/deviceManagement/windowsDriverUpdateProfiles/$WindowsUpdateProfileID/assign"

        $body = @{
            assignments = @(
                @{
                    "@odata.type" = "#microsoft.graph.windowsDriverUpdateProfileAssignment"
                    target        = @{
                        "@odata.type" = "#microsoft.graph.groupAssignmentTarget"
                        groupId       = $EntraIDGroupId
                    }
                }
            )
        }

        if ($PSBoundParameters.ContainsKey('AssignmentFilterId')) {
            $body.assignments[0].target.deviceAndAppManagementAssignmentFilterId = $AssignmentFilterId
            $body.assignments[0].target.deviceAndAppManagementAssignmentFilterType = "include"
        }

        $jsonBody = $body | ConvertTo-Json -Depth 5

        $graphParams = @{
            Method      = 'POST'
            Uri         = $uri
            Body        = $jsonBody
            ContentType = 'application/json'
        }


        try 
        {
            $result = Invoke-MgGraphRequest @graphParams
            $result = "OK"
        }
        catch 
        {
            $result = $_.Exception.Message
        }

        
    return $result 
    }

    Function delete-WindowsDriverUpdateProfile 
    {
        param(
            [Parameter(Mandatory = $true, HelpMessage = "Enter WUFB Driver Ring ID")]
            [string]$ProfileId
        )

   
        $uri = "https://graph.microsoft.com/beta/deviceManagement/windowsDriverUpdateProfiles/$ProfileId"

        $graphParams = @{
            Method = 'DELETE'
            Uri    = $uri
        }

        try 
        {
            Invoke-MgGraphRequest @graphParams
        }
        catch 
        {
            Write-Error "issue when remove profil. Error : $($_.Exception.Message)"
        }
    }

    Function calculate_pilot
    {
        param (
            [Parameter(Mandatory = $True, HelpMessage = "Enter devices object array from merge")]
            [object[]]$intuneAzureMergedDevices,
            [Parameter(Mandatory = $True, HelpMessage = "Enter % of pilot device")]
            [int]$PilotPourcentage
        )

            $RequiredPilotperModel = $intuneAzureMergedDevices | Group-Object -Property model |
                Select-Object @{Name = 'Model'; Expression = {$_.Name}},
                              @{Name = 'Total'; Expression = {$_.Count}},
                              @{Name = 'PilotDevices'; Expression = {($_.Group | Where-Object {$_.EntraDriverUpdateRing -eq 'Pilot'}).Count}},
                              @{Name = 'PilotGoal'; Expression = {[Math]::Ceiling($_.Count * ($PilotPourcentage / 100))}},
                              @{Name = 'Difference'; Expression = {[Math]::Ceiling($_.Count * ($PilotPourcentage / 100)) - ($_.Group | Where-Object {$_.EntraDriverUpdateRing -eq 'Pilot'}).Count}}
            Return $RequiredPilotperModel
    }

    #Microsoft Entra AD 
    Function New-MgGroupCreation
    {
        #Be carefull about @odata.nextlink when i will query Entra AD Group membership 
        [CmdletBinding()]
        param(
            [Parameter(Mandatory=$true, HelpMessage="Enter device Manufacturer")]
            [string]$Manufacturer,

            [Parameter(Mandatory=$true, HelpMessage="Enter device model")]
            [string]$model,
        
            [Parameter(Mandatory=$True, HelpMessage="Enter deployment phase ( PILOT / PROD) ")]
            [ValidateSet("PILOT", "PROD")]
            [string]$Phase
        )
        $groupName = "Intune-Driver Management-$Manufacturer-$model-$Phase"

        $mailNickname = ($model -replace "\s", "") + "-" + (Get-Date -Format "yyyyMMddHHmmss")

        $groupParams = @{
            DisplayName      = $groupName
            Description      = "Created by Intune - Driver Management Script on $date"
            MailEnabled      = $false
            SecurityEnabled  = $true  
            MailNickname     = $mailNickname
        }
        $newGroup = Get-MgGroup -Filter "DisplayName eq '$groupName'"
        If ($newGroup)
        {
            
        }
        Else
        {
            $newGroup = New-MgGroup @groupParams
        }
    return $newGroup.Id
    }

    Function Remove-EntraMgGroup
    {
        #Be carefull about @odata.nextlink when i will query Entra AD Group membership .
        [CmdletBinding()]
        param(

            [Parameter(Mandatory=$true, HelpMessage="Enter device Manufacturer")]
            [string]$Manufacturer,

            [Parameter(Mandatory=$true, HelpMessage="Enter device model")]
            [string]$model,
        
            [Parameter(Mandatory=$True, HelpMessage="Enter deployment phase ( PILOT / PROD) ")]
            [ValidateSet("PILOT", "PROD")] # Defines the only allowed values
            [string]$Phase
        )
        $groupName = "Intune-Driver Management-$Manufacturer-$model-$Phase"


        $MgGroup = Get-MgGroup -Filter "DisplayName eq '$groupName'"
        If ($MgGroup)
        {
            Remove-MGGroup -GroupID $MgGroup.Id
        }
        Else
        {
            
        }
    return $MgGroup.Id
    }

    Function Populate-EntraIDGroup
    {
        param (
            [Parameter(Mandatory = $False, HelpMessage = "Pilot Map")]
            [object[]]$RequiredPilotPerModel,

            [Parameter(Mandatory = $False, HelpMessage = "Entra ID Group Map")]
            [object[]]$PilotEntraIDGroupMembers,

            [Parameter(Mandatory = $False, HelpMessage = "Enter map of situation")]
            [object[]]$intuneAzureMergedDevices,

            [Parameter(Mandatory = $True, HelpMessage = "Entra ID Group")]
            [string]$groupId,

            [Parameter(Mandatory = $True, HelpMessage = "Device Model")]
            [string]$DeviceModel,

            [Parameter(Mandatory = $True, HelpMessage = "Select Environment")]
            [ValidateSet("Prod", "LAB")]
            [string]$environment,

            [Parameter(Mandatory = $False, HelpMessage = "Enter deployment phase ( PILOT / PROD) ")]
            [ValidateSet("PILOT", "PROD")]
            [string]$Phase
        )

        $devicesAdded_Local = [System.Collections.Generic.List[string]]::new()
        $devicesRemoved_Local = [System.Collections.Generic.List[string]]::new()
    
        $updatedGroup = $null 
        Switch ($environment)
        {
            "PROD" 
            {
                Switch ($Phase)
                {
                    "PILOT"
                    {
                        $dateLimite = (Get-Date).AddDays(-21)

                        #Step 1: Remove Inactive Devices from pilot
                        $devicesToRemove_Inactive = $intuneAzureMergedDevices.Where({
                            ($_.model -match $DeviceModel) -and
                            ($_.EntraDriverUpdateRing -eq 'Pilot') -and
                            ($_.LastSyncDateTime -lt $dateLimite)
                        })

                        #Init to avoid issue
                        $inactiveDeviceIDs_toRemove = @() 
                        if ($devicesToRemove_Inactive.Count -gt 0)
                        {
                            $inactiveDeviceIDs_toRemove = $devicesToRemove_Inactive.AzureID
                            $devicesToRemove_Inactive.AzureID | ForEach-Object { [void]$devicesRemoved_Local.Add($_) }
                            Foreach ($device in $devicesToRemove_Inactive)
                            {
                                Remove-MgGroupMemberByRef -DirectoryObjectId $device.AzureID -GroupId $groupId -ErrorAction SilentlyContinue
                            }
                        }
                            
                        #Step 2: Look for current members and ensure that amount of device match pilot goal
                        $currentMembers = $PilotEntraIDGroupMembers.Where({
                            ($_.GroupId -eq $groupId) -and
                            ($_.MemberId -notin $inactiveDeviceIDs_toRemove) # Exclure les appareils inactifs
                        })
                    
                        $AlreadyInEntraIDGroup = $currentMembers.Count
                        $currentMemberIds = $currentMembers.MemberId 

                        $PilotGoalObject = $RequiredPilotPerModel.Where({ ($_.model -like $DeviceModel) })
                        $PilotGoal = $PilotGoalObject.PilotGoal

                        If ($AlreadyInEntraIDGroup -ne $PilotGoal)
                        {
            
                            If ($AlreadyInEntraIDGroup -lt $PilotGoal)
                            {
                            
                                $DevicesToAddCount = $PilotGoal - $AlreadyInEntraIDGroup
    
                                $departmentCounts = $intuneAzureMergedDevices | Group-Object -Property UserDepartment -AsHashTable -AsString

                                #Select all Teams member
                                $PriorityPotentialPilots = $intuneAzureMergedDevices.Where({
                                    ($_.model -match $DeviceModel) -and
                                    ($_.ITSGeneric2 -match "primary") -and
                                    ($_.userType -eq 'Standard') -and
                                    ($_.UserTeamsCommunity -eq 'Member') -and # <-- Priorité 1
                                    ($_.LastSyncDateTime -gt $dateLimite) -and
                                    ($_.UserDepartment -ne "N/A") -and
                                    ($_.AzureID -ne "N/A") -and
                                    (-not [string]::IsNullOrWhiteSpace($_.UserID)) -and
                                    ($departmentCounts.ContainsKey($_.UserDepartment) -and $departmentCounts[$_.UserDepartment].Count -gt 1)
                                })

                                # Filter one missing in current pilots
                                $PriorityDevicesToAdd = $PriorityPotentialPilots.Where({
                                    $_.AzureID -notin $currentMemberIds
                                })

                                # Init final list
                                $allDevicesToAdd = [System.Collections.Generic.List[object]]::new()

                                # If there are any, add them (without exceeding the total $DevicesToAddCount)
                                if ($PriorityDevicesToAdd.Count -gt 0) 
                                {
                                    if ($PriorityDevicesToAdd.Count -ge $DevicesToAddCount) 
                                    {
                                        # If there are more priorities than necessary, they are selected at random.
                                        $allDevicesToAdd.AddRange(@($PriorityDevicesToAdd | Get-Random -Count $DevicesToAddCount)) 

                                    } else 
                                    {
                                        # Otherwise, we'll take them ALL.
                                        $allDevicesToAdd.AddRange($PriorityDevicesToAdd)
                                    }
                                }

                                # --- Step 2: Calculate the number of devices remaining to be added ---
                                $RemainingDevicesToCount = $DevicesToAddCount - $allDevicesToAdd.Count

                                # --- Step 3: If necessary, fill in with secondary devices (Production) ---
                                if ($RemainingDevicesToCount -gt 0) 
                                {
                                
                                    # Select secondary devices
                                    $SecondaryPotentialPilots = $intuneAzureMergedDevices.Where({
                                        ($_.model -match $DeviceModel) -and
                                        ($_.ITSGeneric2 -match "primary") -and
                                        ($_.userType -eq 'Standard') -and
                                        ($_.EntraDriverUpdateRing -eq 'Production') -and # <-- Priorité 2
                                        ($_.LastSyncDateTime -gt $dateLimite) -and
                                        ($_.UserDepartment -ne "N/A") -and
                                        ($_.AzureID -ne "N/A") -and
                                        (-not [string]::IsNullOrWhiteSpace($_.UserID)) -and
                                        ($departmentCounts.ContainsKey($_.UserDepartment) -and $departmentCounts[$_.UserDepartment].Count -gt 1)
                                    })

                                    # Exclude those ALREADY in the group AND those who have just been added (the priority ones)
                                    $priorityDeviceIds = $allDevicesToAdd.AzureID
                                    $SecondaryDevicesAvailable = $SecondaryPotentialPilots.Where({
                                        ($_.AzureID -notin $currentMemberIds) -and
                                        ($_.AzureID -notin $priorityDeviceIds) # <-- Très important
                                    })

                                    # If secondary devices are available...
                                    if ($SecondaryDevicesAvailable.Count -gt 0) 
                                    {
                                        # We determine how much we can add
                                        $ActualSecondaryToAddCount = [System.Math]::Min($RemainingDevicesToCount, $SecondaryDevicesAvailable.Count)
                                    
                                        # They are chosen at random and added to the final list.
                                        $selectedSecondaryPilots = @($SecondaryDevicesAvailable | Get-Random -Count $ActualSecondaryToAddCount) #$selectedSecondaryPilots = $SecondaryDevicesAvailable | Get-Random -Count $ActualSecondaryToAddCount
                                        $allDevicesToAdd.AddRange($selectedSecondaryPilots)
                                    }
                                }

                                # --- Step 4: Process the final list ---
                                If ($allDevicesToAdd.Count -gt 0) 
                                {
                                    $allDevicesToAdd.AzureID | ForEach-Object { [void]$devicesAdded_Local.Add($_) }
                                
                                    Foreach ($device in $allDevicesToAdd) 
                                    {
                                        New-MgGroupMember -GroupId $groupId -DirectoryObjectId $device.AzureID -ErrorAction SilentlyContinue
                                    }
                                }
                                Else 
                                {
                                    
                                
                                }
                            }

                            Else 
                            {
    
                                $DevicesToRemoveCount = $AlreadyInEntraIDGroup - $PilotGoal

                                #Look for everyone
                                $AllPotentialRemovals = $intuneAzureMergedDevices.Where({
                                    ($_.AzureID -in $currentMemberIds) -and        
                                    ($_.model -match $DeviceModel) -and  
                                    ($_.EntraDriverUpdateRing -eq 'pilot') -and
                                    ($_.AzureID -ne "N/A")
                                })


                                $membersToRemove = @()

                                #No teams first
                                $Candidates_NotTeams = $AllPotentialRemovals.Where({ $_.UserTeamsCommunity -eq 'Not Member' })
    
                                if ($Candidates_NotTeams.Count -gt 0) {
                                    $count = [Math]::Min($Candidates_NotTeams.Count, $DevicesToRemoveCount)
                                    $membersToRemove += $Candidates_NotTeams | Get-Random -Count $count
                                }

                                #If remaining Teams
                                $RemainingCount = $DevicesToRemoveCount - $membersToRemove.Count
    
                                if ($RemainingCount -gt 0)
                                {
                                    $Candidates_InTeams = $AllPotentialRemovals.Where({ $_.UserTeamsCommunity -eq 'Member' })
                                    if ($Candidates_InTeams.Count -gt 0) 
                                    {
                                         $count = [Math]::Min($Candidates_InTeams.Count, $RemainingCount)
                                         $membersToRemove += $Candidates_InTeams | Get-Random -Count $count
                                    }
                                }

                                if ($membersToRemove.Count -gt 0) 
                                {
                                    $membersToRemove.AzureID | ForEach-Object { [void]$devicesRemoved_Local.Add($_) }
        
                                    Foreach ($member in $membersToRemove)
                                    {
                                        Remove-MgGroupMemberByRef -DirectoryObjectId $member.AzureID -GroupId $groupId -ErrorAction SilentlyContinue
                                    }
                                }
                            }
                        }
                        Else
                        {
                            # $AlreadyInEntraIDGroup -eq $PilotGoal
                        
                        }
                        
                    }

                    "PROD"
                    {
                        $dynamicRule = "(device.deviceTrustType -in [""AzureAD"", ""ServerAD""]) -and (device.deviceManagementAppId -in [""0000000a-0000-0000-c000-000000000000"",""54b943f8-d761-4f8d-951e-9cea1846db5a""]) -and (device.displayName -notStartsWith ""1A"") -and (device.deviceModel -eq ""$DeviceModel"")" 
                        $params = @{
                            groupTypes = @(
                                "DynamicMembership"
                            )
                            membershipRule = $dynamicRule
                            membershipRuleProcessingState = "On"
                        }

                        Update-MgGroup -GroupId $groupId -BodyParameter $params
                        $updatedGroupResult = Get-MgGroup -GroupId $groupId -Property "DisplayName,Id,MembershipRule"
                        $updatedGroup = $updatedGroupResult
                    }

                }
            }
            "LAB"
            {
                    $dynamicRule = "(device.deviceTrustType -in [""AzureAD"", ""ServerAD""]) -and (device.deviceManagementAppId -in [""0000000a-0000-0000-c000-000000000000"",""54b943f8-d761-4f8d-951e-9cea1846db5a""]) -and (device.displayName -notStartsWith ""1A"") -and (device.deviceModel -eq ""$DeviceModel"")" 
                    $params = @{
                        groupTypes = @(
                            "DynamicMembership"
                        )
                        membershipRule = $dynamicRule
                        membershipRuleProcessingState = "On"
                    }
                    Update-MgGroup -GroupId $groupId -BodyParameter $params
                    $updatedGroupResult = Get-MgGroup -GroupId $groupId -Property "DisplayName,Id,MembershipRule"
                    $updatedGroup = $updatedGroupResult # NOTE : Population de l'objet de retour
                }
        }
        Return [PSCustomObject]@{
            UpdatedGroup     = $updatedGroup
            AddedDeviceIDs   = $devicesAdded_Local
            RemovedDeviceIDs = $devicesRemoved_Local
        }
    }
    
    Function UnPopulate-EntraIDGroup
    {
        param (

                [Parameter(Mandatory = $True, HelpMessage = ‘Please select the environment’)]
                [ValidateSet("Prod", "LAB")]
                [string]$environment,

                [Parameter(Mandatory=$True, HelpMessage="Enter deployment phase ( PILOT / PROD) ")]
                [ValidateSet("PILOT", "PROD")] # Defines the only allowed values
                [string]$Phase,

                [Parameter(Mandatory = $False, HelpMessage = "Entra ID Group Map")]
                [object[]]$PilotEntraIDGroupMembers,

                [Parameter(Mandatory = $False, HelpMessage = "Entra ID Group Map")]
                [string]$GroupID
                )
                
                $devicesRemoved_Local = [System.Collections.Generic.List[string]]::new()
            Switch ($environment)
                {
                    "PROD" 
                    {
                        Switch  ($Phase)
                        {
                            "PILOT"
                            {
                                        #Usefull for removal on entra id group for Teams and pilot
                                        $PotentialPilot = $PilotEntraIDGroupMembers.Where({
                                            ($_.GroupID -eq $GroupID)})

                                        $PotentialPilot.MemberId | ForEach-Object { [void]$devicesRemoved_Local.Add($_) }
                            }

                            "PROD"
                            {

                            }

                        }
                    }
                    "LAB"
                    {

                    }
                }
    Return $devicesRemoved_Local
    }

#endregion

#region [PARALLEL DATA QUERY]
    $headers = @{ "ConsistencyLevel" = "eventual" }
    $tasks = @(
            @{
                Name = "IntuneDevices"
                Script = {
                    param( $Environment, $headers, $Token, $userVip, $PilotCommunity, $TeamsCommunity)
                    Connect-MgGraph -AccessToken ($Token |ConvertTo-SecureString -AsPlainText -Force) -NoWelcome 

                    $intuneProperties = @("id","AzureADDeviceID", "deviceName", "manufacturer", "model", "operatingSystem", "lastSyncDateTime", "EmailAddress", "UserID")
                    $isoDate = (Get-Date).AddDays(-365).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
                    $intuneServerFilter = "operatingSystem eq 'Windows' and lastSyncDateTime gt $isoDate"
            
                    Get-MgDeviceManagementManagedDevice -Filter $intuneServerFilter -Property $intuneProperties -All -Headers $headers | Where-Object {
                        $_.Model -notlike '*Virtual*' -and
                        $_.Model -notlike '*vmWare*' -and
                        $_.deviceName -notlike '1A*'
                        }
                    }
            },
            @{
                Name = "DriverUpdates"
                Script = {
                    param( $Environment, $headers, $Token, $userVip, $PilotCommunity, $TeamsCommunity)
                    Connect-MgGraph -AccessToken ($Token |ConvertTo-SecureString -AsPlainText -Force) -NoWelcome 
                    
                    (Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/beta/deviceManagement/windowsDriverUpdateProfiles/").value
                }
            },
            @{
                Name = "AzureDevices"
                Script = {
                    param( $Environment, $headers, $Token, $userVip, $PilotCommunity, $TeamsCommunity)
                    Connect-MgGraph -AccessToken ($Token |ConvertTo-SecureString -AsPlainText -Force) -NoWelcome 

                    $azureProperties = @("id", "deviceID", "operatingSystem", "displayName", "trustType")
                    $azureFilter = "operatingSystem eq 'Windows' and not(startsWith(displayName,'1A')) and (trustType eq 'AzureAD' or trustType eq 'serverad')" 
                    
                    Get-MgDevice -Filter $azureFilter -Property $azureProperties -All -Headers $headers -CountVariable "azureCount"

                }
            },
            @{
                Name = "AllUsersWithDepartment"
                Script = {
                    param( $Environment, $headers, $Token, $userVip, $PilotCommunity, $TeamsCommunity)
                    Connect-MgGraph -AccessToken ($Token |ConvertTo-SecureString -AsPlainText -Force) -NoWelcome 
            
                    $userFilter = "department ne null"

                    Get-MgUser -Filter $userFilter -Property "id", "displayName", "department" -All -Headers $headers -CountVariable "userCount" 
                }
            },
            @{
                Name = "VipMembers"
                Script = {
                    param( $Environment, $headers, $Token, $userVip, $PilotCommunity, $TeamsCommunity)
                    Connect-MgGraph -AccessToken ($Token |ConvertTo-SecureString -AsPlainText -Force) -NoWelcome
                     
                    $vipGroup = Get-MgGroup -Filter "DisplayName eq '$($userVip)'" -ErrorAction SilentlyContinue
                    if ($null -ne $vipGroup)
                    {
                        Get-MgGroupMember -GroupId $vipGroup.Id -All
                    }
                }
            },
            @{
                Name = "TeamsCommunity"
                Script = {
                    param( $Environment, $headers, $Token, $userVip, $PilotCommunity, $TeamsCommunity)
                    if ([string]::IsNullOrEmpty($TeamsCommunity) -or $TeamsCommunity -eq 'false') 
                    { 
                    return $null
                    }
                    Else
                    {
                        Connect-MgGraph -AccessToken ($Token |ConvertTo-SecureString -AsPlainText -Force) -NoWelcome
                        $TeamsGroup = Get-MgGroup -Filter "DisplayName eq '$($TeamsCommunity)'"  -ErrorAction SilentlyContinue
                        if ($null -ne $TeamsGroup)
                        {
                       
                        Get-MgGroupMember -GroupId $TeamsGroup.id -All
                        }
                    }
                }
            },
            @{
                Name = "PilotCommunityMember"
                Script = {
                    param( $Environment, $headers, $Token, $userVip, $PilotCommunity, $TeamsCommunity)
                    if ([string]::IsNullOrEmpty($PilotCommunity) -or $PilotCommunity -eq 'false')
                    {
                     return $null 
                    }
                    Else
                    {
                        Connect-MgGraph -AccessToken ($Token |ConvertTo-SecureString -AsPlainText -Force) -NoWelcome
                     
                        $pilotGroup = Get-MgGroup -Filter "DisplayName eq '$($PilotCommunity)'"  -ErrorAction SilentlyContinue
                        if ($null -ne $pilotGroup)
                        {
                            # We get the full member objects first
                            Get-MgGroupMember -GroupId $pilotGroup.id -All
                        }
                    }
                }
            },
            @{
                Name = "PilotEntraIDGroupMembers"
                Script = {
                    param( $Environment, $headers, $Token, $userVip, $PilotCommunity, $TeamsCommunity)
                    Connect-MgGraph -AccessToken ($Token |ConvertTo-SecureString -AsPlainText -Force) -NoWelcome
                    $groupNameStart = "Intune-Driver Management-"
                    $groupNameEnd = "-Pilot"

                    $resultsAllDriverGroups = [System.Collections.Generic.List[object]]::new()

                    $allDriverGroups = Get-MgGroup -ConsistencyLevel eventual -Count groupCount -Filter "startsWith(DisplayName, '$groupNameStart') and endsWith(DisplayName, '$groupNameEnd')" -All -erroraction SilentlyContinue

                    if ($allDriverGroups)
                    {
                        foreach ($group in $allDriverGroups) 
                        {
                            $members = Get-MgGroupMember -GroupId $group.Id -All
   
                            if ($null -eq $members) 
                            {
                                $resultsAllDriverGroups.Add([PSCustomObject]@{
                                    GroupName   = $group.DisplayName
                                    GroupId     = $group.Id
                                    MemberName  = $null
                                    MemberId    = $null
                                })
                            } 
                            else 
                            {
                                foreach ($member in $members) 
                                {
                                    $resultsAllDriverGroups.Add([PSCustomObject]@{
                                        GroupName   = $group.DisplayName
                                        GroupId     = $group.Id
                                        MemberName  = $member.DisplayName
                                        MemberId    = $member.Id
                
                                    })
                                }
                            }
                        }
                    }
                    Else
                    {
                        $resultsAllDriverGroups.Add([PSCustomObject]@{
                                    GroupName   = $null
                                    GroupId     = $null
                                    MemberName  = $null
                                    MemberId    = $null
                                        })
                    }
                    return $resultsAllDriverGroups
                }
            },
            @{
                Name = "ActiveDirectory"
                Script = {
                    param( $Environment, $headers, $Token, $userVip, $PilotCommunity, $TeamsCommunity)
                    Switch ($Environment)
                    {
                        "Prod"
                        {
                            import-module activedirectory
                            $intuneProperties = @("ITSGeneric2", "CN", "Name", "ObjectGUID")
                             Get-ADComputer -LDAPFilter "(desktopProfile=*laptop*)" -Properties $intuneProperties  | Select-Object $intuneProperties 
                        }

                        "Lab"
                        {

                        }
                    }
                    
                }
            }
    )   
    
    $jobList = [System.Collections.Generic.List[object]]::new()
    Write-output "[>] Lauching parallel data obtention." 
    foreach ($task in $tasks) 
    {
        $job = Start-ThreadJob -Name $task.Name -ScriptBlock $task.Script -ArgumentList $Environment, $headers, $Token, $userVip, $PilotCommunity, $TeamsCommunity
        $jobList.Add($job) 
        Write-output " [i] Job (Thread) '$($task.Name)' started." 
    }
    Wait-Job -Job $jobList |out-null

    $resultsMap = @{}
    foreach ($job in $jobList) 
    {
        $resultsMap[$job.Name] = Receive-Job -Job $job 
        Remove-Job -Job $job 
    }

    #Map all results to variables 
    $intuneDevicesRaw  = $resultsMap['IntuneDevices']
    $intuneDevices = $intuneDevicesRaw | Sort-Object AzureADDeviceID -Unique
    $allDriverupdate   = $resultsMap['DriverUpdates'] 
    $azureDevices  = $resultsMap['AzureDevices']  
    $AllUsersWithDepartment = $resultsMap['AllUsersWithDepartment'] 
    $vipMembers = $resultsMap['VipMembers'] 
    $PilotCommunityMember = $resultsMap['PilotCommunityMember'] 
    $TeamsCommunityMember = $resultsMap['TeamsCommunity'] 
    $ActiveDirectory =  $resultsMap['ActiveDirectory'] 
    $PilotEntraIDGroupMembers  = $resultsMap['PilotEntraIDGroupMembers']
    Write-output "[✔] All jobs received." 

    #Ensure data a properly obtained otherwise kill the script
    if ($intuneDevices -is [System.Management.Automation.ErrorRecord] -or $null -eq $intuneDevices) 
    {
        Write-Error "Parallel task failed 'IntuneDevices' Stop script."
        return
    }
    if ($allDriverupdate -is [System.Management.Automation.ErrorRecord]) 
    {
        Write-Error "Parallel task failed 'allDriverupdate' Stop script."
        return
    }
    if ($azureDevices -is [System.Management.Automation.ErrorRecord] -or $null -eq $azureDevices) 
    {
        Write-Error "Parallel task failed 'azureDevices' Stop script."
        return
    }
    if ($AllUsersWithDepartment -is [System.Management.Automation.ErrorRecord]) 
    {
        Write-Error "Parallel task failed 'AllUsersWithDepartment' Stop script."
        return
    }
    if ($userVip -and ($vipMembers -is [System.Management.Automation.ErrorRecord]))
    {
        Write-Error "Parallel task failed 'vipMembers' Stop script."
        return
    }
    if ($PilotCommunity -and ($PilotCommunityMember -is [System.Management.Automation.ErrorRecord]))
    {
        Write-Error "Parallel task failed 'PilotCommunityMember' Stop script."
        return
    }
    if ($TeamsCommunity -and ($TeamsCommunityMember -is [System.Management.Automation.ErrorRecord]))
    {
        Write-Error "Parallel task failed 'TeamsCommunityMember' Stop script."
        return 
    }
    if ($ActiveDirectory -is [System.Management.Automation.ErrorRecord] -or $null -eq $ActiveDirectory) 
    {
        Write-Error "Parallel task failed 'ActiveDirectory' Stop script."
        return 
    }
    if ($PilotEntraIDGroupMembers -is [System.Management.Automation.ErrorRecord]) 
    {
        Write-Error "Parallel task failed 'PilotEntraIDGroupMembers' Stop script."
        return
    }
#endregion   

#region [MAP OF THE SITUATION]
    #Simulate potential Windows Update for business Driver ringer 
    Write-output "[>] Simulate Potential Windows Autopatch Driver Update Ring"
    $intuneTreatedDevices = $intuneDevices | Group-Object -Property @{ Expression = { $_.Manufacturer -replace 'Dell Inc.', 'Dell' } }, Model | ForEach-Object {
            $cleanManufacturer = $_.Values[0]
            $model = $_.Values[1]
    
            [PSCustomObject]@{
                Count        = $_.Count
                Manufacturer = $cleanManufacturer
                Model        = $model
                Pilot        = "Device - $cleanManufacturer - $model - Driver Update - Pilot"
                Production   = "Device - $cleanManufacturer - $model - Driver Update - Production"
            }
        }
    
    #Create a table with All available Driver update ring
    Write-output "[>] Create a table with all available Windows Autopatch Driver update ring"
    $windowsUpdateForBusiness  = $allDriverupdate |
        # Group profiles by a unique ‘Manufacturer-Model’ key.
        Group-Object { (($_.displayName -split '-')[1,2] -join '-').Trim() } |
        # Processes each group to create the final object
        ForEach-Object {
            # Search for the ‘Pilot’ and ‘Production’ profiles within the current group.
            $pilotProfile = $_.Group | Where-Object { $_.displayName -like "*Pilot" }
            $productionProfile = $_.Group | Where-Object { $_.displayName -like "*Production" }

            # Split the grouping key to obtain the manufacturer and model
            $keyParts = $_.Name -split '-'
            $manufacturer = $keyParts[0].Trim()
            $model = $keyParts[1].Trim()

            # Creates a clean and tidy PowerShell object with the results
            [PSCustomObject]@{
                Manufacturer          = $manufacturer
                Model                 = $model
                PilotDisplayName      = $pilotProfile.displayName 
                PilotID               = $pilotProfile.id
                ProductionDisplayName = $productionProfile.displayName
                ProductionID          = $productionProfile.id
            }
        }

    #Create various hashtable (Increase performance)    
    Write-output "[>] Create hhashtable to avoid performance issue"    
    #EntraID 
    Write-output " [i] Create hashtable azureDevicesIndex"
    $azureDevicesIndex  = @{}
    $azureDevices | ForEach-Object { $azureDevicesIndex.Add($_.DeviceID, $_) }

    #ActiveDirectory
    Write-output " [i] Create hashtable ActiveDirectoryDevicesIndex"
    if ($ActiveDirectory) 
    {
        $ActiveDirectoryDevicesIndex  = @{}
        $ActiveDirectory | ForEach-Object { $ActiveDirectoryDevicesIndex.Add($_.ObjectGUID, $_) }
    } 
    else 
    {
        $ActiveDirectoryDevicesIndex = @{}
    }

    # Entra VIP users hashtable creation
    Write-output " [i] Create hashtable vipMembers"
    if ($vipMembers.count -Gt 0) 
    {
            $vipIdSet = [System.Collections.Generic.HashSet[string]]::new([string[]]$vipMembers.Id)
    } 
    else 
    {
            $vipIdSet = [System.Collections.Generic.HashSet[string]]::new()
    }

    # Entra Teams users hashtable creation
    Write-output " [i] Create hashtable TeamsCommunityMember"
    if ($TeamsCommunityMember.count -Gt 0) 
    {
        $TeamsIdSet = [System.Collections.Generic.HashSet[string]]::new([string[]]$TeamsCommunityMember.Id)
    } 
    else 
    {
        $TeamsIdSet = [System.Collections.Generic.HashSet[string]]::new()
    }

    # Entra Main Pilot devices hashtable creation
    Write-output " [i] Create hashtable PilotCommunityMember"
    if ($PilotCommunityMember.count -Gt 0) 
    {
        $pilotIDSet = [System.Collections.Generic.HashSet[string]]::new([string[]]$PilotCommunityMember.Id)
    } 
    else 
    {
        $pilotIDSet = [System.Collections.Generic.HashSet[string]]::new()
    }
    #Entra Group / Model  Pilot devices hashtable creation
    Write-output " [i] Create hashtable PilotEntraIDGroupMembers"
    if($PilotEntraIDGroupMembers.count -Gt 0)
    {
        $pilotIDGroupSet = [System.Collections.Generic.HashSet[string]]::new([string[]]$PilotEntraIDGroupMembers.memberId)
    } 
    else 
    {
        $pilotIDGroupSet = [System.Collections.Generic.HashSet[string]]::new()
    }

    #Entra User hashtable creation with VIP or Standard user
    Write-output " [i] Create hashtable userIndex"
    $userIndex = @{}
    foreach ($user in $allUsersWithDepartment) {
        $Vip = if ($vipIdSet.Contains($user.Id)) { 'VIP' } else { 'Standard' }
        $userObject = [PSCustomObject]@{
            Department = $user.Department
            Type     = $Vip
        }
        $userIndex.Add($user.Id, $userObject)
    }

    Write-output "[✔] All hashtable created." 

    Write-output "[>] Cleaning up variable to reduce RAM Consuption"
    Remove-Variable azureDevices, AllUsersWithDepartment, vipMembers
    if ($ActiveDirectory) 
    {
        Remove-Variable ActiveDirectory
    }
    # Force the .NET garbage collector to run
    [System.GC]::Collect()
    Write-output "[✔] Cleanup Done."     
    #Create the map of situation
    Write-output "[>] Create a full map of the situation"

    $intuneAzureMergedDevices  = [System.Collections.Generic.List[object]]::new()
        
    foreach ($intuneDevice in $intuneDevices) 
    {
        #Init Variable
        $azureMatch = $null
        $userMatch = $null
        $activeDirectoryMatch = $null
        $userDepartment = "N/A"
        $userType = "N/A"
        $ITSGeneric2 = "N/A"
        $AzureID_Value = "N/A"
        $DeviceID_Value = "N/A"
        $EntraRing_Value = "Production" 
        $Community_Value = "N/A"
        $Teams_Value = "N/A"

        if ($azureDevicesIndex.ContainsKey($intuneDevice.AzureADDeviceID)) 
        {
            $azureMatch = $azureDevicesIndex[$intuneDevice.AzureADDeviceID]
            
            $AzureID_Value = $azureMatch.id
            $DeviceID_Value = $azureMatch.deviceID
            
            # Calcul du Ring Entra
            $EntraRing_Value = if ($pilotIDGroupSet.Contains($azureMatch.id)) { 'Pilot' } else { 'Production' }

            # Calcul de la Communauté Pilote (si activé)
            If ($PilotCommunity)
            {
                $Community_Value = if ($pilotIDSet.Contains($azureMatch.id)) { 'Pilot' } else { 'Production' }
            }
        }

        # Match User
        if ($userIndex.ContainsKey($intuneDevice.UserID)) 
        {
            $userMatch = $userIndex[$intuneDevice.UserID]
            $userDepartment = $userMatch.Department
            $userType = $userMatch.Type
        }
        
        # Match Active Directory (On-Prem)
        If ($ActiveDirectoryDevicesIndex)
        {
            # Attention au cast [guid], s'assurer que l'ID Intune est valide, sinon mettre un try/catch
            if ($ActiveDirectoryDevicesIndex.ContainsKey([guid]$intuneDevice.AzureADDeviceID)) 
            {
                $activeDirectoryMatch = $ActiveDirectoryDevicesIndex[[guid]$intuneDevice.AzureADDeviceID]
                $ITSGeneric2 = $activeDirectoryMatch.ITSGeneric2
            }
        }

        # Calcul Teams (basé sur l'User ID)
        If($TeamsCommunity)
        {
            $Teams_Value = if ($TeamsIdSet.Contains($intuneDevice.UserID)) { 'Member' } else { 'Not member' }
        }

        $mergedObject = [PSCustomObject]@{
            AzureADDeviceID       = $intuneDevice.AzureADDeviceID
            DeviceName            = $intuneDevice.DeviceName
            ITSGeneric2           = $ITSGeneric2
            manufacturer          = $intuneDevice.manufacturer
            model                 = $intuneDevice.model
            operatingSystem       = $intuneDevice.operatingSystem
            lastSyncDateTime      = $intuneDevice.lastSyncDateTime 
            EmailAddress          = $intuneDevice.EmailAddress 
            UserID                = $intuneDevice.UserID 
            AzureID               = $AzureID_Value
            deviceID              = $intuneDevice.id 
            UserDepartment        = $userDepartment
            userType              = $userType
            EntraDriverUpdateRing = $EntraRing_Value
            DeviceCommunityTeams  = $Community_Value
            UserTeamsCommunity    = $Teams_Value
        }
        $intuneAzureMergedDevices.Add($mergedObject)
    }
    
    Write-output "[>] Cleaning up source device list and lookup tables after merge to reduce RAM Consuption"
    Remove-Variable intuneDevices, azureDevicesIndex, userIndex, pilotIDSet, TeamsIdSet, vipIdSet
    if ($ActiveDirectoryDevicesIndex) 
    {
        Remove-Variable ActiveDirectoryDevicesIndex
    }
        
    # Force the .NET garbage collector to run
    [System.GC]::Collect()
    Write-output "[✔] Cleanup Done." 
    Write-output "[>] Calculate required pilot for each model"
    $RequiredPilotperModel   = calculate_pilot -intuneAzureMergedDevices $intuneAzureMergedDevices -PilotPourcentage $PilotPourcentage
    Write-output "[✔] Calculate Required pilot Done." 
    
#endregion

#region [DRIVER UPDATE RING MANAGEMENT]
    Write-output "[>] Treating driver update ring/  Entra ID Group "
    #HashTable Creation to improve efficiency
    $wufbModelMap = @{}
    $windowsUpdateForBusiness.ForEach({ $wufbModelMap[$_.Model] = $_ })

    $intuneModelMap = @{}
    $intuneTreatedDevices.ForEach({ $intuneModelMap[$_.Model] = $_ })



    #Comparaison and treatment
    #First Implementation of driver Management workaround
    if ($null -ne $windowsUpdateForBusiness) 
    {
        # This block runs ONLY if $groupMembers is NOT null
        $Array_comparator  = Compare-Object $windowsUpdateForBusiness.Model $intuneTreatedDevices.Model -IncludeEqual 
    }
    else 
    {
        $Array_comparator = $intuneTreatedDevices | ForEach-Object {
            [pscustomobject]@{
                InputObject = $_.model
                SideIndicator = '=>' 
            }
        }
    }
    
    $devicesToAdd_Ids = [System.Collections.Generic.HashSet[string]]::new()
    $devicesToRemove_Ids = [System.Collections.Generic.HashSet[string]]::new()
    
    $DriverUpdateRing = foreach ($element in $Array_comparator) 
                   {
                        switch ($element.SideIndicator)
                        {
                            #Exist in WUFB and Intune (To maintain)
                            "==" {
                                    #Find object into hashtable array
                                    $wufbItem = $wufbModelMap[$element.InputObject]
                                    $intuneItem = $intuneModelMap[$element.InputObject]

                                    #Treat Data
                                    #Check if manufacturer is allowed
                                    if ($ManufacturerAllowed -contains $intuneItem.Manufacturer) 
                                    {
                                        Write-verbose "Maintain allowed - $($intuneItem.Manufacturer) - $($intuneItem.Model)" -Verbose
                                        switch ($intuneItem.Count) 
                                        {
                                            { $_ -lt $MinAllowed } 
                                                {
                                                    Switch ($Environment)
                                                    {
                                                        "LAB"
                                                        {
                                                                $GroupID =Remove-EntraMgGroup -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -Phase PILOT
                                                                delete-WindowsDriverUpdateProfile -ProfileId $wufbItem.PilotID
                                                                $pilotStatus = "Not Allowed - Minimum for creation $MinAllowed - Deleted"
                                                                $productionStatus = "Not Allowed - Lab environment - Compliant"
                                                        }
                                                        "PROD"
                                                        {
                                                            If ($wufbItem.PilotDisplayName)
                                                            {
                                                                $GroupID = Remove-EntraMgGroup -Manufacturer $intuneItem.manufacturer -model $intuneItem.Model -Phase PILOT
                                                                $devicesRemoved_Local = UnPopulate-EntraIDGroup -environment Prod -Phase PILOT -PilotEntraIDGroupMembers $PilotEntraIDGroupMembers -GroupID $GroupID
                                                                if ($null -ne $devicesRemoved_Local) {
                                                                foreach ($id in $devicesRemoved_Local) {
                                                                    [void]$devicesToRemove_Ids.Add($id)
                                                                }
                                                            }
                                                                delete-WindowsDriverUpdateProfile -ProfileId $wufbItem.PilotID
                                                                $pilotStatus = "Not Allowed - Minimum for creation $MinAllowed - Deleted"
                                                            }
                                                            Else
                                                            {
                                                                $pilotStatus = "Not Allowed - Minimum for creation $MinAllowed - Compliant"
                                                            }
                                                                                        
                                                            If ($wufbItem.ProductionDisplayName)
                                                            {
                                                                $GroupID =Remove-EntraMgGroup -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -Phase PROD
                                                                delete-WindowsDriverUpdateProfile -ProfileId $wufbItem.ProductionID
                                                                $productionStatus = "Not Allowed - Minimum for creation $MinAllowed - Deleted"
                                                            }
                                                            Else
                                                            {
                                                                $productionStatus = "Not Allowed - Minimum for creation $MinAllowed  - Compliant"
                                                            }
                                                        }
                                                    }
                                                }
                                            default 
                                            { 
                                                Switch ($Environment)
                                                {
                                                    "LAB"
                                                    {
                                                            $PilotStatus = "Allowed"
                                                            $newGroupID = New-MgGroupCreation -Manufacturer $intuneItem.manufacturer -model $intuneItem.Model -Phase PILOT
                                                            If ($newGroupID)
                                                            {
                                                                $PilotStatus += " - Entra ID Group OK"
                                                            }
                                                            Else
                                                            {
                                                                $PilotStatus += " - Entra ID Group NOK"
                                                            }
                                                            $updatedGroup = Populate-EntraIDGroup -groupId $newGroupID  -DeviceModel $intuneItem.Model -environment LAB


                                                            #Creating Update ring .
                                                            $driverRingID = Create-DriverRing -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -stage Pilot -Method automatic -deploymentDeferralInDays 0 -environment LAB
                                                            If ($driverRingID)
                                                            {
                                                                $PilotStatus += " - Driver Ring OK"
                                                            }
                                                            Else
                                                            {
                                                                $PilotStatus += " - Driver Ring NOK"
                                                            }
                                                            $assignement = Set-DriverUpdateProfileAssignment -WindowsUpdateProfileID $driverRingID -EntraIDGroupId $newGroupID
                                                            If ($assignement)
                                                            {
                                                                $PilotStatus += " - Assignement OK"
                                                            }
                                                            Else
                                                            {
                                                                $PilotStatus += " - Assignement NOK"
                                                            }
                                                            $productionStatus = "Not Allowed - Lab environment - Compliant"    
                                                    }
                                                    "PROD"
                                                    {
                                                        #Pilot Creation 
                                                            $PilotStatus = "Allowed"
                                                            #Entra AD Group Creation
                                                            $newGroupID = New-MgGroupCreation -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -Phase PILOT
                                                            If ($newGroupID)
                                                            {
                                                                $PilotStatus += " - Entra ID Group OK"
                                                            }
                                                            Else
                                                            {
                                                                $PilotStatus += " - Entra ID Group NOK"
                                                            }
                                                                                      
                                                            $populateResult = Populate-EntraIDGroup -groupId $newGroupID -DeviceModel $intuneItem.Model -environment PROD -Phase PILOT  -intuneAzureMergedDevices $intuneAzureMergedDevices -RequiredPilotPerModel $RequiredPilotPerModel  -PilotEntraIDGroupMembers $PilotEntraIDGroupMembers
                                                                                       
                                                                                        
                                                            # On ajoute les IDs retournés à nos listes principales
                                                                                        
                                                            if ($null -ne $populateResult.AddedDeviceIDs)
                                                            {
                                                                foreach ($id in $populateResult.AddedDeviceIDs) 
                                                                {
                                                                        [void]$devicesToAdd_Ids.Add($id)
                                                                }
                                                            }
                                                            if ($null -ne $populateResult.RemovedDeviceIDs) 
                                                            {
                                                                foreach ($id in $populateResult.RemovedDeviceIDs) 
                                                                {
                                                                    [void]$devicesToRemove_Ids.Add($id)
                                                                }
                                                            }
                                                                                        
                                                            #Creating Update ring .
                                                            $driverRingID = Create-DriverRing -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -stage Pilot -Method manual  -environment PROD
                                                            If ($driverRingID)
                                                            {
                                                                $PilotStatus += " - Driver Ring OK"
                                                            }
                                                            Else
                                                            {
                                                                $PilotStatus += " - Driver Ring NOK"
                                                            }
                                                            $assignement = Set-DriverUpdateProfileAssignment -WindowsUpdateProfileID $driverRingID -EntraIDGroupId $newGroupID
                                                            If ($assignement)
                                                            {
                                                                $PilotStatus += " - Assignement OK"
                                                            }
                                                            Else
                                                            {
                                                                $PilotStatus += " - Assignement NOK"
                                                            }
                                                                                        
                                                                                        
                                                    #Production Creation 
                                                            $productionStatus = "Allowed"
                                                            #Entra AD Group Creation
                                                            $newGroupID = New-MgGroupCreation -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -Phase PROD
                                                            If ($newGroupID)
                                                            {
                                                                $productionStatus += " - Entra ID Group OK"
                                                            }
                                                            Else
                                                            {
                                                                $productionStatus += " - Entra ID Group NOK"
                                                            }
                                                                                       
                                                            $populateResultProd = Populate-EntraIDGroup -groupId $newGroupID -DeviceModel $intuneItem.Model -environment PROD -Phase PROD -intuneAzureMergedDevices $intuneAzureMergedDevices -RequiredPilotPerModel $RequiredPilotPerModel 
                                                                                        
                                                            #Creating Update ring .
                                                            $driverRingID = Create-DriverRing -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -stage Production -Method manual  -environment PROD
                                                            If ($driverRingID)
                                                            {
                                                                $productionStatus +=  " - Driver Ring OK"
                                                            }
                                                            Else
                                                            {
                                                                $productionStatus += " - Driver Ring NOK"
                                                            }
                                                            $assignement = Set-DriverUpdateProfileAssignment -WindowsUpdateProfileID $driverRingID -EntraIDGroupId $newGroupID
                                                                                
                                                            If ($assignement)
                                                            {
                                                                $productionStatus += " - Assignement OK"
                                                            }
                                                            Else
                                                            {
                                                                $productionStatus += " - Assignement NOK"
                                                            }
                                                    }
                                                }
                                            }
                                        }
                                    }
                                    else 
                                    {
                                        Write-verbose "Maintain not allowed - $($intuneItem.Manufacturer) - $($intuneItem.Model)" -Verbose
                                        if ($wufbItem.PilotDisplayName) 
                                        {
                                            Switch ($Environment)
                                                {
                                                     "LAB"
                                                     {
                                                        $GroupID = Remove-EntraMgGroup -Manufacturer $intuneItem.manufacturer -model $intuneItem.Model -Phase PILOT
                                                     }
                                                     "PROD"
                                                     {
                                                        $GroupID = Remove-EntraMgGroup -Manufacturer $intuneItem.manufacturer -model $intuneItem.Model -Phase PILOT
                                                                $devicesRemoved_Local = UnPopulate-EntraIDGroup -environment Prod -Phase PILOT -PilotEntraIDGroupMembers $PilotEntraIDGroupMembers -GroupID $GroupID
                                                                if ($null -ne $devicesRemoved_Local) 
                                                                {
                                                                    foreach ($id in $devicesRemoved_Local) 
                                                                    {
                                                                        [void]$devicesToRemove_Ids.Add($id)
                                                                    }
                                                                }
                                                     }
                                                }
                                            delete-WindowsDriverUpdateProfile -ProfileId $wufbItem.PilotID
                                            $pilotStatus = "Not Approved - Manufacture - Removing Ring + entra ID Group "
                                        }
                                        else 
                                        {
                                            $pilotStatus = "Not Approved - Manufacturer - Already removed"
                                        }

                                        # Définir le statut de la production en se basant uniquement sur l'existence de ProductionDisplayName
                                        if ($wufbItem.ProductionDisplayName) 
                                        {
                                            Remove-EntraMgGroup -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -Phase PROD
                                            delete-WindowsDriverUpdateProfile -ProfileId $wufbItem.ProductionID
                                            $productionStatus = "Not Approved - Manufacture - Removing Ring + entra "
                                        }
                                        else
                                        { 

                                            $productionStatus = "Not Approved - Manufacturer - Already removed"
                                        }               

                                    }
                                    #Build result
                                    [pscustomobject]@{
                                        Count                 = $intuneItem.Count
                                        Manufacturer          = $wufbItem.Manufacturer
                                        Model                 = $wufbItem.Model
                                        PilotDisplayName      = $wufbItem.PilotDisplayName
                                        PilotID               = $wufbItem.PilotID
                                        ProductionDisplayName = $wufbItem.ProductionDisplayName
                                        ProductionID          = $wufbItem.ProductionID
                                        PilotStatus           = $pilotStatus
                                        ProductionStatus      = $productionStatus
                                        }
                                    }

                            #Exist only in Intune ( to create) 
                            "=>" {
                                    #Find object into hashtable array
                                    $intuneItem = $intuneModelMap[$element.InputObject]
                                    
                                    #TreatData
                                    if ($ManufacturerAllowed -contains $intuneItem.Manufacturer) 
                                    {
                                        Write-verbose "Validating - $($intuneItem.Manufacturer) - $($intuneItem.Model)" -Verbose
                                        switch ($intuneItem.Count) 
                                        {
                                            { $_ -lt $MinAllowed } 
                                                {
                                                    Switch ($Environment)
                                                    {
                                                        "LAB"
                                                        {
                                                            $pilotStatus = "Not Allowed - Minimum for creation $MinAllowed"
                                                            $productionStatus = "Not Allowed - LAB Environment"     
                                                        }
                                                        "PROD"
                                                        {
                                                            $pilotStatus = "Not Allowed - Minimum for creation $MinAllowed"
                                                            $productionStatus = "Not Allowed - Minimum for creation $MinAllowed" 
                                                        }
                                                    }
                                                }
                                            default 
                                                { 
                                                    Switch ($Environment)
                                                    {
                                                        "LAB"
                                                        {
                                                                $PilotStatus = "Allowed"
                                                                $newGroupID = New-MgGroupCreation -Manufacturer $intuneItem.manufacturer -model $intuneItem.Model -Phase PILOT
                                                                If ($newGroupID)
                                                                {
                                                                    $PilotStatus += " - Entra ID Group OK"
                                                                }
                                                                Else
                                                                {
                                                                    $PilotStatus += " - Entra ID Group NOK"
                                                                }
                                                                $updatedGroup = Populate-EntraIDGroup -groupId $newGroupID  -DeviceModel $intuneItem.Model -environment LAB

                                                                #Creating Update ring .
                                                                $driverRingID = Create-DriverRing -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -stage Pilot -Method automatic -deploymentDeferralInDays 0 -environment LAB
                                                                $driverRingID = Create-DriverRing -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -stage Pilot -Method manual  -environment PROD
                                                                If ($driverRingID)
                                                                {
                                                                    $PilotStatus += " - Driver Ring OK"
                                                                }
                                                                Else
                                                                {
                                                                    $PilotStatus += " - Driver Ring NOK"
                                                                }
                                                                $assignement = Set-DriverUpdateProfileAssignment -WindowsUpdateProfileID $driverRingID -EntraIDGroupId $newGroupID
                                                                If ($assignement)
                                                                {
                                                                    $PilotStatus += " - Assignement OK"
                                                                }
                                                                Else
                                                                {
                                                                    $PilotStatus += " - Assignement NOK"
                                                                }
                                                                $productionStatus = "Not Allowed - Lab environment - Compliant"    
                                                        }
                                                                                
                                                                                
                                                        "PROD"
                                                        {
                                                            #Pilot Creation 
                                                            #Entra AD Group Creation
                                                            $PilotStatus = "Allowed"
                                                            $newGroupID = New-MgGroupCreation -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -Phase PILOT
                                                            If ($newGroupID)
                                                            {
                                                                $PilotStatus += " - Entra ID Group OK"
                                                            }
                                                            Else
                                                            {
                                                                $PilotStatus += " - Entra ID Group NOK"
                                                            }

                                                            $populateResult = Populate-EntraIDGroup -groupId $newGroupID -DeviceModel $intuneItem.Model -environment PROD -Phase PILOT -intuneAzureMergedDevices $intuneAzureMergedDevices -RequiredPilotPerModel $RequiredPilotPerModel  -PilotEntraIDGroupMembers $PilotEntraIDGroupMembers
                            
                                                            if ($null -ne $populateResult.AddedDeviceIDs)
                                                            {
                                                                foreach ($id in $populateResult.AddedDeviceIDs) 
                                                                {
                                                                    [void]$devicesToAdd_Ids.Add($id)
                                                                }
                                                            }
                                                                                        
                                                            #Creating Update ring .
                                                            $driverRingID = Create-DriverRing -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -stage Pilot -Method manual  -environment PROD
                                                            If ($driverRingID)
                                                            {
                                                                $PilotStatus += " - Driver Ring OK"
                                                            }
                                                            Else
                                                            {
                                                                $PilotStatus += " - Driver Ring NOK"
                                                            }
                                                            $assignement = Set-DriverUpdateProfileAssignment -WindowsUpdateProfileID $driverRingID -EntraIDGroupId $newGroupID
                                                            If ($assignement)
                                                            {
                                                                $PilotStatus += " - Assignement OK"
                                                            }
                                                            Else
                                                            {
                                                                $PilotStatus += " - Assignement NOK"
                                                            }
                                                                                
                                                            #Production Creation 
                                                            #Entra AD Group Creation
                                                            $productionStatus = "Allowed"
                                                            $newGroupID = New-MgGroupCreation -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -Phase PROD
                                                            If ($newGroupID)
                                                            {
                                                                $productionStatus +=  " - Entra ID Group OK"
                                                            }
                                                            Else
                                                            {
                                                                $productionStatus +=  " - Entra ID Group NOK"
                                                            }
                                                                                       
                                                            $populateResult = Populate-EntraIDGroup -groupId $newGroupID  -DeviceModel $intuneItem.Model -environment PROD -Phase PROD -RequiredPilotPerModel $RequiredPilotPerModel -PilotEntraIDGroupMembers $PilotEntraIDGroupMembers

                                                            #Creating Update ring .
                                                            $driverRingID = Create-DriverRing -Manufacturer $intuneItem.Manufacturer -model $intuneItem.Model -stage Production -Method manual  -environment PROD
                                                            If ($driverRingID)
                                                            {
                                                                $productionStatus += " - Driver Ring OK"
                                                            }
                                                            Else
                                                            {
                                                                $productionStatus += " - Driver Ring NOK"
                                                            }
                                                            $assignement = Set-DriverUpdateProfileAssignment -WindowsUpdateProfileID $driverRingID -EntraIDGroupId $newGroupID
                                                            If ($assignement)
                                                            {
                                                                $productionStatus +=  " - Assignement OK"
                                                            }
                                                            Else
                                                            {
                                                                $productionStatus += " - Assignement NOK"
                                                            }
                                                        }
                                                    }
                                                }
                                        }
                                    }
                                    Else
                                    {
                                        Write-verbose "Not Approved - $($intuneItem.Manufacturer) - $($intuneItem.Model)" -Verbose
                                        Write-verbose "Validating - $($intuneItem.Manufacturer) - $($intuneItem.Model)" -Verbose
                                        $pilotStatus = "Not Allowed - Reason Manufacturer"
                                        $productionStatus = "Not Allowed - Reason Manufacturer"
                                    }
                                    
                                    #Populate result                            
                                    [pscustomobject]@{
                                        Count                 = $intuneItem.Count
                                        Manufacturer          = $intuneItem.Manufacturer
                                        Model                 = $intuneItem.Model
                                        PilotDisplayName      = $null
                                        PilotID               = $null
                                        ProductionDisplayName = $null
                                        ProductionID          = $null
                                        PilotStatus           = $pilotStatus
                                        ProductionStatus      = $productionStatus
                                        }
                                    }
                            
                            # Exist only in WUFB ( to delete) 
                            "<=" {
                                    #Find object into hashtable array
                                    $wufbItem = $wufbModelMap[$element.InputObject]

                                     Write-verbose "Removing - $($wufbItem.Manufacturer) - $($wufbItem.Model)" -Verbose
                                    #action
                                    If ($wufbItem.PilotID)
                                    {
                                        $GroupID = Remove-EntraMgGroup -Manufacturer $wufbItem.Manufacturer -model $wufbItem.Model -Phase PILOT
                                        #Safety should never be executed
                                        $devicesRemoved_Local = UnPopulate-EntraIDGroup -environment Prod -Phase PILOT -PilotEntraIDGroupMembers $PilotEntraIDGroupMembers -GroupID $GroupID
                                        
                                        if ($null -ne $devicesRemoved_Local) 
                                        {
                                            foreach ($id in $devicesRemoved_Local) 
                                            {
                                                [void]$devicesToRemove_Ids.Add($id)
                                            }
                                        }
                                        delete-WindowsDriverUpdateProfile -ProfileId $wufbItem.PilotID
                                        $pilotStatus = "Not exist - Removed"
                                                                                
                                    }
                                    Else
                                    {
                                            $pilotStatus = "Not exist - Already Removed"
                                    }

                                    If ($wufbItem.ProductionID)
                                    {
                                        $GroupID = Remove-EntraMgGroup -Manufacturer $wufbItem.Manufacturer -model $wufbItem.Model -Phase PROD
                                        delete-WindowsDriverUpdateProfile -ProfileId $wufbItem.ProductionID
                                        $productionStatus = "Not exist - Removed"
                                    }
                                    Else
                                    {
                                        $productionStatus = "Not exist - Already Removed"
                                    }
                                                                
                                    #populate result
                                    [pscustomobject]@{
                                        Count                 = 0
                                        Manufacturer          = $wufbItem.Manufacturer
                                        Model                 = $wufbItem.Model
                                        PilotDisplayName      = $wufbItem.PilotDisplayName
                                        PilotID               = $wufbItem.PilotID
                                        ProductionDisplayName = $wufbItem.ProductionDisplayName
                                        ProductionID          = $wufbItem.ProductionID
                                        PilotStatus           = $pilotStatus
                                        ProductionStatus      = $productionStatus
                                        }
                                }
                        }
                    }
                   
    Write-output "[✔] Treating driver update ring/  Entra ID Group Done." 
#endregion

#region [PILOT MAINTAIN MAIN GROUP MANAGEMENT]
if (-not ([string]::IsNullOrEmpty($PilotCommunity) -or $PilotCommunity -eq 'false'))
{
    Write-output "[>] Maintain Main pilot Entra ID Group"

    $mailNickname = ($PilotCommunity -replace "\s", "") + "-" + (Get-Date -Format "yyyyMMddHHmmss")
    $groupParams = @{
        DisplayName     = $PilotCommunity
        Description     = "Intune Windows Autopatch - Pilot - Documentation link"
        MailEnabled     = $false
        SecurityEnabled = $true
        MailNickname    = $mailNickname
    }
    
    # On cherche le groupe
    $pilotGroup = Get-MgGroup -Filter "DisplayName eq '$PilotCommunity'" -ErrorAction SilentlyContinue
    
    If (-not $pilotGroup)
    {
        Write-Warning " [i] Main pilot group $PilotCommunity not found. Creating..."
        
        try 
        {
            $pilotGroup = New-MgGroup @groupParams
        } 
        catch 
        {
            Write-Warning " [i] Unable to create the main pilot group “$PilotCommunity”. Error: $($_.Exception.Message)"
        }
    }
    
    if ($pilotGroup)
    {
        $desiredMemberIDs = [System.Collections.Generic.HashSet[string]]::new()
        @($PilotEntraIDGroupMembers).Where({ -not [string]::IsNullOrEmpty($_.MemberId) }).MemberId | ForEach-Object {
            [void]$desiredMemberIDs.Add($_)
        }
        
        foreach ($id in $devicesToAdd_Ids) 
        {
            [void]$desiredMemberIDs.Add($id)
        }
        
        
        foreach ($id in $devicesToRemove_Ids) 
        {
            [void]$desiredMemberIDs.Remove($id)
        }
       
        
        $currentMemberIDs = [System.Collections.Generic.HashSet[string]]::new()
        if ($null -ne $PilotCommunityMember) 
        {
            $PilotCommunityMember.Id.Where({-not [string]::IsNullOrEmpty($_)}) | ForEach-Object {
                [void]$currentMemberIDs.Add($_)
            }
        } 
        else 
        {
             Write-Warning " [i] No current members found in $PilotCommunity"
        }


        $devicesToSync = $desiredMemberIDs.Where({ $_ -notin $currentMemberIDs })

        $devicesToRemove = $currentMemberIDs.Where({ $_ -notin $desiredMemberIDs })

        #Delta management
        
        if ($devicesToSync) {
            Write-output " [i] - [Sync-Add] Adding $($devicesToSync.Count) missing device(s) to the main group $PilotCommunity”
            foreach ($deviceID in $devicesToSync) {
                New-MgGroupMember -DirectoryObjectId $deviceID -GroupId $pilotGroup.Id -ErrorAction SilentlyContinue
            }
        }

        if ($devicesToRemove) {
            Write-output " [i] - [Sync-Remove] Removing $($devicesToRemove.Count) extra device(s) from the main group $PilotCommunity”
            foreach ($deviceID in $devicesToRemove) {
                Remove-MgGroupMemberByRef -DirectoryObjectId $deviceID -GroupId $pilotGroup.Id -ErrorAction SilentlyContinue
            }
        }
        
        if (-not $devicesToSync -and -not $devicesToRemove) {
             Write-Output  " [i] - [Sync] The primary group $PilotCommunity is already synchronised"
        }
    }
    else
    {
        Write-warning " [X] Stopping maintenance of the $PilotCommunity group because it could not be found or created."
    }
    Write-output "[✔] Maintain Main pilot Entra ID Group Done." 
}
#endregion

#region [TEAMS MAINTAIN COMMUNITY]
if (-not ([string]::IsNullOrEmpty($TeamsCommunity) -or $TeamsCommunity -eq 'false') -and $ManageTeams -eq "yes")
{
    Write-output "[>] Maintain Teams Community"
    # --- Étape 1 : Trouver les utilisateurs à AJOUTER ou SUPPRIMER ---

    # 1. Utilisateurs dont l'appareil vient d'être AJOUTÉ à un groupe pilote
    $UsersToSync = $intuneAzureMergedDevices.Where({
        ($devicesToAdd_Ids.Contains($_.Azureid))
    }).UserID | Select-Object -Unique

    # --- CORRECTION DU BUG ICI ---
    # On prépare un HashSet sécurisé contenant uniquement les IDs des membres actuels
    # Cela évite l'erreur "null-valued expression" si la liste est vide ou nulle
    $CurrentPilotMemberIDs = [System.Collections.Generic.HashSet[string]]::new()

    if ($null -ne $PilotEntraIDGroupMembers -and $null -ne $PilotEntraIDGroupMembers.MemberId)
    {
        # On peuple le HashSet uniquement si on a des membres
        # Le [string[]] assure que PowerShell traite bien cela comme un tableau de strings
        [void]$CurrentPilotMemberIDs.UnionWith([string[]]$PilotEntraIDGroupMembers.MemberId)
    }
    # -----------------------------

    # 2. Utilisateurs dont l'appareil est DÉJÀ dans un groupe pilote, mais qui ne sont pas (encore) dans le groupe Teams
    # On utilise maintenant $CurrentPilotMemberIDs pour la vérification
    $FullSync = $intuneAzureMergedDevices.Where({
        ($CurrentPilotMemberIDs.Contains($_.Azureid)) -and
        ($_.UserTeamsCommunity -eq 'Not Member') -and
        ($_.AzureID -ne "N/A") -and
        (-not [string]::IsNullOrWhiteSpace($_.UserID))
    }).UserID | Select-Object -Unique

    # 3. Utilisateurs à SUPPRIMER : 
    # Ceux dont l'appareil a été retiré d'un groupe pilote ET qui sont actuellement membres du groupe Teams
    $UsersToRemove = $intuneAzureMergedDevices.Where({
        ($devicesToRemove_Ids.Contains($_.Azureid)) -and
        ($_.UserTeamsCommunity -eq 'Member')
    }).UserID | Select-Object -Unique


    # --- Étape 2 : Vérifier ou Créer le groupe Teams ---
    $mailNickname = ($TeamsCommunity -replace "\s", "") + "-" + (Get-Date -Format "yyyyMMddHHmmss")

    $groupParams = @{
        DisplayName      = $TeamsCommunity
        Description      = "Intune Windows Autopatch - Pilot - Documentation link"
        MailEnabled      = $false
        SecurityEnabled  = $true
        MailNickname     = $mailNickname
    }
    
    $pilotGroup = Get-MgGroup -Filter "DisplayName eq '$TeamsCommunity'" -ErrorAction SilentlyContinue
    
    If (-not $pilotGroup)
    {
        Write-Warning "Groupe Teams '$TeamsCommunity' non trouvé. Création en cours..."
        $pilotGroup = New-MgGroup @groupParams
    }

    # --- Étape 3 : Appliquer les ajouts et suppressions ---
    if ($pilotGroup)
    {
        # Ajoute les utilisateurs des appareils NOUVELLEMENT pilotes
        Write-output " [i] - [Teams] Adding $($UsersToSync.Count) new member(s)..."
        Foreach ($user in $UsersToSync)
        {
            New-MgGroupMember -GroupId $pilotGroup.Id -DirectoryObjectId $user -errorAction Silentlycontinue
        }

        # Ajoute les utilisateurs des appareils DÉJÀ pilotes (synchro de rattrapage)
        Write-output " [i] - [Teams] Synchronising $($FullSync.Count) existing member(s)..."
        Foreach ($user in $FullSync)
        {
            New-MgGroupMember -GroupId $pilotGroup.Id -DirectoryObjectId $user -errorAction Silentlycontinue
        }

        # --- BLOC DE SUPPRESSION ---
       Write-output " [i] - [Teams] Removing $($UsersToRemove.Count) member(s)..."
        Foreach ($user in $UsersToRemove)
        {
            Remove-MgGroupMemberByRef -GroupId $pilotGroup.Id -DirectoryObjectId $user -errorAction Silentlycontinue
        }
    }
    else
    {
        Write-warning " [X] Unable to modify members, the group $TeamsCommunity could not be found or created."
    }
    Write-output "[✔] Maintain Teams Community Done." 
}
    
#endregion

#region [CONSOLIDATING DATAS]
Write-output "[>] Consolidating final result"
$intuneAzureMergedDevicesWithActions = foreach ($device in $intuneAzureMergedDevices) 
    {
        $action = 'none' 
        if ($devicesToAdd_Ids.Contains($device.AzureID)) {
            $action = 'Added to Pilot'
        }
        elseif ($devicesToRemove_Ids.Contains($device.AzureID)) {
            $action = 'Removed from Pilot'
        }
        
        $device | Select-Object *, @{Name='ActionTaken'; Expression={$action}}
    }

  
     Write-output "[✔]Consolidating final result Done." 
#endregion

#region [EXPORT RESULT AS ARTIFACT]
Write-output "[>] Export results as artifact"   
$date=  get-date -format "dd-MM-yyyy"
$DriverUpdateRing |Select-object Count,Manufacturer,Model,PilotDisplayName,ProductionDisplayName,PilotStatus,ProductionStatus | Export-Csv -Path "Intune-DriverManagement-UpdateRings-$date.csv" -NoTypeInformation -Encoding UTF8
$intuneAzureMergedDevicesWithActions |  Select-object ActionTaken,DeviceName,ITSGeneric2,Manufacturer,Model,LastSyncDateTime,EmailAddress,UserDepartment,UserType,EntraDriverUpdateRing,DeviceCommunityTeams,UserTeamsCommunity | Export-Csv -Path "Intune-DriverManagement-Devices-$date.csv" -NoTypeInformation -Encoding UTF8 
$RequiredPilotperModel | Export-Csv -Path "Intune-DriverManagement-PilotOverview-$date.csv" -NoTypeInformation -Encoding UTF8
Write-output "[✔] Export results as artifact Done." 
#endregion
