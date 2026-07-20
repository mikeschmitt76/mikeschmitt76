#############################################################
#                                                           
#                 STATIC VARIABLES                        
#                                                           
#############################################################

############################   Standard Variables   ###################################
$global:corpDomain = "instamed\"
$global:corpEmailDomain = "@instamed.com"
$global:envServers = $($env:ComputerName).SubString(3,3)
$global:textInfo = (Get-Culture).TextInfo

###########################   Script Related Variables   #################################
#Company Information
$global:company = "InstaMed"
$global:companyLower = $company.ToLower()
#Sets the AD Connect Server Name & Module Path
$global:adSyncPath = "C:\Program Files\Microsoft Azure AD Sync\Bin\ADSync"
$global:adConnectServer = "IM-PA-OPS02"
#Locations of the Active Workstations & Disabled Workstations OU in AD
$global:activeWorkstationsOU = "OU=Workstations,OU=$company,DC=$companyLower,DC=com"
$global:disabledWorkstationsOU = "OU=Workstations,OU=Disabled,OU=$company,DC=$companyLower,DC=com"
#Input File Location & Name
$global:inputPath = "C:\temp\PowerShell\Active_Directory\Input_Files\"
$global:activeWorkstationFileName = "Active_CORP_WorkStations.txt"
$global:activeWorkstationsFile = $inputPath + $activeWorkstationFileName

#############################################################
#                                                           
#                       FUNCTIONS                           
#                                                           
#############################################################

###########################   Sets the Script Settings    ###################################
#Sets the Script Settings
Function Script-Settings
{
	Get-DialogWindow
	#Enable-PSRemoting -Force
	Set-ExecutionPolicy Unrestricted -Force
	[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
}
Function Get-DialogWindow
{
	#This is for User Input Window
	Add-Type -AssemblyName Microsoft.VisualBasic
	#This is for a Selection List Window
	Add-Type -AssemblyName System.Windows.Forms
	Add-Type -AssemblyName System.Drawing
}
#Function to Start the Script
Function Start-Script
{
	Script-Settings
	Get-EnvServers
	Get-YourUserInfo
	if (-Not($envServers -eq "CORP"))
	{
		Get-EnvDomain
		if ((-Not($corpDomain -eq $envDomain)) -Or (-Not($envServers -eq "PA" -Or $envServers -eq "NB" -Or $envServers -eq "CORP")))
		{
			Get-EnvUserInfo
		}
	}
}

###########################   Info Gathering of Server Environment    ###################################
#Domain Environment of the Servers
Function Get-EnvServers
{
	if ($envServers -eq "QA-")
	{
		$global:envServers = "QA"
	}
	if ($envServers -eq "PA-" -or $envServers -eq "NB-" -or $envServers -eq "COR")
	{
		$global:envServers = "CORP"
	}
}
#Sets the Domain Info for the Environment
Function Get-EnvDomain
{
	Get-EnvServers
	if ($envServers -like "CORP")
	{
		$global:envDomain = $corpDomain
		$global:envPasswordText = "InstaMed Corporate Domain"
		$global:paComputerName = "IM-PA-"
		$global:nbComputerName = "IM-NB-"
		$global:corpComputerName = "IM-CORP-"
	}
	if ($envServers -like "PRD" -Or $envServers -like "DRP")
	{
		$global:envDomain = $corpDomain
		$global:envPasswordText = "InstaMed PRD/DRP Environment"
		if ($envServers -eq "PRD")
		{
			$global:envComputerName = "IM-PRD-"
		}
		if ($envServers -eq "DRP")
		{
			$global:envComputerName = "IM-DRP-"
		}
	}
	if ($envServers -like "STG" -Or $envServers -like "DRS")
	{
		$global:envDomain = "STG\"
		$global:envPasswordText = "InstaMed STG/DRG Environment"
		if ($envServers -eq "STG")
		{
			$global:envComputerName = "IM-STG-"
		}
		if ($envServers -eq "DRS")
		{
			$global:envComputerName = "IM-DRS-"
		}
	}
	if ($envServers -like "QA" -Or $envServers -like "UAT")
	{
		$global:envDomain = "UAT\"
		$global:envPasswordText = "InstaMed QA/UAT Environment"
		if ($envServers -eq "QA")
		{
			$global:envComputerName = "IM-QA-"
		}
		if ($envServers -eq "UAT")
		{
			$global:envComputerName = "IM-UAT-"
		}
	}
	if ($envServers -like "DEV")
	{
		$global:envDomain = "instamed-dev\"
		$global:envPasswordText = "InstaMed DEV Environment"
		$global:envComputerName = "IM-DEV-"
	}
	if ($envDomain -eq "PoC")
	{
		$global:envDomain = "instamedpoc\"
		$global:envPasswordText = "InstaMed PoC Domain"
		$global:envComputerName = "IM-POC-"
	}
}

###########################     Setting the User Info for the Environment      ###################################
#Creates Your Users Credentials for the Current Environment
Function Get-EnvUserInfo
{
	$global:yourEnvUserName = $envDomain + $yourUserName
	$passwordText = $envPasswordText
	$global:yourEnvPassword = Get-PasswordWindow
	$global:yourEnvPasswordSecure = $yourEnvPassword | ConvertTo-SecureString -AsPlainText -Force
	$yourEnvPasswordSecure
	$global:yourEnvUserCredential = New-Object System.Management.Automation.PSCredential -ArgumentList $yourEnvUserName, $yourEnvPasswordSecure
}
#One Function to Run all Functions to get Enviroment Information
Function Get-EnvironmetalInfo
{
	Get-EnvServers
	Get-EnvDomain
	Get-EnvOULocations
	if ((-Not($corpDomain -eq $envDomain)) -Or (-Not($envServers -eq "PA" -Or $envServers -eq "NB" -Or $envServers -eq "CORP")))
	{
		Get-EnvUserInfo
	}
}

###########################   Info Gathering of Script Runner    ###################################
#Creates Your User Info
Function Get-YourUserInfo
{
	#Input section for Username
	$global:yourUserName = $env:UserName
	$global:yourFullName = Get-YourFullName
	$global:yourEmailAddress = $yourUserName + $corpEmailDomain
	$global:yourCorpUserName = $corpDomain + $yourUserName
	if ($envServers -eq "CORP")
	{
		Get-YourCredentials
	}
}
#Creates Your Full Name
Function Get-YourFullName
{
	$global:yourFirstName,$global:yourLastName = $yourUserName | foreach split .
	$yourFirstName = $textInfo.ToTitleCase($yourFirstName.ToLower())
	$yourLastName = $textInfo.ToTitleCase($yourLastName.ToLower())
	$yourFullName = $yourFirstName + " " + $yourLastName
	Return $yourFullName
}
#Converts Password to Secure String
Function Get-YourPasswordSecure
{
	$global:yourPassword = Get-PasswordWindow
	$global:yourPasswordSecure = $yourPassword | ConvertTo-SecureString -AsPlainText -Force
	Return $yourPasswordSecure
}
#Creates Your Users Credentials for the Current Environment
Function Get-YourCredentials
{
	$global:passwordText = "InstaMed Corporate Domain"
	$yourPasswordSecure = Get-YourPasswordSecure
	$global:yourUserCredential = New-Object System.Management.Automation.PSCredential -ArgumentList $yourCorpUserName, $yourPasswordSecure
}

###########################   Creates the Masked Password Box    ###################################
#Creates the OK Button for the Selection List Dialog Window
Function Get-PwdOKButton
{
	$okButton = New-Object System.Windows.Forms.Button
	$okButton.Location = New-Object System.Drawing.Point(150,125)
	$okButton.Size = New-Object System.Drawing.Size(75,23)
	$okButton.Text = "OK"
	$okButton.DialogResult = [System.Windows.Forms.DialogResult]::OK
	Return $okButton
}
#Creates the Cancel Button for the Selection List Dialog Window
Function Get-PwdCancelButton
{
	$cancelButton = New-Object System.Windows.Forms.Button
	$cancelButton.Location = New-Object System.Drawing.Point(225,125)
	$cancelButton.Size = New-Object System.Drawing.Size(75,23)
	$cancelButton.Text = "Cancel"
	$cancelButton.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
	Return $cancelButton
}
#Creates the Label within the Password Window
Function Get-PasswordLabel
{
	$passwordLabel = New-Object System.Windows.Forms.Label
	$passwordLabel.Location = New-Object System.Drawing.Point(15,25)
	$passwordLabel.Size = New-Object System.Drawing.Size(295,35)
	$passwordLabel.Text = "$yourFullName, please enter your password for the $passwordText."
	Return $passwordLabel
}
#Creates the Masked Password Box
Function Get-PasswordBox
{
	$passwordBox = New-Object Windows.Forms.MaskedTextBox
	$passwordBox.Location = New-Object System.Drawing.Point(15,60)
	$passwordBox.Size = New-Object System.Drawing.Size(265,25)
	$passwordBox.PasswordChar = '*'
	Return $passwordBox
}
#Creates the Masked Password Input Window
Function Get-PasswordWindow
{
	Get-DialogWindow
	$passwordWindow = New-Object System.Windows.Forms.Form
	$passwordWindow.Text = "Password"
	$passwordWindow.Size = New-Object System.Drawing.Size(325,200)
	$passwordWindow.StartPosition = 'CenterScreen'
	$okButton = Get-PwdOKButton
	$passwordWindow.AcceptButton = $okButton
	$passwordWindow.Controls.Add($okButton)
	$cancelButton = Get-PwdCancelButton
	$passwordWindow.CancelButton = $cancelButton
	$passwordWindow.Controls.Add($cancelButton)
	$passwordLabel = Get-PasswordLabel
	$passwordWindow.Controls.Add($passwordLabel)
	$passwordBox = Get-PasswordBox
	$passwordWindow.Controls.Add($passwordBox)
	$passwordWindow.Topmost = $true
	$result = $passwordWindow.ShowDialog()
	if ($result -eq [System.Windows.Forms.DialogResult]::OK)
	{
		$yourPassword = $passwordBox.Text
	}
	Return $yourPassword
}

###########################     Setting the Connections to O365 Services      ###################################
#Session to Connect to MSOnline
Function Get-MSOnline
{
	Install-Module MSOnline -Force
	Set-Clipboard -Value "$env:UserName@instamed.com"
	Connect-MsolService | Out-Null
}

###########################     Force Sync Between Local AD & Azure      ###################################
#Starts the AD Connect Sync Cycle so the New USer Account in O365
Function Sync-ADConnect
{
	Get-ADSyncScheduler
	Start-Sleep -Seconds 10
	Start-ADSyncSyncCycle -PolicyType Delta
	Start-Sleep -Seconds 10
	Get-ADSyncScheduler
	Start-Sleep -Seconds 10
}
#Runs the Sync-ADConnect Function on the AD Connect Server
Function Run-ADConnectSync
{
	Start-Sleep -Seconds 10
	Invoke-Command -ComputerName $adConnectServer -Credential $yourUserCredential -ScriptBlock ${Function:Sync-ADConnect}
	Start-Sleep -Seconds 10
}
#Function to Run AD Connect Sync
Function ForceSync-ADConnect
{
	Get-MSOnline
	Run-ADConnectSync
}

##############################   Gathering Lists of WorkStations to Compare  #############################
#Getting the list of Workstations from the Text File
Function Get-ActiveWorkStations
{
	#Creating the Array List Variable
	[System.Collections.ArrayList]$global:activeWorkstations = @()
	#Created the Date Variable used to find Newly Created WorkStations in AD
	$global:whenCreatedDate = Get-Date -Date "03/01/2021"
	#For Loop to get the list of WorkStations from the File
	foreach ($wkst in Get-Content -Path $activeWorkstationsFile)
	{
		$activeWorkstations.Add($wkst) | Out-Null
	}
	#Gathering All the WorkStations from AD Created on 3/1/2021 through to Date of Script Running
	Get-ADComputer -Properties * -Filter * | Where {($_.WhenCreated -gt $whenCreatedDate) -AND (-Not($_.OperatingSystem -like "*Server*"))} | ForEach-Object {$activeWorkstations.Add($_.CN) | Out-Null}
	#Reomve any Dupes from the List & Sort Alphabetically
	$activeWorkStations = $activeWorkStations | Select -Unique
	$activeWorkStations = $activeWorkStations | Sort-Object 
}
#Gathering All of the WorkStation in AD
Function Get-AllWorkStations
{
	#Creating the Array List Variable
	[System.Collections.ArrayList]$global:allWorkstations = @()
	#Gathering All the WorkStations from AD 
	Get-ADComputer -Properties * -Filter * | Where {-Not($_.OperatingSystem -like "*Server*")} | ForEach-Object {$allWorkstations.Add($_.CN) | Out-Null}
	#Reomve any Dupes from the List & Sort Alphabetically
	$allWorkstations = $allWorkStations | Select -Unique
	$allWorkStations = $allWorkStations | Sort-Object
}
#Removes Active WorkStations from the All WorkStations List
Function Remove-ActiveWorkStations
{
	foreach ($station in $activeWorkStations)
	{
		$allWorkStations.Remove($station) | Out-Null
	}
}
#Function to Run the WorkStations Lists
Function Create-WorkStationLists
{
	Get-ActiveWorkStations
	Get-AllWorkStations
	Remove-ActiveWorkStations
}

###################################   Moving & Disabling WorkStations   ###################################
#Disables & Adds "DISABLED WORKSTATION" Description the WorkStations
Function Disable-WorkStations
{
	foreach ($workStation in $allWorkStations)
	{
		Set-ADComputer $workStation -Description "***** DISABLED WORKSTATION *****"
		Get-ADComputer $workStation | Select DistinguishedName | ForEach-Object {Disable-ADAccount -Identity $_.DistinguishedName}
	}
}
#Moves the Disabled WorkStation to the Correct OU in AD
Function Move-DisabledWorkStations
{
	foreach ($workStation in $allWorkStations)
	{
		Get-ADComputer $workStation | Select DistinguishedName, Enabled | Where {-Not($_.Enabled -eq $true)} | ForEach-Object {Move-ADObject -Identity $_.DistinguishedName -TargetPath $disabledWorkstationsOU}
	}
}
#Function to Disable & Move WorkStations
Function CleanUp-OldWorkStations
{
	Disable-WorkStations
	Move-DisabledWorkStations
}

###########################   Function the Runs the Entire Script ######################################
Function WorkStation-CleanUp
{
	#Loads the Script Settings
	Start-Script
	Start-Sleep -Seconds 15
	#Creates the Lists Needed

	#Resync with AD Connect
	ForceSync-ADConnect
}


Function Fix-DisabledWorkStations
{
	$computer = [Microsoft.VisualBasic.Interaction]::InputBox("Enter the Computer Name of the workstation having issues", "Computer Name", $null)
	$disabledWorkStations = @()
	Get-ADComputer -Properties * -Filter * -SearchBase "OU=Workstations,OU=Disabled,OU=Instamed,DC=instamed,DC=com" | ?{($_.Enabled -eq $false) -and ($_.Description -like "*DISABLED*")} | Select CN, WhenCreated, LastLogonDate | ForEach-Object {$disabledWorkStations += $_.CN}
	foreach($disabled in $disabledWorkStations)
	{
		If ($disabled  -eq $computer)
		{
			Set-ADComputer $disabled -Description $null
			Get-ADComputer $disabled | Select DistinguishedName | ForEach-Object {Enable-ADAccount -Identity $_.DistinguishedName}
			Get-ADComputer $disabled | Select DistinguishedName | ForEach-Object {Move-ADObject -Identity $_.DistinguishedName -TargetPath "OU=workstation,OU=Instamed,DC=instamed,DC=com"}
		}
	}
}


Function Disable-WorkStations
{
	$computer = [Microsoft.VisualBasic.Interaction]::InputBox("Enter the Computer Name of the workstation having issues", "Computer Name", $null)
	$inactiveWorkStations = @()
	Get-ADComputer -Properties * -Filter * -SearchBase "OU=workstation,OU=Instamed,DC=instamed,DC=com" | ?{($_.Enabled -eq $true)} | ForEach-Object {$inactiveWorkStations += $_.CN}
	foreach ($inactive in $inactiveWorkStations)
	{
		if ($inactive -eq $computer)
		{
			Set-ADComputer $inactive -Description "***** DISABLED WORKSTATION *****"
			Get-ADComputer $inactive | Select DistinguishedName | ForEach-Object {Disable-ADAccount -Identity $_.DistinguishedName}
			Get-ADComputer $inactive | Select DistinguishedName | ForEach-Object {Move-ADObject -Identity $_.DistinguishedName -TargetPath "OU=Workstations,OU=Disabled,OU=Instamed,DC=instamed,DC=com"}
		}
	}
}

#############################################################
#                                                           
#                  SCRIPT STARTS HERE                       
#                                                           
#############################################################

Start-Script

<#
#Count the number of Windows 10 Workstation not marked to be disabled
(Get-ADComputer -Properties * -Filter * | Where {($_.OperatingSystem -like "*Windows 10*") -and ($_.Enabled -eq $true) -and (-Not($_.Description -like "*DISABLED*"))}).Count
#Collects the FQDN Names for the those computers
$fqdnNames = @()
Get-ADComputer -Properties * -Filter * | Where {($_.OperatingSystem -like "*Windows 10*") -and ($_.Enabled -eq $true) -and (-Not($_.Description -like "*DISABLED*"))}  | ForEach-Object { $fqdnNames += $_.DNSHostName}
#Converts the FQDN from the DNS Name to just the Computer Name as you would see it in Desktop Central
$workStations = @()
foreach ($name in $fqdnNames)
{
	$activeWorkStations.Add($name.SubString(0,($name.IndexOf(".")))) | Out-Null
}
$workStations = $workStation | Select -Unique | Sort-Object
#>
















