#############################################################
#                                                           
#                 BINDING THE PARAMETER                       
#                                                           
#############################################################
<#Passing the Argument of %usersname% from AD Manager into the Script
[CmdletBinding()]
Param
(
	[Parameter(Mandatory=$true,Position=0)]
    [string]$global:userName
)
#Making sure that User Name is Passed Through and set as Global Variables
$global:userName = $userName
#>
#############################################################
#                                                           
#                 STATIC VARIABLES                        
#                                                           
#############################################################

############################   Standard Variables   ###################################
#Environment of the Server or WorkStation the Script is Running On
$global:userName = "nick.walker"
$global:envServers = $($env:ComputerName).SubString(3,3)
#Text Formatting
$global:textInfo = (Get-Culture).TextInfo

###########################   Script Related Variables   #################################
#Company Information
$global:company = "InstaMed"
$global:companyLower = $company.ToLower()
$global:companyEmailDomain = "@" + $companyLower + ".com"
$global:companyDomain = $companyLower + "\"
#Microsoft O365 Email Domain
$global:o365Domain = "@" + $company + ".onmicrosoft.com" 
$global:o365MailDomain = "@" + $company + ".mail.onmicrosoft.com"
#Global Address Book Settings
$global:galSetting = "CN=Default Global Address List,CN=All Global Address Lists,CN=Address Lists Container,CN=$company,CN=Microsoft Exchange,CN=Services,CN=Configuration,DC=$companyLower,DC=com"
#Sets the AD Connect Server Name & Module Path
$global:adServer = "IM-PA-AD01"
$global:adSyncPath = "C:\Program Files\Microsoft Azure AD Sync\Bin\ADSync"
$global:adConnectServer = "IM-PA-OPS02"
#AD OU Setting for Users
$global:ouCorpUsers = "OU=Users,OU=$company,DC=$companyLower,DC=com"

#############################################################
#                                                           
#                       FUNCTIONS                           
#                                                           
#############################################################

###########################   Sets the Script Settings    ###################################
#Sets the Script Settings
Function Script-Settings
{
	[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
	Get-DialogWindow
	Get-AdminCredentials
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

###########################   Info Gathering of Script Runner    ###################################
#Creates Your User Info
Function Get-YourUserInfo
{
	#Input section for Username
	$global:yourUserName = $env:UserName
	$global:yourFullName = Get-YourFullName
	$global:yourEmailAddress = $yourUserName + $companyEmailDomain
	$global:yourCorpUserName = $companyDomain + $yourUserName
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
#Gets the Admin Credentials in order to connect to IM-PA-OPS02 
Function Get-AdminCredentials
{
	$global:adminUserName = [Microsoft.VisualBasic.Interaction]::InputBox("Enter the User Name used by the Admin Account", "Admin Acct Name", $null)
	$global:adminCorpUserName = $companyDomain + $adminUserName
	$adminPasswordSecure = Get-YourPasswordSecure
	$global:adminUserCredential = New-Object System.Management.Automation.PSCredential -ArgumentList $adminCorpUserName, $adminPasswordSecure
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
		$global:envDomain = $companyDomain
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
	if (-Not([string]::IsNullOrWhiteSpace($adminUserName)))
	{
			$passwordLabel.Text = "$yourFullName, please enter your password for the $adminUserName aacount"
	}
	if ([string]::IsNullOrWhiteSpace($adminUserName))
	{
		$passwordLabel.Text = "$yourFullName, please enter your password for the $passwordText."
	}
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

###########################      Creates the Selection Window       ###################################
#Creates the OK Button for the Selection List Dialog Window
Function Get-OKButton
{
	$okButton = New-Object System.Windows.Forms.Button
	$okButton.Location = New-Object System.Drawing.Point(225,175)
	$okButton.Size = New-Object System.Drawing.Size(75,23)
	$okButton.Text = "OK"
	$okButton.DialogResult = [System.Windows.Forms.DialogResult]::OK
	Return $okButton
}
#Creates the Cancel Button for the Selection List Dialog Window
Function Get-CancelButton
{
	$cancelButton = New-Object System.Windows.Forms.Button
	$cancelButton.Location = New-Object System.Drawing.Point(300,175)
	$cancelButton.Size = New-Object System.Drawing.Size(75,23)
	$cancelButton.Text = "Cancel"
	$cancelButton.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
	Return $cancelButton
}
#Creates the Label within the Selection List Dialog Window
Function Get-ListBox($listBoxText)
{
	$listBox = New-Object System.Windows.Forms.Label
	$listBox.Location = New-Object System.Drawing.Point(15,25)
	$listBox.Size = New-Object System.Drawing.Size(370,35)
	$listBox.Text = $listBoxText
	Return $listBox
}
#Creates the Selection Area for the List Dialog Window
Function Get-ListBoxItems($listBoxArray)
{
	$listBoxItems = New-Object System.Windows.Forms.Listbox
	$listBoxItems.Location = New-Object System.Drawing.Point(15,60)
	$listBoxItems.Size = New-Object System.Drawing.Size(340,25)
	$listBoxItems.SelectionMode = 'MultiExtended'
	#Goes through the List Array to Create the Selection List
	foreach ($listBoxItem in $listBoxArray)
	{
		$listBoxItems.Items.Add($listBoxItem) | Out-Null
	}
	$listBoxItems.Height = 115
	Return $listBoxItems
}
#Creates the Selection List Dialog Window
Function Get-SelectionWindow($titleBarText,$listBoxText,$listBoxArray)
{
	Get-DialogWindow
	$selectionWindow = New-Object System.Windows.Forms.Form
	$selectionWindow.Text = $titleBarText
	$selectionWindow.Size = New-Object System.Drawing.Size(400,250)
	$selectionWindow.StartPosition = 'CenterScreen'
	$global:okButton = Get-OKButton
	$selectionWindow.AcceptButton = $okButton
	$selectionWindow.Controls.Add($okButton)
	$global:cancelButton = Get-CancelButton
	$selectionWindow.CancelButton = $cancelButton
	$selectionWindow.Controls.Add($cancelButton)
	$global:listBox = Get-ListBox $listBoxText
	$selectionWindow.Controls.Add($listBox)
	$global:listBoxItems = Get-ListBoxItems $listBoxArray
	$selectionWindow.Controls.Add($listBoxItems)
	$selectionWindow.Topmost = $true
	$result = $selectionWindow.ShowDialog()
	if ($result -eq [System.Windows.Forms.DialogResult]::OK)
	{
		$global:selection = $listBoxItems.Text
	}
	if ($result -eq [System.Windows.Forms.DialogResult]::Cancel)
	{
		$selection = "Cancel"
	}
	Return $selection
}

###########################      Different Connections to O365        ###################################
#Session to Exchange Online with MFA
Function Get-ExchangeOnline
{
	$MFAExchangeModule = ((Get-ChildItem -Path $($env:LOCALAPPDATA+"\Apps\2.0\") -Filter CreateExoPSSession.ps1 -Recurse ).FullName | Select-Object -Last 1)
	#Importing Exchange MFA Module
	. "$MFAExchangeModule"
	Set-Clipboard -Value "$env:UserName@instamed.com"
	Connect-EXOPSSession -WarningAction SilentlyContinue | Out-Null
}
#Session to Connect to MSOnline
Function Get-MSOnline
{
	Install-Module MSOnline -Force
	Set-Clipboard -Value "$env:UserName@instamed.com"
	Connect-MsolService | Out-Null
}
#Session to Connect to Azure AD
Function Get-AzureAD
{
	Install-Module AzureAD -Force
	Set-Clipboard -Value "$env:UserName@instamed.com"
	Connect-AzureAD | Out-Null
}

###########################      Forcing a Sync with AD Connect       ###################################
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
#Connects to Microsoft Online and Runs the AD Connect Sync
Function ForceSync-ADConnect
{
	Get-MSOnline
	Run-ADConnectSync
}

######################   Adding User to Requested Items on the UAF   ##############################
#Creating the Array for the Distro Lists
Function Get-UAFDistroList
{
	[System.Collections.ArrayList]$global:distroList = @()
	Set-Location -Path $filePath
	$distros = Get-Content -Path $distroListPath
	foreach ($dl in $distros)
	{
		$distroList.Add($dl) | Out-Null
	}
	Return $distroList
}
#Creates the Shared Mailbox List from UAF Distro List
Function Get-UAFSharedMailbox
{
	[System.Collections.ArrayList]$global:sharedMailbox = @()
	Set-Location -Path $filePath
	foreach ($sm in Get-Content -Path .\Lists\Shared_Mailboxes.txt)
	{
		$sharedMailbox.Add($sm) | Out-Null 
	}
	Return $sharedMailbox
}
#Creates the Local AD Distro List from UAF Distro List
Function Get-UAFADDistroList
{
	[System.Collections.ArrayList]$global:adDistroList = @()
	Set-Location -Path $filePath
	foreach ($adl in Get-Content -Path .\Lists\AD_Distro_List.txt)
	{
		$adDistroList.Add($adl) | Out-Null 
	}
	Return $adDistroList
}
#Creates the Exchange Online Distro List from UAF Distro List
Function Get-UAFEXODistroList
{
	[System.Collections.ArrayList]$global:exoDistroList = @()
	Set-Location -Path $filePath
	foreach ($exo in Get-Content -Path .\Lists\ExO_Distro_List.txt)
	{
		$exoDistroList.Add($exo) | Out-Null 
	}
	Return $exoDistroList
}
#Gives the New User Access Rights to the Shared Mailbox
Function Get-SharedMailboxAccess ($distro,$fullName)
{
	Add-MailboxPermission -Identity $distro -User $fullName -AccessRights FullAccess -InheritanceType All
}
#Adds the New User to the Active Directory Distribution List
Function Get-ADDistroListMember ($distro,$userName)
{
	Add-ADGroupMember $distro $userName
}
#Adds the New User to the Exchange Online Distribution List
Function Get-ExODistroListMember ($distro,$emailAddress)
{
	Add-DistributionGroupMember -Identity $distro -Member $emailAddress
}
#Creates All the Lists for the UAF Group Member List
Function Get-UAFLists
{
	$global:distroList = Get-UAFDistroList
	$global:sharedMailbox = Get-UAFSharedMailbox
	$global:adDistroList = Get-UAFADDistroList
	$global:exoDistroList = Get-UAFEXODistroList
}

##############################   Gets the Info to Finish New User Creation  ############################
#Creates New User Full Name
Function Get-NewUserFullName($userName)
{
	$global:fullName = Invoke-Command -ComputerName $adServer -ScriptBlock {(Get-ADUser $using:userName).Name}
	$global:userInitials = Invoke-Command -ComputerName $adServer -Credential $yourUserCredential -ScriptBlock {((Get-ADUser $using:userName).GivenName.ToLower())[0] + ((Get-ADUser $userName).Surname.ToLower())[0]}
	$global:identity = Invoke-Command -ComputerName $adServer -Credential $yourUserCredential -ScriptBlock {(Get-ADUser $using:userName).DistinguishedName}
	Return $fullName
}
#Creates the First Day of a New User as part of their Password
Function Get-NewUserFirstDay
{
	$month = [Microsoft.VisualBasic.Interaction]::InputBox("Enter the two-digit Month of the Starting Date for $fullName", "Starting Month", $null)
	$day = [Microsoft.VisualBasic.Interaction]::InputBox("Enter the two-digit Day of the Starting Date for $fullName", "Starting Day", $null)
	#This creates the First Day for the New User
	$global:firstDay = $month + $day
	Return $firstDay
}
#This creates the Email, Proxy & Target Addresses for the New User
Function Get-EmailAddresses
{
	$global:emailAddress = $userName + $companyEmailDomain
	$global:proxyAddress = $userName + $o365Domain
	$global:targetAddress = $userName + $o365MailDomain
	$global:smtpEmail = "SMTP:" + $emailAddress
	$global:smtpProxy = "smtp:" + $proxyAddress
	$global:smtpTarget = "smtp:" + $targetAddress
	$global:smtpTargetPrimary = "SMTP:" + $targetAddress
}
#Gets the JPMC SID to be added to Extention Attribute 10
Function Get-NewUserSID
{
	$global:newUserSID = [Microsoft.VisualBasic.Interaction]::InputBox("Enter the JPMC SID for $fullName", "JPMC SID", $null)
	Return $newUserSID
}
#Gets the Department of the New User from Info Entered through AD Manager
Function Get-Department
{
	$global:department = Invoke-Command -ComputerName $adServer -Credential $yourUserCredential -ScriptBlock {(Get-ADUser $using:userName -Properties *).Department}
	Return $department
}
#Gets the Title for the New User based on the Department
Function Get-NewUserTitle($department)
{
	Set-Location -Path $filePath
	$titleBarText = "Title"
	$listBoxText = "Select the Title for $fullName"
	if ($department -eq "Acct Mgmt" -Or $department -eq "Acct Mgmt Payer" -Or $department -eq "Acct Mgmt Provider Tier 1" -Or $department -eq "Acct Mgmt Provider Tier 2&3")
	{
		$listBoxArray = Get-Content -Path .\Titles\acctMgmtTitles.txt
	}
	if ($department -eq "Application Operations")
	{
		$listBoxArray = Get-Content -Path .\Titles\appOpsTitles.txt
	}
	if ($department -eq "Bus Dev" -Or $department -eq "Bus Dev Bus Mgmt" -Or $department -eq "Bus Dev Provider" -Or $department -eq "Bus Dev Provider T1" -Or $department -eq "Bus Dev Provider T2" -Or $department -eq "Bus Dev Provider T3" -Or $department -eq "Business Development Payer")
	{
		$listBoxArray = Get-Content -Path .\Titles\busDevTitles.txt
	}
	if ($department -eq "Compliance & Security")
	{
		$listBoxArray =  Get-Content -Path .\Titles\comSecTitles.txt
	}
	if($department -eq "Contracting" -Or $department -eq "Network Development")
	{
		$listBoxArray =  Get-Content -Path .\Titles\contractTitles.txt
	}
	if ($department -eq "Corporate" -Or $department -eq "Finance & Accounting" -Or $department -eq "HR & Administration")
	{
		$listBoxArray = Get-Content -Path .\Titles\corpTitles.txt
	}
	if ($department -eq "Customer Service" -Or $department -eq "Technical Excellence")
	{
		$listBoxArray =Get-Content -Path .\Titles\custServTitles.txt
	}
	if ($department -eq "Information Systems" -Or $department -eq "IT Infrastructure" -Or $department -eq "IT Operations")
	{
		$listBoxArray = Get-Content -Path .\Titles\itTitles.txt
	}
	if ($department -eq "Marketing")
	{
		$listBoxArray = Get-Content -Path .\Titles\marketingTitles.txt
	}
	if ($department -eq "Payment Settlement")
	{
		$listBoxArray = Get-Content -Path .\Titles\paySetTitles.txt
	}
	if ($department -eq "Product Development Soft Eng." -Or $department -eq "Product Development Test")
	{
		$listBoxArray = Get-Content -Path .\Titles\prodDevTitles.txt
	}
	if ($department -eq "Product Management")
	{
		$listBoxArray = Get-Content -Path .\Titles\prodMgmtTitles.txt
	}
	if ($department -eq "Professional Services")
	{
		$listBoxArray = Get-Content -Path .\Titles\profServTitles.txt
	}
	if ($department -eq "Service Management")
	{
		$listBoxArray = Get-Content -Path .\Titles\servMgmtTitles.txt
	}
	$global:title = Get-SelectionWindow $titleBarText $listBoxText $listBoxArray
	Return $title
}
#Sets the Description for the New User
Function Get-Description
{
	$global:title = Get-NewUserTitle $department
	$global:description = $title + " in " + $department
	Return $description
}
#Get The Security Group
Function Get-SecurityGroup($department)
{
	switch($department)
	{
		"Acct Mgmt"{$global:secGroup = "ChannelMgmt"; break}
		"Acct Mgmt Payer"{$global:secGroup = "ChannelMgmt"; break}
		"Acct Mgmt Provider Tier 1"{$global:secGroup = "ChannelMgmt"; break}
		"Acct Mgmt Provider Tier 2&3"{$global:secGroup = "ChannelMgmt"; break}
		"Application Operations"{$global:secGroup = "AppOps"; break}
		"Bus Dev"{$global:secGroup = "BusDev"; break}
		"Bus Dev Bus Mgmt"{$global:secGroup = "BusDev"; break}
		"Bus Dev Integration"{$global:secGroup = "BusDev"; break}
		"Bus Dev Provider"{$global:secGroup = "BusDev"; break}
		"Bus Dev Provider T1"{$global:secGroup = "BusDev"; break}
		"Bus Dev Provider T2"{$global:secGroup = "BusDev"; break}
		"Bus Dev Provider T3"{$global:secGroup = "BusDev"; break}
		"Business Development Payer"{$global:secGroup = "BusDev"; break}
		"Compliance & Security"{$global:secGroup = "CompSec"; break}
		"Contracting"{$global:secGroup = $department; break}
		"Corporate"{$global:secGroup = "Legal"; break}
		"Customer Service"{$global:secGroup = "CustomerService"; break}
		"Finance & Accounting"{$global:secGroup = "FinAcct"; break}
		"HR & Administration"{$global:secGroup = Get-HRAdminSecGroup; break}
		"Information Systems"{$global:secGroup = "IT"; break}
		"IT Infrastructure"{$global:secGroup = "IT"; break}
		"IT Operations"{$global:secGroup = "IT"; break}
		"Marketing"{$global:secGroup = $department; break}
		"Network Development"{$global:secGroup = "NRM"; break}
		"Payment Settlement"{$global:secGroup = "PaySet"; break}
		"Product Development Soft Eng."{$global:secGroup = "AppDev"; break}
		"Product Development Test"{$global:secGroup = "QA"; break}
		"Product Management"{$global:secGroup = "ProdMgmt"; break}
		"Professional Services"{$global:secGroup = "ProfServices"; break}
		"Service Management"{$global:secGroup = "ServiceMgmt"; break}
		"Technical Excellence"{$global:secGroup = "CustomerService"; break}
	}
	Return $secGroup
}
#Determines if User Works for HR or Admin & Facilities
Function Get-HRAdminSecGroup
{
	$titleBarText = "Department"
	$listBoxText = "Will $fullName be working Human Resources or in Administration & Facilities?"
	$listBoxArray = "","Administration and Facilities","","","Human Resources"
	$global:dept = Get-SelectionWindow $titleBarText $listBoxText $listBoxArray
	if($dept -eq "Administration and Facilities")
	{
		$global:secGroup = "AdminFac"
	}
	if ($dept -eq "Human Resources")
	{
		$global:secGroup = "HR"
	}
	Return $secGroup
}
#Gets the New Users Department Level
Function Get-DepartmentLevel
{
	$titleBarText = "Dept Level"
	$listBoxText = "Select the Department Level for $fullName"
	$listBoxArray = "","Assoc","","","Mgmt"
	$global:level = Get-SelectionWindow $titleBarText $listBoxText $listBoxArray
	Return $level
}
#Sets Department Level for the New User
Function Get-SecGroupLevel
{
	$global:secGroup = Get-SecurityGroup $department
	$global:level = Get-DepartmentLevel
	$global:secGroupLevel = $secGroup + $level
	Return $secGroupLevel
}
#Function to Run All the New User Needed Info
Function Get-NewUserInfo($userName)
{
	$global:fullName = Get-NewUserFullName $userName
c	$global:department = Get-Department
	$global:description = Get-Description
	$global:secGroupLevel = Get-SecGroupLevel
	Get-EmailAddresses
	$global:password = $firstDay + $userInitials + "Insta"
}
#Setting Attributes Gathered from the Script Remotely using IM-PA-AD01
Function Set-NewUserInfoRemotely
{
	Invoke-Command -ComputerName $adServer -ScriptBlock {Set-ADUser $using:userName -Description $using:description}
	Start-Sleep -Seconds 5
	#Adding the New User to their Departmental Security Group Level
	Invoke-Command -ComputerName $adServer -Credential $yourUserCredential -ScriptBlock {Add-ADGroupMember $using:secGroupLevel $using:userName}
	#Sets the Password for the New User's Account
	Invoke-Command -ComputerName $adServer -Credential $yourUserCredential -ScriptBlock {Set-ADAccountPassword -Identity $using:identity -Reset -NewPassword (ConvertTo-SecureString -AsPlainText $using:password -Force)}
	Start-Sleep -Seconds 5
	#This sets the following attributes for the new users
	#mailNickname is used so that the account can be hidden from the GAL if needed
	Invoke-Command -ComputerName $adServer -Credential $yourUserCredential -ScriptBlock {Set-ADUser $using:userName -Replace @{mailNickname = $using:userName} -Verbose}
	Invoke-Command -ComputerName $adServer -Credential $yourUserCredential -ScriptBlock {Set-ADUser $using:userName -Add @{proxyAddresses = $using:proxyAddress} -Verbose}
	Invoke-Command -ComputerName $adServer -Credential $yourUserCredential -ScriptBlock {Set-ADUser $using:userName -Add @{proxyAddresses = $using:smtpTarget} -Verbose}
	Invoke-Command -ComputerName $adServer -Credential $yourUserCredential -ScriptBlock {Set-ADUser $using:userName -Add @{proxyAddresses = $using:smtpEmail} -Verbose}
	Invoke-Command -ComputerName $adServer -Credential $yourUserCredential -ScriptBlock {Set-ADUser $using:userName -Replace @{targetAddress = $using:smtpTargetPrimary} -Verbose}
	Invoke-Command -ComputerName $adServer -Credential $yourUserCredential -ScriptBlock {Set-ADUser $using:userName -Replace @{showInAddressBook = $using:galSetting} -Verbose}
	Invoke-Command -ComputerName $adServer -Credential $yourUserCredential -ScriptBlock {Set-ADUser $using:userName -Replace @{employeeID = $using:newUserSID} -Verbose}
}
#Setting Attributes Gathered from the Script Locally on the Script Runners Computer
Function Set-NewUserInfoLocally
{
	Set-ADUser $userName -Description $description
	Set-ADUser $userName -Replace @{mailNickname = $userName}
	Set-ADUser $userName -Add @{proxyAddresses = $proxyAddress}
	Set-ADUser $userName -Add @{proxyAddresses = $smtpTarget}
	Set-ADUser $userName -Add @{proxyAddresses = $smtpEmail}
	Set-ADUser $userName -Replace @{targetAddress = $smtpTargetPrimary}
	Set-ADUser $userName -Replace @{showInAddressBook = $galSetting}
	Start-Sleep -Seconds 20
}
	
#############################################################
#                                                           
#                  SCRIPT STARTS HERE                       
#                                                           
#############################################################

#Gets the Settings for the Script
Start-Script

#Run the Force Sync to AD Connect
#ForceSync-ADConnect

#Creates the UAF Lists
Get-UAFLists

#Creates the Info Needed for the User not Gathered in AD Manager 
Get-NewUserInfo $userName

#Applies the Information Gathered to the New User's Attributs in AD
Set-NewUserInfoLocally

#Resync with AD Connect
#Run-ADConnectSync

#Creates the Connection to Exchange Online
#Get-ExchangeOnline

#Cycles through the UAF Distro Groups and Adds the New User to each item Selected
for ($i = 1; $i -gt 0; $i++)
{
	#Selection Window for Distribution Lists
	$titleBarText = "Groups, Lists or Shared Mailbox"
	$listBoxText = "Select the Group, List or Shared Mailbox from the list for $fullName to join the Group or List, or to grant access to the Shared Mailbox."
	$listBoxArray = $distroList
	$global:distro = Get-SelectionWindow $titleBarText $listBoxText $listBoxArray
	if ($distro -ne "Cancel")
	{
		if($distro -eq "Tier 3 Provider")
		{
			$distroList.Remove($distro) | Out-Null
			$distro = "smb.partner"
			Get-ADDistroListMember $distro $userName
			$distro = $null
		}
		if($distro -eq "BDRProvider")
		{
			$distroList.Remove($distro) | Out-Null
			$distro = "SDRProvider"
		}
		if($distro -eq "Network Operation")
		{
			$distroList.Remove($distro) | Out-Null
			$distro = "Network Operations"
		}
		if ($distro -eq "T2/3 Account Management")
		{
			$distroList.Remove($distro) | Out-Null
			$distro = "smb.account.management"
			Get-ADDistroListMember $distro $userName
			$distro = "T3 Account Management"
			Get-ADDistroListMember $distro $userName
			$distro = $null
		}
		if ($distro -eq "T1 Account Management")
		{
			$distroList.Remove($distro) | Out-Null
			$distro = "enterprise.account.management"
			Get-ADDistroListMember $distro $userName
			$distroList.Remove($distro) | Out-Null
			$distro = $null
		}
		if ($distro -eq "enterprise.Account.management")
		{
			$distroList.Remove("T1 Account Management") | Out-Null
		}
		if($distro -eq "Tier 2 Provider")
		{
			$distroList.Remove($distro) | Out-Null
			$distro = "smb.provider"
			Get-ADDistroListMember $distro $userName
			$distro = $null
		}
		if (-Not([string]::IsNullOrWhiteSpace($distro)))
		{
			Compare-Object $distro $sharedMailbox -IncludeEqual | ForEach-Object {if ($_.SideIndicator -eq "=="){Get-SharedMailboxAccess $distro $fullName}}
			Compare-Object $distro $adDistroList -IncludeEqual | ForEach-Object {if ($_.SideIndicator -eq "=="){Get-ADDistroListMember $distro $userName}}
			Compare-Object $distro $exoDistroList -IncludeEqual | ForEach-Object {if ($_.SideIndicator -eq "=="){Get-ExODistroListMember $distro $emailAddress}}
			$distroList.Remove($distro) | Out-Null
		}
	}
	else {
		#Breaks the Loop
		$i = -3
	}
}

#Resync with AD Connect
Run-ADConnectSync







