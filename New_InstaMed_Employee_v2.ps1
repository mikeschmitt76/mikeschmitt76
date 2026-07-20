#############################################################
#                                                           
#                 BINDING THE PARAMETER                       
#                                                           
#############################################################
#Passing the Argument of %usersname% from AD Manager into the Script
[CmdletBinding()]
Param
(
	[Parameter(Mandatory=$true,Position=0)]
    [string]$global:userName
)
#Making sure that User Name is Passed Through and set as Global Variables
$global:userName = $userName

#############################################################
#                                                           
#                 STATIC VARIABLES                        
#                                                           
#############################################################

############################   Standard Variables   ###################################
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
#AD OU Setting for Users
$global:ouCorpUsers = "OU=Users,OU=$company,DC=$companyLower,DC=com"
#Gets the List of Dristro Lists
$global:filePath = "C:\Temp\PowerShell\User_Info\Scripts\UAF\Info"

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
}
Function Get-DialogWindow
{
	#This is for User Input Window
	Add-Type -AssemblyName Microsoft.VisualBasic
	#This is for a Selection List Window
	Add-Type -AssemblyName System.Windows.Forms
	Add-Type -AssemblyName System.Drawing
}
###########################   Info Gathering of Script Runner    ###################################
#Creates Your User Info
Function Get-YourUserInfo
{
    #Input section for Username
    $global:yourUserName = $env:UserName
    $global:yourEmailAddress = $yourUserName + $corpEmailDomain
    $global:yourAdminUserName = $yourUserName + “.admin”
    $yourFirstName,$yourLastName = $yourUserName | foreach split .
    $yourFirstName = $textInfo.ToTitleCase($yourFirstName.ToLower())
    $yourLastName = $textInfo.ToTitleCase($yourLastName.ToLower())
    $global:yourFullName = $yourFirstName + " " + $yourLastName
    $yourAdminUserCredential = Get-YourAdminCredentials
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

##############################   Gets the Info to Finish New User Creation  ############################
#Creates New User Full Name
Function Get-NewUserFullName($userName)
{
	$global:fullName = (Get-ADUser $userName).Name
	$global:userInitials = ((Get-ADUser $userName).GivenName.ToLower())[0] + ((Get-ADUser $userName).Surname.ToLower())[0]
	$global:identity = (Get-ADUser $userName).DistinguishedName
	Return $fullName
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
#Gets the Department of the New User from Info Entered through AD Manager
Function Get-Department
{
	$global:department = (Get-ADUser $userName -Properties *).Department
	Return $department
}
#Gets the Title for the New User based on the Department
Function Get-Title($department)
{
	Set-Location -Path $filePath
	$titleBarText = "Title"
	$listBoxText = "Select the Title for $fullName"
	if ($department -eq "Acct Mgmt" -Or $department -eq "Acct Mgmt Payer" -Or $department -eq "Acct Mgmt Provider Tier 1" -Or $department -eq "Acct Mgmt Provider Tier 2&3")
	{
		$listBoxArray = Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\acctMgmtTitles.txt"
	}
	if ($department -eq "Application Operations")
	{
		$listBoxArray = Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\appOpsTitles.txt"
	}
	if ($department -eq "Bus Dev" -Or $department -eq "Bus Dev Bus Mgmt" -Or $department -eq "Bus Dev Provider" -Or $department -eq "Bus Dev Provider T1" -Or $department -eq "Bus Dev Provider T2" -Or $department -eq "Bus Dev Provider T3" -Or $department -eq "Business Development Payer")
	{
		$listBoxArray = Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\busDevTitles.txt"
	}
	if ($department -eq "Compliance & Security")
	{
		$listBoxArray =  Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\comSecTitles.txt"
	}
	if($department -eq "Contracting" -Or $department -eq "Network Development")
	{
		$listBoxArray =  Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\contractTitles.txt"
	}
	if ($department -eq "Corporate" -Or $department -eq "Finance & Accounting" -Or $department -eq "HR & Administration")
	{
		$listBoxArray = Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\corpTitles.txt"
	}
	if ($department -eq "Customer Service" -Or $department -eq "Technical Excellence")
	{
		$listBoxArray =Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\custServTitles.txt"
	}
	if ($department -eq "Information Systems" -Or $department -eq "IT Infrastructure" -Or $department -eq "IT Operations")
	{
		$listBoxArray = Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\itTitles.txt"
	}
	if ($department -eq "Marketing")
	{
		$listBoxArray = Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\marketingTitles.txt"
	}
	if ($department -eq "Payment Settlement")
	{
		$listBoxArray = Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\paySetTitles.txt"
	}
	if ($department -eq "Product Development Soft Eng." -Or $department -eq "Product Development Test")
	{
		$listBoxArray = Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\prodDevTitles.txt"
	}
	if ($department -eq "Product Management")
	{
		$listBoxArray = Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\prodMgmtTitles.txt"
	}
	if ($department -eq "Professional Services")
	{
		$listBoxArray = Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\profServTitles.txt"
	}
	if ($department -eq "Service Management")
	{
		$listBoxArray = Get-Content -Path "C:\Users\mike.schmitt\Desktop\Scripts\Info\Titles\servMgmtTitles.txt"
	}
	$title = Get-SelectionWindow $titleBarText $listBoxText $listBoxArray
	Return $title
}
#Sets the Description for the New User
Function Get-Description
{
	$global:description = $title + " in " + $department
	Return $description
}
#Get The Security Group
Function Get-SecurityGroup($department)
{
	switch($department)
	{
		
		"Acct Mgmt Payer"{$global:secGroup = "ChannelMgmt"; break}
		"Acct Mgmt Provider Tier 1"{$global:secGroup = "ChannelMgmt"; break}
		"Acct Mgmt Provider Tier 2&3"{$global:secGroup = "ChannelMgmt"; break}
		"Administration and Facilities"{$global:secGroup = "AdminFac"; break}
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
		"HR" {$global:secGroup = "Human Resources"; break}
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
#Gets the New Users Department Level
Function Get-DepartmentLevel
{
	$global:level = (Get-ADUser -Identity $userName -Properties *).departmentNumber
	Get-ADUser -Identity $userName -Properties departmentNumber | Set-ADUser -Clear departmentNumber
	Return $level
}
#Sets Department Level for the New User
Function Get-SecGroupLevel($department)
{
	$global:secGroup = Get-SecurityGroup $department
	$global:level = Get-DepartmentLevel
	$global:secGroupLevel = $secGroup + $level
	Return $secGroupLevel
}

#Setting Attributes Gathered from the Script Locally on the Script Runners Computer
Function Set-NewUserInfo
{
	$global:userFullName = Get-NewUserFullName $userName
	$global:department = Get-Department
	$global:title = Get-Title $department
	$global:description = Get-Description 
	$global:secGroupLevel = Get-SecGroupLevel $department
	if($department -eq "Administration and Facilities" -or $department -eq "HR")
	{
		$global:department = "HR & Administration"
	}
	Get-EmailAddresses
	Set-ADUser $userName -Department $department -Title $title -Description $description
	Set-ADUser $userName -Replace @{mailNickname = $userName}
	Set-ADUser $userName -Add @{proxyAddresses = $proxyAddress}
	Set-ADUser $userName -Add @{proxyAddresses = $smtpTarget}
	Set-ADUser $userName -Add @{proxyAddresses = $smtpEmail}
	Set-ADUser $userName -Replace @{targetAddress = $smtpTargetPrimary}
	Set-ADUser $userName -Replace @{showInAddressBook = $galSetting}
	Add-ADGroupMember $SecGroupLevel $userName
	Start-Sleep -Seconds 20
}

######################   Adding User to Requested Items on the UAF   ##############################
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
Function Get-ExODistroList
{
	[System.Collections.ArrayList]$global:exoDistroList = @()
	Set-Location -Path $filePath
	foreach ($exo in Get-Content -Path .\Lists\xO_Distro_List.txt)
	{
		$exoDistroList.Add($exo) | Out-Null 
	}
	Return $exoDistroList
}
Function Get-SharedMailbox
{
	[System.Collections.ArrayList]$global:sharedMailbox = @()
	Set-Location -Path $filePath
	foreach ($smb in Get-Content -Path .\Lists\Shared_Mailboxes.txt)
	{
		$sharedMailbox.Add($smb) | Out-Null 
	}
	Return $sharedMailbox
}
#Gets the Attributes entered during the User Creation in AD Manager
Function Get-GroupfromAttributes
{
	$adDistroList = Get-UAFADDistroList
	$xoDistroList = Get-ExODistroList
	$sharedMailbox = Get-SharedMailbox
	[System.Collections.ArrayList]$global:distroList = @()
	for([int]$i = 1; $i -le 15; $i++)
	{
		$global:attribute = "extensionAttribute" + $i
		$global:attributeValue = (Get-ADUser -Identity $userName -Properties *).$attribute
		if (-Not([string]::IsNullOrWhiteSpace($attributeValue)))
		{
			$distroList.Add($attributeValue) | Out-Null
			Get-ADUser -Identity $userName -Properties $attribute | Set-ADUser -Clear $attribute
		}
	}
	Return $distroList
}
##################    Adding New User to Distro Lists & Shared Mailbox Rights    ###################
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

############################################################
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

#############################################################
#                                                           
#                  SCRIPT STARTS HERE                       
#                                                           
#############################################################
#Gets the Settings for the Script
Script-Settings

#Creates the Info Needed for the User not Gathered in AD Manager 
Set-NewUserInfoLocally $userName

#Creates the UAF Lists
$global:distroList = @()
$distroList = Get-GroupfromAttributes
#Cycles through the UAF Distro Groups and Adds the New User to each item Selected
foreach ($distro in $distroList)
{
	if($distro -eq "Tier 3 Provider")
	{
		$distro = "smb.partner"
	}
	if($distro -eq "BDRProvider")
	{
		$distro = "SDRProvider"
	}
	if ($distro -eq "T2/3 Account Management")
	{
		$distro = "smb.account.management"
		Add-ADGroupMember $distro $userName
		$distro = "T3 Account Management"
	}
	if ($distro -eq "T1 Account Management")
	{
		$distro = "enterprise.account.management"
	}
	if($distro -eq "Tier 2 Provider")
	{
		$distro = "smb.provider"
	}
	Compare-Object $distro $sharedMailbox -IncludeEqual | ForEach-Object {if ($_.SideIndicator -eq "=="){Get-SharedMailboxAccess $distro $fullName}}
	Compare-Object $distro $adDistroList -IncludeEqual | ForEach-Object {if ($_.SideIndicator -eq "=="){Get-ADDistroListMember $distro $userName}}
	Compare-Object $distro $exoDistroList -IncludeEqual | ForEach-Object {if ($_.SideIndicator -eq "=="){Get-ExODistroListMember $distro $emailAddress}}
}

