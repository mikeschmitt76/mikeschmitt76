#Script Static Variables
$itEmail = "it.helpdesk@instamed.com"
$Recipient = "support.mailbox@instamed.com"
$AustinEmail = "austin.wirta@instamed.com"
$LizEmail = "elizabeth.nyce@instamed.com"
$RobEmail = "rob.fox@instamed.com"
$outputPathSupportMailbox = "C:\temp\PowerShell\Support_Mailbox\Output_Files\"
$messageFileName = "message.html"
$messageFile = $outputPathSupportMailbox + $messageFileName
$textInfo = (Get-Culture).TextInfo
$today = (Get-Date).DayOfWeek
$yesterday = (Get-Date).AddDays(-1).DayOfWeek
$timeOfDay = "Morning", "Afternoon", "Evening"
$outlook = "C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE"

#Adding Assembly Items for Pop-up Dialog Window Creation
Function Get-DialogWindow
{
	#This is for User Input Window
	Add-Type -AssemblyName Microsoft.VisualBasic
	#This is for a Selection List Window
	Add-Type -AssemblyName System.Windows.Forms
	Add-Type -AssemblyName System.Drawing
}
#Creates Your Full Name
Function Get-YourFullName($yourUserName)
{
	#Text Formatting
	$global:textInfo = (Get-Culture).TextInfo
	$global:yourFirstName,$global:yourLastName = $yourUserName | foreach split .
	$yourFirstName = $textInfo.ToTitleCase($yourFirstName.ToLower())
	$yourLastName = $textInfo.ToTitleCase($yourLastName.ToLower())
	$yourFullName = $yourFirstName + " " + $yourLastName
	Return $yourFullName
}
#Creates Email Address based off the User Name
Function Get-YourEmailAddress
{
	$global:yourUserName = $env:UserName
	$global:yourFullName = Get-YourFullName $yourUserName
	$yourEmailAddress = $yourUserName + "@instamed.com"
	Return $yourEmailAddress
}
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
	$passwordLabel.Text = "$yourFullName, please enter your password below."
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
Function Get-PasswordWindow($yourFullName)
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
	$passwordLabel = Get-PasswordLabel $yourFullName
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
#Converts Password to Secure String
Function Get-YourPasswordSecure($yourFullName)
{
	$global:yourPassword = Get-PasswordWindow $yourFullName
	$global:yourPasswordSecure = $yourPassword | ConvertTo-SecureString -AsPlainText -Force
	Return $yourPasswordSecure
}

#####-----------Environment Related Items--------------####
#Domain Environment of the Servers
Function Get-EnvServers
{
	$global:envServers = $env:ComputerName
	$envServers = $envServers.SubString(3,3)
	if ($envServers -eq "QA-")
	{
		$envServers = "QA"
	}
	if ($envServers -eq "PA-")
	{
		$envServers = "PA"
	}
	if ($envServers -eq "NB-")
	{
		$envServers = "NB"
	}
	Return $envServers
}
#Matches the Domain to the Environment of the Servers
Function Get-EnvDomain
{
	$global:envDomain = Get-EnvServers
	if ($envDomain -eq "PA" -Or $envDomain -eq "NB" -Or $envDomain -eq "PRD" -Or $envDomain -eq "DRP")
	{
		$envDomain = "instamed\"
	}
	if ($envDomain -eq "STG" -Or $envDomain -eq "DRS")
	{
		$envDomain = "STG\"
	}
	if ($envDomain -eq "QA" -Or $envDomain -eq "UAT")
	{
		$envDomain = "UAT\"
	}
	if ($envDomain -eq "DEV")
	{
		$envDomain = "instamed-dev\"
	}
	if ($envDomain -eq "PoC")
	{
		$envDomain = "instamedpoc\"
	}
	Return $envDomain
}
#Sets the SearchBase for InstaMed Users, Servers & WorkStations
Function Get-EnvOULocations($ouType)
{
	$global:envName = $env:ComputerName
	$envName = $envName.SubString(3,3)
	if($envName -like "PA*" -Or $envName -like "NB*" -Or $envName -like "COR*")
	{
		$global:ouEnvServers = "OU=Servers,DC=instamed,DC=com"
		$global:ouEnvUsers = "OU=Users,OU=instamed,DC=instamed,DC=com"
		$global:ouEnvComputers = "OU=workstation,OU=instamed,DC=instamed,DC=com"
	}
	if($envName -like "QA*")
	{
		$global:ouEnvServers = "OU=QA,DC=uat,DC=instamed,DC=local"
		$global:ouEnvUsers = "OU=InstaMed,OU=General Users,DC=uat,DC=instamed,DC=local"
	}
	if($envName -eq "UAT")
	{
		$global:ouEnvServers = "OU=UAT,DC=uat,DC=instamed,DC=local"
		$global:ouEnvUsers = "OU=InstaMed,OU=General Users,DC=uat,DC=instamed,DC=local"
	}
		if($envName -eq "DEV")
	{
		$global:ouEnvServers = "OU=DEV 2.0,DC=instamed-dev,DC=com"
		$global:ouEnvUsers = "OU=InstaMed Users,DC=instamed-dev,DC=com"
	}
		if($envName -eq "PRD")
	{
		$global:ouEnvServers = "OU=PRD,OU=Servers,DC=instamed,DC=net"
		$global:ouEnvUsers = "OU=Instamed Users,DC=instamed,DC=net"
	}
		if($envName -eq "DRP")
	{
		$global:ouEnvServers = "OU=DRP,OU=Servers,DC=instamed,DC=net"
		$global:ouEnvUsers = "OU=Instamed Users,DC=instamed,DC=net"
	}
		if($envName -eq "STG")
	{
		$global:ouEnvServers = "OU=STG,OU=Servers,DC=stg,DC=instamed,DC=local"
		$global:ouEnvUsers = "OU=Instamed Users,DC=stg,DC=instamed,DC=local"
	}
		if($envName -eq "DRS")
	{
		$global:ouEnvServers = "OU=DRS,OU=Servers,DC=stg,DC=instamed,DC=local"
		$global:ouEnvUsers = "OU=Instamed Users,DC=stg,DC=instamed,DC=local"
	}
	if($ouType -eq "Servers")
	{
		Return $ouEnvServers
	}
	if($ouType -eq "Users")
	{
		Return $ouEnvUsers
	}
	if($ouType -eq "Workstations" -Or $ouType -eq "Computers")
	{
		Return $ouEnvComputers
	}
}
#Environment User Name
Function Get-EnvUserName($yourUserName)
{
	$global:envDomain = Get-EnvDomain
	$global:envUserName = $envDomain + $yourUserName
	Return $envUserName
}
#Creates User Credentials for the Environment
Function Get-EnvUserCredential
{
	#TLS Version 1.2
	[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
	$global:yourUserName = Get-YourUserName
	$global:envUserName = Get-EnvUserName $yourUserName
	$global:yourPasswordSecure = Get-YourPasswordSecure $YourFullName
	$global:envUserCredential = New-Object System.Management.Automation.PSCredential -ArgumentList $envUserName, $yourPasswordSecure
	$global:o365UserCredential = New-Object System.Management.Automation.PSCredential -ArgumentList $yourEmailAddress, $yourPasswordSecure
	Return $envUserCredential
}
#Getting Uour User Information
Function Get-YourUserInfo
{
	#TLS Version 1.2
	[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
	$global:yourEmailAddress = Get-YourEmailAddress
	$global:envUserName = Get-EnvUserName $yourUserName
}
#Session to Exchange Online with MFA
Function Get-ExchangeOnline
{
	$MFAExchangeModule = ((Get-ChildItem -Path $($env:LOCALAPPDATA+"\Apps\2.0\") -Filter CreateExoPSSession.ps1 -Recurse ).FullName | Select-Object -Last 1)
	#Importing Exchange MFA Module
	. "$MFAExchangeModule"
	Connect-EXOPSSession -WarningAction SilentlyContinue | Out-Null
}
#Support.Mailbox Received Emails
Function Get-SupportMailboxEmails ($startDate, $endDate)
{
	$emailTrace = Get-MessageTrace -RecipientAddress "support.mailbox@instamed.com" -StartDate $startDate -EndDate $endDate | Sort Received | Select Received,SenderAddress,Subject,Status,MessageTraceId
	[System.Collections.ArrayList]$emails = @()
	foreach ($et in $emailTrace)
	{
		if ($et.SenderAddress -ne "support@instamed.com")
		{
			$emails.Add($et) | Out-Null
		}
	}
	Return $emails
}
#Installs the Excel Module
Function Get-InstallExcelModule
{
	Install-Module ImportExcel -Force 
}
#Opens Excel
Function Get-ExcelOpen
{
	$Excel = New-Object -ComObject Excel.Application
	$Excel.Visible = $false
	Return $Excel
}
##########################  The Script Starts Here  #######################
#Gathering Your User Information
Get-YourUserInfo
$yourPasswordSecure = Get-YourPasswordSecure $yourFullName

#Connecting to Exchange Online with MFA
Get-ExchangeOnline


$results = @(); $mobileDevice = @()
$mailboxUsers = Get-Mailbox -ResultSize Unlimited
foreach($mbUser in $mailboxUsers)
{
	$mobileDevices = Get-MobileDevice -Mailbox $mbUser.UserPrincipalName | Where {($_.DeviceOS -like "*iOS*") -AND ($_.FirstSyncTime -lt (Get-Date).AddDays(-550))} | Sort FirstSyncTime -Descending
    foreach($mobileDevice in $mobileDevices)
    {
        #Write-Output "Getting info about a device for $displayName"
		$properties = @{
			Name = $user.name
			UPN = $UPN
			DisplayName = $displayName
			FriendlyName = $mobileDevice.FriendlyName
			ClientType = $mobileDevice.ClientType
			ClientVersion = $mobileDevice.ClientVersion
			DeviceId = $mobileDevice.DeviceId
			DeviceMobileOperator = $mobileDevice.DeviceMobileOperator
			DeviceModel = $mobileDevice.DeviceModel
			DeviceOS = $mobileDevice.DeviceOS
			DeviceTelephoneNumber = $mobileDevice.DeviceTelephoneNumber
			DeviceType = $mobileDevice.DeviceType
			FirstSyncTime = $mobileDevice.FirstSyncTime
			UserDisplayName = $mobileDevice.UserDisplayName
		}
			$results += New-Object psobject -Property $properties
	}
}



 
$results | Select-Object Name,UPN,FriendlyName,DisplayName,ClientType,ClientVersion,DeviceId,DeviceMobileOperator,DeviceModel,DeviceOS,DeviceTelephoneNumber,DeviceType,FirstSyncTime,UserDisplayName | Sort FirstSyncTime -Descending | Out-GridView
 