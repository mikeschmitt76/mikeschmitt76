#############################################################
#                                                           #
#                   STATIC VARIABLES                        #
#                                                           #
#############################################################

#Company Information
$global:company = "InstaMed"
$global:companyLower = $company.ToLower()
$global:companyEmail = $companyLower + ".com"
#Microsoft O365 Email Domain
$global:o365Domain = ".onmicrosoft.com" 
$global:o365MailDomain = ".mail" + $o365Domain
#Global Address Book Settings
$galSetting = "CN=Default Global Address List,CN=All Global Address Lists,CN=Address Lists Container,CN=$company,CN=Microsoft Exchange,CN=Services,CN=Configuration,DC=$companyLower,DC=com"
#AD OU Setting for Users
$ouCorpUsers = "OU=Users,OU=$company,DC=$companyLower,DC=com"
#Gets the Date
$date = (Get-Date).ToString("yyyy-MM-dd")
#Setting the File Path and Name
$filePath = $env:UserProfile + "\Desktop\"
$fileName = $date + "_Users_without_Phone_Number_listed.xlsx"
$file = $filePath + $fileName

#############################################################
#                                                           #
#                       FUNCTIONS                           #
#                                                           #
#############################################################

#Sets the Script Settings
Function Script-Settings
{
	Get-DialogWindow
	Enable-PSRemoting -Force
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
#Creates Your User Info
Function Get-YourUserInfo
{
	#Input section for Username
	$global:yourUserName = $env:UserName
	$global:yourFullName = Get-YourFullName
	$global:yourEmailAddress = Get-YourEmailAddress
	$global:envServers = Get-EnvServers
	$global:envUserName = Get-EnvUserName
	Get-YourCredentials
}
#Creates Your Full Name
Function Get-YourFullName
{
	$textInfo = (Get-Culture).TextInfo
	$global:yourFirstName,$global:yourLastName = $yourUserName | foreach split .
	$yourFirstName = $textInfo.ToTitleCase($yourFirstName.ToLower())
	$yourLastName = $textInfo.ToTitleCase($yourLastName.ToLower())
	$yourFullName = $yourFirstName + " " + $yourLastName
	Return $yourFullName
}
#Creates Email Address based off the User Name
Function Get-YourEmailAddress
{
	$global:yourEmailAddress = $yourUserName + "@instamed.com"
	Return $yourEmailAddress
}
#Domain Environment of the Servers
Function Get-EnvServers
{
	$global:envServers = ($env:ComputerName).SubString(3,3)
	if ($envServers -like "QA*")
	{
		$envServers = "QA"
	}
	if ($envServers -like "PA*")
	{
		$envServers = "PA"
	}
	if ($envServers -like "NB*")
	{
		$envServers = "NB"
	}
	Return $envServers
}
#Matches the Domain to the Environment of the Servers
Function Get-EnvDomain
{
	$global:envDomain = $envServers
	if ($envDomain -eq "PA" -Or $envDomain -eq "NB")
	{
		$envDomain = $corpDomain
		$global:envPasswordText = "Corporate Domain"
	}
	if ($envDomain -eq "PRD" -Or $envDomain -eq "DRP")
	{
		$envDomain = $corpDomain
		$global:envPasswordText = "PRD/DRP Environment"
	}
	if ($envDomain -eq "STG" -Or $envDomain -eq "DRS")
	{
		$envDomain = "STG\"
		$global:envPasswordText = "STG/DRG Environment"
	}
	if ($envDomain -eq "QA" -Or $envDomain -eq "UAT")
	{
		$envDomain = "UAT\"
		$global:envPasswordText = "QA/UAT Environment"
	}
	if ($envDomain -eq "DEV")
	{
		$envDomain = "instamed-dev\"
		$global:envPasswordText = "DEV Environment"
	}
	if ($envDomain -eq "PoC")
	{
		$envDomain = "instamedpoc\"
		$global:envPasswordText = "PoC Domain"
	}
	Return $envDomain
}
#Environment User Name
Function Get-EnvUserName
{
	$global:envDomain = Get-EnvDomain
	$global:envUserName = $envDomain + $yourUserName
	Return $envUserName
}
#Converts Password to Secure String
Function Get-YourEnvPasswordSecure
{
	$global:yourPassword = Get-PasswordWindow
	$global:yourEnvPasswordSecure = $yourPassword | ConvertTo-SecureString -AsPlainText -Force
	Return $yourEnvPasswordSecure
}
#Creates Your Users Credentials for the Current Environment
Function Get-YourCredentials
{
	$global:yourEnvPasswordSecure = Get-YourEnvPasswordSecure
	$global:envUserCredential = New-Object System.Management.Automation.PSCredential -ArgumentList $envUserName, $yourEnvPasswordSecure
	if (-Not($envServers -eq "PA" -or $envServers -eq "NB"))
	{
		$global:corpUserName = $corpDomain + $yourUserName
		$global:envPasswordText = "Corporate Domain"
		$yourEnvPasswordSecure = Get-YourEnvPasswordSecure
		$global:corpUserCredential = New-Object System.Management.Automation.PSCredential -ArgumentList $corpUserName, $yourEnvPasswordSecure
	}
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
	$passwordLabel.Size = New-Object System.Drawing.Size(370,35)
	$passwordLabel.Text = "$yourFullName, please enter your password for the InstaMed $envPasswordText."
	Return $passwordLabel
}
#Creates the Masked Password Box
Function Get-PasswordBox
{
	$passwordBox = New-Object Windows.Forms.MaskedTextBox
	$passwordBox.Location = New-Object System.Drawing.Point(15,60)
	$passwordBox.Size = New-Object System.Drawing.Size(340,25)
	$passwordBox.PasswordChar = '*'
	Return $passwordBox
}
#Creates the Masked Password Input Window
Function Get-PasswordWindow
{
	Get-DialogWindow
	$passwordWindow = New-Object System.Windows.Forms.Form
	$passwordWindow.Text = "Password"
	$passwordWindow.Size = New-Object System.Drawing.Size(400,250)
	$passwordWindow.StartPosition = 'CenterScreen'
	$okButton = Get-OKButton
	$passwordWindow.AcceptButton = $okButton
	$passwordWindow.Controls.Add($okButton)
	$cancelButton = Get-CancelButton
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
#Pulls the list of users
Function Get-UserWithoutPhoneNumbers
{
	[System.Collections.ArrayList]$users = @()
	Get-ADUser -Properties * -SearchBase $ouCorpUsers -Filter {(Company -eq "InstaMed") -AND  (Enabled -eq $true)} | Sort DisplayName | Where {([string]::IsNullOrWhiteSpace($_.OfficePhone)) -OR ([string]::IsNullOrWhiteSpace($_.telephoneNumber))} | ForEach-Object {$users.Add($_) | Out-Null}
	Return $users
}
#Creates the Excel File
Function Get-WorkSheet
{
	$global:Excel = New-Object -ComObject Excel.Application
	$Excel.Visible = $false
	$global:WorkBook = $Excel.WorkBooks.Add()
	$global:WorkSheet = $Workbook.Worksheets.Item(1)
	$WorkSheet.Name = "Users with Phone Numbers Listed"
	$WorkSheet.Cells.Item(1,1) = "Display Name"
	$WorkSheet.Cells.Item(1,2) = "Account Name"
	$WorkSheet.Cells.Item(1,3) = "Office Phone"
	$workSheet.Cells.Item(1,4) = "Telephone Number"
	Return $WorkSheet
}

#############################################################
#                                                           #
#                  SCRIPT STARTS HERE                       #
#                                                           #
#############################################################

#Set the Settings for the SCRIPT
Script-Settings

#Gets the Excel WorkSheet
$global:WorkSheet = Get-WorkSheet

#Get all of the AD Users
$users = Get-UserWithoutPhoneNumbers

#ForEach Loop to Fill-In the WorkSheet
$row = 2
foreach ($user in $users)
{
	$Worksheet.Cells.Item($row,1) = $user.DisplayName
	$Worksheet.Cells.Item($row,2) = $user.SAMAccountName
	$Worksheet.Cells.Item($row,3) = $user.OficePhone
	$WorkSheet.Cells.Item($row,4) = $user.telephoneNumber
	$row++
	#$user |fl
}
#Auto fit the Columns
$usedRange = $Worksheet.UsedRange	
$usedRange.EntireColumn.AutoFit()

#Saves and Closes the Excel File
$Excel.DisplayAlerts = $false
$Workbook.SaveAs($file)
$Excel.DisplayAlerts = $false
$Workbook.Close
$Excel.DisplayAlerts = $false
$Excel.Quit()



	
