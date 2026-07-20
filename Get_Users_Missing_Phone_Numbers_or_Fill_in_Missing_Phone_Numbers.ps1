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
#Process Name Variable
$global:processName = "Excel"
#Setting the Input File Path
$global:inputFilePath = "C:\temp\PowerShell\Active_Directory\Input_Files\"
$global:inputFileName = "Office_Phone.txt"
$global:inputFile = $inputFilePath + $inputFileName
#Setting the Existing File Path
$global:inputFilePath = "C:\temp\PowerShell\Active_Directory\Input_Files\"
$global:inputFileName = "Office_Phone.txt"
$global:inputFile = $inputFilePath + $inputFileName
$global:existFilePath = "C:\temp\PowerShell\Active_Directory\Output_Files\CORP\"
$global:existFileName = "User_Phone_Numbers.xlsx"
$global:existFile = $existFilePath + $existFileName
#Setting the Output File Path and Name
$global:outputFilePath = $env:UserProfile + "\Desktop\"
$global:outputFileName = $date + "_Users_without_Phone_Number_listed.xlsx"
$global:outputFile = $outputFilePath + $outputFileName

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
	$global:beforeIDs = Get-ProcessBeforeID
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
		[void] $listBoxItems.Items.Add($listBoxItem)
	}
	$listBoxItems.Height = 115
	Return $listBoxItems
}
#Creates the Selection List Dialog Window
Function Get-SelectionWindow($titleBarText,$listBoxText,$listBoxArray)
{
	$selectionWindow = New-Object System.Windows.Forms.Form
	$selectionWindow.Text = $titleBarText
	$selectionWindow.Size = New-Object System.Drawing.Size(400,250)
	$selectionWindow.StartPosition = 'CenterScreen'
	$okButton = Get-OKButton
	$selectionWindow.AcceptButton = $okButton
	$selectionWindow.Controls.Add($okButton)
	$cancelButton = Get-CancelButton
	$selectionWindow.CancelButton = $cancelButton
	$selectionWindow.Controls.Add($cancelButton)
	$listBox = Get-ListBox $listBoxText
	$selectionWindow.Controls.Add($listBox)
	$listBoxItems = Get-ListBoxItems $listBoxArray
	$selectionWindow.Controls.Add($listBoxItems)
	$selectionWindow.Topmost = $true
	$result = $selectionWindow.ShowDialog()
	if ($result -eq [System.Windows.Forms.DialogResult]::OK)
	{
		$selection = $listBoxItems.Text
	}
	if ($result -eq [System.Windows.Forms.DialogResult]::Cancel)
	{
		$selection = "Cancel"
	}
	Return $selection
}
#Get the PIDs of the Currently Opened Process
Function Get-ProcessBeforeID
{
	$global:beforeIDs = 0
	#Checks to see if EXCEL is currently running and stores the info into a variable
	$processes = Get-Process
	foreach ($process in $processes) 
	{
		if ($process.ProcessName -eq $processName) 
		{
			#Captures the ID numbers for the current EXCEL session to be compared 
			$beforeProcesses = Get-Process -Name EXCEL
			$beforeIDs = $beforeProcesses.id
		}
	}
	Return $beforeIDs
}
#Gets All PIDs for the Process
Function Get-ProcessAfterID
{
	$global:afterIDs = 0
	$afterProcesses = Get-Process -Name $processName
	$afterIDs = $afterProcesses.id
	Return $afterIDs
}
#Compares and Closes the Hidden Processes Opened by PowerShell
Function Get-CloseHiddenProcess($beforeIDs,$afterIDs)
{
	$differentIDs = Compare-Object $beforeIDs $afterIDs
	foreach ($id in $differentIDs.InputObject) 
	{
		#If the variable for the ID numbers before the hidden session is 0, this prevent the closing of the process with the ID of 0
		if ($id -ne 0) 
		{
			Get-Process -ID $id | Stop-Process -Force -Verbose
		}
	}
}
#Closes All Active Processes for a particual process
Function Get-CloseAllActiveProcess($processName)
{
	Get-Process -Name $processName | Stop-Process -Force -Verbose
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
#Creates the User List with Account and Office Phone to be added to Local AD
Function Get-AddPhoneUserList($WorkSheet)
{
	for ($i = $WorkSheet.usedrange.rows.count; $i -gt 1; $i--)
	{ 
		$mitelNumber = $WorkSheet.Range("C$i").Text
		$numberToEnter = $WorkSheet.Range("D$i").Text
		$NumberOne = $numberToEnter.SubString(4)
		$NumberTwo = $mitelNumber.SubString(8)
		if ($NumberOne -eq $NumberTwo)
		{
			$userObj = New-Object System.Object
			$userObj = @{
				account = $WorkSheet.Range("B$i").Text
				officePhone = $numberToEnter
			}
			#$WorkSheet.Cells.Item($i, $i).EntireRow.Delete()
			$userList += $userObj
		}
	}
	
}
#Compares the Data and Inserts Phone Number in to Ptofile
Function Add-PhoneNumbers($userList)
{
	foreach ($user in $userList)
	{
		Get-ADUser $user.account -Properties * | Out-Null
		Set-ADUser $user.account -OfficePhone $user.officePhone
		Set-ADUser $user.account -Replace @{telephoneNUmber = $user.officePhone} -Verbose
	}
}
#Gets the Users
Function Get-UserPhoneNumber
{
	[System.Collections.ArrayList]$global:officePhone = @()
	$phoneNumbers = Get-Content -Path $inputFile
	foreach ($number in $phoneNumbers)
	{
		$officePhone.Add($number) | Out-Null
	}
	Return $officePhone
}
#Pulls the list of users
Function Get-UserWithoutPhoneNumbers
{
	[System.Collections.ArrayList]$users = @()
	Get-ADUser -Properties * -SearchBase $ouCorpUsers -Filter {(Company -eq "InstaMed") -AND  (Enabled -eq $true)} | Sort DisplayName | Where {([string]::IsNullOrWhiteSpace($_.OfficePhone)) -OR ([string]::IsNullOrWhiteSpace($_.telephoneNumber))} | ForEach-Object {$users.Add($_) | Out-Null}
	Return $users
}
#Control to Check the Cert Store Output
Function Get-FindorReplace
{
	Try
	{
		$titleBarText = "Adding or Gathering"
		$listBoxText = "Is this script being used to Gather users with missing phone number - OR - Is this script being used to Add the phone numbers to the user's properties?"
		$listBoxArray = "","Gather Information","","Adding Information",""
		$global:infoType = Get-SelectionWindow $titleBarText $listBoxText $listBoxArray
	}
	Catch [System.Exception]
	{
		Write-Host -f Red "Error:"$_.Exception.Message 
	}
	Return $infoType
}
#Session to Exchange Online with MFA
Function Get-ExchangeOnline
{
	$MFAExchangeModule = ((Get-ChildItem -Path $($env:LOCALAPPDATA+"\Apps\2.0\") -Filter CreateExoPSSession.ps1 -Recurse ).FullName | Select-Object -Last 1)
	#Importing Exchange MFA Module
	. "$MFAExchangeModule"
	Connect-EXOPSSession -WarningAction SilentlyContinue | Out-Null
}
#Session to Connect to MSOnline
Function Get-MSOnline
{
	Install-Module MSOnline -Force
	Connect-MsolService | Out-Null
}
#Session to Connect to Azure AD
Function Get-AzureAD
{
	Install-Module AzureAD -Force
	Connect-AzureAD | Out-Null
}
#Creates Conncetion to O365 Services - AzureAD, Exchange & MSOnline
Function ConnectO365
{
	Get-AzureAD
	Get-MSOnline
	Get-ExchangeOnline
	Import-Module RemoteAD_PA -Force
}

#############################################################
#                                                           #
#                  SCRIPT STARTS HERE                       #
#                                                           #
#############################################################

#Set the Settings for the SCRIPT
Script-Settings

#Gathering Your User Information
Get-YourUserInfo

#Dertermine if you are Gather Info or Putting Info into Local AD
$global:infoType = Get-FindorReplace

#If pulling User Info, this will be used
if ($infoType -eq "Gathering Information")
{
	#Gets the Excel WorkSheet
	$global:WorkSheet = Get-WorkSheet
	#Get all of the AD Users
	$global:users = Get-UserWithoutPhoneNumbers
	#ForEach Loop to Fill-In the WorkSheet
	$row = 2
	foreach ($user in $users)
	{
		$Worksheet.Cells.Item($row,1) = $user.DisplayName
		$Worksheet.Cells.Item($row,2) = $user.SAMAccountName
		$Worksheet.Cells.Item($row,3) = $user.OficePhone
		$WorkSheet.Cells.Item($row,4) = $user.telephoneNumber
		$row++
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
}
if ($infoType -eq "Adding Information")
{
	$objExcel = New-Object -ComObject Excel.Application
	$objExcel.Visible = $false
	$WorkBook = $objExcel.Workbooks.Open($existFile)
	$WorkSheet = $WorkBook.WorkSheets.Item(1)
	#Get the List of Numbers
	$global:officePhone = Get-UserPhoneNumber
	foreach ($phone in $officePhone)
	{
		$code = $phone.SubString(3,3)
		$code = $code + "-"
		$deskPhone = $phone.SubString(8)
		$workPhone = $code + $deskPhone
		$WorkSheet.Cells.Item($row,4) = $workPhone
		$row++
	}
	#Get the Array List of Users with Account and Phone Number for the User
	[System.Collections.ArrayList]$global:userList = Get-AddPhoneUserList
	Add-PhoneNumbers $userList
	#Closes and Re-Opens the Workbook To get the Row Count
	$WorkBook.Close($True)
}

#Kills any hung Excel Processes 
$afterIDs = Get-ProcessAfterID
Get-CloseHiddenProcess $beforeIDs $afterIDs








