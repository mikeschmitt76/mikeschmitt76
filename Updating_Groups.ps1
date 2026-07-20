#############################################################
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
$global:filePath = "C:\PWSH_Files\Active_Directory\Input_Files\"
$global:outputPath = "C:\PWSH_Files\Active_Directory\Output_Files\CORP\"
$global:groupListFileName = "Group_List.txt"
$global:groupListFile = $filePath + $GroupListFileName
$global:groupList = Get-Content -Path $groupListFile
$groupList = $groupList | Select -Unique | Sort
#Sets the AD Connect Server Name & Module Path
$global:adServer = "IM-PA-AD01"
$global:adSyncPath = "C:\Program Files\Microsoft Azure AD Sync\Bin\ADSync"
$global:adConnectServer = "IM-PA-OPS02"
#AD OU Setting for Users
$global:ouCorpUsers = "OU=Users,OU=$company,DC=$companyLower,DC=com"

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
#Function to Start the Script
Function Start-Script
{
	Script-Settings
	Get-YourUserInfo
	Get-ExchangeOnline
	Get-MSOnline
}

###########################   Info Gathering of Script Runner    ###################################
#Creates Your User Info
Function Get-YourUserInfo
{
	#Input section for Username
	$global:yourUserName = $env:UserName
	$global:yourFullName = Get-YourFullName
	$global:yourEmailAddress = $yourUserName + $companyEmailDomain
	$global:yourAdminUserCredential = Get-YourAdminCredentials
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
Function Get-YourAdminPasswordSecure
{
	$global:yourAdminPassword = Get-PasswordWindow
	$global:yourAdminPasswordSecure = $yourAdminPassword | ConvertTo-SecureString -AsPlainText -Force
	Return $yourAdminPasswordSecure
}

###########################   Admin Account    ###################################
#Gets the Admin Credentials in order to connect to IM-PA-OPS02 
Function Get-YourAdminCredentials
{
	$global:yourAdminUserName = $yourUserName + ".admin"
	$global:yourAdminCorpUserName = $yourAdminUserName + $companyEmailDomain
	$yourAdminPasswordSecure = Get-YourAdminPasswordSecure
	$global:yourAdminUserCredential = New-Object System.Management.Automation.PSCredential -ArgumentList $yourAdminCorpUserName, $yourAdminPasswordSecure
	Return $yourAdminUserCredential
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
	$passwordLabel.Text = "$yourFullName, please enter your Admin password for the InstaMed Corporate Domain"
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
Function Get-MSOnline
{
	Install-Module MSOnline -Force -Scope CurrentUser
	Set-Clipboard -Value "$env:UserName@instamed.com"
	Connect-MsolService | Out-Null
}
###########################      Forcing a Sync with AD Connect       ###################################
#Starts the AD Connect Sync Cycle so the New USer Account in O365
Function Sync-ADConnect
{
	Start-Sleep -Seconds 15
	Get-ADSyncScheduler
	Start-ADSyncSyncCycle -PolicyType Delta
	Start-Sleep -Seconds 15
	Get-ADSyncScheduler
}
#Runs the Sync-ADConnect Function on the AD Connect Server
Function Run-ADConnectSync
{
	Start-Sleep -Seconds 15
	Invoke-Command -ComputerName $adConnectServer -Credential $yourAdminUserCredential -ScriptBlock ${Function:Sync-ADConnect}
	Start-Sleep -Seconds 15
}

##############################Gets the Groups Information  ###############################
#Creates the Output File for Current Group Memberships
Function Get-GroupOutput($userName)
{
	#Date Formatting
	$global:fileDate = (Get-Date).ToString("yyyyMMdd")
	#Creates the file of all of the Groups the User was a member of before running this script
	$output = @()
	$relationship = @()
	$outputFile = $outputPath + $fileDate + "_" + $userName + "_Delete_UAF.txt"
	#Active Directory Distro List
	[System.Collections.ArrayList]$global:adGroupList = @()
	Get-ADPrincipalGroupMembership -Identity $userName | %{$adGroupList.Add($_.Name) | Out-Null}
	Start-Sleep -Seconds 15
	$adgroupList | %{$properties = [ordered]@{'Group Name'=$_;'Group Category'="AD Group Member"};$output += New-Object -TypeName PSObject -Property $properties}
	#Exchange Distro List
	[System.Collections.ArrayList]$global:exoMemberList = @()
	$global:mailbox = Get-Mailbox $emailAddress -ResultSize Unlimited
	Get-UnifiedGroup | ?{(Get-UnifiedGroupLinks $_.Alias -LinkType Members).DistinguishedName -contains $mailbox.DistinguishedName} | %{$exoMemberList.Add($_.DisplayName) | Out-Null}
	$global:distroGroups = Get-DistributionGroup | ?{(-Not(($_.Name -like "InstaMedTest") -Or ($_.Name -like "Marketing Team") -Or ($_.Name -like "Network Development") -or ($_.Name -like "smb.account.management") -Or ($_.Name -like "smb.partner") -Or ($_.Name -like "smb.provider")))} 
	$distroGroups | ?{(Get-DistributionGroupMember $_.Name | %{$_.PrimarySmtpAddress}) -like $emailAddress} | %{$exoMemberList.Add($_.Name) | Out-Null}
	Start-Sleep -Seconds 15
	$exoMemberList.Remove("All Staff") | Out-Null
	$exoMemberList.Remove("all.employees") | Out-Null
	$exoMemberList.Remove("Business Users") | Out-Null
	$exoMemberList.Remove($o365LicenseGroup) | Out-Null
	foreach ($name in $output.'Group Name')
	{
		if ($exoMemberList -eq $name)
		{
			$exoMemberList.Remove($name) | Out-Null
		}
	}
	$exoMemberList | %{$properties = [ordered]@{"Group Name"=$_;"Group Category"="Exchange Online Distro"};$output += New-Object -TypeName PSObject -Property $properties}
	#Shared Mailbox List
	[System.Collections.ArrayList]$global:sharedMailboxList = @()
	Get-Mailbox -RecipientTypeDetails SharedMailbox | Get-MailboxPermission -User $emailAddress | %{$sharedMailboxList.Add($_.Identity) | Out-Null}
	Start-Sleep -Seconds 15
	$sharedMailboxList | %{$properties = [ordered]@{"Group Name"=$_;"Group Category"="Shared Mailbox"};$output += New-Object -TypeName PSObject -Property $properties}
	$output = $output | Sort "Group Name","Group Category"
	$uafTypeOnFile = "Type of UAF:  DELETE"
	$uafTypeOnFile | Out-File -FilePath $outputFile -Append
	$sidOnFile = "User's JPMC SID #:  " + ((Get-ADUser $userName -Properties *).employeeID).ToString()
	$sidOnFile | Out-File -FilePath $outputFile -Append
	$nameOnFile = "User's Full Name:  " + $fullName
	$nameOnFile | Out-File -FilePath $outputFile -Append
	$emailOnFile = "User's Email Address:  " + $emailAddress
	$emailOnFile | Out-File -FilePath $outputFile -Append
	$timeStamp = "Date & Time of the Report being Generated:  " + (Get-Date).ToString()
	$timeStamp | Out-File -FilePath $outputFile -Append
	$output | Out-File -FilePath $outputFile -Append
	$manager = $manager.SubString(3,($manager.indexof(",") - 3))
	$properties = [ordered]@{"Employee Name"=$manager;"Relationship"="Manager"};$relationship += New-Object -TypeName PSObject -Property $properties
	if (-Not([string]::IsNullOrWhiteSpace($directReports)))
	{
		$directReports | %{$name = $_.SubString(3,($_.IndexOf(",") - 3));$properties = [ordered]@{"Employee Name"=$name;"Relationship"="Direct Report"};$relationship += New-Object -TypeName PSObject -Property $properties}
	}
	$relationship | Out-File -FilePath $outputFile -Append
}

########################   Changes the DIfferent Department Names beign Updated   ############################################
#Changes the Account Management Department
Function Fix-AcctMgmtDepartment
{
	Get-ADUser -Filter * -Properties * | ?{$_.Department -like "*Acct*"} | %{$department = $_.Department;$department = $department.Replace("Acct", "Account");$department = $department.Replace("Mgmt", "Management");$title = $_.Title;$description = $title + " in " + $department;Set-ADUser -Identity $_.SAMAccountName -Department $department -Description $description}
}
#Changes the Business Development Department
Function Fix-BusDevDepartment
{
	Get-ADUser -Filter * -Properties * | ?{$_.Department -like "*Bus*"} | %{$department = $_.Department;$department = $department.Replace("Bus", "Business");$department = $department.Replace("Dev", "Development");$title = $_.Title;$description = $title + " in " + $department;Set-ADUser -Identity $_.SAMAccountName -Department $department -Description $description}
}

################################   Group Membership   ######################################################
#Gets the members of each of the groups
Function Get-GroupMembers
{
	foreach ($group in $groupList)
	{
		$outputGroupFileName = "All_Types\All_Members_of_" + $group + "_Group.txt"
		$outputGroupFile = $outputPath + $outputGroupFileName
		$outputFileName = "ActiveDirectory\Members_of_" + $group + "_Group.txt"
		$outputFile = $outputPath + $outputFileName
		Get-ADGroup -Filter * -Properties * | ?{$_.Name -eq $group -Or $_.SAMAccountName -eq $group} | %{Get-ADGroupMember -Identity $group} | ?{$_.objectClass -eq "user"} | %{$userList += $_.SAMAccountName.ToLower();$_.SAMAccountName.ToLower() | Out-File -FilePath $outputFile -Append}
		$outputFileName = "MSOnline\Members_of_" + $group + "_Group.txt"
		$outputFile = $outputPath + $outputFileName
		Get-MsolGroup -All | ?{$_.DisplayName -eq $group} | %{$objectID = $_.ObjectID;Get-MsolGroupMember -GroupObjectID $objectID} | ?{$_.GroupMemberType -eq "User"} | %{$userName,$domain = $_.EmailAddress | foreach split("@");$userList += $userName.ToLower();$userName.ToLower() | Out-File -FilePath $outputFile -Append}
		$outputFileName = "ExchangeOnline\Members_of_" + $group + "_Group.txt"
		$outputFile = $outputPath + $outputFileName
		Get-DistributionGroup | ?{$_.DisplayName -eq $group -or $_.Name -eq $group} | %{Get-DistributionGroupMember -Identity $group} | ?{$_.RecipientType -eq "UserMailbox"} | %{$firstName,$lastName = $_.Name | foreach split(" ");$userName = $firstName + "." + $lastName;$userList += $userName.ToLower();$userList = $userList | Select -Unique | Sort;$userName.ToLower() | Out-File -FilePath $outputFile -Append;$userList | Out-File -FilePath $outputGroupFile} 
	}
}
#############################################################
#                                                           
#                  SCRIPT STARTS HERE                       
#                                                           
#############################################################

#Gets the Settings for the Script
Start-Script

#Gets the Members of the Groups
Get-GroupMembers
