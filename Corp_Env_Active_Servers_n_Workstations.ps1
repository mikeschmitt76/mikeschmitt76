#############################################################
#                                                           
#               					    STATIC VARIABLES                        
#                                                           
#############################################################
$global:corpDomain = "instamed\"
$global:corpEmailDomain = "@instamed.com"
$global:envServers = $($env:ComputerName).SubString(3,3)
$global:textInfo = (Get-Culture).TextInfo
[System.Collections.ArrayList]$global:comparedList = @()
[System.Collections.ArrayList]$global:activeWorkStations = @()
[System.Collections.ArrayList]$global:allWorkStations = @()
#File & Folder Info
$global:fileDate = (Get-Date).ToString("yyyy-MM-dd")
$global:inputPath = "C:\temp\PowerShell\Active_Directory\Input_Files\"
$global:outputPath = "C:\temp\PowerShell\Active_Directory\Output_Files\CORP\"
$global:inputFileName = "Workstation_List_DC.txt"
$global:inputFile = $inputPath + $inputFileName
$global:outputAllWorkStationFileName = $fileDate + "_All_CORP_WorkStations.txt"
$global:outputActiveWorkStationFileName = $fileDate + "_Active_CORP_WorkStations.txt"
$global:outputInactiveWorkStationFileName = $fileDate + "_Inactive_CORP_WorkStations.txt"
$global:outputAllWorkStationFile = $outputPath + $outputAllWorkStationFileName
$global:outputActiveWorkStationFile = $outputPath + $outputActiveWorkStationFileName
$global:outputInactiveWorkStationFile = $outputPath + $outputInactiveWorkStationFileName
$global:outputFileName = $fileDate + "_CORP_WorkStation_List.xlsx"
$global:outputFile = $outputPath + $outputFileName

#############################################################
#                                                           
#                       						FUNCTIONS                           
#                                                           
############################################################

###########################   Sets the Script Settings    ###################################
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
	$global:textInfo = (Get-Culture).TextInfo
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
	Get-YourCredentials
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

###########################   Info Gathering of Corp Environment    ###################################
#Domain to the Environmental
Function Get-CorpDomainInfo
{
	$global:envDomain = $corpDomain
	$global:ouEnvHyperVHosts = "OU=Hyper-V,OU=Servers,OU=Instamed,DC=instamed,DC=com"
	$global:ouEnvDCServers = "OU=Domain Controllers,DC=instamed,DC=com"
	$global:ouEnvServers = "OU=Servers,OU=Instamed,DC=instamed,DC=com"
	$global:ouEnvUsers = "OU=Users,OU=instamed,DC=instamed,DC=com"
	$global:ouEnvWorkStations = "OU=workstation,OU=instamed,DC=instamed,DC=com"
}

###########################   Getting the CORP WorkStation Lists    ###################################
#Gathering of the WorkStations from the Desktop Central List
Function Get-DCListWorkStations
{
	foreach ($ws in Get-Content -Path $inputFile)
	{
		$activeWorkStations.Add($ws) | Out-Null
	}
	$activeWorkStations = $activeWorkStations | Select -Unique
	$activeWorkStations | Sort-Object | Out-Null
}
#Gathering WorkStation that have been Created since 3/1/2021
Function Get-NewWorkStations
{
	$date = Get-Date -Date "3/1/2021"
	Get-ADComputer -SearchBase $ouEnvWorkStations -Filter * -Properties * | Where {$_.Created -ge $date} | ForEach-Object {$activeWorkStations.Add($_.Name) | Out-Null}
	$activeWorkStations = $activeWorkStations | Select -Unique
	$activeWorkStations | Sort-Object | Out-Null
}
#Gets All of the WorkStations
Function Get-AllWorkStations
{
	Get-ADComputer -SearchBase $ouEnvWorkStations -Filter * -Properties * | ForEach-Object {$allWorkStations.Add($_.Name) | Out-Null}
	$comparedList = $allWorkStations
	$allWorkStations = $allWorkStations | Select -Unique
	$allWorkStations = $allWorkStations | Sort-Object 
}

###########################   Comparing  CORP WorkStation Lists    ###################################
#Removing WorkStations that are Active
Function Remove-ActiveWorkStations
{
	foreach ($active in $activeWorkStations)
	{
		$comparedList.Remove($active) | Out-Null
	}
	$comparedList = $comparedList | Select -Unique
	$comparedList | Sort-Object | Out-Null
}

###########################   Exporting the CORP WorkStation Lists    ###################################
#Creates the Files for Review
Function Export-WorkStationFiles
{
	foreach ($aws in $activeWorkStations)
	{
		$aws | Out-File -FilePath $outputActiveWorkStationFile -Append
	}
	foreach ($iws in $comparedList)
	{
		$iws | Out-File -FilePath $outputInactiveWorkStationFile -Append
	}
	foreach ($all in $allWorkStations)
	{
		$all | Out-File -FilePath $outputAllWorkStationFile -Append
	}
}

#############################################################
#                                                           
#                                     SCRIPT STARTS HERE                       
#                                                           
#############################################################

#Starts the Script, Gets the Info Needed of Script Runner and Environment
Start-Script

Get-CorpDomainInfo
Get-DCListWorkStations
Get-NewWorkStations
Get-AllWorkStations
Remove-ActiveWorkStations
Export-WorkStationFiles
