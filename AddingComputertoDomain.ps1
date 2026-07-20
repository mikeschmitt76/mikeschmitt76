#############################################################
#                                                           
#                   STATIC VARIABLES                        
#                                                           
#############################################################
$global:envDomain = "instamed\"
$global:envPasswordText = "InstaMed Corporate Domain"
$global:OU = "OU=workstation,OU=Instamed,DC=instamed,DC=com"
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
########################   Info Gathering of Script Runner    ###############################
#Creates Your User Info
Function Get-YourUserInfo
{
	#Input section for Username
	$global:yourUserName = [Microsoft.VisualBasic.Interaction]::InputBox("Enter your InstaMed Corparte User Name", "Corp UserName", $null)
	$global:yourFullName = Get-YourFullName
}
#Creates Your Full Name
Function Get-YourFullName
{
	$global:yourFirstName,$global:yourLastName = $yourUserName | foreach split .
	$yourFirstName = $textInfo.ToTitleCase($yourFirstName.ToLower())
	$yourLastName = $textInfo.ToTitleCase($yourLastName.ToLower())
	$global:yourFullName = $yourFirstName + " " + $yourLastName
	Return $yourFullName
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
	$passwordLabel.Text = "$yourFullName, please enter your password for the $envPasswordText."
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
	$yourUserName = $envDomain + $yourUserName
	$global:yourPasswordSecure = Get-YourPasswordSecure
	$global:yourUserCredential = New-Object System.Management.Automation.PSCredential -ArgumentList $yourUserName, $yourPasswordSecure
}
#Function to Start the Script
Function Start-Script
{
	Script-Settings
	Get-DialogWindow
	Get-YourUserInfo
	Get-YourCredentials
	Join-IMDomain
}
#Joins the Computer to the Domain
Function Join-IMDomain
{
	Add-Computer -DomainName instamed.com -OUPath $OU -Credential $yourUserCredential
	$name = [Microsoft.VisualBasic.Interaction]::InputBox("Enter new Computer Name", "Computer Name", "IM-")
	Rename-Computer -NewName $name -DomainCredential $yourUserCredential
	Restart-Computer
}

Start-Script
