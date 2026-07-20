#############################################################
#                                                           
#               					    STATIC VARIABLES                        
#                                                           
#############################################################
$global:corpDomain = "instamed\"
$global:corpEmailDomain = "@instamed.com"
$global:envServers = $($env:ComputerName).SubString(3,3)
[System.Collections.ArrayList]$global:hyperVServers = @()
[System.Collections.ArrayList]$global:allEnvServers = @()
[System.Collections.ArrayList]$global:comparedList = @()
[System.Collections.ArrayList]$global:activeServers = @()
[System.Collections.ArrayList]$global:activeWorkstations = @()
#File & Folder Info
$global:fileDate = (Get-Date).ToString("yyyy-MM-dd")
$global:outputPath = "C:\temp\PowerShell\Active_Directory\Output_Files\AD_Cleanup\"
$global:outputFileName = $($fileDate + "_Server_List_by_Environment.xlsx")
$global:outputFile = $outputPath + $outputFileName
$global:outputAllDevServerList = $outputPath + "_" + $fileDate + "_DEV_All_Servers.txt"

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
	Get-EnvServers
	Get-YourUserInfo
	if (-Not($envServers -eq "CORP"))
	{
		Get-EnvironmetalInfo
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

###########################   Info Gathering of Server Environment    ###################################
#Domain Environment of the Servers
Function Get-EnvServers
{
	if ($envServers -eq "PRD")
	{
		$global:envHostServers = "IRV"
		$global:ouEnvHyperVHosts = "OU=HyperV,OU=PRD,OU=Servers,DC=instamed,DC=net"
	}
	if ($envServers -eq "DRP")
	{
		$global:envHostServers = "PHL"
		$global:ouEnvHyperVHosts = "OU=HyperV,OU=DRP,OU=Servers,DC=instamed,DC=net"
	}
	if ($envServers -eq "QA-")
	{
		$global:envServers = "QA"
	}
	if ($envServers -eq "PA-")
	{
		$global:envServers = "PA"
		$global:ouEnvHyperVHosts = "OU=Hyper-V,OU=Servers,OU=Instamed,DC=instamed,DC=com"
	}
	if ($envServers -eq "NB-")
	{
		$global:envServers = "NB"
		$global:ouEnvHyperVHosts = "OU=Hyper-V,OU=Servers,OU=Instamed,DC=instamed,DC=com"
		if ($env:ComputerName -eq "IM-NB-OPS01" -or $env:ComputerName -like "IM-DEV-AD*")
		{
			$global:envServers = "DEV"
			$global:hyperVServers = "IM-NB-HPV01", "IM-NB-HPV02", "IM-NB-HPV03", "IM-NB-HPV04"
		}
	}
	if ($envServers -eq "COR")
	{
		$global:envServers = "CORP"
		$global:ouEnvHyperVHosts = "OU=Hyper-V,OU=Servers,OU=Instamed,DC=instamed,DC=com"
	}
}
#Matches the Domain to the Environment of the Servers
Function Get-EnvDomain
{
	Get-EnvServers
	if ($envServers -like "PRD" -Or $envServers -like "DRP")
	{
		$global:envDomain = $corpDomain
		$global:envPasswordText = "InstaMed PRD/DRP Environment"
		if ($envServers -eq "PRD")
		{
			$global:allEnvFile = $outputPath + $fileDate + "_" + $envServers + "_All_Servers.txt"
			$global:actServFile = $outputPath + $fileDate + "_" + $envServers + "_Active_Hosts_VMs_n_Aliases.txt"
			$global:difListFile = $outputPath + $fileDate + "_" + $envServers + "_Inactive_Servers_n_Aliases.txt"
			$global:drsActServFile = $outputPath + $fileDate + "_DRS_Active_VMs_n_Aliases.txt"
		}
		if ($envServers -eq "DRP")
		{
			$global:allEnvFile = $outputPath + $fileDate + "_" + $envServers + "_All_Servers.txt"
			$global:actServFile = $outputPath + $fileDate + "_" + $envServers + "_Active_Hosts_VMs_n_Aliases.txt"
			$global:difListFile = $outputPath + $fileDate + "_" + $envServers + "_Inactive_Servers_n_Aliases.txt"
			$global:stgActServFile = $outputPath + $fileDate + "_STG_Active_VMs_n_Aliases.txt"
		}
	}
	if ($envServers -like "STG" -Or $envServers -like "DRS")
	{
		$global:envDomain = "STG\"
		$global:envPasswordText = "InstaMed STG/DRG Environment"
		if ($envServers -eq "STG")
		{
			$global:stgAllServersFile = $outputPath + $fileDate + "_" + $envServers + "_All_Servers.txt"
			
		}
		if ($envServers -eq "DRS")
		{
			$global:drsAllServersFile = $outputPath + $fileDate + "_" + $envServers + "_All_Servers.txt"
		}
	}
	if ($envServers -like "QA" -Or $envServers -like "UAT")
	{
		$global:envDomain = "UAT\"
		$global:envPasswordText = "InstaMed QA/UAT Environment"
		if ($envServers -eq "QA")
		{
			$global:allEnvFile = $outputPath + $fileDate + "_" + $envServers + "_All_Servers.txt"
			$global:actServFile = $outputPath + $fileDate + "_" + $envServers + "_Active_Hosts_VMs_n_Aliases.txt"
			$global:difListFile = $outputPath + $fileDate + "_" + $envServers + "_Inactive_Servers_n_Aliases.txt"
		}
		if ($envServers -eq "UAT")
		{
			$global:allEnvFile = $outputPath + $fileDate + "_" + $envServers + "_All_Servers.txt"
			$global:actServFile = $outputPath + $fileDate + "_" + $envServers + "_Active_Hosts_VMs_n_Aliases.txt"
			$global:difListFile = $outputPath + $fileDate + "_" + $envServers + "_Inactive_Servers_n_Aliases.txt"
		}
	}
	if ($envServers -like "DEV")
	{
		$global:envDomain = "instamed-dev\"
		$global:envPasswordText = "InstaMed DEV Environment"
		$global:allEnvFile = $outputPath + $fileDate + "_" + $envServers + "_All_Servers.txt"
		$global:actServFile = $outputPath + $fileDate + "_" + $envServers + "_Active_Hosts_VMs_n_Aliases.txt"
		$global:difListFile = $outputPath + $fileDate + "_" + $envServers + "_Inactive_Servers_n_Aliases.txt"
	}
	if ($envDomain -eq "PoC")
	{
		$global:envDomain = "instamedpoc\"
		$global:envPasswordText = "InstaMed PoC Domain"
		$global:allEnvFile = $outputPath + $fileDate + "_" + $envServers + "_All_Servers.txt"
		$global:actServFile = $outputPath + $fileDate + "_" + $envServers + "_Active_Hosts_VMs_n_Aliases.txt"
		$global:difListFile = $outputPath + $fileDate + "_" + $envServers + "_Inactive_Servers_n_Aliases.txt"
	}
}
#Sets the SearchBase for InstaMed Users, Servers & WorkStations
Function Get-EnvOULocations
{
	if($envServers -like "*QA*")
	{
		$global:ouEnvDCServers = "OU=QA,OU=Domain Controllers,DC=uat,DC=instamed,DC=local"
		$global:ouEnvServers = "OU=QA,DC=uat,DC=instamed,DC=local"
		$global:ouEnvUsers = "OU=InstaMed,OU=General Users,DC=uat,DC=instamed,DC=local"
	}
	if($envServers -like "UAT")
	{
		$global:ouEnvDCServers = "OU=UAT,OU=Domain Controllers,DC=uat,DC=instamed,DC=local"
		$global:ouEnvServers = "OU=UAT,DC=uat,DC=instamed,DC=local"
		$global:ouEnvUsers = "OU=InstaMed,OU=General Users,DC=uat,DC=instamed,DC=local"
	}
	if($envServers -like "DEV")
	{
		$global:ouEnvDCServers = "OU=Domain Controllers,DC=instamed-dev,DC=com"
		$global:ouEnvServers = "OU=DEV 2.0,DC=instamed-dev,DC=com"
		$global:ouEnvUsers = "OU=InstaMed Users,DC=instamed-dev,DC=com"
	}
	if($envServers -like "PRD")
	{
		$global:ouEnvDCServers = "OU=PRD,OU=Domain Controllers,DC=instamed,DC=net"
		$global:ouEnvServers = "OU=PRD,OU=Servers,DC=instamed,DC=net"
		$global:ouEnvUsers = "OU=Instamed Users,DC=instamed,DC=net"
	}
	if($envServers -like "DRP")
	{
		$global:ouEnvDCServers = "OU=DRP,OU=Domain Controllers,DC=instamed,DC=net"
		$global:ouEnvServers = "OU=DRP,OU=Servers,DC=instamed,DC=net"
		$global:ouEnvUsers = "OU=Instamed Users,DC=instamed,DC=net"
	}
	if($envServers -like "STG")
	{
		$global:ouEnvDCServers = "OU=STG,OU=Domain Controllers,DC=stg,DC=instamed,DC=local"
		$global:ouEnvServers = "OU=STG,OU=Servers,DC=stg,DC=instamed,DC=local"
		$global:ouEnvUsers = "OU=Instamed Users,DC=stg,DC=instamed,DC=local"
	}
	if($envServers -like "DRS")
	{
		$global:ouEnvDCServers = "OU=DRS,OU=Domain Controllers,DC=stg,DC=instamed,DC=local"
		$global:ouEnvServers = "OU=DRS,OU=Servers,DC=stg,DC=instamed,DC=local"
		$global:ouEnvUsers = "OU=Instamed Users,DC=stg,DC=instamed,DC=local"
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
	Get-EnvDomain
	Get-EnvOULocations
	if ((-Not($corpDomain -eq $envDomain)) -Or (-Not($envServers -eq "PA" -Or $envServers -eq "NB" -Or $envServers -eq "CORP")))
	{
		Get-EnvUserInfo
	}
}

###########################   Gathering of the Servers for the Environment    ###################################
#Gets the HPV Servers
Function HyperV-Hosts
{
	if ($envServers -eq "PRD" -or $envServers -eq "DRP")
	{
		Get-ADComputer -SearchBase $ouEnvHyperVHosts -Filter {Name -like "*-HPV*"} | Sort Name | Where {$_.Name -like "*$envHostServers*"} | ForEach-Object {$hyperVServers.Add($_.Name) | Out-Null}
		$hyperVServers = $hyperVServers | Select -Unique
		$hyperVServers = $hyperVServers | Sort-Object 
	}
}
#Gets all the Running VM on the list of Host Servers
Function HyperV-Guests
{
	if ($envServers -eq "PRD")
	{
		[System.Collections.ArrayList]$global:virtualDRSServers = @()
		foreach ($hpv in $hyperVServers)
		{
			$activeServers.Add($hpv) | Out-Null
			Get-VM -ComputerName $hpv  | Select Name, State |  Sort Name | Where-Object {($_.State -eq 'Running') -and ($_.Name -like "*PRD*")} | ForEach-Object {$activeServers.Add($_.Name) | Out-Null}
			Get-VM -ComputerName $hpv  | Select Name, State |  Sort Name | Where-Object {($_.State -eq 'Running') -and ($_.Name -like "*DRS*")} | ForEach-Object {$virtualDRSServers.Add($_.Name) | Out-Null}
		}
		$virtualDRSServers = $virtualDRSServers | Select -Unique
		$virtualDRSServers = $virtualDRSServers | Sort-Object 
	 }
	 if ($envServers -eq "DRP")
	 {
		[System.Collections.ArrayList]$global:virtualSTGServers = @()
		foreach ($hpv in $hyperVServers)
		{
			$activeServers.Add($hpv) | Out-Null
			Get-VM -ComputerName $hpv  | Select Name, State | Sort Name | Where-Object {($_.State -eq 'Running') -and ($_.Name -like "*DRP*")} | ForEach-Object {$activeServers.Add($_.Name) | Out-Null}
			Get-VM -ComputerName $hpv  | Select Name, State |  Sort Name | Where-Object {($_.State -eq 'Running') -and ($_.Name -like "*STG*")} | ForEach-Object {$virtualSTGServers.Add($_.Name) | Out-Null}
		}
		$virtualSTGServers = $virtualSTGServers | Select -Unique
		$virtualSTGServers = $virtualSTGServers | Sort-Object 
	 }
	 if ($envServers -eq "QA")
	 {
		foreach ($hpv in $hyperVServers)
		{
			$activeServers.Add($hpv) | Out-Null
			Get-VM -ComputerName $hpv  | Select Name, State | Sort Name | Where-Object {($_.State -eq 'Running') -and ($_.Name -like "*QA*")} | ForEach-Object {$activeServers.Add($_.Name) | Out-Null}
		}
	 }
	 if ($envServers -eq "UAT")
	 {
		foreach ($hpv in $hyperVServers)
		{
			$activeServers.Add($hpv) | Out-Null
			Get-VM -ComputerName $hpv  | Select Name, State |  Sort Name | Where-Object {($_.State -eq 'Running') -and ($_.Name -like "*UAT*")} | ForEach-Object {$activeServers.Add($_.Name) | Out-Null}
		}
	 }
	 if ($envServers -eq "DEV")
	 {
		 if ($env:ComputerName -eq "IM-NB-OPS01")
		 {
			 [System.Collections.ArrayList]$global:devServers = @()
			 foreach ($hpv in $hyperVServers)
			{
				Get-VM -ComputerName $hpv  | Select Name, State | Sort Name | Where-Object {($_.State -eq 'Running') -and ($_.Name -like "*DEV*" -or $_.Name -like "*QA*")} | ForEach-Object {$devServers.Add($_.Name) | Out-Null}
			}
		 }
		$devServers = $devServers | Select -Unique
		$devServers = $devServers | Sort-Object 
	 }
	 $activeServers = $activeServers | Select -Unique
	 $activeServers = $activeServers | Sort-Object 
}
#Gets all of the Servers in Active Directory
Function All-EnvServers
{
	 if ($envServers -eq "PRD")
	{
		 Get-ADComputer -SearchBase $ouEnvDCServers -Filter {Name -like "*AD*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
		Get-ADComputer -Properties * -Filter * | Sort Name | Where {$_.Name -like "*PRD*" -or $_.Name -like "IM-IRV-HPV*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
	}
	if ($envServers -eq "DRP")
	{
		 Get-ADComputer -SearchBase $ouEnvDCServers -Filter {Name -like "*AD*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
		Get-ADComputer -Properties * -Filter * | Sort Name | Where {$_.Name -like "*DRP*" -or $_.Name -like "IM-PHL-HPV*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
	}
	if ($envServers -eq "STG")
	{
		 Get-ADComputer -SearchBase $ouEnvDCServers -Filter {Name -like "*AD*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
		Get-ADComputer -Properties * -Filter * | Sort Name | Where {$_.Name -like "*STG*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
	}
	if ($envServers -eq "DRS")
	{
		 Get-ADComputer -SearchBase $ouEnvDCServers -Filter {Name -like "*AD*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
		Get-ADComputer -Properties * -Filter * | Sort Name | Where {$_.Name -like "*DRS*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
	}
	if ($envServers -eq "QA")
	{
		 Get-ADComputer -SearchBase $ouEnvDCServers -Filter {Name -like "*AD*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
		Get-ADComputer -Properties * -Filter * | Sort Name | Where {$_.Name -like "*QA*" -or $_.Name -like "*HPV*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
	}
	if ($envServers -eq "UAT")
	{
		 Get-ADComputer -SearchBase $ouEnvDCServers -Filter {Name -like "*AD*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
		Get-ADComputer -Properties * -Filter * | Sort Name | Where {$_.Name -like "*UAT*" -or $_.Name -like "*HPV*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
	}
	if ($envServers -eq "DEV")
	{
		 if ($env:ComputerNmae -like "IM-DEV-AD*")
		 {
			 Get-ADComputer -SearchBase $ouEnvDCServers -Filter {Name -like "*AD*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
			Get-ADComputer -Properties * -Filter * | Sort Name | Where {$_.Name -like "*DEV*" -or $_.Name -like "*QA*"} | ForEach-Object {$allEnvServers.Add($_.Name) | Out-Null}
		 }
	}
	$allEnvServers = $allEnvServers | Select -Unique
	$allEnvServers = $allEnvServers | Sort-Object
	$global:comparedList = $allEnvServers
}
#Creates the All Environment Server List
Function CreateList-AllServers
{
	if ($envServers -eq "STG")
	{
		foreach ($aes in $allEnvServers)
		{
			$aes | Out-File -FilePath $stgAllServersFile -Append
		}
	}
	if ($envServers -eq "DRS")
	{
		foreach ($aes in $allEnvServers)
		{
			$aes | Out-File -FilePath $drsAllServersFile -Append
		}
	}
	if ($envServers -eq "DEV")
	{
		if (-Not([string]::IsNullOrWhiteSpace($allEnvServers)))
		{
			foreach ($aes in $allEnvServers)
			{
				$aes | Out-File -FilePath $outputAllDevServerList -Append
			}
		}
		if (-Not([string]::IsNullOrWhiteSpace($devServers)))
		{
			foreach ($ds in $devServers)
			{
				 $ds | Out-File -FilePath $outputDEVServerList -Append
			}
		}
	}
	if ($envServers -eq "PRD")
	{
		foreach ($drs in $virtualDRSServers)
		{
			$drs | Out-File -FilePath $drsActServFile -Append
		}
		foreach ($aes in $allEnvServers)
		{
			$aes | Out-File -FilePath $allEnvFile -Append
		}
	}
	if ($envServers -eq "DRP")
	{
		foreach ($stg in $virtualSTGServers)
		{
			$stg | Out-File -FilePath $stgActServFile -Append
		}
		foreach ($aes in $allEnvServers)
		{
			$aes | Out-File -FilePath $allEnvFile -Append
		}
	}
	if ($envServers -eq "QA")
	{
		foreach ($aes in $allEnvServers)
		{
			$aes | Out-File -FilePath $allEnvFile -Append
		}
	}
	if ($envServers -eq "UAT")
	{
		foreach ($aes in $allEnvServers)
		{
			$aes | Out-File -FilePath $allEnvFile -Append
		}
	}
}
#Compares the All Servers List to the Active List
Function Remove-ActiveServers
{
	foreach ($server in $activeServers)
	{
		$comparedList.Remove($server) | Out-Null
	}
}
#Removes Current Aliases from the List
Function Remove-Aliases
{
	[System.Collections.ArrayList]$global:aliasList = @()
	[System.Collections.ArrayList]$global:adjustmentList = @()
	foreach ($server in $activeServers)
	{
		if ($server.SubString(($server.Length) - 1) -eq "A" -or $server.SubString(($server.Length) - 1) -eq "B" -or $server.SubString(($server.Length) - 1) -eq "C" -or $server.SubString(($server.Length) - 1) -eq "D")
		{
			$aliasList.Add($server.SubString(7,(($server.Length) - 8))) | Out-Null
		}
	}
	$aliasList = $aliasList | Select -Unique
	$aliasList = $aliasList | Sort-Object 
	foreach ($compared in $comparedList)
	{
		foreach($other in $aliasList)
		{
			if ($compared -like "*$other*")
			{
				$adjustmentList.Add($compared) | Out-Null
			}
		}
	}
	foreach ($adj in $adjustmentList)
	{
		$activeServers.Add($adj) | Out-Null
		$comparedList.Remove($adj) | Out-Null
	}
}

#Creates Remaining Lists Needed to Validate Information
Function CreateList-Validation
{
	foreach ($vs in $activeServers)
	{
		$vs | Out-File -FilePath $actServFile -Append
	}
	foreach ($ia in $comparedList)
	{
		$ia | Out-File -FilePath $difListFile -Append
	}	
}

#Parsing the Files Locally for the DRS and STG Environments
Function CreateList-STGandDRS
{
	$environments = "STG", "DRS"
	$global:fileDate = (Get-Date).ToString("yyyy-MM-dd")
	$global:outputPath = "C:\temp\PowerShell\Active_Directory\Output_Files\AD_Cleanup\"
	foreach ($env in $environments)
	{
		[System.Collections.ArrayList]$global:allEnvServers = @()
		[System.Collections.ArrayList]$global:comparedList = @()
		[System.Collections.ArrayList]$global:activeServers = @()
		[System.Collections.ArrayList]$global:aliasList = @()
		$global:allServersFile = $outputPath + $fileDate + "_" + $env + "_All_Servers.txt"
		$global:actServFile = $outputPath + $fileDate + "_" + $env + "_Active_VMs_n_Aliases.txt"
		$global:difListFile = $outputPath + $fileDate + "_" + $env + "_Inactive_Servers_n_Aliases.txt"
		foreach ($aes in Get-Content -Path $allServersFile)
		{
			$allEnvServers.Add($aes) | Out-Null
		}
		$allEnvServers = $allEnvServers | Select -Unique
		$allEnvServers | Sort-Object | Out-Null
		foreach ($act in Get-Content -Path $actServFile)
		{
			$activeServers.Add($act) | Out-Null
		}
		$activeServers = $activeServers | Select -Unique
		$activeServers = $activeServers | Sort-Object 
		Get-Item -Path $actServFile | Remove-Item -Force
		$comparedList = $allEnvServers
		foreach ($server in $activeServers)
		{
			if ($server.SubString(($server.Length) - 1) -eq "A" -or $server.SubString(($server.Length) - 1) -eq "B" -or $server.SubString(($server.Length) - 1) -eq "C" -or $server.SubString(($server.Length) - 1) -eq "D")
			{
				$aliasList.Add($server.SubString(7,(($server.Length) - 8))) | Out-Null
			}
		}
		$aliasList = $aliasList | Select -Unique
		$aliasList = $aliasList | Sort-Object 
		foreach ($compared in $comparedList)
		{
			foreach($other in $aliasList)
			{
				if ($compared -like "*$other*")
				{
					$activeServers.Add($compared) | Out-Null
				}
			}
		}
		$activeServers = $activeServers | Select -Unique
		$activeServers = $activeServers | Sort-Object 
		foreach($server in $activeServers)
		{
			$comparedList.Remove($server) | Out-Null
			$server | Out-File -FilePath $actServFile -Append
		}
		$comparedList = $comparedList | Select -Unique
		$comparedList = $comparedList | Sort-Object 
		foreach ($ia in $comparedList)
		{
			$ia | Out-File -FilePath $difListFile -Append
		}
	}
}
#Combining Files for the DEV Environment
Function DEVLifeList-Cleanup
{
	[System.Collections.ArrayList]$global:aliasList = @()
	[System.Collections.ArrayList]$global:adjustmentList = @()
	foreach ($dev in Get-Content -Path $outputDEVServerList)
	{
		$activeServers.Add($dev.SubString(0,(($dev.length) - ($dev.length - $dev.IndexOf(" - "))))) | Out-Null
	}
}
	

#Opens Excel
Function Get-ExcelOpen
{
	$Excel = New-Object -ComObject Excel.Application
	$Excel.Visible = $false
	Return $Excel
}

#############################################################
#                                                           
#                                     SCRIPT STARTS HERE                       
#                                                           
#############################################################

#Starts the Script, Gets the Info Needed of Script Runner and Environment
Start-Script

#Getting the Info for the HPV Servers and their Guest Servers
HyperV-Hosts
HyperV-Guests

#Gets all of the Servers from AD
All-EnvServers

#Creates Server List Files
CreateList-AllServers

#Compares the Lists and Removes Active and Aliases
Remove-ActiveServers
Remove-Aliases

#Creates Remianing Lists
CreateList-Validation

#Run Locally for STG & DRS File Creation
#CreateList-STGandDRS


