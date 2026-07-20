#Set the Execution Policy & Remote PowerShell
Set-ExecutionPolicy RemoteSigned -Force
Enable-PSRemoting -Force

#Company Information
$company = "InstaMed"
$companyLower = $company.ToLower()
$companyEmail = $companyLower + ".com"

#This sets the OU path for where the new user will be placed
$ou = "OU=Users,OU=$company,DC=$companyLower,DC=com"

#Microsoft O365 Email Domain
$o365Domain = ".onmicrosoft.com" 
$o365MailDomain = ".mail" + $o365Domain

#Global Address Book Settings
$galSetting = "CN=Default Global Address List,CN=All Global Address Lists,CN=Address Lists Container,CN=$company,CN=Microsoft Exchange,CN=Services,CN=Configuration,DC=$companyLower,DC=com"

#Get all of the AD Users
$users = Get-ADUser -Filter * -SearchBase $ou
	
#Loop through all of the Users
foreach ($user in $users)
{	
	#Sets the User Name
	$userName = $user.SAMAccountName

	<#This creates the Email, Proxy & Target Addresses for the New User
	$emailAddress = $userName + "@" + $companyEmail
	$proxyAddress = $userName + "@" + $companyLower + $o365Domain
	$targetAddress = $userName + "@" + $company + $o365MailDomain
	$smtpEmail = "SMTP:" + $emailAddress
	$smtpProxy = "smtp:" + $proxyAddress
	$smtpTarget = "smtp:" + $targetAddress
	$smtpTargetPrimary = "SMTP:" + $targetAddress
	Set-ADUser $userName -Replace @{mailNickname = $userName} -Verbose
	Set-ADUser $userName -Replace @{proxyAddresses = $smtpEmail,$smtpProxy,$smtpTarget} -Verbose
	Set-ADUser $userName -Replace @{targetAddress = $smtpTargetPrimary} -Verbose
	#>
	
	#This sets the User Info
	$userInfo = Get-ADUser -Identity $userName -Properties *
	
	#If Statement to fix the Office Location
	if ($userInfo.Office -eq "PA" -Or $userInfo.Office -eq "Philadelphila" -Or $userInfo.Office -eq "Philadelpiha" -Or $userInfo.Office -eq "Philadephia")
	{
		Set-ADUser $userName -Office "Philadelphia" -Verbose
	}
	if ($userInfo.Office -eq "CA")
	{
		Set-ADUser $userName -Office "Newport Beach" -Verbose
	}
	
	#Creates the files that contains the Username, Department & Title for the User
	$obj = New-Object psobject
    $obj | Add-Member NoteProperty "Name" $userInfo.DisplayName
	$obj | Add-Member NoteProperty "Manager" $userInfo.Manager
	$obj | Add-Member NoteProperty "Company" $userInfo.Company
    $obj | Add-Member NoteProperty "State" $userInfo.State
	$obj | Add-Member NoteProperty "Telephone Number" $userInfo.telephoneNumber
	$obj | Add-Member NoteProperty "Office" $userInfo.Office
    $obj | Export-CSV "C:\temp\O365\User_Info\Users_Info.csv" -Append -NoTypeInformation -Encoding UTF8
	<#If Statement to check the Mail Nickname
	if ([string]::IsNullOrWhiteSpace($userInfo.mailNickname))
	{
		Set-ADUser $userName -Replace @{mailNickname = $userName} -Verbose
	}	
	
	#If statements to check the Proxy Address List
	if ([string]::IsNullOrWhiteSpace($userInfo.proxyAddresses))
	{
		Set-ADUser $userName -Replace @{proxyAddresses = $smtpEmail,$smtpProxy,$smtpTarget} -Verbose
	}
	
	#If Statement to check Target Address
	if ([string]::IsNullOrWhiteSpace($userInfo.targetAddress))
	{
		Set-ADUser $userName -Replace @{targetAddress = $smtpTargetPrimary} -Verbose
	}#>
	
}
