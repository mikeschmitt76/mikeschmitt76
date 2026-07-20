#############################################################
#                                                           
#                 STATIC VARIABLES                        
#                                                           
#############################################################

############################   Standard Variables   ###################################
$global:corpDomain = "instamed\"
$global:corpEmailDomain = "@instamed.com"
$global:envServers = $($env:ComputerName).SubString(3,3)
$global:textInfo = (Get-Culture).TextInfo

###########################   Script Related Variables   #################################
#Company Information
$global:company = "InstaMed"
$global:companyLower = $company.ToLower()
#Sets the AD Connect Server Name & Module Path
$global:adSyncPath = "C:\Program Files\Microsoft Azure AD Sync\Bin\ADSync"
$global:adConnectServer = "IM-PA-OPS02"
#Locations of the Active Workstations & Disabled Workstations OU in AD
$global:activeWorkstationsOU = "OU=Workstations,OU=$company,DC=$companyLower,DC=com"
$global:disabledWorkstationsOU = "OU=Workstations,OU=Disabled,OU=$company,DC=$companyLower,DC=com"
#Input File Location & Name
$global:inputPath = "C:\temp\PowerShell\Active_Directory\Input_Files\"
$global:activeWorkstationFileName = "Active_CORP_WorkStations.txt"
$global:activeWorkstationsFile = $inputPath + $activeWorkstationFileName

#############################################################
#                                                           
#                       FUNCTIONS                           
#                                                           
#############################################################

###########################   Sets the Script Settings    ###################################
#Sets the Script Settings
Function Script-Settings
{
	Get-DialogWindow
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
#Function to Start the Script
Function Start-Script
{
	Script-Settings
	Get-YourUserInfo
}

###########################   Info Gathering of Server Environment    ###################################

###########################   Info Gathering of Script Runner    ###################################
#Creates Your User Info
Function Get-YourUserInfo
{
	#Input section for Username
	$global:yourUserName = $env:UserName
	$global:yourEmailAddress = $yourUserName + $corpEmailDomain
}

###########################     Setting the Connections to O365 Services      ###################################
#Session to Connect to MSOnline
Function Get-MSOnline
{
	Install-Module MSOnline -Force
	Set-Clipboard -Value "$env:UserName@instamed.com"
	Connect-MsolService | Out-Null
}

###########################     Force Sync Between Local AD & Azure      ###################################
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
#Function to Run AD Connect Sync
Function ForceSync-ADConnect
{
	Get-MSOnline
	Run-ADConnectSync
}

###########################   Function the Runs the Entire Script ######################################
Function LocalAD-MSOnline-Resync
{
	#Loads the Script Settings
	Start-Script
	Start-Sleep -Seconds 15
	ForceSync-ADConnect
}

#############################################################
#                                                           
#                  SCRIPT STARTS HERE                       
#                                                           
#############################################################


LocalAD-MSOnline-Resync


Run-ADConnectSync
