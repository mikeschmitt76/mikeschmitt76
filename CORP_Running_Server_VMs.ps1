#Running Server VMs for the CORP Environment
$hpvServers = "IM-NB-HPV01", "IM-NB-HPV02", "IM-NB-HPV03", "IM-NB-HPV04", "IM-PA-HPV02", "IM-PA-HPV03"
foreach ($hpv in $hpvServers)
{
	Get-VM -ComputerName $hpv | Where {(($_.State -eq "Running") -and (-Not($_.Name -like "IM-DEV-*" -or $_.Name -like "IM-QA-*")))} | ForEach-Object {$_.Name >> C:\users\mike.schmitt\desktop\CORP_Server_VMs.txt}
}

