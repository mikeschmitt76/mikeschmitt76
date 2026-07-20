#Running VMs for the DEV Environment
$hpvServers = "IM-NB-HPV01", "IM-NB-HPV02", "IM-NB-HPV03", "IM-NB-HPV04"
foreach ($hpv in $hpvServers)
{
	Get-VM -ComputerName $hpv | Where {($_.State -eq "Running") -and (-Not($_.Name -like "IM-NB-*"))} | ForEach-Object {$_.Name >> C:\users\mike.schmitt\desktop\DEV_VMs.txt}
}

