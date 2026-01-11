#Autoload Script to run at startup using Task Scheduler
$Action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument '-File "D:\Work Scripts\MilagePS\Main.ps1"' #Change path as needed
$Trigger = New-ScheduledTaskTrigger -AtLogon
Register-ScheduledTask -Action $Action -Trigger $Trigger -TaskName 'RunMyScriptAtStartup' -User 'NT AUTHORITY\SYSTEM'