<#
	.SYNOPSIS
	Uninstall unnecessary Office 2010-2016 updates

	.DESCRIPTION
	Goes through Office products installed with Windows Installer (MSI) and uninstalls their updates
	that are no longer applied (superseded or obsoleted by newer ones) but still can be uninstalled

	.EXAMPLE
	.\Uninstall_Old_Office_2010_2016_Updates.ps1 -WhatIf

	Show which updates would be uninstalled, without uninstalling anything

	.EXAMPLE
	.\Uninstall_Old_Office_2010_2016_Updates.ps1

	Uninstall the updates

	.LINK
	http://forum.ru-board.com/topic.cgi?forum=5&topic=39544&start=981&limit=1&m=1#1
#>
#Requires -RunAsAdministrator
#Requires -Version 5.1

[CmdletBinding(SupportsShouldProcess)]
param ()

<#
	.SYNOPSIS
	Convert a GUID packed by Windows Installer into the {XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX} form

	.DESCRIPTION
	The first three groups are stored reversed, in the rest the two characters of every byte are swapped
#>
function ConvertFrom-PackedGuid
{
	param
	(
		[Parameter(Mandatory = $true)]
		[ValidatePattern("^[0-9A-Fa-f]{32}$")]
		[string]
		$PackedGuid
	)

	$Order = @(
		7, 6, 5, 4, 3, 2, 1, 0,
		11, 10, 9, 8,
		15, 14, 13, 12,
		17, 16, 19, 18,
		21, 20, 23, 22, 25, 24, 27, 26, 29, 28, 31, 30
	)
	$Guid = (-join ($Order | ForEach-Object -Process {$PackedGuid[$_]})).ToUpper()

	"{{{0}-{1}-{2}-{3}-{4}}}" -f $Guid.Substring(0, 8), $Guid.Substring(8, 4), $Guid.Substring(12, 4), $Guid.Substring(16, 4), $Guid.Substring(20, 12)
}

$ProductsPath = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products"

# Product codes of Office 2010-2016 end with 0FF1CE, which is packed as 000000F01FEC
$OfficeProducts = Get-ChildItem -Path $ProductsPath -ErrorAction Ignore | Where-Object -FilterScript {$_.PSChildName -match "^[0-9A-F]{20}000000F01FEC$"}

$Updates = @(
	foreach ($Product in $OfficeProducts)
	{
		$ProductName = (Get-ItemProperty -Path "$($Product.PSPath)\InstallProperties" -Name DisplayName -ErrorAction Ignore).DisplayName
		$ProductCode = ConvertFrom-PackedGuid -PackedGuid $Product.PSChildName

		$Patches = Get-ChildItem -Path "$($Product.PSPath)\Patches" -ErrorAction Ignore | Where-Object -FilterScript {$_.PSChildName -match "^[0-9A-Fa-f]{32}$"}
		foreach ($Patch in $Patches)
		{
			$Properties = Get-ItemProperty -Path $Patch.PSPath -ErrorAction Ignore

			# State 1 means the update is applied. 2 is superseded, 4 is obsoleted
			if (($null -eq $Properties.State) -or ($Properties.State -eq 1))
			{
				continue
			}

			if ($Properties.Uninstallable -ne 1)
			{
				continue
			}

			[PSCustomObject]@{
				ProductName = $ProductName
				ProductCode = $ProductCode
				UpdateName  = $Properties.DisplayName
				PatchCode   = ConvertFrom-PackedGuid -PackedGuid $Patch.PSChildName
			}
		}
	}
)

if ($Updates.Count -eq 0)
{
	Write-Information -MessageData "" -InformationAction Continue
	Write-Verbose -Message "There are no unnecessary Office 2010-2016 updates to uninstall" -Verbose

	return
}

Write-Information -MessageData "" -InformationAction Continue
Write-Verbose -Message "Unnecessary Office updates found: $($Updates.Count)" -Verbose
$Updates | Format-Table -Property UpdateName, PatchCode -GroupBy ProductName -AutoSize | Out-Host

$RestartRequired = $false
$Counter = 0

foreach ($Update in $Updates)
{
	$Counter++

	if ($PSCmdlet.ShouldProcess("$($Update.UpdateName) $($Update.PatchCode) ($($Update.ProductName))", "Uninstall"))
	{
		Write-Information -MessageData "" -InformationAction Continue
		Write-Verbose -Message "Uninstalling $Counter of $($Updates.Count): $($Update.UpdateName)" -Verbose

		$Process = Start-Process -FilePath "$env:SystemRoot\System32\msiexec.exe" -ArgumentList "/package $($Update.ProductCode) /uninstall $($Update.PatchCode) /qn /norestart" -Wait -PassThru

		switch ($Process.ExitCode)
		{
			0
			{
				continue
			}
			{$_ -in 1641, 3010}
			{
				$RestartRequired = $true
				continue
			}
			default
			{
				Write-Warning -Message "msiexec.exe exited with code $($Process.ExitCode) while uninstalling $($Update.UpdateName)"
			}
		}
	}
}

if ($RestartRequired)
{
	Write-Information -MessageData "" -InformationAction Continue
	Write-Warning -Message "Restart the computer to complete uninstalling the updates"
}
