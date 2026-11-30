<#
	.SYNOPSIS
	Remove all Microsoft Office remnants silently

	.DESCRIPTION
	A merged Windows PowerShell 5.1 port of the Microsoft Customer Support Services scripts
	OffScrub_O16msi.vbs (Office 2016 MSI, extended to Office 2013 MSI) and OffScrubC2R.vbs (Office 2013/2016/2019/2021/2024/Microsoft 365 Click-to-Run), version 2.19

	The script takes no arguments and shows no prompts:
	1. detects Office MSI and Click-to-Run products
	2. closes running Office apps
	3. tries a regular uninstall (Office setup.exe, OfficeClickToRun.exe, msiexec.exe)
	4. wipes everything that is left: licenses, services, scheduled tasks, files, shortcuts, registry and Windows Installer metadata

	.NOTES
	Office settings of the current user (HKCU\Software\Microsoft\Office) are removed. User documents and templates are kept

	.NOTES
	All Office 15.0 and 16.0 MSI family products are removed, including standalone ones (e.g. Microsoft Access database engine 2016)

	.NOTES
	Office 2010 and older are not removed. If they are installed, the resources shared with them are kept

	.NOTES
	Exit codes: 0 - done, 3010 - done, a restart is required
#>

#Requires -RunAsAdministrator
#Requires -Version 5.1

# Relaunch in a 64-bit host if we are running as a 32-bit process on a 64-bit OS
if ([System.Environment]::Is64BitOperatingSystem -and (-not [System.Environment]::Is64BitProcess))
{
	& "$env:SystemRoot\SysNative\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath
	exit $LASTEXITCODE
}

#region Variables
$ProgressPreference = "SilentlyContinue"

$WorkDir = Join-Path -Path $env:TEMP -ChildPath "OfficeScrub"
if (-not (Test-Path -LiteralPath $WorkDir))
{
	New-Item -Path $WorkDir -ItemType Directory -Force | Out-Null
}

$NativeView = [Microsoft.Win32.RegistryView]::Default
$RegViews = @($NativeView)
if ([System.Environment]::Is64BitOperatingSystem)
{
	$NativeView = [Microsoft.Win32.RegistryView]::Registry64
	$RegViews = @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32)
}
$Hives = @{
	HKLM = [Microsoft.Win32.RegistryHive]::LocalMachine
	HKCU = [Microsoft.Win32.RegistryHive]::CurrentUser
	HKCR = [Microsoft.Win32.RegistryHive]::ClassesRoot
}

$ProgramFilesDirs = @($env:ProgramFiles, ${env:ProgramFiles(x86)} | Where-Object -FilterScript {$_} | Select-Object -Unique)
$CommonFilesDirs = @($env:CommonProgramFiles, ${env:CommonProgramFiles(x86)} | Where-Object -FilterScript {$_} | Select-Object -Unique)
$ProfilesDir = [System.Environment]::ExpandEnvironmentVariables((Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList").ProfilesDirectory)
if (-not (Test-Path -LiteralPath $ProfilesDir))
{
	$ProfilesDir = Split-Path -Path $env:USERPROFILE -Parent
}
# Real user profiles, including Default and Public, excluding legacy junctions
$Profiles = @(Get-ChildItem -LiteralPath $ProfilesDir -Directory -Force -ErrorAction Ignore | Where-Object -FilterScript {-not ($_.Attributes -band [System.IO.FileAttributes]::ReparsePoint)} | ForEach-Object -Process {$_.FullName})

# Folders that must never be deleted, whatever the registry or Windows Installer metadata say
$ProtectedPaths = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
@(
	$env:SystemDrive, $env:SystemRoot, "$env:SystemRoot\System32", "$env:SystemRoot\SysWOW64", "$env:SystemRoot\Installer",
	$env:ProgramData, $env:PUBLIC, $ProfilesDir, "$env:ProgramData\Microsoft", "$env:ProgramData\Microsoft\Office"
) + $ProgramFilesDirs + $CommonFilesDirs + $Profiles + ($CommonFilesDirs | ForEach-Object -Process {"$_\Microsoft Shared"}) | Where-Object -FilterScript {$_} | ForEach-Object -Process {
	[void]$ProtectedPaths.Add($_.TrimEnd("\"))
}

$ARP = "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"
$WIProducts = "SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products"
$WIComponents = "SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Components"
$PermanentClient = "00000000000000000000000000000000"

# Microsoft Online Services Sign-in Assistant (x64, x86) and the Click-to-Run package
$ExtraProducts = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
@("{6C1ADE97-24E1-4AE4-AEDD-86D3A209CE60}", "{9520DDEB-237A-41DB-AA20-F2EF2360DCEB}", "{9AC08E99-230B-47E8-9721-4577B7F124EA}") | ForEach-Object -Process {
	[void]$ExtraProducts.Add($_)
}
$ExtraPackedProducts = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

# Strings that identify a Click-to-Run path
$C2RPatterns = @(
	"\ROOT\OFFICE1",
	"Microsoft Office\Root\",
	"\microsoft shared\ClickToRun",
	"\Microsoft Office\PackageManifests",
	"\Microsoft Office\PackageSunrisePolicies",
	"Microsoft Office 15",
	"Microsoft Office 16"
)

# Processes to end
$KnownProcesses = @(
	"appvshnotify.exe", "integratedoffice.exe", "integrator.exe", "firstrun.exe", "communicator.exe", "msosync.exe", "onenotem.exe",
	"iexplore.exe", "mavinject32.exe", "werfault.exe", "perfboost.exe", "roamingoffice.exe", "officeondemand.exe"
)
$C2RClientProcesses = @("officeclicktorun.exe", "officec2rclient.exe")

# Known Office type libraries
$TypeLibs = @(
	"{000204EF-0000-0000-C000-000000000046}", "{00020802-0000-0000-C000-000000000046}", "{00020813-0000-0000-C000-000000000046}",
	"{00020905-0000-0000-C000-000000000046}", "{0002123C-0000-0000-C000-000000000046}", "{00024517-0000-0000-C000-000000000046}",
	"{0002E157-0000-0000-C000-000000000046}", "{00062FFF-0000-0000-C000-000000000046}", "{0006F062-0000-0000-C000-000000000046}",
	"{0006F080-0000-0000-C000-000000000046}", "{012F24C1-35B0-11D0-BF2D-0000E8D0D146}", "{06CA6721-CB57-449E-8097-E65B9F543A1A}",
	"{07B06096-5687-4D13-9E32-12B4259C9813}", "{0A2F2FC4-26E1-457B-83EC-671B8FC4C86D}", "{0AF7F3BE-8EA9-4816-889E-3ED22871FE05}",
	"{0D452EE1-E08F-101A-852E-02608C4D0BB4}", "{0EA692EE-BB50-4E3C-AEF0-356D91732725}", "{1F8E79BA-9268-4889-ADF3-6D2AABB3C32C}",
	"{2374F0B1-3220-4C71-B702-AF799F31ABB4}", "{238AA1AC-786F-4C17-BAAB-253670B449B9}", "{28DD2950-2D4A-42B5-ABBF-500AA42E7EC1}",
	"{2A59CA0A-4F1B-44DF-A216-CB2C831E5870}", "{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}", "{2F7FC181-292B-11D2-A795-DFAA798E9148}",
	"{3120BA9F-4FC8-4A4F-AE1E-02114F421D0A}", "{31411197-A502-11D2-BBCA-00C04F8EC294}", "{3B514091-5A69-4650-87A3-607C4004C8F2}",
	"{47730B06-C23C-4FCA-8E86-42A6A1BC74F4}", "{49C40DDF-1B04-4868-B3B5-E49F120E4BFA}", "{4AC9E1DA-5BAD-4AC7-86E3-24F4CDCECA28}",
	"{4AFFC9A0-5F99-101B-AF4E-00AA003F0F07}", "{4D95030A-A3A9-4C38-ACA8-D323A2267698}", "{55A108B0-73BB-43DB-8C03-1BEF4E3D2FE4}",
	"{56D04F5D-964F-4DBF-8D23-B97989E53418}", "{5B87B6F0-17C8-11D0-AD41-00A0C90DC8D9}", "{66CDD37F-D313-4E81-8C31-4198F3E42C3C}",
	"{6911FD67-B842-4E78-80C3-2D48597C2ED0}", "{698BB59C-38F1-4CEF-92F9-7E3986E708D3}", "{6DDCE504-C0DC-4398-8BDB-11545AAA33EF}",
	"{6EFF1177-6974-4ED1-99AB-82905F931B87}", "{73720002-33A0-11E4-9B9A-00155D152105}", "{759EF423-2E8F-4200-ADF0-5B6177224BEE}",
	"{76F6F3F5-9937-11D2-93BB-00105A994D2C}", "{773F1B9A-35B9-4E95-83A0-A210F2DE3B37}", "{7D868ACD-1A5D-4A47-A247-F39741353012}",
	"{7E36E7CB-14FB-4F9E-B597-693CE6305ADC}", "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}", "{8404DD0E-7A27-4399-B1D9-6492B7DD7F7F}",
	"{8405D0DF-9FDD-4829-AEAD-8E2B0A18FEA4}", "{859D8CF5-7ADE-4DAB-8F7D-AF171643B934}", "{8E47F3A2-81A4-468E-A401-E1DEBBAE2D8D}",
	"{91493440-5A91-11CF-8700-00AA0060263B}", "{9A8120F2-2782-47DF-9B62-54F672075EA1}", "{9B7C3E2E-25D5-4898-9D85-71CEA8B2B6DD}",
	"{9B92EB61-CBC1-11D3-8C2D-00A0CC37B591}", "{9D58B963-654A-4625-86AC-345062F53232}", "{9DCE1FC0-58D3-471B-B069-653CE02DCE88}",
	"{A4D51C5D-F8BF-46CC-92CC-2B34D2D89716}", "{A717753E-C3A6-4650-9F60-472EB56A7061}", "{AA53E405-C36D-478A-BBFF-F359DF962E6D}",
	"{AAB9C2AA-6036-4AE1-A41C-A40AB7F39520}", "{AB54A09E-1604-4438-9AC7-04BE3E6B0320}", "{AC0714F2-3D04-11D1-AE7D-00A0C90F26F4}",
	"{AC2DE821-36A2-11CF-8053-00AA006009FA}", "{B30CDC65-4456-4FAA-93E3-F8A79E21891C}", "{B8812619-BDB3-11D0-B19E-00A0C91E29D8}",
	"{B9164592-D558-4EE7-8B41-F1C9F66D683A}", "{B9AA1F11-F480-4054-A84E-B5D9277E40A8}", "{BA35B84E-A623-471B-8B09-6D72DD072F25}",
	"{BDEADE33-C265-11D0-BCED-00A0C90AB50F}", "{BDEADEF0-C265-11D0-BCED-00A0C90AB50F}", "{C04E4E5E-89E6-43C0-92BD-D3F2C7FBA5C4}",
	"{C3D19104-7A67-4EB0-B459-D5B2E734D430}", "{C78F486B-F679-4AF5-9166-4E4D7EA1CEFC}", "{CA973FCA-E9C3-4B24-B864-7218FC1DA7BA}",
	"{CBA4EBC4-0C04-468D-9F69-EF3FEED03236}", "{CBBC4772-C9A4-4FE8-B34B-5EFBD68F8E27}", "{CD2194AA-11BE-4EFD-97A6-74C39C6508FF}",
	"{E0B12BAE-FC67-446C-AAE8-4FA1F00153A7}", "{E985809A-84A6-4F35-86D6-9B52119AB9D7}", "{ECD5307E-4419-43CF-8BDA-C9946AC375CF}",
	"{EDCD5812-6A06-43C3-AFAC-46EF5D14E22C}", "{EDDCFF16-3AEE-4883-BD91-0F3978640DFB}", "{EE9CFA8C-F997-4221-BE2F-85A5F603218F}",
	"{F2A7EE29-8BF6-4A6D-83F1-098E366C709C}", "{F3685D71-1FC6-4CBD-B244-E60D8C89990B}"
)

# State
$RebootRequired = $false
$ExplorerKilled = $false
$PendingDelete = New-Object -TypeName System.Collections.Generic.List[string]
$EmptyFolders = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
# Results of the Windows Installer components scan
$ScanFiles = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$ScanApps = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$ScanRegValues = New-Object -TypeName System.Collections.Generic.List[object]
$ScanComponents = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
#endregion Variables

#region Helpers
function Invoke-Process
{
	param
	(
		[string]
		$FilePath,

		[string]
		$ArgumentList,

		[int]
		$TimeoutMinutes = 60
	)

	try
	{
		$Parameters = @{
			FilePath    = $FilePath
			WindowStyle = "Hidden"
			PassThru    = $true
			ErrorAction = "Stop"
		}
		if ($ArgumentList)
		{
			$Parameters.ArgumentList = $ArgumentList
		}
		$Process = Start-Process @Parameters
		# Cache the handle, otherwise the exit code is not available
		$null = $Process.Handle

		if (-not $Process.WaitForExit($TimeoutMinutes * 60000))
		{
			return -1
		}

		return $Process.ExitCode
	}
	catch
	{
		return -1
	}
}

# Open a registry key in the given registry view. Returns $null if the key doesn't exist
function Open-RegKey
{
	param
	(
		[string]
		$Hive,

		[string]
		$Path,

		$View,

		[switch]
		$Writable
	)

	try
	{
		[Microsoft.Win32.RegistryKey]::OpenBaseKey($Hives[$Hive], $View).OpenSubKey($Path.Trim("\"), $Writable.IsPresent)
	}
	catch
	{
		$null
	}
}

# Subkey names from the 64-bit and 32-bit registry views
function Get-RegSubKey
{
	param
	(
		[string]
		$Hive,

		[string]
		$Path
	)

	$Names = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
	foreach ($View in $RegViews)
	{
		$Key = Open-RegKey -Hive $Hive -Path $Path -View $View
		if ($Key)
		{
			foreach ($Name in $Key.GetSubKeyNames())
			{
				[void]$Names.Add($Name)
			}
			$Key.Close()
		}
	}

	$Names
}

# The first found value from the 64-bit and 32-bit registry views
function Get-RegValue
{
	param
	(
		[string]
		$Hive,

		[string]
		$Path,

		[string]
		$Name
	)

	foreach ($View in $RegViews)
	{
		$Key = Open-RegKey -Hive $Hive -Path $Path -View $View
		if ($Key)
		{
			$Value = $Key.GetValue($Name, $null)
			$Key.Close()
			if ($null -ne $Value)
			{
				return $Value
			}
		}
	}
}

# Remove all deny rules from a registry key and its subkeys
function Reset-RegKeyAccess
{
	param
	(
		[Microsoft.Win32.RegistryKey]
		$Key,

		[string]
		$Name
	)

	$Rights = [System.Security.AccessControl.RegistryRights]"ReadKey, ChangePermissions"
	$SubKey = $Key.OpenSubKey($Name, [Microsoft.Win32.RegistryKeyPermissionCheck]::ReadWriteSubTree, $Rights)
	if (-not $SubKey)
	{
		return
	}

	$Acl = $SubKey.GetAccessControl([System.Security.AccessControl.AccessControlSections]::Access)
	$DenyRules = @($Acl.GetAccessRules($true, $false, [System.Security.Principal.SecurityIdentifier]) | Where-Object -FilterScript {$_.AccessControlType -eq "Deny"})
	if ($DenyRules)
	{
		foreach ($Rule in $DenyRules)
		{
			[void]$Acl.RemoveAccessRule($Rule)
		}
		$SubKey.SetAccessControl($Acl)
	}
	foreach ($Child in $SubKey.GetSubKeyNames())
	{
		Reset-RegKeyAccess -Key $SubKey -Name $Child
	}
	$SubKey.Close()
}

function Remove-RegKey
{
	param
	(
		[string]
		$Hive,

		[string]
		$Path,

		# All views by default
		$View
	)

	$Path = $Path.Trim("\")
	$Index = $Path.LastIndexOf("\")
	# Never delete a hive root or a first-level key
	if ($Index -lt 1)
	{
		return
	}
	$Parent = $Path.Substring(0, $Index)
	$Leaf = $Path.Substring($Index + 1)

	$Views = $RegViews
	if ($null -ne $View)
	{
		$Views = @($View)
	}

	foreach ($CurrentView in $Views)
	{
		$Key = Open-RegKey -Hive $Hive -Path $Parent -View $CurrentView -Writable
		if ($Key)
		{
			$SubKey = $null
			try
			{
				$SubKey = $Key.OpenSubKey($Leaf)
			}
			catch {}

			if ($SubKey)
			{
				$SubKey.Close()
				try
				{
					$Key.DeleteSubKeyTree($Leaf, $false)
				}
				catch
				{
					# Some Office keys have the "Everyone: Deny Delete" rule. Remove the deny rules and try again
					try
					{
						Reset-RegKeyAccess -Key $Key -Name $Leaf
						$Key.DeleteSubKeyTree($Leaf, $false)
					}
					catch {}
				}
			}
			$Key.Close()
		}
	}
}

function Remove-RegValue
{
	param
	(
		[string]
		$Hive,

		[string]
		$Path,

		# Empty string is for the default value
		[string]
		$Name,

		[switch]
		$SkipMultiString
	)

	foreach ($View in $RegViews)
	{
		$Key = Open-RegKey -Hive $Hive -Path $Path -View $View -Writable
		if ($Key)
		{
			try
			{
				if ($null -ne $Key.GetValue($Name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames))
				{
					if (-not ($SkipMultiString -and ($Key.GetValueKind($Name) -eq [Microsoft.Win32.RegistryValueKind]::MultiString)))
					{
						$Key.DeleteValue($Name, $false)
					}
				}
			}
			catch {}
			$Key.Close()
		}
	}
}

# Convert a Windows Installer packed GUID (32 chars) to a regular one, and vice versa
$PackedOrder = @(7, 6, 5, 4, 3, 2, 1, 0, 11, 10, 9, 8, 15, 14, 13, 12, 17, 16, 19, 18, 21, 20, 23, 22, 25, 24, 27, 26, 29, 28, 31, 30)
function ConvertFrom-PackedGuid
{
	param
	(
		[string]
		$Packed
	)

	if ($Packed -notmatch "^[0-9A-Fa-f]{32}$")
	{
		return ""
	}

	$Source = $Packed.ToUpper()
	$Builder = New-Object -TypeName System.Text.StringBuilder -ArgumentList 32
	foreach ($Index in $PackedOrder)
	{
		[void]$Builder.Append($Source[$Index])
	}
	$Plain = $Builder.ToString()

	"{$($Plain.Substring(0, 8))-$($Plain.Substring(8, 4))-$($Plain.Substring(12, 4))-$($Plain.Substring(16, 4))-$($Plain.Substring(20, 12))}"
}

function ConvertTo-PackedGuid
{
	param
	(
		[string]
		$Guid
	)

	$Source = ($Guid -replace "[{}-]").ToUpper()
	if ($Source -notmatch "^[0-9A-F]{32}$")
	{
		return ""
	}

	$Builder = New-Object -TypeName System.Text.StringBuilder -ArgumentList 32
	foreach ($Index in $PackedOrder)
	{
		[void]$Builder.Append($Source[$Index])
	}

	$Builder.ToString()
}

# Decode a Windows Installer squished GUID (20 chars, base85) used in the published components
$SquishedAlphabet = '!$%&''()*+,-.0123456789=?@ABCDEFGHIJKLMNOPQRSTUVWXYZ[]^_`abcdefghijklmnopqrstuvwxyz{}~'
function ConvertFrom-SquishedGuid
{
	param
	(
		[string]
		$Squished
	)

	if ($Squished.Length -lt 20)
	{
		return ""
	}

	$Hex = ""
	for ($Group = 0; $Group -lt 4; $Group++)
	{
		[uint64]$Total = 0
		[uint64]$Power = 1
		for ($i = 0; $i -lt 5; $i++)
		{
			$Index = $SquishedAlphabet.IndexOf($Squished[$Group * 5 + $i])
			if ($Index -lt 0)
			{
				return ""
			}
			$Total += [uint64]$Index * $Power
			$Power *= 85
		}
		if ($Total -gt [uint32]::MaxValue)
		{
			return ""
		}
		$Hex += "{0:X8}" -f $Total
	}

	"{" + $Hex.Substring(0, 8) + "-" + $Hex.Substring(12, 4) + "-" + $Hex.Substring(8, 4) + "-" + $Hex.Substring(22, 2) + $Hex.Substring(20, 2) + "-" +
	$Hex.Substring(18, 2) + $Hex.Substring(16, 2) + $Hex.Substring(30, 2) + $Hex.Substring(28, 2) + $Hex.Substring(26, 2) + $Hex.Substring(24, 2) + "}"
}

# Check whether a product code (or an upgrade code) is in the removal scope:
# all Office 15.0 and 16.0 MSI products, including the Click-to-Run integration packages, and the Click-to-Run package itself
function Test-OfficeProduct
{
	param
	(
		[string]
		$ProductCode
	)

	if ($ProductCode.Length -ne 38)
	{
		return $false
	}
	if ($ExtraProducts.Contains($ProductCode))
	{
		return $true
	}
	if ($ProductCode -match "^\{[0-9A-F]{2}(\d{2})[0-9A-F]{4}-([0-9A-F]{4})-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]000000FF1CE\}$")
	{
		return ([int]$Matches[1] -ge 15)
	}

	return $false
}

# The same for a packed GUID with a cheap pre-check to speed up scanning of thousands of entries
function Test-PackedOfficeProduct
{
	param
	(
		[string]
		$Packed
	)

	if ($Packed.Length -ne 32)
	{
		return $false
	}
	if ((-not $Packed.EndsWith("0000F01FEC", [System.StringComparison]::OrdinalIgnoreCase)) -and (-not $ExtraPackedProducts.Contains($Packed)))
	{
		return $false
	}

	Test-OfficeProduct -ProductCode (ConvertFrom-PackedGuid -Packed $Packed)
}

function Test-C2RPath
{
	param
	(
		[string]
		$Value
	)

	if ($Value)
	{
		foreach ($Pattern in $C2RPatterns)
		{
			if ($Value.IndexOf($Pattern, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)
			{
				return $true
			}
		}
	}

	return $false
}

# Check whether a path is inside one of the Office MSI install folders
function Test-MsiOfficePath
{
	param
	(
		[string]
		$Value
	)

	if ($Value)
	{
		foreach ($Root in $MsiInstallRoots)
		{
			if ($Value.StartsWith("$Root\", [System.StringComparison]::OrdinalIgnoreCase))
			{
				return $true
			}
		}
	}

	return $false
}

function Stop-OfficeProcess
{
	param
	(
		# Leave the Click-to-Run client alive: it is needed for a regular uninstall
		[switch]
		$KeepC2RClient
	)

	$Stopped = $false
	foreach ($Process in @(Get-CimInstance -ClassName Win32_Process -ErrorAction Ignore))
	{
		if (($Process.ProcessId -eq $PID) -or (-not $Process.Name))
		{
			continue
		}

		$Name = $Process.Name.ToLower()
		$Path = $Process.ExecutablePath
		if ($C2RClientProcesses -contains $Name)
		{
			$Stop = -not $KeepC2RClient
		}
		else
		{
			$Stop = ($KnownProcesses -contains $Name) -or ($Path -and ((Test-C2RPath -Value $Path) -or (Test-MsiOfficePath -Value $Path) -or $ScanApps.Contains($Path)))
		}

		if ($Stop)
		{
			Stop-Process -Id $Process.ProcessId -Force -ErrorAction Ignore
			$Stopped = $true
		}
	}

	if ($Stopped)
	{
		Start-Sleep -Seconds 3
	}
}

function Remove-OfficeService
{
	param
	(
		[string]
		$Name
	)

	$Service = Get-CimInstance -ClassName Win32_Service -Filter "Name = '$Name'" -ErrorAction Ignore
	if (-not $Service)
	{
		return
	}

	Stop-Service -Name $Name -Force -ErrorAction Ignore
	$Service = Get-CimInstance -ClassName Win32_Service -Filter "Name = '$Name'" -ErrorAction Ignore
	if ($Service.ProcessId)
	{
		Stop-Process -Id $Service.ProcessId -Force -ErrorAction Ignore
	}
	& "$env:SystemRoot\System32\sc.exe" delete $Name | Out-Null
}

# Delete a file or a folder. What cannot be deleted now will be deleted on the next restart
function Remove-Path
{
	param
	(
		[string]
		$Path
	)

	if (-not $Path)
	{
		return
	}
	$Path = $Path.TrimEnd("\")
	if (($Path.Length -lt 4) -or $ProtectedPaths.Contains($Path) -or (-not (Test-Path -LiteralPath $Path)))
	{
		return
	}

	[void]$EmptyFolders.Add((Split-Path -Path $Path -Parent))

	if (Test-Path -LiteralPath $Path -PathType Leaf)
	{
		Remove-Item -LiteralPath $Path -Force -ErrorAction Ignore
		if (Test-Path -LiteralPath $Path)
		{
			$PendingDelete.Add($Path)
		}
		return
	}

	# rd doesn't follow junctions and doesn't stop on the first locked file
	$null = Invoke-Process -FilePath "$env:SystemRoot\System32\cmd.exe" -ArgumentList "/d /c rd /s /q `"$Path`""
	if (-not (Test-Path -LiteralPath $Path))
	{
		return
	}

	# Something holds the files. End the Office apps again and, as a last resort, File Explorer with the Office shell extensions loaded
	Stop-OfficeProcess
	if (-not $script:ExplorerKilled)
	{
		$script:ExplorerKilled = $true
		Stop-Process -Name explorer -Force -ErrorAction Ignore
		Start-Sleep -Seconds 2
	}
	$null = Invoke-Process -FilePath "$env:SystemRoot\System32\cmd.exe" -ArgumentList "/d /c rd /s /q `"$Path`""
	if (-not (Test-Path -LiteralPath $Path))
	{
		return
	}

	Get-ChildItem -LiteralPath $Path -Recurse -Force -File -ErrorAction Ignore | ForEach-Object -Process {$PendingDelete.Add($_.FullName)}
	Get-ChildItem -LiteralPath $Path -Recurse -Force -Directory -ErrorAction Ignore | Sort-Object -Property {$_.FullName.Length} -Descending | ForEach-Object -Process {$PendingDelete.Add($_.FullName)}
	$PendingDelete.Add($Path)
}

# Delete a folder if it is empty, then its empty parents. Only Office and Start menu folders are touched
function Remove-EmptyFolder
{
	param
	(
		[string]
		$Path
	)

	while ($Path)
	{
		$Path = $Path.TrimEnd("\")
		$IsOfficeFolder = $Path -match "\\(Microsoft Office( 1[56])?|Microsoft Shared|MSOCache|MSECache|ClickToRun|OfficeSoftwareProtectionPlatform)(\\|$)"
		$IsStartMenuFolder = ($Path -match "\\Start Menu\\Programs\\.+") -and ($Path -notmatch "\\Start Menu\\Programs\\Startup$")
		if ((-not ($IsOfficeFolder -or $IsStartMenuFolder)) -or $ProtectedPaths.Contains($Path) -or (-not (Test-Path -LiteralPath $Path -PathType Container)))
		{
			return
		}
		if (@(Get-ChildItem -LiteralPath $Path -Force -ErrorAction Ignore).Count -ne 0)
		{
			return
		}

		Remove-Item -LiteralPath $Path -Force -ErrorAction Ignore
		if (Test-Path -LiteralPath $Path)
		{
			return
		}
		$Path = Split-Path -Path $Path -Parent
	}
}

# Late-bound access to the Windows Installer automation interface
function Invoke-Msi
{
	param
	(
		$Object,

		[string]
		$Member,

		[System.Reflection.BindingFlags]
		$Type,

		[object[]]
		$Arguments
	)

	, $Object.GetType().InvokeMember($Member, $Type, $null, $Object, $Arguments)
}

# Read a property from the Property table of an .msi file
function Get-MsiFileProperty
{
	param
	(
		[string]
		$Path,

		[string]
		$Property
	)

	$Database = $View = $Record = $null
	try
	{
		$Database = Invoke-Msi -Object $Installer -Member OpenDatabase -Type InvokeMethod -Arguments @($Path, 0)
		$View = Invoke-Msi -Object $Database -Member OpenView -Type InvokeMethod -Arguments @("SELECT ``Value`` FROM ``Property`` WHERE ``Property`` = '$Property'")
		$null = Invoke-Msi -Object $View -Member Execute -Type InvokeMethod
		$Record = Invoke-Msi -Object $View -Member Fetch -Type InvokeMethod
		if ($Record)
		{
			[string](Invoke-Msi -Object $Record -Member StringData -Type GetProperty -Arguments @(1))
		}
		$null = Invoke-Msi -Object $View -Member Close -Type InvokeMethod
	}
	catch {}
	finally
	{
		foreach ($ComObject in @($Record, $View, $Database))
		{
			if ($ComObject)
			{
				[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ComObject)
			}
		}
	}
}

# Get all files of an .msi file grouped by the component ID
function Get-MsiComponentFile
{
	param
	(
		[string]
		$Path
	)

	$Map = @{}
	$Database = $View = $null
	try
	{
		$Query = "SELECT ``Component``.``ComponentId``, ``File``.``FileName`` FROM ``Component``, ``File`` WHERE ``Component``.``Component`` = ``File``.``Component_``"
		$Database = Invoke-Msi -Object $Installer -Member OpenDatabase -Type InvokeMethod -Arguments @($Path, 0)
		$View = Invoke-Msi -Object $Database -Member OpenView -Type InvokeMethod -Arguments @($Query)
		$null = Invoke-Msi -Object $View -Member Execute -Type InvokeMethod
		while ($Record = Invoke-Msi -Object $View -Member Fetch -Type InvokeMethod)
		{
			$ComponentId = [string](Invoke-Msi -Object $Record -Member StringData -Type GetProperty -Arguments @(1))
			# "short|long" file name
			$FileName = ([string](Invoke-Msi -Object $Record -Member StringData -Type GetProperty -Arguments @(2))).Split("|")[-1]
			if ($ComponentId -and $FileName)
			{
				if (-not $Map.ContainsKey($ComponentId))
				{
					$Map[$ComponentId] = New-Object -TypeName System.Collections.Generic.List[string]
				}
				$Map[$ComponentId].Add($FileName)
			}
			[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Record)
		}
		$null = Invoke-Msi -Object $View -Member Close -Type InvokeMethod
	}
	catch {}
	finally
	{
		foreach ($ComObject in @($View, $Database))
		{
			if ($ComObject)
			{
				[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ComObject)
			}
		}
	}

	$Map
}

# Product codes of all per-machine products registered with Windows Installer
function Get-InstalledProduct
{
	$Products = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
	foreach ($Packed in @(Get-RegSubKey -Hive HKLM -Path $WIProducts) + @(Get-RegSubKey -Hive HKCR -Path "Installer\Products"))
	{
		$ProductCode = ConvertFrom-PackedGuid -Packed $Packed
		if ($ProductCode)
		{
			[void]$Products.Add($ProductCode)
		}
	}

	$Products
}
#endregion Helpers

#region Detection
# Delete Windows Installer metadata entries with invalid names: they break the Windows Installer API
function Repair-InstallerMetadata
{
	$Locations = @(
		@("HKCU", "Software\Classes\Installer\Products"),
		@("HKCR", "Installer\Products"),
		@("HKLM", $WIProducts),
		@("HKLM", $WIComponents),
		@("HKCR", "Installer\Components")
	)
	foreach ($Location in $Locations)
	{
		foreach ($SubKey in @(Get-RegSubKey -Hive $Location[0] -Path $Location[1]))
		{
			if ($SubKey.Length -ne 32)
			{
				Remove-RegKey -Hive $Location[0] -Path "$($Location[1])\$SubKey"
			}
		}
	}
}

# Find Click-to-Run package folders, GUIDs, and "Programs and Features" entries
function Find-C2R
{
	$script:C2RPackages = New-Object -TypeName System.Collections.Generic.List[object]
	$script:C2RArpEntries = New-Object -TypeName System.Collections.Generic.List[string]
	$script:C2RUninstallString = $null
	$script:C2RVersion = 0

	foreach ($Key in @("SOFTWARE\Microsoft\Office\15.0\ClickToRun", "SOFTWARE\Microsoft\Office\16.0\ClickToRun", "SOFTWARE\Microsoft\Office\ClickToRun"))
	{
		$Folder = [string](Get-RegValue -Hive HKLM -Path $Key -Name PackageFolder)
		$Guid = [string](Get-RegValue -Hive HKLM -Path $Key -Name PackageGUID)
		if ($Folder)
		{
			$script:C2RPackages.Add([PSCustomObject]@{Folder = $Folder.TrimEnd("\"); Guid = $Guid})
		}
		if ($Guid)
		{
			[void]$ExtraProducts.Add("{$($Guid.Trim('{}'))}")
		}
	}
	# Fallback to the default locations
	foreach ($Dir in $ProgramFilesDirs)
	{
		foreach ($Folder in @("$Dir\Microsoft Office 15", "$Dir\Microsoft Office 16", "$Dir\Microsoft Office"))
		{
			$IsPackage = Test-Path -LiteralPath $Folder
			if ($Folder.EndsWith("\Microsoft Office"))
			{
				$IsPackage = Test-Path -LiteralPath "$Folder\PackageManifests"
			}
			if ($IsPackage -and (-not ($script:C2RPackages | Where-Object -FilterScript {$_.Folder -eq $Folder})))
			{
				$script:C2RPackages.Add([PSCustomObject]@{Folder = $Folder; Guid = "9AC08E99-230B-47E8-9721-4577B7F124EA"})
			}
		}
	}
	foreach ($ProductCode in $ExtraProducts)
	{
		[void]$ExtraPackedProducts.Add((ConvertTo-PackedGuid -Guid $ProductCode))
	}

	if ($null -ne (Get-RegValue -Hive HKLM -Path "SOFTWARE\Microsoft\Office\15.0\ClickToRun\ProductReleaseIDs\Active\culture" -Name "x-none"))
	{
		$script:C2RVersion = 15
	}
	if (($null -ne (Get-RegValue -Hive HKLM -Path "SOFTWARE\Microsoft\Office\ClickToRun\ProductReleaseIDs\Active\culture" -Name "x-none")) -or
		($null -ne (Get-RegValue -Hive HKLM -Path "SOFTWARE\Microsoft\Office\ClickToRun\ProductReleaseIDs" -Name ActiveConfiguration)))
	{
		$script:C2RVersion = 16
	}

	foreach ($Entry in @(Get-RegSubKey -Hive HKLM -Path $ARP))
	{
		$UninstallString = [string](Get-RegValue -Hive HKLM -Path "$ARP\$Entry" -Name UninstallString)
		$IsClient = $UninstallString -match "OfficeClickToRun\.exe"
		if ($IsClient -or ($UninstallString -match "Microsoft Office 1"))
		{
			$script:C2RArpEntries.Add($Entry)
			# Prefer the entry of a product itself over its proofing tools
			if ($IsClient -and ((-not $script:C2RUninstallString) -or ($script:C2RUninstallString -match "\.proof")))
			{
				$script:C2RUninstallString = $UninstallString.Trim()
			}
		}
	}
}

# Find Office MSI products
function Find-MsiOffice
{
	# Office 15.0 and 16.0 suites: "Programs and Features" entries like Office16.PROPLUS
	$script:MsiSuites = New-Object -TypeName System.Collections.Generic.List[string]
	foreach ($Entry in @(Get-RegSubKey -Hive HKLM -Path $ARP))
	{
		$PackageRefs = Get-RegValue -Hive HKLM -Path "$ARP\$Entry" -Name PackageRefs
		$DisplayVersion = [string](Get-RegValue -Hive HKLM -Path "$ARP\$Entry" -Name DisplayVersion)
		if (($null -ne $PackageRefs) -and ($DisplayVersion -match "^1[56]\."))
		{
			$script:MsiSuites.Add($Entry)
		}
	}

	# Office 2010 and older stay intact, so the resources shared with them must be kept
	$script:LegacyOffice = $false
	foreach ($ProductCode in @(Get-InstalledProduct))
	{
		if (($ProductCode -match "^\{[0-9A-F]{2}1[24][0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]000000FF1CE\}$") -or
			($ProductCode -match "(78E1-11D2-B60F-006097C998E7|6000-11D3-8CFE-0[01]50048383C9|BDCA-11D1-B7AE-00C04FB92F3D|6D54-11D4-BEE3-00C04F990354)\}$"))
		{
			$script:LegacyOffice = $true
		}
	}

	# Office 15.0 and 16.0 MSI install folders
	$script:MsiInstallRoots = @(
		foreach ($Version in @("15.0", "16.0"))
		{
			foreach ($View in $RegViews)
			{
				$Key = Open-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Office\$Version\Common\InstallRoot" -View $View
				if ($Key)
				{
					[string]$Key.GetValue("Path")
					$Key.Close()
				}
			}
		}
		foreach ($Dir in $ProgramFilesDirs)
		{
			"$Dir\Microsoft Office\Office15"
			"$Dir\Microsoft Office\Office16"
		}
	) | Where-Object -FilterScript {$_} | ForEach-Object -Process {$_.TrimEnd("\")} | Where-Object -FilterScript {($_.Length -gt 3) -and (-not $ProtectedPaths.Contains($_))} | Select-Object -Unique
}

# Scan Windows Installer components to find the files and registry values that belong only to the products being removed
function Find-ComponentResource
{
	$Root = Open-RegKey -Hive HKLM -Path $WIComponents -View $NativeView
	if (-not $Root)
	{
		return
	}

	$MsiFiles = @{}
	foreach ($Component in $Root.GetSubKeyNames())
	{
		$Key = $null
		try
		{
			$Key = $Root.OpenSubKey($Component)
		}
		catch {}
		if ((-not $Key) -or ($Component.Length -ne 32))
		{
			continue
		}

		$OfficeClient = $null
		$OtherClients = $false
		foreach ($Client in $Key.GetValueNames())
		{
			if ($Client -eq $PermanentClient)
			{
				continue
			}
			if (Test-PackedOfficeProduct -Packed $Client)
			{
				if (-not $OfficeClient)
				{
					$OfficeClient = $Client
				}
			}
			else
			{
				$OtherClients = $true
			}
		}

		# The component goes away only if all its clients are being removed
		if ($OfficeClient -and (-not $OtherClients))
		{
			[void]$ScanComponents.Add($Component)
			$KeyPath = [string]$Key.GetValue($OfficeClient)

			if ($KeyPath -match "^[02]([0-2]):\\?(.+)$")
			{
				# Registry key path: 00 - HKCR, 01 - HKCU, 02 - HKLM (2x for the 64-bit ones)
				$Hive = @("HKCR", "HKCU", "HKLM")[[int]$Matches[1]]
				$RegPath = $Matches[2]
				$Index = $RegPath.LastIndexOf("\")
				if ($Index -gt 0)
				{
					# A trailing backslash means the default value of the key
					$ScanRegValues.Add([PSCustomObject]@{Hive = $Hive; Path = $RegPath.Substring(0, $Index); Name = $RegPath.Substring($Index + 1)})
				}
			}
			elseif ($KeyPath.Length -gt 4)
			{
				# File or folder key path. "C?\..." marks a shared DLL
				$KeyPath = $KeyPath.Substring(0, 1) + ":" + $KeyPath.Substring(2)
				if (Test-Path -LiteralPath $KeyPath)
				{
					$Folder = $KeyPath.TrimEnd("\")
					if (Test-Path -LiteralPath $KeyPath -PathType Leaf)
					{
						$Folder = Split-Path -Path $KeyPath -Parent
					}
					[void]$EmptyFolders.Add($Folder)

					# Get the file names of the component from the cached .msi file of the product
					if (-not $MsiFiles.ContainsKey($OfficeClient))
					{
						$MsiFiles[$OfficeClient] = @{}
						$LocalPackage = [string](Get-RegValue -Hive HKLM -Path "$WIProducts\$OfficeClient\InstallProperties" -Name LocalPackage)
						if ($LocalPackage -and (Test-Path -LiteralPath $LocalPackage))
						{
							$MsiFiles[$OfficeClient] = Get-MsiComponentFile -Path $LocalPackage
						}
					}
					foreach ($FileName in $MsiFiles[$OfficeClient][(ConvertFrom-PackedGuid -Packed $Component)])
					{
						# Smart tags file is shared with the previous Office versions
						if (($FileName -eq "FPERSON.DLL") -and $LegacyOffice)
						{
							continue
						}

						$File = "$Folder\$FileName"
						[void]$ScanFiles.Add($File)
						if ($FileName -match "\.exe$" -and ($FileName -notmatch "^(setup|ose|ose64|osppsvc|explorer)\.exe$"))
						{
							[void]$ScanApps.Add($File)
						}
					}
				}
			}
		}
		$Key.Close()
	}
	$Root.Close()
}
#endregion Detection

#region Preparation
# Remove Office licenses from the Software Protection Platform and the local license cache
function Remove-License
{
	if (-not $LegacyOffice)
	{
		$Query = "SELECT ID, Name, PartialProductKey FROM SoftwareLicensingProduct WHERE ApplicationId = '0ff1ce15-a989-479d-af46-f275c6370663' AND PartialProductKey IS NOT NULL"
		foreach ($License in @(Get-CimInstance -Query $Query -ErrorAction Ignore))
		{
			$null = Invoke-CimMethod -InputObject $License -MethodName UninstallProductKey -ErrorAction Ignore
		}
	}

	foreach ($UserProfile in $Profiles)
	{
		Remove-Path -Path "$UserProfile\AppData\Local\Microsoft\Office\Licenses"
	}
}

# Delete the registry items that make File Explorer and Windows Shell lock the Office files
function Remove-ShellIntegration
{
	if ($LegacyOffice)
	{
		return
	}

	# Protocol handlers, context menu handlers
	Remove-RegKey -Hive HKLM -Path "SOFTWARE\Classes\Protocols\Handler\osf"
	foreach ($CLSID in @("{573FFD05-2805-47C2-BCE0-5F19512BEB8D}", "{8BA85C75-763B-4103-94EB-9470F12FE0F7}", "{CD55129A-B1A1-438E-A425-CEBC7DC684EE}", "{D0498E0A-45B7-42AE-A9AA-ABA463DBD3BF}", "{E768CD3B-BDDC-436D-9C13-E1B39CA257B1}"))
	{
		Remove-RegKey -Hive HKLM -Path "SOFTWARE\Classes\CLSID\$CLSID"
	}

	# Groove icon overlays
	foreach ($Overlay in @("Microsoft SPFS Icon Overlay 1 (ErrorConflict)", "Microsoft SPFS Icon Overlay 2 (SyncInProgress)", "Microsoft SPFS Icon Overlay 3 (InSync)"))
	{
		Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\ShellIconOverlayIdentifiers\$Overlay"
	}

	# Shell extensions
	$Approved = @(
		"{B28AA736-876B-46DA-B3A8-84C5E30BA492}", "{8B02D659-EBBB-43D7-9BBA-52CF22C5B025}", "{0875DCB6-C686-4243-9432-ADCCF0B9F2D7}", "{42042206-2D85-11D3-8CFF-005004838597}",
		"{993BE281-6695-4BA5-8A2A-7AACBFAAB69E}", "{C41662BB-1FA0-4CE0-8DC5-9B7F8279FF97}", "{506F4668-F13E-4AA1-BB04-B43203AB3CC0}", "{D66DC78C-4F61-447F-942B-3FB6980118CF}",
		"{46137B78-0EC3-426D-8B89-FF7C3A458B5E}", "{8BA85C75-763B-4103-94EB-9470F12FE0F7}", "{CD55129A-B1A1-438E-A425-CEBC7DC684EE}", "{D0498E0A-45B7-42AE-A9AA-ABA463DBD3BF}",
		"{E768CD3B-BDDC-436D-9C13-E1B39CA257B1}"
	)
	foreach ($CLSID in $Approved)
	{
		Remove-RegValue -Hive HKLM -Path "SOFTWARE\Microsoft\Windows\CurrentVersion\Shell Extensions\Approved" -Name $CLSID
	}

	# Browser helper objects
	foreach ($CLSID in @("{31D09BA0-12F5-4CCE-BE8A-2923E76605DA}", "{B4F3A835-0E21-4959-BA22-42B3008E02FF}", "{D0498E0A-45B7-42AE-A9AA-ABA463DBD3BF}"))
	{
		Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Browser Helper Objects\$CLSID"
	}

	# OneNote namespace extension, web sites, disk cleanup handler
	Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Desktop\NameSpace\{0875DCB6-C686-4243-9432-ADCCF0B9F2D7}"
	Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Desktop\NameSpace\{B28AA736-876B-46DA-B3A8-84C5E30BA492}"
	Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\NetworkNeighborhood\NameSpace\{46137B78-0EC3-426D-8B89-FF7C3A458B5E}"
	Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\VolumeCaches\Microsoft Office Temp Files"
}

function Remove-OfficeTask
{
	$Known = @(
		"FF_INTEGRATEDstreamSchedule", "FF_INTEGRATEDUPDATEDETECTION", "C2RAppVLoggingStart", "Office 15 Subscription Heartbeat",
		"Microsoft Office 15 Sync Maintenance for {d068b555-9700-40b8-992c-f866287b06c1}", "Office Background Streaming", "Office Subscription Maintenance",
		"OfficeInventoryAgentFallBack", "OfficeTelemetryAgentFallBack", "OfficeInventoryAgentLogOn", "OfficeTelemetryAgentLogOn",
		"Office Automatic Updates", "Office ClickToRun Service Monitor"
	)
	foreach ($Task in @(Get-ScheduledTask -ErrorAction Ignore))
	{
		$IsKnown = ($Known -contains $Task.TaskName) -and (($Task.TaskPath -eq "\") -or ($Task.TaskPath -eq "\Microsoft\Office\"))
		# Tasks of the newer Click-to-Run builds
		$IsC2R = ($Task.TaskPath -eq "\Microsoft\Office\") -and ($Task.Actions | Where-Object -FilterScript {Test-C2RPath -Value $_.Execute})
		if ($IsKnown -or $IsC2R)
		{
			Unregister-ScheduledTask -TaskName $Task.TaskName -TaskPath $Task.TaskPath -Confirm:$false -ErrorAction Ignore
		}
	}

	# Delete the \Microsoft\Office task folder if it is empty
	try
	{
		$Scheduler = New-Object -ComObject Schedule.Service
		$Scheduler.Connect()
		$Folder = $Scheduler.GetFolder("\Microsoft\Office")
		if (($Folder.GetTasks(1).Count -eq 0) -and ($Folder.GetFolders(0).Count -eq 0))
		{
			$Scheduler.GetFolder("\Microsoft").DeleteFolder("Office", 0)
		}
	}
	catch {}
}

# Remove the packages that Click-to-Run registers for its helper apps
function Remove-OfficeAppx
{
	foreach ($Name in @("Microsoft.Office.ActionsServer", "Microsoft.OfficePushNotificationUtility", "aimgr"))
	{
		foreach ($Package in @(Get-AppxPackage -Name $Name -AllUsers -ErrorAction Ignore))
		{
			Remove-AppxPackage -Package $Package.PackageFullName -AllUsers -ErrorAction Ignore
		}
	}
}

# Unpin and delete the shortcuts that point to the products being removed
function Remove-OfficeShortcut
{
	$Roots = @("$env:ProgramData\Microsoft\Windows\Start Menu")
	foreach ($UserProfile in $Profiles)
	{
		$Roots += "$UserProfile\Desktop"
		$Roots += "$UserProfile\AppData\Roaming\Microsoft\Windows\Start Menu"
		$Roots += "$UserProfile\AppData\Roaming\Microsoft\Windows\SendTo"
		$Roots += "$UserProfile\AppData\Roaming\Microsoft\Internet Explorer\Quick Launch"
	}
	$Roots = @($Roots | Where-Object -FilterScript {Test-Path -LiteralPath $_})
	if (-not $Roots)
	{
		return
	}

	$WshShell = New-Object -ComObject WScript.Shell
	$Shell = New-Object -ComObject Shell.Application

	foreach ($Shortcut in @(Get-ChildItem -LiteralPath $Roots -Filter *.lnk -Recurse -Force -File -ErrorAction Ignore))
	{
		$Target = $null
		try
		{
			$Target = $WshShell.CreateShortcut($Shortcut.FullName).TargetPath
		}
		catch {}
		if (-not $Target)
		{
			continue
		}

		$Delete = $false
		if ($Target -match "\{[0-9A-Fa-f-]{36}\}")
		{
			# Windows Installer shortcut
			$Delete = Test-OfficeProduct -ProductCode $Matches[0]
		}
		elseif ((Test-C2RPath -Value $Target) -or $ScanApps.Contains($Target))
		{
			$Delete = $true
		}
		elseif ((-not (Test-Path -LiteralPath $Target)) -and ($Target -match "\\Office1[56]\\"))
		{
			# Office shortcut with a non-existent target
			$Delete = $true
		}

		if ($Delete)
		{
			if ($Shortcut.FullName -match "\\User Pinned\\TaskBar\\")
			{
				try
				{
					$Shell.NameSpace($Shortcut.DirectoryName).ParseName($Shortcut.Name).InvokeVerb("taskbarunpin")
				}
				catch {}
			}
			Remove-Item -LiteralPath $Shortcut.FullName -Force -ErrorAction Ignore
			[void]$EmptyFolders.Add($Shortcut.DirectoryName)
		}
	}

	foreach ($ComObject in @($WshShell, $Shell))
	{
		[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ComObject)
	}
}
#endregion Preparation

#region Uninstall
# Delete "Programs and Features" entries of the products being removed
function Remove-ArpEntry
{
	foreach ($Entry in @(Get-RegSubKey -Hive HKLM -Path $ARP))
	{
		$IsProduct = ($Entry.Length -ge 38) -and (Test-OfficeProduct -ProductCode $Entry.Substring(0, 38))
		if ($IsProduct -or ($MsiSuites -contains $Entry) -or ($C2RArpEntries -contains $Entry))
		{
			Remove-RegKey -Hive HKLM -Path "$ARP\$Entry"
		}
	}
}

# Remove Office 16.0 MSI suites by calling their own setup.exe
function Uninstall-MsiSuite
{
	if (-not $MsiSuites.Count)
	{
		return
	}

	# The Office Source Engine service has to be installed, not disabled, and running as LocalSystem
	$OSE = @(Get-CimInstance -ClassName Win32_Service -Filter "Name LIKE 'ose%'" -ErrorAction Ignore)
	if (-not $OSE)
	{
		return
	}
	foreach ($Service in $OSE)
	{
		if ($Service.StartMode -eq "Disabled")
		{
			Set-Service -Name $Service.Name -StartupType Manual -ErrorAction Ignore
		}
		if ($Service.StartName -ne "LocalSystem")
		{
			$null = Invoke-CimMethod -InputObject $Service -MethodName Change -Arguments @{StartName = "LocalSystem"; StartPassword = ""} -ErrorAction Ignore
		}
	}

	foreach ($Entry in $MsiSuites)
	{
		# Office16.PROPLUS -> PROPLUS
		$Sku = $Entry.Substring($Entry.IndexOf(".") + 1).ToUpper()
		$UninstallString = [string](Get-RegValue -Hive HKLM -Path "$ARP\$Entry" -Name UninstallString)
		if (-not $UninstallString)
		{
			continue
		}

		$Dll = ""
		if ($UninstallString -match "(?i)\s(/dll\s.+)$")
		{
			$Dll = " " + $Matches[1].Trim()
		}
		$Setup = ($UninstallString -replace "\s/.*$").Trim().Trim('"')
		if (-not (Test-Path -LiteralPath $Setup -PathType Leaf))
		{
			# Office16.PROPLUS -> Office16
			$Folder = $Entry.Split(".")[0]
			$Setup = $CommonFilesDirs | ForEach-Object -Process {"$_\Microsoft Shared\$Folder\Office Setup Controller\setup.exe"} | Where-Object -FilterScript {Test-Path -LiteralPath $_} | Select-Object -First 1
		}
		if (-not $Setup)
		{
			continue
		}

		$Config = "$WorkDir\config.xml"
		@(
			"<Configuration Product=`"$Sku`">",
			"<Display Level=`"None`" CompletionNotice=`"No`" SuppressModal=`"Yes`" NoCancel=`"No`" AcceptEula=`"Yes`" />",
			"<Setting Id=`"MSIRESTARTMANAGERCONTROL`" Value=`"Disable`" />",
			"<Setting Id=`"SETUP_REBOOT`" Value=`"Never`" />",
			"</Configuration>"
		) | Set-Content -LiteralPath $Config -Encoding Unicode -Force

		Stop-Service -Name msiserver -Force -ErrorAction Ignore
		$ExitCode = Invoke-Process -FilePath $Setup -ArgumentList "/uninstall $Sku /config `"$Config`"$Dll" -TimeoutMinutes 120
		if ($ExitCode -eq 3010)
		{
			$script:RebootRequired = $true
		}
	}
}

# Remove Click-to-Run products with the Click-to-Run client. Fall back to the Office Deployment Tool if the client is missing
function Uninstall-C2R
{
	if (-not $C2RVersion)
	{
		return
	}

	$Client = $null
	$Arguments = $null
	if ($C2RUninstallString -match '^"?(.+?OfficeClickToRun\.exe)"?\s+(.*)$')
	{
		$Client = $Matches[1]
		# "productstoremove=ExcelRetail.16_en-us_x-none" -> "productstoremove=AllProducts"
		$Arguments = ($Matches[2] -replace "productstoremove=\S+", "productstoremove=AllProducts") + " displaylevel=false"
	}
	if ((-not $Client) -or (-not (Test-Path -LiteralPath $Client -PathType Leaf)))
	{
		$Client = $CommonFilesDirs | ForEach-Object -Process {"$_\Microsoft Shared\ClickToRun\OfficeClickToRun.exe"} | Where-Object -FilterScript {Test-Path -LiteralPath $_} | Select-Object -First 1
		$Arguments = "scenario=install scenariosubtype=ARP sourcetype=None productstoremove=AllProducts displaylevel=false"
	}

	if ($Client)
	{
		Start-Service -Name ClickToRunSvc -ErrorAction Ignore
		$null = Invoke-Process -FilePath $Client -ArgumentList $Arguments -TimeoutMinutes 120
	}
	elseif ($C2RVersion -eq 16)
	{
		# Download the Office Deployment Tool and check that it is signed by Microsoft
		$Setup = "$WorkDir\setup.exe"
		try
		{
			[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
			Invoke-WebRequest -Uri "https://officecdn.microsoft.com/pr/wsus/setup.exe" -OutFile $Setup -UseBasicParsing -ErrorAction Stop
			$Signature = Get-AuthenticodeSignature -LiteralPath $Setup
			if (($Signature.Status -eq "Valid") -and ($Signature.SignerCertificate.Subject -like "*O=Microsoft Corporation*"))
			{
				"<Configuration>", "  <Remove All=`"TRUE`" />", "  <Display Level=`"None`" />", "</Configuration>" | Set-Content -LiteralPath "$WorkDir\RemoveAll.xml" -Encoding Unicode -Force
				$null = Invoke-Process -FilePath $Setup -ArgumentList "/configure `"$WorkDir\RemoveAll.xml`"" -TimeoutMinutes 120
			}
		}
		catch {}
		Remove-Item -LiteralPath $Setup -Force -ErrorAction Ignore
	}

	# The client can hand the job over to another instance: wait until all of them are done
	$Deadline = (Get-Date).AddMinutes(120)
	while ((Get-Date) -lt $Deadline)
	{
		$Running = @(Get-CimInstance -ClassName Win32_Process -Filter "Name = 'OfficeClickToRun.exe' OR Name = 'OfficeC2RClient.exe'" -ErrorAction Ignore | Where-Object -FilterScript {$_.CommandLine -match "scenario="})
		if (-not $Running)
		{
			break
		}
		Start-Sleep -Seconds 5
	}
}

# Remove the published component registration of the Click-to-Run packages that survived the uninstall
function Unregister-C2RIntegration
{
	foreach ($Package in $C2RPackages)
	{
		if (-not (Test-Path -LiteralPath "$($Package.Folder)\root\Integration"))
		{
			continue
		}

		Remove-Item -Path "$($Package.Folder)\root\Integration\C2RManifest*.xml" -Force -ErrorAction Ignore
		$Extension = "/U /Extension PackageRoot=`"$($Package.Folder)\root`" PackageGUID=$($Package.Guid)"
		$Integrator = "$($Package.Folder)\root\Integration\integrator.exe"
		if (Test-Path -LiteralPath $Integrator)
		{
			$null = Invoke-Process -FilePath $Integrator -ArgumentList $Extension -TimeoutMinutes 10
			$null = Invoke-Process -FilePath $Integrator -ArgumentList "/U" -TimeoutMinutes 10
		}
		$Integrator = "$env:ProgramData\Microsoft\ClickToRun\{$($Package.Guid)}\integrator.exe"
		if (Test-Path -LiteralPath $Integrator)
		{
			$null = Invoke-Process -FilePath $Integrator -ArgumentList $Extension -TimeoutMinutes 10
		}
	}
}

# Remove every Windows Installer product in the scope with msiexec.exe
function Uninstall-MsiProduct
{
	foreach ($ProductCode in @(Get-InstalledProduct))
	{
		if (-not (Test-OfficeProduct -ProductCode $ProductCode))
		{
			continue
		}

		Stop-OfficeProcess
		Stop-Service -Name msiserver -Force -ErrorAction Ignore
		$Arguments = "/x$ProductCode MSIRESTARTMANAGERCONTROL=Disable REBOOT=ReallySuppress NOREMOVESPAWN=True /q"
		$ExitCode = Invoke-Process -FilePath "$env:SystemRoot\System32\msiexec.exe" -ArgumentList $Arguments -TimeoutMinutes 120
		if (($ExitCode -eq 3010) -or ($ExitCode -eq 1618))
		{
			$script:RebootRequired = $true
		}
	}

	Stop-Service -Name msiserver -Force -ErrorAction Ignore
}
#endregion Uninstall

#region Cleanup
function Clear-File
{
	Stop-OfficeProcess
	Remove-OfficeTask

	# Services
	Remove-OfficeService -Name OfficeSvc
	Remove-OfficeService -Name ClickToRunSvc
	if (-not $LegacyOffice)
	{
		# Office Source Engine and Office Software Protection Platform are shared with the previous Office versions
		Remove-OfficeService -Name ose
		Remove-OfficeService -Name ose64
		Remove-OfficeService -Name osppsvc
		Remove-RegKey -Hive HKLM -Path "SYSTEM\CurrentControlSet\Services\ose"
		Remove-RegKey -Hive HKLM -Path "SYSTEM\CurrentControlSet\Services\ose64"
	}
	Get-Process -Name msiexec -ErrorAction Ignore | Stop-Process -Force -ErrorAction Ignore

	# Files found by the Windows Installer components scan
	foreach ($File in $ScanFiles)
	{
		Remove-Path -Path $File
	}

	# Click-to-Run packages
	foreach ($Package in $C2RPackages)
	{
		if ($Package.Folder -match "\\Microsoft Office 1[56]$")
		{
			Remove-Path -Path $Package.Folder
		}
	}
	foreach ($Dir in $ProgramFilesDirs + $CommonFilesDirs)
	{
		Remove-Path -Path "$Dir\Microsoft Office 15"
		Remove-Path -Path "$Dir\Microsoft Office 16"
	}
	foreach ($Dir in $ProgramFilesDirs)
	{
		Remove-Path -Path "$Dir\Microsoft Office\PackageManifests"
		Remove-Path -Path "$Dir\Microsoft Office\PackageSunrisePolicies"
		Remove-Path -Path "$Dir\Microsoft Office\root"
		Remove-Path -Path "$Dir\Microsoft Office\AppXManifest.xml"
		Remove-Path -Path "$Dir\Microsoft Office\FileSystemMetadata.xml"
		Remove-Path -Path "$Dir\Microsoft Office\Updates"
		Remove-Path -Path "$Dir\Microsoft Office\Office15"
		Remove-Path -Path "$Dir\Microsoft Office\Office16"

		# Local installation source of Office 2003 and newer: the folders with .msi files of the products being removed
		foreach ($Package in @(Get-ChildItem -LiteralPath "$Dir\MSECache" -Filter *.msi -Recurse -Force -File -ErrorAction Ignore))
		{
			if (Test-OfficeProduct -ProductCode ([string](Get-MsiFileProperty -Path $Package.FullName -Property ProductCode)))
			{
				Remove-Path -Path $Package.DirectoryName
			}
		}
	}
	foreach ($Dir in $CommonFilesDirs)
	{
		Remove-Path -Path "$Dir\Microsoft Shared\ClickToRun"
		Remove-Path -Path "$Dir\Microsoft Shared\Office15"
		Remove-Path -Path "$Dir\Microsoft Shared\Office16"
		if (-not $LegacyOffice)
		{
			Remove-Path -Path "$Dir\Microsoft Shared\Source Engine"
			Remove-Path -Path "$Dir\Microsoft Shared\OfficeSoftwareProtectionPlatform"
		}
	}
	Remove-Path -Path "$env:ProgramData\Microsoft\ClickToRun"
	Remove-Path -Path "$env:ProgramData\Microsoft\Office\FFPackageLocker"
	Remove-Path -Path "$env:ProgramData\Microsoft\Office\ClickToRunPackageLocker"
	Remove-Path -Path "$env:ProgramData\Microsoft\Office\FFStatePBLocker"
	foreach ($File in @("opa15.dat", "opa15.bak", "opa16.dat", "opa16.bak"))
	{
		Remove-Path -Path "$env:ProgramData\Microsoft\Office\Data\$File"
	}
	if (-not $LegacyOffice)
	{
		Remove-Path -Path "$env:ProgramData\Microsoft\Office\Heartbeat"
		Remove-Path -Path "$env:ProgramData\Microsoft\OfficeSoftwareProtectionPlatform"
	}
	foreach ($UserProfile in $Profiles)
	{
		Remove-Path -Path "$UserProfile\Microsoft Office"
		Remove-Path -Path "$UserProfile\Microsoft Office 15"
		Remove-Path -Path "$UserProfile\Microsoft Office 16"

		# Office caches and telemetry
		if ($LegacyOffice)
		{
			foreach ($Folder in @("15.0", "16.0", "OTele"))
			{
				Remove-Path -Path "$UserProfile\AppData\Local\Microsoft\Office\$Folder"
			}
		}
		else
		{
			Remove-Path -Path "$UserProfile\AppData\Local\Microsoft\Office"
		}
	}

	# Office 16.0 MSI install folders
	foreach ($Root in $MsiInstallRoots)
	{
		Remove-Path -Path $Root
	}

	# Local installation source (MSOCache) on all fixed drives
	foreach ($Drive in @(Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DriveType = 3" -ErrorAction Ignore))
	{
		$Cache = "$($Drive.DeviceID)\MSOCache\All Users"
		foreach ($Folder in @(Get-ChildItem -LiteralPath $Cache -Directory -Force -ErrorAction Ignore))
		{
			if (($Folder.Name -match "^\{[0-9A-F]{2}1[56][0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]000000FF1CE\}") -or ($Folder.Name -match "1[56]\.data$"))
			{
				Remove-Path -Path $Folder.FullName
			}
		}
		[void]$EmptyFolders.Add($Cache)
	}

	Remove-OfficeShortcut

	# Empty folders
	foreach ($Dir in $CommonFilesDirs)
	{
		[void]$EmptyFolders.Add("$Dir\Microsoft Shared\Office15")
		[void]$EmptyFolders.Add("$Dir\Microsoft Shared\Office16")
	}
	foreach ($Dir in $ProgramFilesDirs)
	{
		[void]$EmptyFolders.Add("$Dir\Microsoft Office\Office15")
		[void]$EmptyFolders.Add("$Dir\Microsoft Office\Office16")
		[void]$EmptyFolders.Add("$Dir\Microsoft Office")
	}
	[void]$EmptyFolders.Add("$env:ProgramData\Microsoft\Office\Data")
	foreach ($Folder in @($EmptyFolders | Sort-Object -Property Length -Descending))
	{
		Remove-EmptyFolder -Path $Folder
	}
}

# Delete the values that point to Click-to-Run, and then the empty keys, in HKLM\SOFTWARE\Microsoft\Office
function Clear-OfficeKey
{
	param
	(
		[string]
		$Path,

		$View
	)

	$Key = Open-RegKey -Hive HKLM -Path $Path -View $View -Writable
	if (-not $Key)
	{
		return
	}

	foreach ($SubKey in $Key.GetSubKeyNames())
	{
		Clear-OfficeKey -Path "$Path\$SubKey" -View $View
	}
	foreach ($Name in $Key.GetValueNames())
	{
		try
		{
			$Kind = $Key.GetValueKind($Name)
			if ((($Kind -eq "String") -or ($Kind -eq "ExpandString")) -and (Test-C2RPath -Value ([string]$Key.GetValue($Name, "", [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames))))
			{
				$Key.DeleteValue($Name, $false)
			}
		}
		catch {}
	}
	$IsEmpty = ($Key.SubKeyCount -eq 0) -and ($Key.ValueCount -eq 0)
	$Key.Close()

	if ($IsEmpty -and (-not $LegacyOffice))
	{
		Remove-RegKey -Hive HKLM -Path $Path -View $View
	}
}

# Delete the registrations of the known Office type libraries whose files don't exist anymore
function Clear-TypeLib
{
	foreach ($View in $RegViews)
	{
		$Root = Open-RegKey -Hive HKLM -Path "SOFTWARE\Classes\TypeLib" -View $View -Writable
		if (-not $Root)
		{
			continue
		}

		foreach ($TypeLib in $TypeLibs)
		{
			# The type libraries that belong to Windows are not writable: they are skipped
			$LibKey = $null
			try
			{
				$LibKey = $Root.OpenSubKey($TypeLib, $true)
			}
			catch {}
			if (-not $LibKey)
			{
				continue
			}

			foreach ($Version in $LibKey.GetSubKeyNames())
			{
				$VersionKey = $LibKey.OpenSubKey($Version)
				$CanDelete = $VersionKey.SubKeyCount -gt 0
				foreach ($Lcid in $VersionKey.GetSubKeyNames())
				{
					foreach ($Platform in @("Win32", "Win64"))
					{
						$PlatformKey = $VersionKey.OpenSubKey("$Lcid\$Platform")
						if ($PlatformKey)
						{
							# Cut the resource index off: "C:\...\MSO.DLL\3" -> "C:\...\MSO.DLL"
							$File = ([string]$PlatformKey.GetValue("")).Trim('"')
							$Dot = $File.LastIndexOf(".")
							if (($Dot -ge 0) -and ($File.Length -gt $Dot + 4))
							{
								$File = $File.Substring(0, $Dot + 4)
							}
							try
							{
								if ($File -and (Test-Path -LiteralPath ([System.Environment]::ExpandEnvironmentVariables($File)) -ErrorAction Stop))
								{
									$CanDelete = $false
								}
							}
							catch
							{
								# Keep the registration if the path cannot be checked
								$CanDelete = $false
							}
							$PlatformKey.Close()
						}
					}
				}
				$VersionKey.Close()

				if ($CanDelete)
				{
					try
					{
						$LibKey.DeleteSubKeyTree($Version, $false)
					}
					catch {}
				}
			}
			$IsEmpty = $LibKey.SubKeyCount -eq 0
			$LibKey.Close()

			if ($IsEmpty)
			{
				try
				{
					$Root.DeleteSubKeyTree($TypeLib, $false)
				}
				catch {}
			}
		}
		$Root.Close()
	}
}

# Delete Windows Installer metadata of the products being removed
function Clear-InstallerMetadata
{
	# Upgrade codes
	foreach ($Location in @(@("HKLM", "SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UpgradeCodes"), @("HKCR", "Installer\UpgradeCodes")))
	{
		$Root = Open-RegKey -Hive $Location[0] -Path $Location[1] -View $NativeView -Writable
		if (-not $Root)
		{
			continue
		}
		foreach ($UpgradeCode in $Root.GetSubKeyNames())
		{
			$Key = $null
			try
			{
				$Key = $Root.OpenSubKey($UpgradeCode, $true)
			}
			catch {}
			if (-not $Key)
			{
				continue
			}
			$Removed = $false
			foreach ($Product in $Key.GetValueNames())
			{
				if (Test-PackedOfficeProduct -Packed $Product)
				{
					try
					{
						$Key.DeleteValue($Product, $false)
						$Removed = $true
					}
					catch {}
				}
			}
			$IsEmpty = $Key.ValueCount -eq 0
			$Key.Close()
			if (($Removed -and $IsEmpty) -or (Test-PackedOfficeProduct -Packed $UpgradeCode))
			{
				Remove-RegKey -Hive $Location[0] -Path "$($Location[1])\$UpgradeCode" -View $NativeView
			}
		}
		$Root.Close()
	}

	# Products and features
	foreach ($Location in @(@("HKLM", $WIProducts), @("HKCR", "Installer\Features"), @("HKCR", "Installer\Products"), @("HKCU", "Software\Microsoft\Installer\Products"), @("HKCU", "Software\Microsoft\Installer\Features")))
	{
		foreach ($Product in @(Get-RegSubKey -Hive $Location[0] -Path $Location[1]))
		{
			if (Test-PackedOfficeProduct -Packed $Product)
			{
				Remove-RegKey -Hive $Location[0] -Path "$($Location[1])\$Product"
			}
		}
	}

	# Global components: delete the clients being removed, then the components without clients
	$Root = Open-RegKey -Hive HKLM -Path $WIComponents -View $NativeView -Writable
	if ($Root)
	{
		foreach ($Component in $Root.GetSubKeyNames())
		{
			$Key = $null
			try
			{
				$Key = $Root.OpenSubKey($Component, $true)
			}
			catch {}
			if (-not $Key)
			{
				continue
			}

			$Removed = $false
			$Clients = 0
			foreach ($Client in $Key.GetValueNames())
			{
				if (Test-PackedOfficeProduct -Packed $Client)
				{
					try
					{
						$Key.DeleteValue($Client, $false)
						$Removed = $true
					}
					catch {}
				}
				elseif ($Client -ne $PermanentClient)
				{
					$Clients++
				}
			}
			$Key.Close()

			if (($Clients -eq 0) -and ($Removed -or $ScanComponents.Contains($Component)))
			{
				try
				{
					$Root.DeleteSubKeyTree($Component, $false)
				}
				catch {}
				Remove-RegKey -Hive HKCR -Path "Installer\Components\$Component" -View $NativeView
			}
		}
		$Root.Close()
	}

	# Published components: every string of a REG_MULTI_SZ value starts with a squished product code
	$Root = Open-RegKey -Hive HKCR -Path "Installer\Components" -View $NativeView -Writable
	if ($Root)
	{
		foreach ($Component in $Root.GetSubKeyNames())
		{
			$Key = $null
			try
			{
				$Key = $Root.OpenSubKey($Component, $true)
			}
			catch {}
			if (-not $Key)
			{
				continue
			}

			$Removed = $false
			foreach ($Name in $Key.GetValueNames())
			{
				if ($Key.GetValueKind($Name) -ne [Microsoft.Win32.RegistryValueKind]::MultiString)
				{
					continue
				}

				$Strings = @($Key.GetValue($Name))
				$Keep = @($Strings | Where-Object -FilterScript {-not (($_.Length -ge 20) -and (Test-OfficeProduct -ProductCode (ConvertFrom-SquishedGuid -Squished $_.Substring(0, 20))))})
				if ($Keep.Count -ne $Strings.Count)
				{
					$Removed = $true
					if ($Keep.Count -gt 0)
					{
						$Key.SetValue($Name, [string[]]$Keep, [Microsoft.Win32.RegistryValueKind]::MultiString)
					}
					else
					{
						$Key.DeleteValue($Name, $false)
					}
				}
			}
			$IsEmpty = ($Key.ValueCount -eq 0) -and ($Key.SubKeyCount -eq 0)
			$Key.Close()

			if ($Removed -and $IsEmpty)
			{
				try
				{
					$Root.DeleteSubKeyTree($Component, $false)
				}
				catch {}
			}
		}
		$Root.Close()
	}

	# Win32 assemblies
	foreach ($Assembly in @(Get-RegSubKey -Hive HKCR -Path "Installer\Win32Assemblies"))
	{
		if ($Assembly -match "Office1[56]")
		{
			Remove-RegKey -Hive HKCR -Path "Installer\Win32Assemblies\$Assembly"
		}
	}
}

function Clear-Registry
{
	Stop-OfficeProcess

	Remove-ArpEntry

	# Registry values found by the Windows Installer components scan
	foreach ($Value in $ScanRegValues)
	{
		Remove-RegValue -Hive $Value.Hive -Path $Value.Path -Name $Value.Name -SkipMultiString
	}

	# Current user
	Remove-RegKey -Hive HKCU -Path "Software\Policies\Microsoft\Office\15.0"
	Remove-RegKey -Hive HKCU -Path "Software\Policies\Microsoft\Office\16.0"
	if ($LegacyOffice)
	{
		# Keep the settings of Office 2010 and older
		foreach ($Key in @("15.0", "16.0", "Registration", "ClickToRun"))
		{
			Remove-RegKey -Hive HKCU -Path "Software\Microsoft\Office\$Key"
		}
	}
	else
	{
		Remove-RegKey -Hive HKCU -Path "Software\Microsoft\Office"
	}

	# Internet Explorer menu extensions ("Export to Microsoft Excel") and file extension handlers of the Office apps
	$MenuExt = "Software\Microsoft\Internet Explorer\MenuExt"
	foreach ($Extension in @(Get-RegSubKey -Hive HKCU -Path $MenuExt))
	{
		$Value = [string](Get-RegValue -Hive HKCU -Path "$MenuExt\$Extension" -Name "")
		if ((Test-C2RPath -Value $Value) -or ($Value -match "\\Office1[56]\\"))
		{
			Remove-RegKey -Hive HKCU -Path "$MenuExt\$Extension"
		}
	}
	$Extensions = "Software\Microsoft\Windows\CurrentVersion\Extensions"
	$Key = Open-RegKey -Hive HKCU -Path $Extensions -View $NativeView
	if ($Key)
	{
		$Names = @($Key.GetValueNames() | Where-Object -FilterScript {(Test-C2RPath -Value ([string]$Key.GetValue($_))) -or ([string]$Key.GetValue($_) -match "\\Office1[56]\\")})
		$Key.Close()
		foreach ($Name in $Names)
		{
			Remove-RegValue -Hive HKCU -Path $Extensions -Name $Name
		}
	}

	# Click-to-Run
	$Keys = @(
		"15.0\Common\InstallRoot\Virtual", "16.0\Common\InstallRoot\Virtual", "Common\InstallRoot\Virtual",
		"15.0\ClickToRun", "15.0\ClickToRunStore", "16.0\ClickToRun", "16.0\ClickToRunStore", "ClickToRun", "ClickToRunStore"
	)
	foreach ($Key in $Keys + @("C2RSvcMgr", "DmsClient"))
	{
		Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Office\$Key"
	}
	Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\ClickToRun"

	# Event providers and their channels whose resource files don't exist anymore
	$WINEVT = "SOFTWARE\Microsoft\Windows\CurrentVersion\WINEVT"
	$Channels = $null
	foreach ($Publisher in @(Get-RegSubKey -Hive HKLM -Path "$WINEVT\Publishers"))
	{
		$File = [string](Get-RegValue -Hive HKLM -Path "$WINEVT\Publishers\$Publisher" -Name ResourceFileName)
		if (((Test-C2RPath -Value $File) -or (Test-MsiOfficePath -Value $File)) -and (-not (Test-Path -LiteralPath $File)))
		{
			if ($null -eq $Channels)
			{
				$Channels = @(Get-RegSubKey -Hive HKLM -Path "$WINEVT\Channels")
			}
			foreach ($Channel in $Channels)
			{
				if ([string](Get-RegValue -Hive HKLM -Path "$WINEVT\Channels\$Channel" -Name OwningPublisher) -eq $Publisher)
				{
					Remove-RegKey -Hive HKLM -Path "$WINEVT\Channels\$Channel"
				}
			}
			Remove-RegKey -Hive HKLM -Path "$WINEVT\Publishers\$Publisher"
		}
	}

	# App-V
	foreach ($Hive in @("HKCU", "HKLM"))
	{
		# The key that belongs to Click-to-Run only
		Remove-RegKey -Hive $Hive -Path "SOFTWARE\Microsoft\AppVISV"

		# The key that is shared with the App-V client of Windows
		$Path = "SOFTWARE\Microsoft\AppV\ISV"
		foreach ($View in $RegViews)
		{
			$Key = Open-RegKey -Hive $Hive -Path $Path -View $View
			if ($Key)
			{
				$Names = @($Key.GetValueNames() | Where-Object -FilterScript {Test-C2RPath -Value $_})
				$Key.Close()
				foreach ($Name in $Names)
				{
					Remove-RegValue -Hive $Hive -Path $Path -Name $Name
				}
			}
		}
	}

	# Machine settings
	foreach ($Version in @("15", "16"))
	{
		Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Office\$Version.0"
		Remove-RegValue -Hive HKLM -Path "SOFTWARE\Microsoft\Office\Common\OffDiag\Location" -Name $Version
		Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Windows NT\CurrentVersion\Terminal Server\Install\Software\Microsoft\Office\$Version.0"
		Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Windows NT\CurrentVersion\Terminal Server\Install\Software\Microsoft\OfficeCustomizeWizard\$Version.0"
		Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\OfficeCustomizeWizard\$Version.0"
		Remove-RegValue -Hive HKLM -Path "SOFTWARE\Microsoft\Office\InfoPath\Converters\Import\InfoPath.DesignerExcelImport\Versions" -Name "$Version.0"
		Remove-RegValue -Hive HKLM -Path "SOFTWARE\Microsoft\Office\InfoPath\Converters\Import\InfoPath.DesignerWordImport\Versions" -Name "$Version.0"
	}
	Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Office\Excel\Addins\Microsoft.PerformancePoint.Planning.Client.Excel"
	foreach ($Name in @("Lync15", "Lync16", "GrooveMonitor", "LobiServer", "BCSSync"))
	{
		Remove-RegValue -Hive HKLM -Path "SOFTWARE\Microsoft\Windows\CurrentVersion\Run" -Name $Name
	}
	foreach ($View in $RegViews)
	{
		$Key = Open-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Windows\CurrentVersion\Run" -View $View
		if ($Key)
		{
			$Names = @($Key.GetValueNames() | Where-Object -FilterScript {Test-C2RPath -Value ([string]$Key.GetValue($_))})
			$Key.Close()
			foreach ($Name in $Names)
			{
				Remove-RegValue -Hive HKLM -Path "SOFTWARE\Microsoft\Windows\CurrentVersion\Run" -Name $Name
			}
		}
	}
	foreach ($Entry in @(Get-RegSubKey -Hive HKLM -Path "SOFTWARE\Microsoft\Office\Delivery\SourceEngine\Downloads"))
	{
		if (($Entry -match "^\{[0-9A-F]{2}1[56][0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]000000FF1CE\}") -or ($Entry -match "1[56]\.data$"))
		{
			Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Office\Delivery\SourceEngine\Downloads\$Entry"
		}
	}
	# Groove blocks a reinstall if it finds groove.exe by this key
	if ([string](Get-RegValue -Hive HKCR -Path "GrooveFile\Shell\Open\Command" -Name "") -match "\\Office1[56]\\")
	{
		Remove-RegKey -Hive HKCR -Path "GrooveFile"
	}

	# The resources shared with the previous Office versions
	if (-not $LegacyOffice)
	{
		Remove-RegKey -Hive HKLM -Path "SOFTWARE\Classes\CLSID\{2027FC3B-CF9D-4ec7-A823-38BA308625CC}"
		Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Office Test"
		Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Office\Common"
		foreach ($Converter in @("Export\MEWord12", "Export\Word12", "Export\Word97", "Import\MEWord12", "Import\Word12", "Import\Word97"))
		{
			Remove-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Shared Tools\Text Converters\$Converter"
		}
		Remove-RegKey -Hive HKLM -Path "SYSTEM\CurrentControlSet\Services\Outlook"
	}

	foreach ($View in $RegViews)
	{
		Clear-OfficeKey -Path "SOFTWARE\Microsoft\Office" -View $View
	}

	Clear-InstallerMetadata
	Clear-TypeLib
}

# Delete the cached .msi and .msp files of Office that are not referenced by any installed product
function Clear-InstallerCache
{
	$Referenced = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
	$UserData = Open-RegKey -Hive HKLM -Path "SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData" -View $NativeView
	if (-not $UserData)
	{
		return
	}
	foreach ($Sid in $UserData.GetSubKeyNames())
	{
		foreach ($Location in @(@("Products", "\InstallProperties"), @("Patches", "")))
		{
			$Key = $UserData.OpenSubKey("$Sid\$($Location[0])")
			if (-not $Key)
			{
				continue
			}
			foreach ($Item in $Key.GetSubKeyNames())
			{
				$ItemKey = $Key.OpenSubKey("$Item$($Location[1])")
				if ($ItemKey)
				{
					$LocalPackage = [string]$ItemKey.GetValue("LocalPackage")
					if ($LocalPackage)
					{
						[void]$Referenced.Add($LocalPackage)
					}
					$ItemKey.Close()
				}
			}
			$Key.Close()
		}
	}
	$UserData.Close()
	# No references at all means that the metadata could not be read: don't touch the cache
	if (-not $Referenced.Count)
	{
		return
	}

	$Database = $Summary = $null
	foreach ($File in @(Get-ChildItem -LiteralPath "$env:SystemRoot\Installer" -Force -File -ErrorAction Ignore | Where-Object -FilterScript {$_.Extension -match "^\.(msi|msp)$"}))
	{
		if ($Referenced.Contains($File.FullName))
		{
			continue
		}

		$IsOffice = $false
		if ($File.Extension -eq ".msi")
		{
			$IsOffice = [string](Get-MsiFileProperty -Path $File.FullName -Property ProductCode) -match "000000FF1CE\}$"
		}
		else
		{
			# Product codes that the patch targets are in the Template property of the summary information
			try
			{
				$Database = Invoke-Msi -Object $Installer -Member OpenDatabase -Type InvokeMethod -Arguments @($File.FullName, 32)
				$Summary = Invoke-Msi -Object $Database -Member SummaryInformation -Type GetProperty -Arguments @(0)
				$IsOffice = [string](Invoke-Msi -Object $Summary -Member Property -Type GetProperty -Arguments @(7)) -match "000000FF1CE\}"
			}
			catch {}
			finally
			{
				foreach ($ComObject in @($Summary, $Database))
				{
					if ($ComObject)
					{
						[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ComObject)
					}
				}
				$Summary = $null
				$Database = $null
			}
		}

		if ($IsOffice)
		{
			Remove-Path -Path $File.FullName
		}
	}
}

# Schedule the files in use to be deleted on the next restart
function Register-PendingDelete
{
	if (-not $PendingDelete.Count)
	{
		return
	}

	$Key = Open-RegKey -Hive HKLM -Path "SYSTEM\CurrentControlSet\Control\Session Manager" -View $NativeView -Writable
	if ($Key)
	{
		$Operations = New-Object -TypeName System.Collections.Generic.List[string]
		$Current = $Key.GetValue("PendingFileRenameOperations", $null)
		if ($null -ne $Current)
		{
			$Operations.AddRange([string[]]@($Current))
		}
		foreach ($Path in $PendingDelete)
		{
			$Operations.Add("\??\$Path")
			$Operations.Add("")
		}
		$Key.SetValue("PendingFileRenameOperations", [string[]]$Operations, [Microsoft.Win32.RegistryValueKind]::MultiString)
		$Key.Close()
	}
	$script:RebootRequired = $true
}
#endregion Cleanup

#region Main
Write-Verbose -Message "Detecting Office products" -Verbose
$Installer = New-Object -ComObject WindowsInstaller.Installer
Repair-InstallerMetadata
Find-C2R
Find-MsiOffice
Find-ComponentResource

Write-Verbose -Message "Closing Office apps" -Verbose
Remove-License
Remove-ShellIntegration
Stop-OfficeProcess -KeepC2RClient
Remove-OfficeTask
Remove-OfficeShortcut

Write-Verbose -Message "Uninstalling Office" -Verbose
Uninstall-MsiSuite
Uninstall-C2R
Unregister-C2RIntegration
Stop-OfficeProcess
Remove-OfficeAppx
# "Programs and Features" entries go first to avoid possible custom action dependencies
Remove-ArpEntry
Uninstall-MsiProduct

Write-Verbose -Message "Cleaning up files" -Verbose
Clear-File

Write-Verbose -Message "Cleaning up registry" -Verbose
Clear-Registry

Write-Verbose -Message "Cleaning up Windows Installer cache" -Verbose
Clear-InstallerCache
Register-PendingDelete
[void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Installer)

# Make sure File Explorer is back
Start-Sleep -Seconds 2
if (-not (Get-Process -Name explorer -ErrorAction Ignore))
{
	Start-Process -FilePath "$env:SystemRoot\explorer.exe"
}

if ($RebootRequired)
{
	Write-Verbose -Message "Office has been removed. Restart the computer to complete the removal" -Verbose
}
else
{
	Write-Verbose -Message "Office has been removed" -Verbose
}
Remove-Item -LiteralPath $WorkDir -Recurse -Force -ErrorAction Ignore

if ($RebootRequired)
{
	exit 3010
}
exit 0
#endregion Main
