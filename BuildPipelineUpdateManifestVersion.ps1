param (
    [Parameter(Mandatory = $true)][string]$BuildNumber,
    [Parameter(Mandatory = $true)][string]$ManifestConfigFile
)

Write-Host "Updating Manifest version number...";
Write-Host "format: X.[year].[dayOfYear].[dayBuildNumber]";
Write-Host "Current build number: $($BuildNumber)";
Write-Host "Manifest config file: $($ManifestConfigFile)";

$buildNumberSplitArray = "$($BuildNumber)".Split(".");
$dayBuildCounter = $buildNumberSplitArray[$buildNumberSplitArray.Length-1];
$dayOfYear = (Get-Date).DayOfYear;
$year = (Get-Date).Year-2000;
Write-Host "Version will be set to: X.$($year).$($dayOfYear).$($dayBuildCounter)";

$manifest = (Get-Content "$($ManifestConfigFile)" | ConvertFrom-Json);
$currentManifestVersion = $manifest.solution.version;
Write-Host "-> Current manifest version [$($currentManifestVersion)]";

$bidarray= "$($currentManifestVersion)".Split(".");
$bidarray[$bidarray.Length-3] = $year;
$bidarray[$bidarray.Length-2] = $dayOfYear;
$bidarray[$bidarray.Length-1] = $dayBuildCounter;
$manifest.solution.version = [System.String]::Join(".",$bidarray);
Write-Host "-> Updating manifest version to [$($manifest.solution.version)]";

$manifest | ConvertTo-Json -Compress -Depth 10 | Set-Content "$($ManifestConfigFile)" -Confirm:$false;
Write-Host "-> done";