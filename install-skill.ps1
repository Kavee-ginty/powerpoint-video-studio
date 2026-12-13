[CmdletBinding()]
param([string]$Destination)
$ErrorActionPreference='Stop'
$source=Join-Path $PSScriptRoot 'skills\powerpoint-video-studio'
if(-not $Destination){
 $Destination=Join-Path ([Environment]::GetFolderPath('UserProfile')) '.agents\skills\powerpoint-video-studio'
}
$destinationPath=[IO.Path]::GetFullPath($Destination)
if(Test-Path -LiteralPath $destinationPath){throw "Skill already exists; nothing overwritten: $destinationPath"}
if(-not(Test-Path -LiteralPath (Join-Path $source 'SKILL.md'))){throw 'Skill source missing'}
$parent=Split-Path -Parent $destinationPath
New-Item -ItemType Directory -Path $parent -Force|Out-Null
Copy-Item -LiteralPath $source -Destination $destinationPath -Recurse
$copied=Get-ChildItem -LiteralPath $source -File -Recurse
foreach($file in $copied){
 $relative=$file.FullName.Substring($source.Length).TrimStart('\','/')
 $target=Join-Path $destinationPath $relative
 if((Get-FileHash -LiteralPath $file.FullName).Hash -ne (Get-FileHash -LiteralPath $target).Hash){
  throw "Installed copy failed verification: $relative"
 }
}
Write-Output "Installed skill at $destinationPath. It will be available on your next Codex turn; restart if it does not appear."
