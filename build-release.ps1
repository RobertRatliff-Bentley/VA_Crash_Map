$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$ver = (Select-String -Path "$root\src\VA_Crash_Map_MicroStation.py" -Pattern '^APP_VERSION\s*=\s*"([^"]+)"').Matches[0].Groups[1].Value
$stage = Join-Path $root "dist\VA_Crash_Map_$ver"
Remove-Item (Join-Path $root 'dist') -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force $stage | Out-Null
Copy-Item "$root\installer\*", "$root\src\VA_Crash_Map_MicroStation.py", "$root\README.md" $stage
Compress-Archive -Path "$stage\*" -DestinationPath "$root\dist\VA_Crash_Map_$ver-Installer.zip"
Compress-Archive -Path "$root\vba\*" -DestinationPath "$root\dist\VA_Crash_Map_$ver-VBA_Source.zip"
Get-ChildItem "$root\dist\*.zip" | Select-Object Name, Length
