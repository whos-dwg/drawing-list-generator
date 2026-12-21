param([switch]$NoOpen)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'cad-installations.ps1')

$dataRoot=if ($env:DRAWING_LIST_DATA_DIR) {$env:DRAWING_LIST_DATA_DIR} else {Join-Path $env:LOCALAPPDATA 'DrawingList'}
$reportDir=Join-Path $dataRoot 'logs\cad-diagnostics'
[void][IO.Directory]::CreateDirectory($reportDir)
$out=Join-Path $reportDir ('autocad-diagnostic-'+(Get-Date -Format yyyyMMdd-HHmmss)+'-'+[guid]::NewGuid().ToString('N').Substring(0,8)+'.txt')
$lines=@('Drawing List AutoCAD diagnostic', ('Time: '+(Get-Date)), '', 'Detected Core Consoles in scan order:')
$installations=@(Get-CadInstallations)
if (!$installations.Count) { $lines+='No supported installation detected in the Autodesk program directories or registered installation locations.' }
foreach ($item in $installations) {
  $library=Join-Path (Split-Path -Parent $PSScriptRoot) ("cad\{0}\DrawingList.CadPlugin.dll" -f $item.version)
  $lines+=("AutoCAD {0}: {1}; scanner installed: {2}" -f $item.version,$item.path,(Test-Path -LiteralPath $library -PathType Leaf))
}
[IO.File]::WriteAllLines($out,[string[]]$lines,[Text.Encoding]::UTF8)
Write-Output $out
if (!$NoOpen) { Start-Process -FilePath (Join-Path $env:SystemRoot 'System32\notepad.exe') -ArgumentList ('"'+$out+'"') }
