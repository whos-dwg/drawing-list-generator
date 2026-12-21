param(
  [string]$Dwg,
  [string]$Output,
  [string]$DiagnosticLog,
  [string]$ScanId,
  [string]$ApplicationVersion,
  [string]$ScanConfig,
  [ValidateRange(1,600)][int]$TimeoutSeconds=600,
  [switch]$DetectOnly
)
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'cad-installations.ps1')

$app = Split-Path -Parent $PSScriptRoot
$installations = @(Get-WorkerInstallations | ForEach-Object {
  $scanner = Join-Path $app ("cad\" + $_.version + "\DrawingList.CadPlugin.dll")
  [pscustomobject]@{ version=$_.version; path=$_.path; scannerAvailable=(Test-Path -LiteralPath $scanner) }
})
$usableInstallations = @($installations | Where-Object scannerAvailable)
if ($DetectOnly) {
  [pscustomobject]@{
    available = $usableInstallations.Count -gt 0
    selectedVersion = if ($usableInstallations.Count) { $usableInstallations[0].version } else { $null }
    installations = $installations
    compatibilityNote = 'Supported targets are AutoCAD 2018, 2021, and 2026. A version-specific scanner must be packaged for the installed version.'
  } | ConvertTo-Json -Depth 4 -Compress
  exit 0
}
if (!$Dwg -or !$Output) { throw 'Dwg and Output are required.' }
$blockNames=@('A1_TITLE_EN');$numberTag='DWG_NUMBER'
if($ScanConfig){
  $config=Get-Content -LiteralPath $ScanConfig -Raw -Encoding UTF8|ConvertFrom-Json
  $blockNames=@($config.blockNames)
  $numberTag=[string]$config.attributeMap.DWG_NUMBER
  if(!$blockNames.Count -or [string]::IsNullOrWhiteSpace($numberTag)){throw 'Block names and a drawing-number attribute are required.'}
}
if ([string]::IsNullOrWhiteSpace($ScanId)) { $ScanId=(Get-Date -Format 'yyyyMMdd-HHmmss')+'-'+[guid]::NewGuid().ToString('N').Substring(0,4).ToUpperInvariant() }
if ([string]::IsNullOrWhiteSpace($DiagnosticLog)) {
  $dataRoot=if ($env:DRAWING_LIST_DATA_DIR) {$env:DRAWING_LIST_DATA_DIR} else {Join-Path $env:LOCALAPPDATA 'DrawingList'}
  $diagnosticRoot=Join-Path $dataRoot 'logs\cad-diagnostics';New-Item -ItemType Directory -Force -Path $diagnosticRoot|Out-Null
  $DiagnosticLog=Join-Path $diagnosticRoot ("scan_{0}_{1}.log" -f $ScanId,([IO.Path]::GetFileNameWithoutExtension($Dwg)-replace '[^A-Za-z0-9._-]','-'))
}
function Write-Diagnostic([string]$area,[string]$stage,[string]$detail=''){$line=(Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss.fffZ')+" [$ScanId] [$area] $stage"+$(if($detail){" | $detail"});Add-Content -LiteralPath $DiagnosticLog -Value $line -Encoding UTF8}
$detected=($installations|ForEach-Object {$_.version}) -join ','
Write-Diagnostic 'SCAN' 'START' ("applicationVersion={0} windows={1} inputFile={2} inputFullPath={3} fileSize={4} detectedAutoCADVersions={5}" -f $ApplicationVersion,[Environment]::OSVersion.VersionString,[IO.Path]::GetFileName($Dwg),[IO.Path]::GetFullPath($Dwg),(Get-Item -LiteralPath $Dwg).Length,$detected)
if (!$usableInstallations.Count) { Write-Diagnostic 'SCAN RESULT' 'FAILED' 'stage=AUTOCAD_DETECTION selectedAutoCAD=none';throw 'No usable AutoCAD 2018, 2021, or 2026 scanner was found. Ask an administrator to install the matching scanner package.' }

$failures = @()
foreach ($installation in $usableInstallations) {
  $plugin = Join-Path $app ("cad\" + $installation.version + "\DrawingList.CadPlugin.dll")
  if (!(Test-Path -LiteralPath $plugin)) {
    $failures += "AutoCAD $($installation.version): version-specific scanner is not installed"
    continue
  }
  $tempParent = [IO.DirectoryInfo]::new([IO.Path]::GetTempPath())
  $tempRoot = Join-Path $tempParent.FullName ("drawing-list-cad-" + [guid]::NewGuid().ToString('N'))
  New-Item -ItemType Directory -Path $tempRoot | Out-Null
  Write-Diagnostic 'SCAN' 'AUTOCAD_START_BEGIN' ("selectedVersion={0} executable={1} temporaryWorkingPath={2}" -f $installation.version,$installation.path,$tempRoot)
  try {
    $loadPlugin = Join-Path $tempRoot 'DrawingList.CadPlugin.dll'
    Copy-Item -LiteralPath $plugin -Destination $loadPlugin
    if ($installation.version -eq 2026) {
      $dependencyFile=[IO.Path]::ChangeExtension($plugin,'deps.json')
      Copy-Item -LiteralPath $dependencyFile -Destination (Join-Path $tempRoot 'DrawingList.CadPlugin.deps.json')
    }
    $script = Join-Path $tempRoot 'scan.scr'
    $stdoutFile = Join-Path $tempRoot 'accoreconsole.stdout.log'
    $stderrFile = Join-Path $tempRoot 'accoreconsole.stderr.log'
    # All version-specific builds run the same side-database command. Starting
    # in a neutral session avoids activating missing fonts or external refs.
    $quietCommands = @(
      '_.FILEDIA','0',
      '_.CMDDIA','0',
      '_.ATTDIA','0',
      '_.ATTREQ','0',
      '_.PROXYNOTICE','0',
      '_.XREFNOTIFY','0',
      '_.EXPERT','5',
      '_.FONTALT','simplex.shx'
    )
    # The script parser in older Core Consoles expects legacy-encoded commands.
    # Pass the absolute DLL path through the Windows process environment so
    # Unicode directory names never go through the script file's encoding.
    if ($loadPlugin -match '[^\x00-\x7F]') {
      $env:DRAWING_LIST_PLUGIN=$loadPlugin
      $loadCommands=@('(command "_.NETLOAD" (getenv "DRAWING_LIST_PLUGIN"))')
    } else {
      $loadCommands=@('_.NETLOAD',('"' + $loadPlugin.Replace('\','/') + '"'))
    }
    $commands = @($quietCommands + $loadCommands + @('DLSCANFILE','_.QUIT','Y')) -join "`n"
    [System.IO.File]::WriteAllText($script, $commands + "`n", [System.Text.Encoding]::ASCII)
    # Never consume a failed previous engine's output.
    $attemptOutput = Join-Path $tempRoot 'attempt.json'
    $env:DRAWING_LIST_OUTPUT = $attemptOutput
    $env:DRAWING_LIST_CAD_VERSION = [string]$installation.version
    $env:DRAWING_LIST_DWG = $Dwg
    $env:DRAWING_LIST_BLOCK_NAMES = $blockNames -join "`n"
    $env:DRAWING_LIST_NUMBER_TAG = $numberTag
    $env:DRAWING_LIST_DIAGNOSTIC_LOG = $DiagnosticLog
    $env:DRAWING_LIST_SCAN_ID = $ScanId
    # Core Console uses its installed language; all scripted commands are global.
    $processArguments = '/s "{0}"' -f $script
    $displayInvocation = ('"{0}" {1}' -f $installation.path, $processArguments)
    $workingDirectory=Split-Path -Parent $installation.path
    Write-Diagnostic 'AUTOCAD PROCESS' 'INVOCATION' ("executable={0} invocation={1} serializedArguments={2} workingDirectory={3}" -f $installation.path,$displayInvocation,$processArguments,$workingDirectory)
    Write-Diagnostic 'SCAN' 'DWG_OPEN_BEGIN' $Dwg
    $startedAt=Get-Date
    $process = Start-Process -FilePath $installation.path -ArgumentList $processArguments -WorkingDirectory $workingDirectory -WindowStyle Hidden -PassThru -RedirectStandardOutput $stdoutFile -RedirectStandardError $stderrFile
    Write-Diagnostic 'SCAN' 'AUTOCAD_STARTED' ("pid={0} started={1:o}" -f $process.Id,$startedAt)
    $completed=$process.WaitForExit($TimeoutSeconds*1000)
    if(!$completed){
      Write-Diagnostic 'AUTOCAD PROCESS' 'TIMEOUT' ("pid={0} timeoutSec={1}" -f $process.Id,$TimeoutSeconds)
      if (!$process.HasExited) {
        & (Join-Path $env:SystemRoot 'System32\taskkill.exe') /PID $process.Id /T /F 2>$null | Out-Null
        if (!$process.WaitForExit(5000)) { throw 'The timed-out scanner did not exit.' }
      }
      throw "AutoCAD scanner exceeded its $TimeoutSeconds-second time limit."
    }
    $process.Refresh();$endedAt=Get-Date;$duration=[math]::Round(($endedAt-$startedAt).TotalSeconds,3)
    $rawExitCode=$process.ExitCode
    [string]$stdoutText = if (Test-Path -LiteralPath $stdoutFile) { Get-Content -LiteralPath $stdoutFile -Raw -Encoding Unicode -ErrorAction SilentlyContinue | Out-String } else { '' }
    [string]$stderrText = if (Test-Path -LiteralPath $stderrFile) { Get-Content -LiteralPath $stderrFile -Raw -Encoding Unicode -ErrorAction SilentlyContinue | Out-String } else { '' }
    [string]$nativeOutput = $stdoutText + $stderrText
    $exitCodeSource='process';$exitCode=$rawExitCode
    if($null -eq $exitCode -or [string]::IsNullOrWhiteSpace([string]$exitCode)){
      $exitCodeSource='stdout-fallback'
      if($nativeOutput -match 'ErrorStatus\s*=\s*(\d+)'){$exitCode=[int]$Matches[1]}elseif($nativeOutput -match '(?m)^\s*DLSCAN_OK\b'){$exitCode=0}else{$exitCode=-1}
    }
    Write-Diagnostic 'AUTOCAD PROCESS' 'PROCESS_RESULT' ("pid={0} started={1:o} ended={2:o} durationSec={3} exitCode={4} exitCodeSource={5}" -f $process.Id,$startedAt,$endedAt,$duration,$exitCode,$exitCodeSource)
    Add-Content -LiteralPath $DiagnosticLog -Value "--- AUTOCAD STDOUT ---`r`n$stdoutText`r`n--- AUTOCAD STDERR ---`r`n$stderrText`r`n--- PROCESS RESULT ---`r`nExitCode: $exitCode`r`nExitCodeSource: $exitCodeSource`r`nDuration: $duration sec" -Encoding UTF8
    if (!(Test-Path -LiteralPath $attemptOutput -PathType Leaf)) { throw "Core Console exit $exitCode; no scan result." }
    $report = Get-Content -LiteralPath $attemptOutput -Raw -Encoding UTF8 | ConvertFrom-Json -ErrorAction Stop
    if ($report.status -ne 'ok') { throw "Scanner returned $($report.status): $($report.error.code) $($report.error.message)" }
    if ($exitCode -ne 0 -or $nativeOutput -match '(?m)^\s*DLSCAN_ERROR\b') { throw "Core Console did not finish successfully (exit $exitCode)." }
    if ($null -eq $report.layouts) { throw 'Scanner returned no layout collection.' }
    if ($report.frameSchemaVersion -ne 1 -or $report.fieldEvaluation.version -ne 1) {
      throw 'The installed scanner must support per-frame review and per-attribute field evaluation. Restore the current scanner package.'
    }
    [IO.File]::Copy($attemptOutput,[IO.Path]::GetFullPath($Output),$true)
    Write-Diagnostic 'SCAN' 'OUTPUT_WRITTEN' ("path={0} selectedVersion={1} size={2}" -f $Output,$installation.version,(Get-Item -LiteralPath $Output).Length)
    exit 0
  } catch {
    Write-Diagnostic 'SCAN RESULT' 'FAILED' ("stage=AUTOCAD_PROCESS exceptionType={0} message={1}" -f $_.Exception.GetType().FullName,($_.Exception.Message-replace '\s+',' '))
    $failures += "AutoCAD $($installation.version): $($_.Exception.Message)"
  } finally {
    $created=Get-Item -LiteralPath $tempRoot -Force -ErrorAction SilentlyContinue
    if ($created -and $created.Parent.FullName.TrimEnd('\') -ieq $tempParent.FullName.TrimEnd('\') -and
        $created.Name -match '^drawing-list-cad-[0-9a-f]{32}$' -and !($created.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
      Remove-Item -LiteralPath $created.FullName -Recurse -Force -ErrorAction SilentlyContinue
    }
  }
}
throw ('Unable to read the DWG with the installed AutoCAD versions. ' + ($failures -join '; '))
