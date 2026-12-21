# Return concrete Core Console executables. Prefer the release validated on a
# workstation when several releases are installed. Multiple paths of a given
# year remain available for fallback.
function Sort-CadInstallations($Candidates) {
  $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
  foreach ($year in @(2021,2026,2018)) {
    foreach ($candidate in $Candidates) {
      if ($candidate.version -eq $year -and $candidate.path -and $seen.Add($candidate.path)) { $candidate }
    }
  }
}

function Get-CadInstallations {
  $roots = @($env:ProgramFiles,${env:ProgramFiles(x86)}) | Where-Object {$_} | ForEach-Object {Join-Path $_ 'Autodesk'} | Sort-Object -Unique
  $found = @(foreach ($root in $roots) {
    foreach ($year in @(2018,2021,2026)) {
      $exe = Join-Path $root "AutoCAD $year\accoreconsole.exe"
      if (Test-Path -LiteralPath $exe -PathType Leaf) {
        [pscustomobject]@{version=$year;path=$exe}
      }
    }
  })
  $keys = @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*','HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*')
  $found += @(foreach ($entry in (Get-ItemProperty -Path $keys -ErrorAction SilentlyContinue)) {
    if ($entry.InstallLocation -and $entry.DisplayName -match 'AutoCAD.*?\b(2018|2021|2026)\b') {
      $year = [int]$Matches[1]
      $exe = Join-Path $entry.InstallLocation 'accoreconsole.exe'
      if (Test-Path -LiteralPath $exe -PathType Leaf) {
        [pscustomobject]@{version=$year;path=$exe}
      }
    }
  })
  if (!$found.Count) {
    # Only search Autodesk's program folders when the conventional directories
    # and registered installations gave no result.
    $found = @(foreach ($root in $roots) {
      if (!(Test-Path -LiteralPath $root -PathType Container)) { continue }
      foreach ($file in (Get-ChildItem -LiteralPath $root -Filter 'accoreconsole.exe' -File -Recurse -ErrorAction SilentlyContinue)) {
        if ($file.FullName -match '(?<!\d)(2018|2021|2026)(?!\d)') {
          [pscustomobject]@{version=[int]$Matches[1];path=$file.FullName}
        }
      }
    })
  }
  Sort-CadInstallations $found
}

function Get-WorkerInstallations {
  # The server passes its own DetectOnly result via the child environment.
  # Standalone/expired workers also work with ordinary installation discovery.
  if ($env:DRAWING_LIST_CAD_INSTALLATIONS) {
    try {
      $cached = @($env:DRAWING_LIST_CAD_INSTALLATIONS | ConvertFrom-Json -ErrorAction Stop)
      $usable = @($cached | ForEach-Object {$_} | Where-Object {
        $_.version -in 2018,2021,2026 -and [IO.Path]::IsPathRooted($_.path) -and
        [IO.Path]::GetFileName($_.path) -ieq 'accoreconsole.exe' -and (Test-Path -LiteralPath $_.path -PathType Leaf)
      })
      if ($usable.Count) { Sort-CadInstallations $usable; return }
    } catch { Write-Verbose 'Expired AutoCAD detection result.' }
  }
  Get-CadInstallations
}
