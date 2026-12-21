param(
  [Parameter(Mandatory=$true)][ValidateSet('Inspect','Write')][string]$Mode,
  [Parameter(Mandatory=$true)][string]$Template,
  [Parameter(Mandatory=$true)][string]$Plan,
  [Parameter(Mandatory=$true)][string]$Output
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
$payload = Get-Content -LiteralPath $Plan -Raw -Encoding UTF8 | ConvertFrom-Json
$metadataName = '_DrawingListLastIssue'
$mappingName = '_DrawingListRegisterMapping'

function Get-ColumnNumber([string]$letters) {
  if ($letters -notmatch '^[A-Z]{1,3}$') { throw "Invalid Excel column: $letters" }
  $column = 0
  foreach ($letter in $letters.ToUpperInvariant().ToCharArray()) {
    $column = $column * 26 + ([int]$letter - 64)
  }
  return $column
}

function Get-ColumnLetters([int]$column) {
  $letters = ''
  while ($column -gt 0) {
    $column--
    $letters = [char](65 + $column % 26) + $letters
    $column = [math]::Floor($column / 26)
  }
  return $letters
}

function Get-FieldMap($preset) {
  $fields = @{}
  $reserved = @{}
  $start = 0
  foreach ($field in $preset.outputFields) {
    if ($field.startCell.Trim() -notmatch '^([A-Z]+)([1-9][0-9]*)$') { throw "Invalid start cell: $($field.startCell)" }
    $column = Get-ColumnNumber $Matches[1]
    $row = [int]$Matches[2]
    if ($reserved.ContainsKey($column)) { throw "Output columns overlap at $($field.startCell)." }
    if ($start -and $row -ne $start) { throw 'Register output fields must start on the same row.' }
    $start = $row
    $fields[$field.name] = $column
    $reserved[$column] = $field.name
  }
  foreach ($name in 'Drawing Number','Drawing Title','Size','Current Batch') {
    if (!$fields.ContainsKey($name)) { throw "Required register field is missing: $name" }
  }
  # The identity of a column is independent of the formula used to populate it.
  $signatureParts=@([string]$start)
  foreach ($column in @($reserved.Keys | Sort-Object)) {
    $signatureParts += "$column=$($reserved[$column])"
  }
  $hash=[Security.Cryptography.SHA256]::Create()
  try {
    $bytes=[Text.Encoding]::UTF8.GetBytes(($signatureParts | ConvertTo-Json -Compress))
    $signature=[BitConverter]::ToString($hash.ComputeHash($bytes)).Replace('-','')
  } finally { $hash.Dispose() }
  return @{fields=$fields; reserved=$reserved; start=$start; signature=$signature}
}

function Stop-WorkbookInput([string]$code,[string]$message,[string[]]$sheets) {
  $failure=@{code=$code;message=$message}
  if ($sheets) { $failure.sheets=@($sheets) }
  [IO.File]::WriteAllText($outputPath+'.error.json',($failure | ConvertTo-Json -Compress),[Text.UTF8Encoding]::new($false))
  throw $message
}

function Select-Worksheet($book,[string]$name) {
  $names = @($book.Worksheets | ForEach-Object { $_.Name })
  if ($names -contains $name) { return $book.Worksheets.Item($name) }
  Stop-WorkbookInput 'WORKSHEET_NOT_FOUND' "Select the target worksheet. '$name' was not found. Available worksheets: $($names -join ', ')." $names
}

function Get-LastContent($sheet,[int]$order) {
  # Find with xlFormulas ignores leftover cell formatting, also sees formula cells.
  # Pass every search setting so the user's Find dialog cannot affect the result.
  $found = $sheet.Cells.Find('*',$sheet.Cells.Item(1,1),-4123,2,$order,2,$false,$false,$false)
  if (!$found) { return 0 }
  if ($order -eq 1) { return [int]$found.Row }
  return [int]$found.Column
}

function Read-Purpose($sheet,$row,$map,$right,$markColumns) {
  $first=$map.fields['Current Batch']
  $number=$map.fields['Drawing Number']; $title=$map.fields['Drawing Title']; $size=$map.fields['Size']
  $last=$row+4
  if ($last -gt $sheet.Rows.Count) { throw "Incomplete Purpose of Issue at row $row." }
  $values=$sheet.Range("A$($row):$(Get-ColumnLetters $right)$last").Value2
  # Check the actual pairs. T and Con alone are not safe identifiers.
  $codes=@('','^P[\sI|/\\]*CR[\sI|/\\]*PR$','^T$','^CON$','^I[\sI|/\\]*O$')
  $labels=@('','^PRELIMINARY\b.*COMMENT\b.*PRESENTATION\b|初步資料','^TENDER\b|投標','^CONSTRUCTION\b|施工','^INFORMATION\b.*OTHER\b|參考資料')
  $lines=@(for($i=1;$i -le 5;$i++){
    $a=([string]$values[$i,$number]).Trim()
    $b=([string]$values[$i,$title]).Trim()
    if ($i -gt 1 -and ($a -notmatch $codes[$i-1] -or $b -notmatch $labels[$i-1] -or ([string]$values[$i,$size]).Trim())) {
      throw "Check Purpose of Issue on '$($sheet.Name)', row $($row+$i-1) ('$a'). Expected the four company legend rows. A drawing may be inside the legend."
    }
    $line=@{}
    for ($col=1;$col -le $right;$col++){
      $text=[string]$values[$i,$col]
      if (!$text.Trim()) { continue }
      $line[(Get-ColumnLetters $col)]=$text
      if ($i -gt 1 -and $col -ge $first -and ($col -eq $first -or !$map.reserved.ContainsKey($col))) {
        $markColumns[$col]=$true
      }
    }
    $line
  })
  return [pscustomobject]@{sourceRow=$row;lines=$lines}
}

function Get-PrintRight($sheet) {
  $area=[string]$sheet.PageSetup.PrintArea
  if ($area) {
    $right=0
    foreach($part in $sheet.Range($area).Areas) { $right=[math]::Max($right,[int]($part.Column+$part.Columns.Count-1)) }
    if($right){return $right}
  }
  return 12
}

function Read-Register($sheet,$map) {
  $fields=$map.fields
  $number=$fields['Drawing Number']; $title=$fields['Drawing Title']
  $size=$fields['Size']; $batch=$fields['Current Batch']; $start=$map.start
  $lastRow=Get-LastContent $sheet 1
  $lastColumn=[math]::Max((Get-LastContent $sheet 2),($fields.Values | Measure-Object -Maximum).Maximum)
  $limitRow=$sheet.Rows.Count; $limitColumn=$sheet.Columns.Count
  if ($start -gt $limitRow -or $lastColumn -gt $limitColumn) { throw 'The mapped cells exceed the dimensions of this workbook format.' }
  $records=New-Object 'Collections.Generic.List[object]'
  $category=''
  $categories=@($payload.preset.classificationOrder)+@($payload.preset.defaultCategory,'PLANS & ELEVATIONS','DETAILS','DOOR SCHEDULE','DOOR DETAIL','MILLWORK DETAIL','LOOSE FURNITURE DETAIL','DECORATIVE LIGHTING DETAIL','OTHER DRAWINGS')
  $end=$start-1; $footer=0; $sample=0
  $pendingFooterRows=New-Object 'Collections.Generic.List[int]'
  $categoryRows=New-Object 'Collections.Generic.List[int]'
  $ambiguousRows=New-Object 'Collections.Generic.List[string]'
  $placeholders=New-Object 'Collections.Generic.List[int]'
  $markColumns=@{}; $dateColumns=@{}; $extras=@{}
  foreach ($field in $fields.GetEnumerator()) {
    if ($field.Key -notin 'Drawing Number','Drawing Title','Size','Current Batch') { $extras[$field.Value]=Get-ColumnLetters $field.Value }
  }
  $savedLast=$null
  foreach ($name in $sheet.Names) {
    if ($name.Name -match ('!' + $metadataName + '$') -and $name.RefersTo -match '^=(\d+)$') { $savedLast=[int]$Matches[1] }
    if ($name.Name -match ('!' + $mappingName + '$') -and $name.RefersTo -ne ('="' + $map.signature + '"')) {
      throw 'The output column mapping or start row differs from the previous register. Restore the original cell mapping before updating this workbook.'
    }
  }
  $purpose=$null; $otherFooterEnd=0
  $legacyHeaderRow=0
  $rowsPerRead=[math]::Max(1,[math]::Min(1000,[math]::Floor(65536 / $lastColumn)))
  for ($top=1; $top -le $lastRow; $top+=$rowsPerRead) {
    $bottom=[math]::Min($lastRow,$top+$rowsPerRead-1)
    $values=$sheet.Range("A${top}:$(Get-ColumnLetters $lastColumn)$bottom").Value2
    for ($row=$top; $row -le $bottom; $row++) {
      $ri=$row-$top+1
      $rawNumber=$values[$ri,$number]; $no=([string]$rawNumber).Trim()
      $caption=[string]$values[$ri,$title]; $paper=[string]$values[$ri,$size]
      $captionTrim=$caption.Trim()
      if ($purpose -and $row -le $purpose.sourceRow+4) { continue }
      if ($row -ge $start -and $no -match '^(?:PURPOSE\s+OF\s+ISSUE|ISSUE\s+PURPOSE|發圖目的|发图目的)(?:\s|:|：|$)') {
        if ($purpose) { throw "Duplicate Purpose of Issue on '$($sheet.Name)' at row $row." }
        $purpose=Read-Purpose $sheet $row $map $lastColumn $markColumns
        if (!$footer) { $footer=if($pendingFooterRows.Count){$pendingFooterRows[0]}else{$row} }
        if ($pendingFooterRows.Count) { $otherFooterEnd=$pendingFooterRows[$pendingFooterRows.Count-1] }
        $pendingFooterRows.Clear()
        continue
      }
      # An identifiable header is stronger evidence than interpreting data at
      # guessed coordinates. Never read over (or start below) an existing list.
      if ($row -lt $start -or (!$records.Count -and !$legacyHeaderRow)) {
        $numberHeader=0; $titleHeader=0; $sizeHeader=0; $dateHeader=$false
        for ($col=1; $col -le $lastColumn; $col++) {
          $label=([string]$values[$ri,$col]).Trim()
          if ($label -match '^(?:DWG\.?|DRAWING)\s*(?:NO\.?|NUMBER|#)$') { $numberHeader=$col }
          elseif ($label -ieq 'Drawing Title') { $titleHeader=$col }
          elseif ($label -ieq 'Size') { $sizeHeader=$col }
          elseif ($col -lt $batch -and $label -match '^(?:DAY|MONTH|YEAR|DATE)$') { $dateHeader=$true }
        }
        if ($numberHeader -and $titleHeader) {
          if ($numberHeader -ne $number -or $titleHeader -ne $title -or ($sizeHeader -and $sizeHeader -ne $size) -or $row -ge $start) {
            throw "Register headings on row $row disagree with the selected start cells. Check the worksheet and column mapping."
          }
          $legacyHeaderRow=$row
        } elseif ($legacyHeaderRow -and $row -gt $legacyHeaderRow -and $row -lt $start -and ($no -or $captionTrim -or $paper.Trim())) {
          $hasBatchValue=$false
          for ($col=$batch; $col -le $lastColumn; $col++) {
            if (([string]$values[$ri,$col]).Trim()) { $hasBatchValue=$true; break }
          }
          $noOk=(!$no) -or ($no -match '^(?:圖號|圖紙編號|編號|DWG\.?\s*NO\.?|NO\.?|#)$')
          $titleOk=(!$captionTrim) -or ($captionTrim -match '^(?:圖名|圖紙名稱|名稱|TITLE|DRAWING\s*TITLE)$')
          $sizeOk=(!$paper.Trim()) -or ($paper.Trim() -match '^(?:尺寸|圖幅|大小|SIZE)$')
          $isSubHeader = ($row -eq ($legacyHeaderRow + 1)) -and !$hasBatchValue -and $noOk -and $titleOk -and $sizeOk
          if (!$isSubHeader) {
            throw "The selected start row $start skips existing register content at row $row."
          }
        }
        # A dated existing issue is occupied even if its drawings are all blank.
        # A styled or prelabelled future issue alone does not establish history.
        if ($dateHeader -and $row -lt $start) {
          for ($col=$batch; $col -le $lastColumn; $col++) {
            if (([string]$values[$ri,$col]).Trim()) { $dateColumns[$col]=$true }
          }
        }
      }
      if ($row -lt $start) { continue }
      $hasBatchMark=$false
      for ($col=$batch; $col -le $lastColumn; $col++) {
        if ($col -ne $batch -and $map.reserved.ContainsKey($col)) { continue }
        if (([string]$values[$ri,$col]).Trim()) { $hasBatchMark=$true; break }
      }
      $footerLabelPattern='^(?:NOTES?|REMARKS?|LEGEND|FOOTER|PURPOSE\s+OF\s+ISSUE|ISSUE\s+PURPOSE|PRELIMINARY\s*/\s*COMMENT|TENDER|CONSTRUCTION|INFORMATION\s*/\s*OTHER|備註|說明|圖例)(?:\s*:|\s|$)'
      $signOffPattern='(?:acknowledg(?:e)?ment|approval|signed\s*off|return\s+to\s+design|業主簽收|簽收|請回傳|回傳設計|核准|確認簽名)'
      $isEnglishPhrase=($no -match "^[A-Za-z]+(?:\x27[A-Za-z]+)?(?:\s*[/&,]\s*[A-Za-z]+(?:\x27[A-Za-z]+)?|\s+[A-Za-z]+(?:\x27[A-Za-z]+)?)*$")
      $isSignOffRow=(!$paper.Trim()) -and (($no -match $signOffPattern) -or (!$no -and ($captionTrim -match $signOffPattern)) -or ($isEnglishPhrase -and ($captionTrim -match $signOffPattern)))
      $isShortAlphaCode=($no -match '^[A-Za-z]{1,8}$') -and ($no -notmatch $footerLabelPattern) -and ($no -notmatch $signOffPattern)
      $looksLikeDrawingNo=[bool]$no -and !$isSignOffRow -and ($no -notmatch $footerLabelPattern) -and (($no -match '\d') -or ($no -match '^[A-Za-z0-9]+-[A-Za-z0-9]+') -or ($isShortAlphaCode -and ($hasBatchMark -or $captionTrim -or $paper.Trim())) -or (!$isEnglishPhrase -and $no -notmatch $signOffPattern))
      if ($footer) {
        if (!$purpose -and ($no -or $captionTrim -or $hasBatchMark)) { $otherFooterEnd=$row }
        $isKnownFooterLabel=$isSignOffRow -or ($no -match $footerLabelPattern)
        $looksLikeDrawing=([bool]$no -and !$isKnownFooterLabel -and ($captionTrim -or $paper.Trim() -or $hasBatchMark)) -or ($no -and $paper.Trim())
        if ($looksLikeDrawing -or (!$no -and $captionTrim -and ($categories -contains $captionTrim -or $paper.Trim()))) {
          $ambiguousRows.Add($(if($no){"row $row ('$no')"}else{"row $row"}))
        }
        continue
      }
      if ($isSignOffRow -or (!$paper.Trim() -and !$looksLikeDrawingNo -and (($no -match $footerLabelPattern) -or (!$no -and ($captionTrim -match $footerLabelPattern))))) {
        $footer=if($pendingFooterRows.Count){$pendingFooterRows[0]}else{$row}
        $otherFooterEnd=$row
        $pendingFooterRows.Clear()
        continue
      }
      if ($no -and !$paper.Trim() -and !$looksLikeDrawingNo) {
        $pendingFooterRows.Add($row)
        continue
      }
      if (!$no -and $captionTrim -and $categories -contains $captionTrim) {
        if ($pendingFooterRows.Count) {
          foreach ($pendingRow in $pendingFooterRows) { $ambiguousRows.Add("row $pendingRow") }
          $pendingFooterRows.Clear()
        }
        $category=$captionTrim.ToUpperInvariant(); $categoryRows.Add($row); $end=$row; continue
      }
      if (!$no) {
        # Some templates contain example title/size/mark rows with the number
        # intentionally blank. Those rows can be replaced only in a blank register.
        if ($captionTrim -and $paper.Trim()) {
          if ($pendingFooterRows.Count) {
            foreach ($pendingRow in $pendingFooterRows) { $ambiguousRows.Add("row $pendingRow") }
            $pendingFooterRows.Clear()
          }
          $placeholders.Add($row); $end=$row; if (!$sample) {$sample=$row}; continue
        }
        $any=$false
        for ($col=1; $col -le $lastColumn; $col++) {
          if (([string]$values[$ri,$col]).Trim()) { $any=$true; break }
        }
        if ($any) {
          $pendingFooterRows.Add($row)
        }
        continue
      }
      if ($pendingFooterRows.Count) {
        foreach ($pendingRow in $pendingFooterRows) { $ambiguousRows.Add("row $pendingRow") }
        $pendingFooterRows.Clear()
      }
      if ($rawNumber -isnot [string]) {
        # Numeric identifiers may use an Excel custom zero-padding format.
        $no=([string]$sheet.Cells.Item($row,$number).Text).Trim()
        if (!$no -or $no -match '^#+$') { throw "Drawing number at row $row cannot be read as displayed text." }
      }
      if (!$sample) { $sample=$row }
      $marks=@{}; $extra=@{}
      foreach ($col in $extras.Keys) { $extra[$extras[$col]]=[string]$values[$ri,$col] }
      for ($col=$batch; $col -le $lastColumn; $col++) {
        if ($col -ne $batch -and $map.reserved.ContainsKey($col)) { continue }
        $val=[string]$values[$ri,$col]
        if (!$val.Trim()) { continue }
        $marks[(Get-ColumnLetters $col)]=$val
        $markColumns[$col]=$true
      }
      $records.Add([pscustomobject]@{row=$row;number=$no;title=$caption;size=$paper;category=$category;history=$marks;extraCells=$extra})
      $end=$row
    }
  }
  if ($ambiguousRows.Count) {
    throw "Worksheet '$($sheet.Name)' has ambiguous content at $($ambiguousRows -join ', '). Confirm whether those rows are drawings or move them to the footer before updating."
  }
  if ($pendingFooterRows.Count -and !$footer) {
    $footer=$pendingFooterRows[0]; $otherFooterEnd=$pendingFooterRows[$pendingFooterRows.Count-1]
  }
  if ($records.Count -and $placeholders.Count) {
    throw "Previous register contains drawing rows without a number at row(s) $($placeholders -join ', '). Fill in their drawing numbers before updating."
  }
  $hasSavedLast=($null -ne $savedLast)
  $lastIssue=if($hasSavedLast){[int]$savedLast}else{0}
  if ($records.Count -or $markColumns.Count) {
    foreach ($col in @($markColumns.Keys)+@($dateColumns.Keys)) {
      if ($col -eq $batch -or !$map.reserved.ContainsKey($col)) { $lastIssue=[math]::Max($lastIssue,$col) }
    }
  }
  [pscustomobject]@{
    worksheet=$sheet.Name; startRow=$start; endRow=$end; maxRows=$limitRow; maxColumns=$limitColumn
    records=$records.ToArray(); categoryRows=$categoryRows.ToArray(); lastBatchColumn=if($lastIssue){Get-ColumnLetters $lastIssue}else{$null}; hasSavedLast=$hasSavedLast
    purpose=$purpose; printRight=Get-PrintRight $sheet; otherFooterEnd=$otherFooterEnd
    footerRow=if($footer){$footer}else{$null}; styleRow=if($sample){$sample}else{$null}
  }
}

function Move-Purpose($sheet,$block,[int]$inserted) {
  if (!$block.sourceRow) { return }
  $source=[int]$block.sourceRow+$inserted
  $target=[int]$block.startRow
  if ($target -gt $source) {
    [void]$sheet.Range("A$($source):A$($target-1)").EntireRow.Insert(-4121)
  } elseif ($target -lt $source) {
    # Contract the unused template padding only. The original five native
    # rows move together, including mixed fonts, borders and prior issue marks.
    $padding=$sheet.Range("A$($target):A$($source-1)").EntireRow
    $content=$padding.Find('*',$padding.Cells.Item(1,1),-4123,2,1,1,$false,$false,$false)
    if ($content) {
      $first=$content.Address()
      do {
        if ($content.HasFormula -or ([string]$content.Value2).Trim()) { throw "Cannot move Purpose of Issue over data at $($content.Address())." }
        $content=$padding.FindNext($content)
      } while ($content -and $content.Address() -ne $first)
    }
    [void]$padding.Delete(-4162)
  }
}

function Write-Purpose($sheet,$map,$block,$batchColumn) {
  $first=[int]$block.startRow
  $last=[int]$block.endRow
  $right=$block.printColumn
  if ($last -ne $first+4 -or $block.lines.Count -ne 5 -or $block.tenderRow -ne $first+2) {
    throw 'The five-row Purpose of Issue plan is incomplete.'
  }
  if (!$block.sourceRow) {
    $area=$sheet.Range("A$($first):$right$last")
    if ($sheet.Application.WorksheetFunction.CountA($area) -gt 0) { throw 'There is existing content in the planned Purpose of Issue area.' }
    $area.RowHeight=20.25
    $area.Interior.Pattern=-4142
    $area.Font.Name='Verdana'; $area.Font.Size=14.5
    $area.Font.Bold=$false; $area.Font.Italic=$false
    $area.HorizontalAlignment=-4108
    $area.Borders.LineStyle=1; $area.Borders.Weight=2
    $heading=$sheet.Range("A$($first):$right$first")
    $heading.Font.Size=15; $heading.Font.Bold=$true
    for ($i=0; $i -lt 5; $i++) {
      foreach($field in $block.lines[$i].PSObject.Properties) {
        $c=$sheet.Cells.Item(($first+$i),(Get-ColumnNumber $field.Name))
        $c.NumberFormat='@'; $c.Value2=[string]$field.Value
        if ($field.Name -ne $batchColumn) { $c.HorizontalAlignment=-4131 }
      }
    }
  }
  if ($batchColumn) {
    $mark=$sheet.Range("$batchColumn$($block.tenderRow)")
    $mark.Value2='v'
  }
  # The one new mark is the only change allowed to existing legend values.
  for ($i=0; $i -lt 5; $i++) {
    foreach($field in $block.lines[$i].PSObject.Properties) {
      $a=$field.Name+($first+$i)
      if ([string]$sheet.Range($a).Value2 -cne [string]$field.Value) { throw "Purpose of Issue differs from the preview at $a." }
    }
  }
}

function Set-RegisterPrintArea($sheet,$block,$rows,$start) {
  $first=[int]$block.startRow; $last=[int]$block.endRow
  $end=$start+$rows.Count-1
  $gap=$sheet.Range("A$($first-5):A$($first-1)")
  $normal=[double]$sheet.Rows.Item($end).RowHeight
  if ($normal -le 0) { $normal=20.25 }
  $printArea='$A$1:$'+$block.printColumn+'$'+$last
  # A retained NOTES/signature block can sit thousands of rows below the
  # compacted drawings. Keep its addresses, but don't print unused pages.
  $notes=[int]$payload.footerRow
  if ($first -gt $end+6 -and $notes -gt $end+1) {
    $unused=$sheet.Range("A$($end+1):A$($notes-1)").EntireRow
    if ($sheet.Application.WorksheetFunction.CountA($unused) -eq 0) { $unused.Hidden=$true }
  }
  # These five rows are spacers, not extra empty drawing entries.
  $space=$sheet.Range("A$($first-5):$($block.printColumn)$($first-1)")
  foreach($edge in 7,10,11,12) { $space.Borders.Item($edge).LineStyle=-4142 }
  $space.Interior.Pattern=-4142
  if ($end -gt [int]$payload.existingEndRow) {
    $edgeRange=$sheet.Range("$($block.printColumn)$([math]::Max($start,[int]$payload.existingEndRow+1)):$($block.printColumn)$end")
    $edgeRange.Borders.Item(10).LineStyle=1; $edgeRange.Borders.Item(10).Weight=2
  }
  # Use Excel's printer metrics. They include paper, margins, scale, repeating
  # headers and variable row heights. Old manual breaks refer to yesterday's list.
  [void]$sheet.Activate()
  $setup=$sheet.PageSetup
  $scale=$setup.Zoom
  [void]$sheet.ResetAllPageBreaks()
  # ResetAllPageBreaks resets the print zoom on some Excel builds.
  if ($scale) { $setup.Zoom=[int]$scale }
  # Changing zoom alone leaves the Excel break collection stale until a
  # layout operation. Commit the final area and spacer heights after zoom.
  $setup.PrintArea=$printArea
  $gap.RowHeight=$normal
  try { $sheet.DisplayPageBreaks=$true } catch {
    throw 'Excel needs an available printer (e.g. Microsoft Print to PDF) to paginate the drawing list.'
  }
  # A legacy title range wider than the printed area can force Excel
  # to create one horizontal page per batch. The list is one page wide.
  if ($setup.PrintTitleColumns -and $sheet.VPageBreaks.Count) {
    $setup.PrintTitleColumns=''
    if ($scale) { $setup.Zoom=[int]$scale }
    $gap.RowHeight=$normal
  }
  if (!$scale -or $sheet.VPageBreaks.Count) {
    if (!$scale) { $scale=100 }
    # Use a fixed zoom so Excel will honor the manual last-page break.
    while ($scale -gt 10) {
      $setup.Zoom=[int]$scale
      $gap.RowHeight=$normal
      if (!$sheet.VPageBreaks.Count) { break }
      $scale=[math]::Max(10,[math]::Floor($scale*0.9))
    }
    $setup.Zoom=[int]$scale
    $gap.RowHeight=$normal
    if ($sheet.VPageBreaks.Count) { throw 'The register is wider than one printed page at minimum zoom.' }
  }
  $breaks=$sheet.HPageBreaks
  if ($breaks.Count -and $breaks.Item($breaks.Count).Location.Row -gt $end) {
    # Start a fresh page with the last few drawings, including a nearby
    # heading. Never leave the footer on its own or cut it in half.
    $idx=$rows.Count-1; $moved=0
    while ($idx -gt 0 -and $moved -lt 3) {
      if($rows[$idx].kind -eq 'drawing'){ $moved++ }
      if($moved -ge 3 -or $rows[$idx-1].kind -eq 'blank'){ break }
      $idx--
    }
    if($idx -gt 0 -and $rows[$idx-1].kind -eq 'category'){ $idx-- }
    if ($idx -gt 0) {
      [void]$sheet.HPageBreaks.Add($sheet.Cells.Item(($start+$idx),1))
    }
  }
  $pages=$sheet.HPageBreaks.Count
  if ($pages -and $sheet.HPageBreaks.Item($pages).Location.Row -gt $end) {
    throw 'The last drawing and the complete issue legend do not fit together. Check the paper size and margins.'
  }
  # Leave precisely five empty rows. Stretch only these rows to put the
  # legend at the foot of the last printed page without inserting extra rows.
  $lo=$normal; $hi=405.0
  for ($n=0; $n -lt 10 -and $hi-$lo -gt 0.5; $n++) {
    $mid=($lo+$hi)/2
    $gap.RowHeight=$mid
    if ($sheet.HPageBreaks.Count -gt $pages) { $hi=$mid } else { $lo=$mid }
  }
  $gap.RowHeight=[math]::Max($normal,$lo-1.5)
  if ($sheet.HPageBreaks.Count -gt $pages) { $gap.RowHeight=$normal }
}

function Write-Register($sheet,$map) {
  $start=$map.start
  if ($start -ne $payload.startRow) { throw 'The planned register start row changed.' }
  $rows=@($payload.rows); $end=$start+$rows.Count-1
  $clearEnd=[math]::Max($end,[int]$payload.existingEndRow)
  if ($clearEnd -gt $sheet.Rows.Count) { throw 'The updated register exceeds the worksheet row limit.' }
  $footer=[int]$payload.footerRow
  $legendTop=$null
  if ($payload.purpose.sourceRow) {
    # Excel sometimes stores the shared upper line on the preceding row.
    # Inserting before the original block can otherwise lose this border.
    $source=[int]$payload.purpose.sourceRow
    $original=$sheet.Range("A$($source):$($payload.purpose.printColumn)$source").Borders.Item(8)
    if ($original.LineStyle -and $original.LineStyle -ne -4142) {
      $legendTop=@{style=$original.LineStyle;weight=$original.Weight;color=$original.Color}
    }
  }
  $count=0
  if ($footer -and $end -ge $footer) {
    $count=$end-$footer+1
    [void]$sheet.Range("A${footer}:A$($footer+$count-1)").EntireRow.Insert(-4121)
  }
  $managed=@{}
  foreach ($key in $map.reserved.Keys) { $managed[[int]$key]=$true }
  $firstIssue=$map.fields['Current Batch']
  $lastIssue=if ($payload.lastBatchColumn) { Get-ColumnNumber $payload.lastBatchColumn } else { 0 }
  if ($lastIssue -gt $sheet.Columns.Count) { throw 'The new issue exceeds the worksheet column limit.' }
  if ($lastIssue -ge $firstIssue) {
    for ($col=$firstIssue; $col -le $lastIssue; $col++) { $managed[$col]=$true }
  }
  if ($clearEnd -ge $start) {
    foreach ($col in $managed.Keys) {
      $letters=Get-ColumnLetters $col
      $range=$sheet.Range("$letters${start}:$letters$clearEnd")
      [void]$range.ClearContents()
      $range.NumberFormat='@'
    }
  }
  if ($rows.Count) {
    # Preserve per-cell custom formatting on stationary rows, migrate custom batch
    # formatting when a drawing moves rows, clear only former category/vacated
    # source rows, and copy full template styling to newly added rows.
    $styleRow=[int]$payload.styleRow
    if (!$styleRow) { $styleRow=[math]::Min($sheet.Rows.Count,$start+1) }
    $existingEnd=[int]$payload.existingEndRow
    $newStart=[math]::Max($start,$existingEnd+1)
    $maxManagedCol=[int]($managed.Keys | Measure-Object -Maximum).Maximum
    $categoryLastCol=[math]::Max(12,$maxManagedCol)
    $categoryLastLetter=Get-ColumnLetters $categoryLastCol

    $templateStyles=@{}
    for ($col=1; $col -le $categoryLastCol; $col++) {
      $ex=$sheet.Cells.Item($styleRow,$col)
      $templateStyles[$col]=@{pattern=$ex.Interior.Pattern;color=$ex.Interior.Color;bold=[bool]$ex.Font.Bold;italic=[bool]$ex.Font.Italic;fontColor=$ex.Font.Color;example=$ex}
    }

    $movedStyles=New-Object 'Collections.Generic.List[object]'
    $rowsToRestore=New-Object 'Collections.Generic.HashSet[int]'
    foreach ($oldCatRow in @($payload.categoryRows)) {
      if ($oldCatRow -ge $start -and $oldCatRow -le $clearEnd) { [void]$rowsToRestore.Add([int]$oldCatRow) }
    }
    $stationaryRows=New-Object 'Collections.Generic.HashSet[int]'
    $firstIssueLetter=Get-ColumnLetters $firstIssue
    $batchRowUniform=$true
    $baseTpl=$templateStyles[$firstIssue]
    for ($c=$firstIssue+1; $c -le $categoryLastCol; $c++) {
      $ct=$templateStyles[$c]
      if ($ct.pattern -ne $baseTpl.pattern -or ($ct.pattern -ne -4142 -and $ct.color -ne $baseTpl.color) -or $ct.bold -ne $baseTpl.bold -or $ct.italic -ne $baseTpl.italic -or $ct.fontColor -ne $baseTpl.fontColor) {
        $batchRowUniform=$false; break
      }
    }
    for ($i=0; $i -lt $rows.Count; $i++) {
      $targetRow=$start+$i
      $item=$rows[$i]
      if ($item.kind -eq 'drawing' -and $item.sourceRow) {
        $srcRow=[int]$item.sourceRow
        if ($srcRow -eq $targetRow) {
          [void]$stationaryRows.Add($targetRow)
        } else {
          if ($srcRow -ge $start -and $srcRow -le $clearEnd) { [void]$rowsToRestore.Add($srcRow) }
          if ($targetRow -le $existingEnd) { [void]$rowsToRestore.Add($targetRow) }
          if ($batchRowUniform -and $categoryLastCol -ge $firstIssue) {
            $probe=$sheet.Range("${firstIssueLetter}${srcRow}:${categoryLastLetter}${srcRow}")
            $pPat=$probe.Interior.Pattern; $pCol=$probe.Interior.Color
            $pBold=$probe.Font.Bold; $pItal=$probe.Font.Italic; $pFCol=$probe.Font.Color
            $sameAsTpl=($pPat -eq $baseTpl.pattern) -and ($pPat -eq -4142 -or $pCol -eq $baseTpl.color) -and ($pBold -is [bool] -and $pBold -eq $baseTpl.bold) -and ($pItal -is [bool] -and $pItal -eq $baseTpl.italic) -and ($null -ne $pFCol -and $pFCol -isnot [DBNull] -and $pFCol -eq $baseTpl.fontColor)
            if ($sameAsTpl) { continue }
          }
          foreach ($col in $managed.Keys) {
            if ($col -lt $firstIssue) { continue }
            $cellName=(Get-ColumnLetters $col)+$targetRow
            $plannedVal=$item.cells.$cellName
            if ([string]::IsNullOrEmpty([string]$plannedVal)) { continue }
            $srcCell=$sheet.Cells.Item($srcRow,$col)
            $tpl=$templateStyles[$col]
            $srcPattern=$srcCell.Interior.Pattern
            $srcColor=$srcCell.Interior.Color
            $srcBold=[bool]$srcCell.Font.Bold
            $srcItalic=[bool]$srcCell.Font.Italic
            $srcFontColor=$srcCell.Font.Color
            if ($srcPattern -ne $tpl.pattern -or ($srcPattern -ne -4142 -and $srcColor -ne $tpl.color) -or $srcBold -ne $tpl.bold -or $srcItalic -ne $tpl.italic -or $srcFontColor -ne $tpl.fontColor) {
              $movedStyles.Add(@{row=$targetRow;col=$col;pattern=$srcPattern;color=$srcColor;bold=$srcBold;italic=$srcItalic;fontColor=$srcFontColor})
            }
          }
        }
      } elseif ($item.kind -eq 'blank' -and $targetRow -le $existingEnd) {
        [void]$rowsToRestore.Add($targetRow)
      }
    }
    $restoreList=@($rowsToRestore | Where-Object { !$stationaryRows.Contains($_) } | Sort-Object)
    $restoreSpans=New-Object 'Collections.Generic.List[object]'
    foreach ($r in $restoreList) {
      if ($restoreSpans.Count -and $restoreSpans[$restoreSpans.Count-1].end -eq ($r - 1)) {
        $restoreSpans[$restoreSpans.Count-1].end=$r
      } else {
        $restoreSpans.Add([pscustomobject]@{start=$r;end=$r})
      }
    }
    foreach ($span in $restoreSpans) {
      for ($col=1; $col -le $categoryLastCol; $col++) {
        $tpl=$templateStyles[$col]
        $letters=Get-ColumnLetters $col
        $range=$sheet.Range("$letters$($span.start):$letters$($span.end)")
        if ($tpl.pattern -eq -4142) { $range.Interior.Pattern=-4142 }
        else { $range.Interior.Pattern=$tpl.pattern; $range.Interior.Color=$tpl.color }
        $range.Font.Bold=$tpl.bold
        $range.Font.Italic=$tpl.italic
        $range.Font.Color=$tpl.fontColor
      }
    }

    if ($end -ge $newStart) {
      $templateHeight=$sheet.Rows.Item($styleRow).RowHeight
      $added=$sheet.Range("A${newStart}:A$end").EntireRow
      $added.Hidden=$false
      $added.RowHeight=$templateHeight
      for ($col=1; $col -le $categoryLastCol; $col++) {
        $letters=Get-ColumnLetters $col
        $tpl=$templateStyles[$col]
        $example=$tpl.example
        $newRange=$sheet.Range("$letters${newStart}:$letters$end")
        if ($tpl.pattern -eq -4142) { $newRange.Interior.Pattern=-4142 }
        else { $newRange.Interior.Pattern=$tpl.pattern; $newRange.Interior.Color=$tpl.color }
        $newRange.Font.Bold=$tpl.bold
        $newRange.Font.Italic=$tpl.italic
        $newRange.Font.Color=$tpl.fontColor
        $newRange.HorizontalAlignment=$example.HorizontalAlignment
        $newRange.VerticalAlignment=$example.VerticalAlignment
        $newRange.WrapText=[bool]$example.WrapText
        foreach ($edge in @(7,8,9,10)) {
          $srcBorder=$example.Borders.Item($edge)
          $dstBorder=$newRange.Borders.Item($edge)
          if ($srcBorder.LineStyle -eq -4142) {
            $dstBorder.LineStyle=-4142
          } else {
            $dstBorder.LineStyle=$srcBorder.LineStyle
            $dstBorder.Weight=$srcBorder.Weight
            $dstBorder.Color=$srcBorder.Color
          }
        }
        if ($end -gt $newStart) {
          $insideSrc=if($example.Borders.Item(9).LineStyle -ne -4142){$example.Borders.Item(9)}else{$example.Borders.Item(8)}
          $insideDst=$newRange.Borders.Item(12)
          if ($insideSrc.LineStyle -eq -4142) {
            $insideDst.LineStyle=-4142
          } else {
            $insideDst.LineStyle=$insideSrc.LineStyle
            $insideDst.Weight=$insideSrc.Weight
            $insideDst.Color=$insideSrc.Color
          }
        }
      }
    }
    $reg=$sheet.Range("A${start}:L$end"); $reg.Font.Name='Verdana'; $reg.Font.Size=15
    $byColumn=@{}
    foreach ($col in $managed.Keys) {
      # Excel accepts a two-dimensional SAFEARRAY when writing a column in a single call.
      $byColumn[$col]=New-Object 'object[,]' $rows.Count,1
    }
    for ($i=0; $i -lt $rows.Count; $i++) {
      $row=$start+$i
      foreach ($cell in $rows[$i].cells.PSObject.Properties) {
        if ($cell.Name -notmatch '^([A-Z]+)([1-9][0-9]*)$' -or [int]$Matches[2] -ne $row) { throw "Invalid planned cell $($cell.Name) at row $row." }
        $col=Get-ColumnNumber $Matches[1]
        if (!$byColumn.ContainsKey($col)) { throw "Unexpected planned column at $($cell.Name)." }
        if (![string]::IsNullOrEmpty([string]$cell.Value)) { $byColumn[$col][$i,0]=[string]$cell.Value }
      }
      if ($rows[$i].kind -eq 'category') {
        $category=$sheet.Range("A${row}:${categoryLastLetter}$row"); $category.Interior.Color=12632256; $category.Font.Bold=$true
      }
    }
    foreach ($styleItem in $movedStyles) {
      $cell=$sheet.Cells.Item($styleItem.row,$styleItem.col)
      if ($styleItem.pattern -eq -4142) { $cell.Interior.Pattern=-4142 }
      else { $cell.Interior.Pattern=$styleItem.pattern; $cell.Interior.Color=$styleItem.color }
      $cell.Font.Bold=$styleItem.bold
      $cell.Font.Italic=$styleItem.italic
      $cell.Font.Color=$styleItem.fontColor
    }
    foreach ($col in $byColumn.Keys) {
      $letters=Get-ColumnLetters $col; $range=$sheet.Range("$letters${start}:$letters$end")
      if ($rows.Count -eq 1) { $range.Value2=$byColumn[$col][0,0] }
      else { $range.Value2=$byColumn[$col] }
      # General-format cells can reinterpret a text identifier or an equals
      # prefix. Refuse to deliver a workbook which disagrees with the preview.
      if ($range.HasFormula -ne $false) { throw "Unexpected Excel formula in output column $letters." }
      $actual=$range.Value2
      for ($i=0; $i -lt $rows.Count; $i++) {
        $value=if ($rows.Count -eq 1) { $actual } else { $actual[($i+1),1] }
        $expected=$byColumn[$col][$i,0]
        if (![string]::Equals([string]$value,[string]$expected,[StringComparison]::Ordinal)) {
          throw "Excel changed the value written to $letters$($start+$i). Check cell formatting and the original text length."
        }
      }
    }
  }
  if ($payload.purpose) {
    Move-Purpose $sheet $payload.purpose $count
    Write-Purpose $sheet $map $payload.purpose $payload.currentBatchColumn
    Set-RegisterPrintArea $sheet $payload.purpose $rows $start
    if ($legendTop) {
      $target=[int]$payload.purpose.startRow
      $top=$sheet.Range("A$($target):$($payload.purpose.printColumn)$target").Borders.Item(8)
      if ($top.LineStyle -ne $legendTop.style) {
        $top.LineStyle=$legendTop.style; $top.Weight=$legendTop.weight; $top.Color=$legendTop.color
      }
    }
  }
  [void]$sheet.Names.Add($metadataName,"=$lastIssue",$false)
  [void]$sheet.Names.Add($mappingName,('="' + $map.signature + '"'),$false)
}

$inputPath=[IO.Path]::GetFullPath($Template)
$outputPath=[IO.Path]::GetFullPath($Output)
if ($inputPath -eq $outputPath) { throw 'The output must be separate from the original workbook.' }
$map=Get-FieldMap $payload.preset
$excel=$null; $book=$null; $sheet=$null; $owned=$false; $excelJob=$null
$framework=[Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()
$refs=@('System.dll','System.Xml.dll','System.IO.Compression.dll',(Join-Path $framework 'WPF\WindowsBase.dll'))
Add-Type -Path (Join-Path $PSScriptRoot 'WorkbookPreflight.cs') -ReferencedAssemblies $refs
Add-Type -Path (Join-Path $PSScriptRoot 'ExcelProcessJob.cs')
try { [WorkbookPreflight]::Check($inputPath) }
catch { Stop-WorkbookInput 'WORKBOOK_PREFLIGHT' ("Workbook check failed before opening Excel. " + $_.Exception.GetBaseException().Message) }
try {
  $existingPids=@(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
  $excel=New-Object -ComObject Excel.Application
  [uint32]$excelProcessId=0
  [void][ExcelProcessJob]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd,[ref]$excelProcessId)
  if (!$excelProcessId -or $existingPids -contains $excelProcessId) { throw 'Could not establish an independent Excel session. Existing Excel windows were left open.' }
  $owned=$true
  $excelJob=[ExcelProcessJob]::new([int]$excelProcessId)
  $excel.Visible=$false; $excel.DisplayAlerts=$false; $excel.EnableEvents=$false
  $excel.AutomationSecurity=3; $excel.AskToUpdateLinks=$false; $excel.ScreenUpdating=$false
  $book=$excel.Workbooks.Open($inputPath,0,$true)
  $prevCalc=$null; try { $prevCalc=$excel.Calculation; $excel.Calculation=-4135 } catch {}
  $fileFormat=[int]$book.FileFormat
  $extension=[IO.Path]::GetExtension($inputPath).ToLowerInvariant()
  $allowedFormats=switch ($extension) {
    '.xls' { @(-4143,39,43,56) } # Common binary Excel workbook formats
    '.xlsx' { @(51,61) }         # Transitional and Strict Open XML
    default { throw 'Select an XLS or XLSX workbook.' }
  }
  if ($fileFormat -notin $allowedFormats) {
    throw "The workbook format (Excel FileFormat $fileFormat) does not match $extension. Save the template as a genuine $extension workbook."
  }
  if ($Mode -eq 'Inspect') {
    $sheet=Select-Worksheet $book $payload.preset.targetWorksheet
    try { $result=Read-Register $sheet $map }
    catch [Management.Automation.RuntimeException] { Stop-WorkbookInput 'INVALID_WORKBOOK_LAYOUT' $_.Exception.Message }
    [IO.File]::WriteAllText($outputPath,($result | ConvertTo-Json -Depth 8 -Compress),[Text.UTF8Encoding]::new($false))
  } else {
    $sheet=Select-Worksheet $book $payload.worksheet
    Write-Register $sheet $map
    if ($null -ne $prevCalc) { try { $excel.Calculation=$prevCalc } catch {} }
    $book.SaveCopyAs($outputPath)
  }
} finally {
  try { if ($book) { $book.Close($false) } }
  finally {
    try { if ($owned) { $excel.Quit() } }
    finally {
      if ($sheet) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet) }
      if ($book) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book) }
      if ($excel) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
      [GC]::Collect(); [GC]::WaitForPendingFinalizers()
      if ($excelJob) { $excelJob.Dispose() }
    }
  }
}
