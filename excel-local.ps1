param([switch]$NoBrowser)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName Microsoft.VisualBasic
$work = Join-Path $PSScriptRoot 'work'
$instanceFile = Join-Path $work 'excel-local.json'
$assetTypes = @{
    '/' = 'text/html; charset=utf-8'
    '/app.css' = 'text/css; charset=utf-8'
    '/app.js' = 'application/javascript; charset=utf-8'
    '/core.js' = 'application/javascript; charset=utf-8'
    '/expense-core.js' = 'application/javascript; charset=utf-8'
    '/audit.js' = 'application/javascript; charset=utf-8'
    '/sap-ed.js' = 'application/javascript; charset=utf-8'
    '/ed-rows.js' = 'application/javascript; charset=utf-8'
    '/vendor/xlsx.full.min.js' = 'application/javascript; charset=utf-8'
}

function Send-Response($context, [int]$status, [string]$type, [byte[]]$bytes) {
    $response = $context.Response
    $response.StatusCode = $status
    $response.ContentType = $type
    $response.Headers['Cache-Control'] = 'no-store'
    $response.Headers['X-Content-Type-Options'] = 'nosniff'
    $response.Headers['X-Frame-Options'] = 'DENY'
    $response.Headers['Referrer-Policy'] = 'no-referrer'
    $response.ContentLength64 = $bytes.Length
    $response.OutputStream.Write($bytes, 0, $bytes.Length)
    $response.Close()
}

function Send-Text($context, [int]$status, [string]$message) {
    Send-Response $context $status 'text/plain; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes($message))
}

function Set-RangeValue2Bulk($range, [object[,]]$values) {
    [void][Microsoft.VisualBasic.Interaction]::CallByName(
        $range,
        'Value2',
        [Microsoft.VisualBasic.CallType]::Let,
        $values
    )
}

function Add-RectBatchBlocks([System.Collections.Generic.List[object]]$blocks, $ops, [bool]$isTextPool, [System.Collections.Generic.List[object]]$perCellOps) {
    if ($ops.Count -eq 0) { return }
    $byRow = [System.Collections.Generic.SortedDictionary[int, System.Collections.Generic.SortedDictionary[int, object]]]::new()
    foreach ($op in $ops) {
        if (-not $byRow.ContainsKey($op.Row)) {
            $byRow[$op.Row] = [System.Collections.Generic.SortedDictionary[int, object]]::new()
        }
        $byRow[$op.Row][$op.Col] = $op
    }
    $activeBySpan = @{}
    foreach ($r in $byRow.Keys) {
        $colMap = $byRow[$r]
        $cols = @($colMap.Keys)
        $spans = [System.Collections.Generic.List[object]]::new()
        $spanStart = $cols[0]
        $spanEnd = $cols[0]
        for ($i = 1; $i -lt $cols.Count; $i++) {
            if ($cols[$i] -eq ($spanEnd + 1)) {
                $spanEnd = $cols[$i]
            } else {
                $spans.Add(@($spanStart, $spanEnd))
                $spanStart = $cols[$i]
                $spanEnd = $cols[$i]
            }
        }
        $spans.Add(@($spanStart, $spanEnd))

        $nextActive = @{}
        foreach ($sp in $spans) {
            $c0 = $sp[0]; $c1 = $sp[1]
            $key = "$c0`:$c1"
            $rowOps = @(for ($c = $c0; $c -le $c1; $c++) { $colMap[$c] })
            if ($activeBySpan.ContainsKey($key)) {
                $blk = $activeBySpan[$key]
                if ($blk.EndRow -eq ($r - 1) -and ($r - $blk.StartRow + 1) -le 2000) {
                    $blk.EndRow = $r
                    $blk.Rows.Add($rowOps)
                    $nextActive[$key] = $blk
                    continue
                }
                $blocks.Add($blk)
                $activeBySpan.Remove($key)
            }
            $newRows = [System.Collections.Generic.List[object]]::new()
            $newRows.Add($rowOps)
            $nextActive[$key] = [pscustomobject]@{
                StartRow = $r
                EndRow   = $r
                StartCol = $c0
                EndCol   = $c1
                IsText   = $isTextPool
                Rows     = $newRows
            }
        }
        foreach ($k in @($activeBySpan.Keys)) {
            if (-not $nextActive.ContainsKey($k)) {
                $blocks.Add($activeBySpan[$k])
            }
        }
        $activeBySpan = $nextActive
    }
    foreach ($k in $activeBySpan.Keys) {
        $blocks.Add($activeBySpan[$k])
    }
}

function New-ColumnSegment($sheet, [int]$cNum, [int]$r0, [int]$r1, [System.Collections.Generic.List[object]]$targetList) {
    if ($r1 -gt $r0) {
        $segRange = $sheet.Range($sheet.Cells.Item($r0, $cNum), $sheet.Cells.Item($r1, $cNum))
        $ha = $segRange.HasArray
        $hf = $segRange.HasFormula
        $mc = $segRange.MergeCells
        $vals = $segRange.Value2
        $noArray = ($ha -is [bool]) -and (-not $ha)
        $noFormula = ($hf -is [bool]) -and (-not $hf)
        $noMerge = ($mc -is [bool]) -and (-not $mc)
        $formulaRows = [System.Collections.Generic.HashSet[int]]::new()
        $checkFormulaPerCell = $false
        if ($noArray -and -not $noFormula) {
            $fRng = $null
            try { $fRng = $segRange.SpecialCells(-4123) } catch { $fRng = $null }
            if ($null -ne $fRng) {
                foreach ($area in $fRng.Areas) {
                    $aStart = [int]$area.Row
                    $aEnd = $aStart + [int]$area.Rows.Count - 1
                    for ($ar = $aStart; $ar -le $aEnd; $ar++) { [void]$formulaRows.Add($ar) }
                }
            } else {
                $checkFormulaPerCell = $true
            }
        }
        $targetList.Add([pscustomobject]@{
            StartRow            = $r0
            EndRow              = $r1
            NoArray             = $noArray
            NoFormula           = $noFormula
            NoMerge             = $noMerge
            CheckFormulaPerCell = $checkFormulaPerCell
            FormulaRows         = $formulaRows
            Values              = $vals
        })
    } else {
        $targetList.Add([pscustomobject]@{
            StartRow            = $r0
            EndRow              = $r1
            NoArray             = $false
            NoFormula           = $false
            NoMerge             = $false
            CheckFormulaPerCell = $true
            FormulaRows         = $null
            Values              = $null
        })
    }
}

function Find-ColumnSegment($segList, [int]$row) {
    $lo = 0; $hi = $segList.Count - 1
    while ($lo -le $hi) {
        $mid = [int](($lo + $hi) / 2)
        $seg = $segList[$mid]
        if ($row -lt $seg.StartRow) { $hi = $mid - 1 }
        elseif ($row -gt $seg.EndRow) { $lo = $mid + 1 }
        else { return $seg }
    }
    return $null
}

function Invoke-SheetPlan($sheet, $plan, [string]$sheetName, $notes) {
    if ($null -eq $plan) { return }
    $ops = [System.Collections.Generic.List[object]]::new()
    $orderIdx = 0
    foreach ($item in $plan) {
        if ($null -eq $item -or $null -eq $item.cells) { continue }
        $r = [int]$item.row + 1
        foreach ($write in $item.cells) {
            $c = [int]$write.col + 1
            $hasPrev = ($null -ne $write.PSObject.Properties['previous'])
            $prevVal = if ($hasPrev) { [string]$write.previous } else { $null }
            $hasFormula = [bool]$write.formula
            $hasPrevFormula = [bool]($hasFormula -and $write.previousFormula)
            $isText = [bool]$write.text
            $hasNote = [bool]$write.note
            $ops.Add([pscustomobject]@{
                Order          = $orderIdx
                Row            = $r
                Col            = $c
                Write          = $write
                HasPrev        = $hasPrev
                PrevVal        = $prevVal
                HasFormula     = $hasFormula
                HasPrevFormula = $hasPrevFormula
                IsText         = $isText
                HasNote        = $hasNote
                IsMerged       = $false
                ForcePerCell   = $false
            })
            $orderIdx++
        }
    }
    if ($ops.Count -eq 0) { return }

    # 1. Pre-read contiguous/nearby column segments for bulk safety inspection
    $rowsByCol = @{}
    foreach ($op in $ops) {
        if (-not $rowsByCol.ContainsKey($op.Col)) {
            $rowsByCol[$op.Col] = [System.Collections.Generic.HashSet[int]]::new()
        }
        [void]$rowsByCol[$op.Col].Add($op.Row)
    }

    $segmentsByCol = @{}
    foreach ($col in $rowsByCol.Keys) {
        $sortedRows = @($rowsByCol[$col] | Sort-Object)
        $segList = [System.Collections.Generic.List[object]]::new()
        $segStart = $sortedRows[0]
        $segEnd = $sortedRows[0]
        for ($i = 1; $i -lt $sortedRows.Count; $i++) {
            $rv = $sortedRows[$i]
            if (($rv - $segEnd) -le 32 -and ($rv - $segStart) -lt 2000) {
                $segEnd = $rv
            } else {
                New-ColumnSegment $sheet $col $segStart $segEnd $segList
                $segStart = $rv
                $segEnd = $rv
            }
        }
        New-ColumnSegment $sheet $col $segStart $segEnd $segList
        $segmentsByCol[$col] = $segList
    }

    # 2. Validate every target cell in original plan order (preserving exact safety gates & errors)
    $seenCoords = @{}
    foreach ($op in $ops) {
        $coordKey = "$($op.Row),$($op.Col)"
        $isDup = $seenCoords.ContainsKey($coordKey)
        if ($isDup) {
            $seenCoords[$coordKey].ForcePerCell = $true
            $op.ForcePerCell = $true
        }
        $seg = Find-ColumnSegment $segmentsByCol[$op.Col] $op.Row
        $canFastCheck = (-not $isDup) -and ($null -ne $seg) -and ($seg.EndRow -gt $seg.StartRow) -and
            $seg.NoArray -and (-not $seg.CheckFormulaPerCell) -and (-not $op.HasPrevFormula) -and
            ($seg.NoFormula -or (-not $seg.FormulaRows.Contains($op.Row)))

        if ($canFastCheck) {
            $existingVal = $seg.Values[($op.Row - $seg.StartRow + 1), 1]
            $replace = $op.HasPrev -and ([string]$existingVal -ceq $op.PrevVal)
            if ($null -ne $existingVal -and !$replace) {
                $cell = $sheet.Cells.Item($op.Row, $op.Col)
                throw ('Excel 检查到目标格已有公式或内容 ' + $cell.Address() + '。')
            }
            if (-not $seg.NoMerge) {
                $cell = $sheet.Cells.Item($op.Row, $op.Col)
                $cellMerged = [bool]$cell.MergeCells
                if ($cellMerged -and $cell.MergeArea.Cells.Item(1, 1).Address() -ne $cell.Address()) {
                    throw ('Excel 检查到目标格是合并从属格 ' + $cell.Address() + '。')
                }
                $op.IsMerged = $cellMerged
            }
        } else {
            $cell = $sheet.Cells.Item($op.Row, $op.Col)
            $cellVal = $cell.Value2
            $replace = $op.HasPrev -and ([string]$cellVal -ceq $op.PrevVal)
            $cellHasFormula = [bool]$cell.HasFormula
            $replaceFormula = $op.HasPrevFormula -and $cellHasFormula -and
                ([string]$cell.Formula -ceq [string]$op.Write.previousFormula)
            if ([bool]$cell.HasArray -or (!$replaceFormula -and ($cellHasFormula -or ($null -ne $cellVal -and !$replace)))) {
                throw ('Excel 检查到目标格已有公式或内容 ' + $cell.Address() + '。')
            }
            $cellMerged = [bool]$cell.MergeCells
            if ($cellMerged -and $cell.MergeArea.Cells.Item(1, 1).Address() -ne $cell.Address()) {
                throw ('Excel 检查到目标格是合并从属格 ' + $cell.Address() + '。')
            }
            $op.IsMerged = $cellMerged
        }
        $seenCoords[$coordKey] = $op
    }

    # 3. Partition into batchable rectangular blocks (numeric & safe short text) and per-cell writes
    $numericOps = [System.Collections.Generic.List[object]]::new()
    $textOps = [System.Collections.Generic.List[object]]::new()
    $perCellOps = [System.Collections.Generic.List[object]]::new()

    foreach ($op in $ops) {
        if ($op.ForcePerCell -or $op.HasFormula -or $op.HasNote -or $op.HasPrev -or $op.IsMerged) {
            $perCellOps.Add($op)
        } elseif ($op.IsText) {
            $txt = [string]$op.Write.value
            if ($txt.Length -le 250) { $textOps.Add($op) } else { $perCellOps.Add($op) }
        } else {
            $numericOps.Add($op)
        }
    }

    $blocks = [System.Collections.Generic.List[object]]::new()
    Add-RectBatchBlocks $blocks $numericOps $false $perCellOps
    Add-RectBatchBlocks $blocks $textOps $true $perCellOps

    foreach ($blk in $blocks) {
        $h = $blk.EndRow - $blk.StartRow + 1
        $w = $blk.EndCol - $blk.StartCol + 1
        if (($h * $w) -le 1) {
            $perCellOps.Add($blk.Rows[0][0])
            continue
        }
        $arr = New-Object 'object[,]' $h, $w
        for ($ri = 0; $ri -lt $h; $ri++) {
            $rowOps = $blk.Rows[$ri]
            for ($ci = 0; $ci -lt $w; $ci++) {
                $wItem = $rowOps[$ci].Write
                if ($blk.IsText) {
                    $arr[$ri, $ci] = "'" + [string]$wItem.value
                } else {
                    $arr[$ri, $ci] = [double]$wItem.value
                }
            }
        }
        $rng = $sheet.Range($sheet.Cells.Item($blk.StartRow, $blk.StartCol), $sheet.Cells.Item($blk.EndRow, $blk.EndCol))
        Set-RangeValue2Bulk $rng $arr
    }

    if ($perCellOps.Count -gt 0) {
        $orderedFallback = @($perCellOps | Sort-Object Order)
        foreach ($op in $orderedFallback) {
            $cell = $sheet.Cells.Item($op.Row, $op.Col)
            $write = $op.Write
            if ($op.HasFormula) { $cell.Formula = [string]$write.formula }
            elseif ($op.IsText) { $cell.Value2 = "'" + [string]$write.value }
            else { $cell.Value2 = [double]$write.value }
            if ($op.HasNote) {
                $notes.Add(@{ Sheet = $sheetName; Address = $cell.Address(); Text = [string]$write.note })
            }
        }
    }
}

function Write-Workbook($job, $ExcelApp = $null) {
    $extension = [string]$job.extension
    if (-not $extension -and $job.templatePath) {
        $extension = [IO.Path]::GetExtension([string]$job.templatePath).TrimStart('.').ToLowerInvariant()
    }
    if ($extension -notin @('xlsx', 'xlsm')) { throw '模板须为 XLSX 或 XLSM。' }
    $filePath = Join-Path $work (([guid]::NewGuid().ToString('N')) + '.' + $extension)
    $ownsExcel = ($null -eq $ExcelApp)
    $excel = $ExcelApp
    $book = $null
    $prevScreenUpdating = $true
    $hasPrevScreen = $false
    $calculation = $null
    $calcSaved = $false
    $calcRestored = $false
    try {
        if ($job.template) {
            [IO.File]::WriteAllBytes($filePath, [Convert]::FromBase64String($job.template))
        } elseif ($job.templatePath) {
            [IO.File]::Copy([string]$job.templatePath, $filePath, $true)
        } else {
            throw '未提供模板数据。'
        }
        if ($ownsExcel) {
            $excel = New-Object -ComObject Excel.Application
            $excel.Visible = $false
            $excel.ScreenUpdating = $false
            $excel.DisplayAlerts = $false
            $excel.EnableEvents = $false
            $excel.AutomationSecurity = 3
        } else {
            $prevScreenUpdating = $excel.ScreenUpdating
            $hasPrevScreen = $true
            $excel.ScreenUpdating = $false
        }
        $book = $excel.Workbooks.Open($filePath, 0, $false)
        if ($book.ReadOnly) { throw 'Excel 以只读方式打开了模板。' }
        $hasSheetsProp = ($null -ne $job.PSObject.Properties['sheets'] -and $null -ne $job.sheets)
        $tasks = @(if ($hasSheetsProp) { $job.sheets } else { $job })
        $notes = [System.Collections.Generic.List[object]]::new()
        $calculation = $excel.Calculation
        $calcSaved = $true
        $excel.Calculation = -4135
        foreach ($task in $tasks) {
            $sheet = $book.Worksheets.Item([string]$task.sheet)
            $count = [int]$task.insertCount
            if ($count -gt 0) {
                $first = [int]$task.insertRow
                $last = $first + $count - 1
                $width = [string]$task.insertWidth
                if ($width) {
                    if ($width -notmatch '^[A-Z]{1,3}$') { throw '无法识别插行范围。' }
                    $oldLast = $sheet.UsedRange.Row + $sheet.UsedRange.Rows.Count - 1
                    $geometry = @{}
                    for ($r = $first; $r -le $oldLast; $r++) {
                        $row = $sheet.Range("A$r").EntireRow
                        $geometry[$r] = @($row.RowHeight, $row.Hidden)
                    }
                    $sheet.Range(('A{0}:{1}{2}' -f $first, $width, $last)).Insert(-4121, 0) | Out-Null
                    if (!$task.insertBlank) {
                        $source = $sheet.Range(('A{0}:{1}{0}' -f ($last + 1), $width))
                        $source.Copy($sheet.Range(('A{0}:{1}{2}' -f $first, $width, $last))) | Out-Null
                    }
                    for ($r = $first; $r -le $oldLast + $count; $r++) {
                        $row = $sheet.Range("A$r").EntireRow
                        $expected = $geometry[[Math]::Max($first, $r - $count)]
                        if ($row.RowHeight -ne $expected[0]) { $row.RowHeight = $expected[0] }
                        if ($row.Hidden -ne $expected[1]) { $row.Hidden = $expected[1] }
                    }
                } else {
                    $sheet.Range(('A{0}:A{1}' -f $first, $last)).EntireRow.Insert(-4121) | Out-Null
                    $sourceRow = $sheet.Range(('A{0}' -f ($last + 1))).EntireRow
                    $sourceRow.Copy($sheet.Range(('A{0}:A{1}' -f $first, $last)).EntireRow) | Out-Null
                }
                if ($task.boundaries) {
                    foreach ($fix in $task.boundaries) {
                        $cell = $sheet.Range([string]$fix.address)
                        $formula = [string]$cell.Formula
                        $pattern = '(?<![\w.$!:])' + [regex]::Escape([string]$fix.expected).Replace(':', '\s*:\s*') + '(?![\w.$!:])'
                        $matches = [regex]::Matches($formula, $pattern, [Text.RegularExpressions.RegexOptions]::IgnoreCase)
                        if ($matches.Count -ne 1) { throw ('Excel 插行后无法核对合计公式 ' + $fix.address + '。') }
                        $match = $matches[0]
                        $cell.Formula = $formula.Substring(0, $match.Index) + $fix.replacement + $formula.Substring($match.Index + $match.Length)
                    }
                }
            }
            Invoke-SheetPlan $sheet $task.plan ([string]$task.sheet) $notes
            if ($task.plainNote) { $sheet.Range([string]$task.plainNote).Font.ColorIndex = -4105 }
            if ($task.deleteRows) {
                $deleted = @($task.deleteRows | Sort-Object -Descending)
                $oldLast = $sheet.UsedRange.Row + $sheet.UsedRange.Rows.Count - 1
                $first = $deleted[-1]
                $keep = @(for ($r = $first; $r -le $oldLast; $r++) {
                    if ($r -notin $deleted) {
                        $row = $sheet.Range("A$r").EntireRow
                        @{ Height = $row.RowHeight; Hidden = $row.Hidden }
                    }
                })
                foreach ($r in $deleted) { $sheet.Range("A${r}:S${r}").Delete(-4162) | Out-Null }
                for ($i = 0; $i -lt $keep.Count; $i++) {
                    $row = $sheet.Range(('A{0}' -f ($first + $i))).EntireRow
                    if ($row.RowHeight -ne $keep[$i].Height) { $row.RowHeight = $keep[$i].Height }
                    if ($row.Hidden -ne $keep[$i].Hidden) { $row.Hidden = $keep[$i].Hidden }
                }
            }
            if ($task.sampleEnd) {
                $end = [int]$task.sampleEnd
                $number = $sheet.Range("B6:B$end")
                $number.WrapText = $false
                $number.ShrinkToFit = $true
                foreach ($column in @('D','E','R')) {
                    $text = $sheet.Range(('{0}6:{0}{1}' -f $column, $end))
                    $text.ShrinkToFit = $false
                    $text.WrapText = $true
                }
                $sheet.Range("A6:R$end").Rows.AutoFit() | Out-Null
            }
        }
        if ($job.show) {
            foreach ($name in $job.show) {
                $sheet = $book.Sheets.Item([string]$name)
                if ($sheet.Visible -eq 0) { $sheet.Visible = -1 }
            }
            if ($book.ActiveSheet.Name -notin $job.show) {
                $book.Sheets.Item([string]$job.show[0]).Activate()
            }
        } elseif ($job.hide) {
            $dirSheet = $null
            try { $dirSheet = $book.Worksheets.Item('目录') } catch { $dirSheet = $null }
            if ($dirSheet) { $dirSheet.Activate() }
        }
        if ($job.hide) {
            foreach ($name in $job.hide) {
                $sheet = $book.Sheets.Item([string]$name)
                if ($sheet.Visible -eq -1) { $sheet.Visible = 0 }
            }
        }
        $excel.Calculation = $calculation
        $calcRestored = $true
        $recalcMode = if ($null -ne $job.PSObject.Properties['recalculate']) { [string]$job.recalculate } else { '' }
        if ($recalcMode -eq 'rebuild') { $excel.CalculateFullRebuild() }
        elseif ($recalcMode -eq 'full') { $excel.CalculateFull() }
        else { $excel.Calculate() }
        $book.Save()
        if ($notes.Count) {
            # Excel can reject new notes until the workbook is reopened after inserting sample rows.
            $book.Close($false)
            try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) } catch {}
            $book = $null
            $book = $excel.Workbooks.Open($filePath, 0, $false)
            if ($book.ReadOnly) { throw 'Excel 以只读方式打开了待加批注的底稿。' }
            foreach ($note in $notes) {
                $cell = $book.Worksheets.Item($note.Sheet).Range($note.Address)
                if ($cell.Comment) { throw ('Excel 检查到目标格已有批注 ' + $note.Address + '。') }
                $comment = $cell.AddComment($note.Text)
                $comment.Shape.TextFrame.AutoSize = $true
            }
            $book.Save()
        }
        try { $book.Close($false) } catch {
            Write-Warning $_.Exception.Message
            if ($ownsExcel) { try { $excel.Quit() } catch { Write-Warning $_.Exception.Message } }
        }
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) } catch {}
        $book = $null
        return ,([IO.File]::ReadAllBytes($filePath))
    } finally {
        try {
            if ($book) {
                if ($calcSaved -and -not $calcRestored -and $excel) {
                    try { $excel.Calculation = $calculation } catch {}
                }
                try { $book.Close($false) } catch { Write-Warning $_.Exception.Message }
                try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) } catch {}
            }
        } finally {
            try {
                if ($ownsExcel) {
                    if ($excel) {
                        try { $excel.Quit() } catch { Write-Warning $_.Exception.Message }
                        finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
                    }
                } elseif ($hasPrevScreen -and $excel) {
                    try { $excel.ScreenUpdating = $prevScreenUpdating } catch {}
                }
            } finally {
                if ([IO.File]::Exists($filePath)) { [IO.File]::Delete($filePath) }
            }
        }
    }
}

function Optimize-Journal($job) {
    $extension = [string]$job.extension
    if ($extension -notin @('xlsx', 'xls', 'xlsm')) { throw '序时账须为 XLSX、XLS 或 XLSM。' }
    $filePath = Join-Path $work (([guid]::NewGuid().ToString('N')) + '.' + $extension)
    $outPath = Join-Path $work (([guid]::NewGuid().ToString('N')) + '.xlsx')
    $excel = $null
    $book = $null
    try {
        [IO.File]::WriteAllBytes($filePath, [Convert]::FromBase64String($job.template))
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.EnableEvents = $false
        $excel.AutomationSecurity = 3
        $book = $excel.Workbooks.Open($filePath, 0, $false)
        if ($book.ReadOnly) { throw 'Excel 以只读方式打开了序时账。' }

        $sheetName = [string]$job.sheetName
        $ws = $book.Worksheets.Item($sheetName)

        # 若原工作簿已有旧透视表页 Sheet1 且不是数据页，先移除以便重建
        if ($sheetName -ne 'Sheet1') {
            foreach ($s in @($book.Worksheets)) {
                if ($s.Name -eq 'Sheet1') { $s.Delete() | Out-Null; break }
            }
        }

        $headerRow = [int]$job.headerRow
        $subRow = [int]$job.subRow
        $lastDataRow = [int]$job.lastDataRow
        $headers = @($job.headers)

        # 1. 如需剔除期间损益结转行，先按原表 1-based 行号倒序删除
        $deleteRows = @($job.deleteRows | Sort-Object -Descending)
        foreach ($dr in $deleteRows) {
            if ([int]$dr -gt 0) {
                $ws.Rows.Item([int]$dr).Delete() | Out-Null
                if ([int]$dr -le $lastDataRow) { $lastDataRow-- }
            }
        }

        # 2. 取消表头区域合并，将扁平化单行表头写入 headerRow，并删去副表头行和上方标题行
        $topClearEnd = if ($subRow -gt $headerRow) { $subRow } else { $headerRow }
        $ws.Range(('1:{0}' -f $topClearEnd)).UnMerge()
        for ($c = 0; $c -lt $headers.Count; $c++) {
            $ws.Cells.Item($headerRow, $c + 1).Value2 = [string]$headers[$c]
        }
        if ($subRow -gt $headerRow) {
            $ws.Rows.Item($subRow).Delete() | Out-Null
            $lastDataRow--
        }
        if ($headerRow -gt 1) {
            $ws.Range(('1:{0}' -f ($headerRow - 1))).EntireRow.Delete() | Out-Null
            $lastDataRow -= ($headerRow - 1)
        }

        # 统一「月」列格式为两位文本（01..12），避免 10/11/12 数值排在文本 01..09 前面
        $monthColIdx = [Array]::IndexOf($headers, '月') + 1
        if ($monthColIdx -gt 0 -and $lastDataRow -ge 2) {
            for ($mr = 2; $mr -le $lastDataRow; $mr++) {
                $mv = $ws.Cells.Item($mr, $monthColIdx).Value2
                if ($null -ne $mv) {
                    $mNum = 0
                    if ([int]::TryParse(([string]$mv).Trim(), [ref]$mNum) -and $mNum -ge 1 -and $mNum -le 12) {
                        $ws.Cells.Item($mr, $monthColIdx).Value2 = "'" + ('{0:D2}' -f $mNum)
                    }
                }
            }
        }

        # 追加派生列（如「对方科目」「匹配类型」，或 U8/T+ 仅有日期列时派生的「月」列）
        $extraCols = if ($null -ne $job.extraColumns) { @($job.extraColumns) } else { @() }
        if ($extraCols.Count -gt 0) {
            $excel.ScreenUpdating = $false
            for ($ec = 0; $ec -lt $extraCols.Count; $ec++) {
                $colDef = $extraCols[$ec]
                $colIdx = $headers.Count + 1 + $ec
                $ws.Cells.Item(1, $colIdx).Value2 = [string]$colDef.header
                $vals = @($colDef.values)
                for ($vi = 0; $vi -lt $vals.Count; $vi++) {
                    $s = [string]$vals[$vi]
                    if ($colDef.header -eq '月' -and $s) {
                        $ws.Cells.Item(2 + $vi, $colIdx).Value2 = "'" + $s
                    } elseif ($s) {
                        $ws.Cells.Item(2 + $vi, $colIdx).Value2 = "'" + $s
                    }
                }
            }
        }

        # 3. 插入 Sheet1 并建立真正的 Excel 原生数据透视表（不含表尾总计/单位行）
        $pivotSheet = $book.Worksheets.Add($ws)
        if ($sheetName -ne 'Sheet1') { $pivotSheet.Name = 'Sheet1' }
        $totalColCount = $headers.Count + $extraCols.Count
        $pivotCols = [int]$job.pivotColCount
        if ($pivotCols -lt 1 -or $pivotCols -gt $totalColCount) { $pivotCols = $totalColCount }
        $srcRange = $ws.Range($ws.Cells.Item(1, 1), $ws.Cells.Item($lastDataRow, $pivotCols))
        $cache = $book.PivotCaches().Create(1, $srcRange)
        $pt = $cache.CreatePivotTable($pivotSheet.Range('A3'), '数据透视表1')

        $pos = 1
        foreach ($rf in @($job.pivotRowFields)) {
            $pf = $pt.PivotFields([string]$rf)
            $pf.Orientation = 1
            $pf.Position = $pos
            $pos++
        }
        try { $pt.RowAxisLayout(2) } catch {}
        try { $pt.SubtotalLocation(1) } catch {}

        foreach ($df in @($job.pivotDataFields)) {
            $field = $pt.PivotFields([string]$df)
            $dataField = $pt.AddDataField($field, ('求和项:' + [string]$df), -4157)
            $dataField.NumberFormat = '#,##0.00'
        }

        # 可选科目筛选（例如仅显示损益类科目）
        if ($null -ne $job.includeSubjects -and @($job.includeSubjects).Count -gt 0) {
            $keepSet = @{}
            foreach ($k in @($job.includeSubjects)) { $keepSet[[string]$k] = $true }
            $subjField = $pt.PivotFields([string]$job.pivotRowFields[0])
            $items = @($subjField.PivotItems())
            $hasMatch = $false
            foreach ($it in $items) {
                if ($keepSet.ContainsKey([string]$it.Name)) { $hasMatch = $true; break }
            }
            if ($hasMatch) {
                foreach ($it in $items) {
                    $want = $keepSet.ContainsKey([string]$it.Name)
                    if ([bool]$it.Visible -ne $want) {
                        try { $it.Visible = $want } catch {}
                    }
                }
            }
        }

        $pivotSheet.Columns.AutoFit() | Out-Null
        $pivotSheet.Activate() | Out-Null
        $book.SaveAs($outPath, 51)
        try { $book.Close($false) } catch {
            Write-Warning $_.Exception.Message
            try { $excel.Quit() } catch { Write-Warning $_.Exception.Message }
        }
        $book = $null
        return ,([IO.File]::ReadAllBytes($outPath))
    } finally {
        try {
            if ($book) { try { $book.Close($false) } catch { Write-Warning $_.Exception.Message } }
        } finally {
            try {
                if ($excel) {
                    try { $excel.Quit() } catch { Write-Warning $_.Exception.Message }
                    finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
                }
            } finally {
                if ([IO.File]::Exists($filePath)) { [IO.File]::Delete($filePath) }
                if ([IO.File]::Exists($outPath)) { [IO.File]::Delete($outPath) }
            }
        }
    }
}

function Invoke-FillBatch($job) {
    $batchJobs = @(if ($null -ne $job.PSObject.Properties['jobs'] -and $null -ne $job.jobs) { $job.jobs })
    if ($batchJobs.Count -eq 0) { throw '请提供待处理的批量任务 jobs。' }
    $batchExcel = $null
    $results = [System.Collections.Generic.List[object]]::new()
    $succeeded = 0
    $failed = 0
    try {
        $batchExcel = New-Object -ComObject Excel.Application
        $batchExcel.Visible = $false
        $batchExcel.ScreenUpdating = $false
        $batchExcel.DisplayAlerts = $false
        $batchExcel.EnableEvents = $false
        $batchExcel.AutomationSecurity = 3
        for ($bi = 0; $bi -lt $batchJobs.Count; $bi++) {
            $item = $batchJobs[$bi]
            $resEntry = [ordered]@{ index = $bi; ok = $false }
            if ($null -ne $item.PSObject.Properties['id'] -and $null -ne $item.id) {
                $resEntry['id'] = $item.id
            }
            try {
                if ($item.templatePath -and $item.outputPath) {
                    if ([IO.Path]::GetFullPath([string]$item.templatePath) -ieq [IO.Path]::GetFullPath([string]$item.outputPath)) {
                        throw 'outputPath 不能与 templatePath 相同。'
                    }
                }
                $outBytes = Write-Workbook $item $batchExcel
                $resEntry['ok'] = $true
                $resEntry['size'] = $outBytes.Length
                if ($item.outputPath) {
                    $outFull = [IO.Path]::GetFullPath([string]$item.outputPath)
                    $outDir = [IO.Path]::GetDirectoryName($outFull)
                    if ($outDir -and -not [IO.Directory]::Exists($outDir)) {
                        [IO.Directory]::CreateDirectory($outDir) | Out-Null
                    }
                    [IO.File]::WriteAllBytes($outFull, $outBytes)
                    $resEntry['outputPath'] = $outFull
                } else {
                    $resEntry['data'] = [Convert]::ToBase64String($outBytes)
                }
                $succeeded++
            } catch {
                $resEntry['error'] = $_.Exception.Message
                $failed++
                $results.Add([pscustomobject]$resEntry)
                if ($job.stopOnError) { break }
                continue
            }
            $results.Add([pscustomobject]$resEntry)
        }
    } finally {
        if ($batchExcel) {
            try { $batchExcel.Quit() } catch { Write-Warning $_.Exception.Message }
            finally {
                try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($batchExcel) } catch {}
                $batchExcel = $null
            }
        }
    }
    return ([ordered]@{
        ok        = ($failed -eq 0)
        total     = $batchJobs.Count
        succeeded = $succeeded
        failed    = $failed
        results   = @($results)
    } | ConvertTo-Json -Depth 10)
}

New-Item -ItemType Directory -Path $work -Force | Out-Null
$sha = [Security.Cryptography.SHA256]::Create()
try { $folderId = [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($PSScriptRoot))).Replace('-', '').Substring(0, 16) }
finally { $sha.Dispose() }
$mutex = [Threading.Mutex]::new($false, ('Local\WorkpaperFiller-' + $folderId))
$locked = $false
$listener = $null
try {
    try { $locked = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $locked = $true }
    if (!$locked) {
        $old = Get-Content -LiteralPath $instanceFile -Raw | ConvertFrom-Json
        $existingUrl = 'http://127.0.0.1:{0}/' -f [int]$old.port
        $health = Invoke-WebRequest -UseBasicParsing -TimeoutSec 3 -Uri ($existingUrl + 'health')
        if ($health.Content -ne 'workpaper-filler-excel') { throw '无法连接已经打开的底稿助手。' }
        if (!$NoBrowser) { Start-Process $existingUrl }
        return
    }
    foreach ($port in 45760..45779) {
        $candidate = [Net.HttpListener]::new()
        $url = 'http://127.0.0.1:{0}/' -f $port
        $candidate.Prefixes.Add($url)
        try { $candidate.Start(); $listener = $candidate; break }
        catch [Net.HttpListenerException] { $candidate.Close() }
    }
    if (!$listener) { throw '无法启动本机服务，端口 45760 至 45779 均不可用。' }
    $token = [guid]::NewGuid().ToString('N') + [guid]::NewGuid().ToString('N')
    @{ port = $port; pid = $PID } | ConvertTo-Json | Set-Content -LiteralPath $instanceFile -Encoding UTF8
    Write-Output ('READY ' + $url)
    if (!$NoBrowser) { Start-Process $url }
    while ($listener.IsListening) {
        $context = $listener.GetContext()
        $request = $context.Request
        $route = $request.Url.AbsolutePath
        try {
            if ($request.HttpMethod -eq 'GET' -and $route -eq '/health') {
                Send-Text $context 200 'workpaper-filler-excel'
            } elseif ($request.HttpMethod -eq 'GET' -and $assetTypes.ContainsKey($route)) {
                if ($route -eq '/') {
                    $html = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'index.html'))
                    $html = $html.Replace('name="excel-local-token" content=""', ('name="excel-local-token" content="' + $token + '"'))
                    $bytes = [Text.Encoding]::UTF8.GetBytes($html)
                } else {
                    $bytes = [IO.File]::ReadAllBytes((Join-Path $PSScriptRoot $route.TrimStart('/')))
                }
                Send-Response $context 200 $assetTypes[$route] $bytes
            } elseif ($request.HttpMethod -eq 'POST' -and $route -in @('/excel/fill', '/excel/fill-batch', '/excel/optimize-journal', '/excel/stop')) {
                if ($request.Headers['X-Excel-Token'] -cne $token) {
                    Send-Text $context 403 '页面会话已失效，请刷新后再试。'
                } elseif ($route -eq '/excel/stop') {
                    Send-Text $context 200 '已关闭本机 Excel 服务。'
                    break
                } else {
                    if (![Type]::GetTypeFromProgID('Excel.Application')) { throw '此电脑未安装桌面版 Microsoft Excel。' }
                    $reader = [IO.StreamReader]::new($request.InputStream, [Text.Encoding]::UTF8)
                    try { $job = $reader.ReadToEnd() | ConvertFrom-Json } finally { $reader.Dispose() }
                    if ($route -eq '/excel/fill-batch') {
                        $payloadJson = Invoke-FillBatch $job
                        Send-Response $context 200 'application/json; charset=utf-8' ([Text.Encoding]::UTF8.GetBytes($payloadJson))
                    } else {
                        $bytes = if ($route -eq '/excel/optimize-journal') { Optimize-Journal $job } else { Write-Workbook $job }
                        Send-Response $context 200 'application/octet-stream' $bytes
                    }
                }
            } else { Send-Text $context 404 '找不到此页面。' }
        } catch {
            try { Send-Text $context 422 $_.Exception.Message } catch { $context.Response.Abort() }
        } finally {
            $Error.Clear()
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
        }
    }
} catch {
    Add-Content -LiteralPath (Join-Path $work 'excel-local.log') -Value ([string]$_) -Encoding UTF8
    throw
} finally {
    if ($listener) { $listener.Close() }
    if ($locked) {
        if (Test-Path -LiteralPath $instanceFile) { Remove-Item -LiteralPath $instanceFile }
        $mutex.ReleaseMutex()
    }
    $mutex.Dispose()
}
