<#
.SYNOPSIS
  win_office.ps1 - Zero-dependency Windows Office COM automation CLI (Word / Excel / PowerPoint).
  Reads, edits, and exports Office documents directly without fragile GUI clicking.
  Run with Windows PowerShell 5.1:
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File win_office.ps1 <command> [options]
#>
param(
    [Parameter(Position = 0)]
    [ValidateSet(
        "word-read", "word-create", "word-replace", "word-to-pdf",
        "excel-info", "excel-read", "excel-write", "excel-to-pdf",
        "ppt-read", "ppt-to-pdf"
    )]
    [string]$Action,

    [string]$Path = "",
    [string]$OutPath = "",
    [string]$Title = "",
    [string]$Content = "",
    [string]$ContentFile = "",
    [string]$Find = "",
    [string]$Replace = "",
    [string]$Sheet = "",
    [string]$Range = "",
    [string]$Cell = "",
    [string]$Value = "",
    [string]$JsonCells = "",
    [int]$MaxRows = 60,
    [int]$MaxChars = 12000
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

function Resolve-AbsPath([string]$p, [bool]$mustExist = $true) {
    if ([string]::IsNullOrWhiteSpace($p)) { throw "Missing -Path parameter." }
    if ($mustExist) {
        if (-not (Test-Path -LiteralPath $p)) { throw "File not found: $p" }
        return (Resolve-Path -LiteralPath $p).Path
    }
    if ([System.IO.Path]::IsPathRooted($p)) { return $p }
    return [System.IO.Path]::GetFullPath((Join-Path (Get-Location).Path $p))
}

function Release-Com($obj) {
    if ($null -ne $obj) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) } catch { }
    }
}

function New-OfficeApp([string]$progId) {
    $fallbacks = @{
        "Word.Application"       = @("KWPS.Application")
        "Excel.Application"      = @("KET.Application")
        "PowerPoint.Application" = @("KWPP.Application")
    }
    try {
        return New-Object -ComObject $progId
    } catch {
        $primaryErr = $_.Exception.Message
        if ($fallbacks.ContainsKey($progId)) {
            foreach ($alt in $fallbacks[$progId]) {
                try {
                    return New-Object -ComObject $alt
                } catch { }
            }
        }
        throw "Failed to create COM object '$progId' (and WPS fallback if applicable). Ensure Microsoft Office or WPS Office is installed on this Windows machine. Details: $primaryErr"
    }
}

switch ($Action) {
    "word-read" {
        $abs = Resolve-AbsPath $Path $true
        $word = New-OfficeApp "Word.Application"
        $doc = $null
        try {
            $word.Visible = $false
            $word.DisplayAlerts = 0
            $doc = $word.Documents.Open($abs, $false, $true) # ReadOnly = true
            $txt = $doc.Content.Text -replace "\r", "`n"
            $truncated = $false
            if ($txt.Length -gt $MaxChars) {
                $txt = $txt.Substring(0, $MaxChars)
                $truncated = $true
            }
            Write-Output ("File: {0} | Paragraphs: {1} | Tables: {2}" -f $abs, $doc.Paragraphs.Count, $doc.Tables.Count)
            Write-Output "---"
            Write-Output $txt
            if ($truncated) { Write-Output "`n...[truncated at $MaxChars chars; pass -MaxChars to read more]" }
        } finally {
            if ($doc) { try { $doc.Close($false) } catch { }; Release-Com $doc }
            try { $word.Quit() } catch { }
            Release-Com $word
        }
    }

    "word-create" {
        $abs = Resolve-AbsPath $Path $false
        $dir = Split-Path -Parent $abs
        if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $body = $Content
        if (-not [string]::IsNullOrWhiteSpace($ContentFile)) {
            $body = Get-Content -LiteralPath $ContentFile -Raw -Encoding UTF8
        }
        $word = New-OfficeApp "Word.Application"
        $doc = $null
        try {
            $word.Visible = $false
            $word.DisplayAlerts = 0
            $doc = $word.Documents.Add()
            $sel = $word.Selection
            if (-not [string]::IsNullOrWhiteSpace($Title)) {
                $sel.Style = -2 # wdStyleHeading1
                $sel.TypeText($Title)
                $sel.TypeParagraph()
                $sel.Style = -1 # wdStyleNormal
            }
            if (-not [string]::IsNullOrEmpty($body)) {
                $lines = $body -split "\r?\n"
                for ($i = 0; $i -lt $lines.Length; $i++) {
                    $sel.TypeText($lines[$i])
                    if ($i -lt $lines.Length - 1) { $sel.TypeParagraph() }
                }
            }
            $doc.SaveAs2([ref]$abs, [ref]16) # wdFormatDocumentDefault (.docx)
            Write-Output "Created Word document: $abs"
        } finally {
            if ($doc) { try { $doc.Close($false) } catch { }; Release-Com $doc }
            try { $word.Quit() } catch { }
            Release-Com $word
        }
    }

    "word-replace" {
        if ([string]::IsNullOrEmpty($Find)) { throw "Missing -Find parameter." }
        $abs = Resolve-AbsPath $Path $true
        $saveTarget = if ([string]::IsNullOrWhiteSpace($OutPath)) { $abs } else { Resolve-AbsPath $OutPath $false }
        $word = New-OfficeApp "Word.Application"
        $doc = $null
        try {
            $word.Visible = $false
            $word.DisplayAlerts = 0
            $doc = $word.Documents.Open($abs)
            $findObj = $doc.Content.Find
            $findObj.ClearFormatting()
            $findObj.Replacement.ClearFormatting()
            # wdReplaceAll = 2, wdFindContinue = 1
            $ok = $findObj.Execute($Find, $false, $false, $false, $false, $false, $true, 1, $false, $Replace, 2)
            if ($saveTarget -eq $abs) {
                $doc.Save()
            } else {
                $doc.SaveAs2([ref]$saveTarget)
            }
            Write-Output ("Word replace finished (matched={0}): {1}" -f $ok, $saveTarget)
        } finally {
            if ($doc) { try { $doc.Close($false) } catch { }; Release-Com $doc }
            try { $word.Quit() } catch { }
            Release-Com $word
        }
    }

    "word-to-pdf" {
        $abs = Resolve-AbsPath $Path $true
        $pdf = if ([string]::IsNullOrWhiteSpace($OutPath)) { [System.IO.Path]::ChangeExtension($abs, ".pdf") } else { Resolve-AbsPath $OutPath $false }
        $word = New-OfficeApp "Word.Application"
        $doc = $null
        try {
            $word.Visible = $false
            $word.DisplayAlerts = 0
            $doc = $word.Documents.Open($abs, $false, $true)
            $doc.ExportAsFixedFormat($pdf, 17) # wdExportFormatPDF = 17
            Write-Output "Exported PDF: $pdf"
        } finally {
            if ($doc) { try { $doc.Close($false) } catch { }; Release-Com $doc }
            try { $word.Quit() } catch { }
            Release-Com $word
        }
    }

    "excel-info" {
        $abs = Resolve-AbsPath $Path $true
        $excel = New-OfficeApp "Excel.Application"
        $wb = $null
        try {
            $excel.Visible = $false
            $excel.DisplayAlerts = $false
            $wb = $excel.Workbooks.Open($abs, 0, $true)
            Write-Output ("File: {0} | Sheets: {1}" -f $abs, $wb.Worksheets.Count)
            for ($s = 1; $s -le $wb.Worksheets.Count; $s++) {
                $ws = $wb.Worksheets.Item($s)
                $ur = $ws.UsedRange
                $rows = $ur.Rows.Count
                $cols = $ur.Columns.Count
                $headers = @()
                $maxC = [Math]::Min($cols, 12)
                for ($c = 1; $c -le $maxC; $c++) {
                    $v = $ur.Cells.Item(1, $c).Text
                    if ($v) { $headers += $v }
                }
                Write-Output ("  [{0}] ""{1}"" ({2} rows x {3} cols) | Row1: {4}" -f $s, $ws.Name, $rows, $cols, ($headers -join " | "))
                Release-Com $ur
                Release-Com $ws
            }
        } finally {
            if ($wb) { try { $wb.Close($false) } catch { }; Release-Com $wb }
            try { $excel.Quit() } catch { }
            Release-Com $excel
        }
    }

    "excel-read" {
        $abs = Resolve-AbsPath $Path $true
        $excel = New-OfficeApp "Excel.Application"
        $wb = $null
        $ws = $null
        try {
            $excel.Visible = $false
            $excel.DisplayAlerts = $false
            $wb = $excel.Workbooks.Open($abs, 0, $true)
            if ([string]::IsNullOrWhiteSpace($Sheet)) {
                $ws = $wb.Worksheets.Item(1)
            } elseif ($Sheet -match "^\d+$") {
                $ws = $wb.Worksheets.Item([int]$Sheet)
            } else {
                $ws = $wb.Worksheets.Item($Sheet)
            }
            $rng = if ([string]::IsNullOrWhiteSpace($Range)) { $ws.UsedRange } else { $ws.Range($Range) }
            $rCount = [Math]::Min($rng.Rows.Count, $MaxRows)
            $cCount = [Math]::Min($rng.Columns.Count, 30)
            Write-Output ("Sheet: ""{0}"" | Showing {1}/{2} rows x {3}/{4} cols" -f $ws.Name, $rCount, $rng.Rows.Count, $cCount, $rng.Columns.Count)
            for ($r = 1; $r -le $rCount; $r++) {
                $rowVals = @()
                for ($c = 1; $c -le $cCount; $c++) {
                    $t = ($rng.Cells.Item($r, $c).Text -replace "[\r\n\t]+", " ").Trim()
                    $rowVals += $t
                }
                Write-Output ("R{0}: {1}" -f $r, ($rowVals -join "`t"))
            }
            Release-Com $rng
        } finally {
            Release-Com $ws
            if ($wb) { try { $wb.Close($false) } catch { }; Release-Com $wb }
            try { $excel.Quit() } catch { }
            Release-Com $excel
        }
    }

    "excel-write" {
        $abs = Resolve-AbsPath $Path $true
        $excel = New-OfficeApp "Excel.Application"
        $wb = $null
        $ws = $null
        try {
            $excel.Visible = $false
            $excel.DisplayAlerts = $false
            $wb = $excel.Workbooks.Open($abs)
            if ([string]::IsNullOrWhiteSpace($Sheet)) {
                $ws = $wb.Worksheets.Item(1)
            } elseif ($Sheet -match "^\d+$") {
                $ws = $wb.Worksheets.Item([int]$Sheet)
            } else {
                $ws = $wb.Worksheets.Item($Sheet)
            }
            $written = 0
            if (-not [string]::IsNullOrWhiteSpace($JsonCells)) {
                $items = $JsonCells | ConvertFrom-Json
                foreach ($it in $items) {
                    $ws.Range($it.cell).Value2 = $it.value
                    $written++
                }
            } elseif (-not [string]::IsNullOrWhiteSpace($Cell)) {
                $ws.Range($Cell).Value2 = $Value
                $written = 1
            } else {
                throw "Provide -Cell and -Value, or -JsonCells '[{""cell"":""A1"",""value"":""123""}]'."
            }
            if ([string]::IsNullOrWhiteSpace($OutPath)) {
                $wb.Save()
                Write-Output ("Updated {0} cell(s) in {1} (sheet: {2})" -f $written, $abs, $ws.Name)
            } else {
                $outAbs = Resolve-AbsPath $OutPath $false
                $wb.SaveAs($outAbs)
                Write-Output ("Saved {0} updated cell(s) to {1} (sheet: {2})" -f $written, $outAbs, $ws.Name)
            }
        } finally {
            Release-Com $ws
            if ($wb) { try { $wb.Close($false) } catch { }; Release-Com $wb }
            try { $excel.Quit() } catch { }
            Release-Com $excel
        }
    }

    "excel-to-pdf" {
        $abs = Resolve-AbsPath $Path $true
        $pdf = if ([string]::IsNullOrWhiteSpace($OutPath)) { [System.IO.Path]::ChangeExtension($abs, ".pdf") } else { Resolve-AbsPath $OutPath $false }
        $excel = New-OfficeApp "Excel.Application"
        $wb = $null
        try {
            $excel.Visible = $false
            $excel.DisplayAlerts = $false
            $wb = $excel.Workbooks.Open($abs, 0, $true)
            $wb.ExportAsFixedFormat(0, $pdf) # xlTypePDF = 0
            Write-Output "Exported PDF: $pdf"
        } finally {
            if ($wb) { try { $wb.Close($false) } catch { }; Release-Com $wb }
            try { $excel.Quit() } catch { }
            Release-Com $excel
        }
    }

    "ppt-read" {
        $abs = Resolve-AbsPath $Path $true
        $ppt = New-OfficeApp "PowerPoint.Application"
        $pres = $null
        try {
            # Open without window (WithWindow = 0 / msoFalse)
            $pres = $ppt.Presentations.Open($abs, -1, 0, 0)
            Write-Output ("File: {0} | Slides: {1}" -f $abs, $pres.Slides.Count)
            for ($i = 1; $i -le $pres.Slides.Count; $i++) {
                $slide = $pres.Slides.Item($i)
                $texts = @()
                foreach ($shape in $slide.Shapes) {
                    if ($shape.HasTextFrame -eq -1 -and $shape.TextFrame.HasText -eq -1) {
                        $t = ($shape.TextFrame.TextRange.Text -replace "[\r\n]+", " ").Trim()
                        if ($t) { $texts += $t }
                    }
                }
                Write-Output ("--- Slide {0} ---`n{1}" -f $i, ($texts -join "`n"))
                Release-Com $slide
            }
        } finally {
            if ($pres) { try { $pres.Close() } catch { }; Release-Com $pres }
            try { $ppt.Quit() } catch { }
            Release-Com $ppt
        }
    }

    "ppt-to-pdf" {
        $abs = Resolve-AbsPath $Path $true
        $pdf = if ([string]::IsNullOrWhiteSpace($OutPath)) { [System.IO.Path]::ChangeExtension($abs, ".pdf") } else { Resolve-AbsPath $OutPath $false }
        $ppt = New-OfficeApp "PowerPoint.Application"
        $pres = $null
        try {
            $pres = $ppt.Presentations.Open($abs, -1, 0, 0)
            $pres.SaveAs($pdf, 32) # ppSaveAsPDF = 32
            Write-Output "Exported PDF: $pdf"
        } finally {
            if ($pres) { try { $pres.Close() } catch { }; Release-Com $pres }
            try { $ppt.Quit() } catch { }
            Release-Com $ppt
        }
    }
}
