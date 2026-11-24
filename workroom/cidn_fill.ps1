# Fills a copy of the CI/DN template with Excel and exports CI + DN as one PDF.
# Called by workroom/cidn.py:  powershell -File cidn_fill.ps1 -Job <job.json>
# job.json: { xlsx, pdf, pdf_sheets: [..], ops: [ {op: clear|set|copy|delete_sheet|break_links|add_picture, sheet, ...} ] }
param([Parameter(Mandatory = $true)][string]$Job)
$ErrorActionPreference = 'Stop'
$j = Get-Content -LiteralPath $Job -Raw -Encoding UTF8 | ConvertFrom-Json
$inv = [Globalization.CultureInfo]::InvariantCulture
$xl = New-Object -ComObject Excel.Application
$exit = 0
try {
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.AskToUpdateLinks = $false
    $wb = $xl.Workbooks.Open([string]$j.xlsx, 0, $false)
    try {
        foreach ($op in $j.ops) {
            if ($op.op -eq 'delete_sheet') {
                # the hidden customer-address sheet must not go to the customer; skip if it is not there
                $old = $xl.DisplayAlerts
                $xl.DisplayAlerts = $false
                foreach ($sh in @($wb.Worksheets)) {
                    if ($sh.Name -eq [string]$op.sheet) { [void]$sh.Delete(); break }
                }
                $xl.DisplayAlerts = $old
                continue
            }
            if ($op.op -eq 'break_links') {
                # external links (to files the customer does not have) would ask to update on open
                $links = $wb.LinkSources(1)
                if ($null -ne $links) {
                    foreach ($link in @($links)) { $wb.BreakLink([string]$link, 1) }
                }
                continue
            }
            $ws = $wb.Worksheets.Item([string]$op.sheet)
            if ($op.op -eq 'add_picture') {
                # company logo (taken from the company template) at the top right, right edge on the right edge of $op.right_of
                $anchor = $ws.Range([string]$op.right_of)
                $pic = $ws.Shapes.AddPicture([string]$op.path, 0, -1, $anchor.Left, $anchor.Top, -1, -1)
                $pic.LockAspectRatio = -1
                $pic.Height = [double]::Parse([string]$op.height, $inv)
                $pic.Left = $anchor.Left + $anchor.Width - $pic.Width
                continue
            }
            if ($op.op -eq 'clear') {
                [void]$ws.Range([string]$op.range).ClearContents()
            }
            elseif ($op.op -eq 'decimals') {
                # show exactly as many decimals as the customer PO wrote; keep the template's format style
                $cell = $ws.Range([string]$op.addr)
                $d = [int]$op.digits
                $frac = ''
                if ($d -gt 0) { $frac = '.' + ('0' * $d) }
                $f = [string]$cell.NumberFormat
                if ($f -match '#,##0') { $cell.NumberFormat = [regex]::Replace($f, '#,##0(\.0+)?', '#,##0' + $frac) }
                else { $cell.NumberFormat = '#,##0' + $frac }
            }
            elseif ($op.op -eq 'copy') {
                [void]$ws.Range([string]$op.from).Copy($ws.Range([string]$op.to))
            }
            elseif ($op.op -eq 'set') {
                $cell = $ws.Range([string]$op.addr)
                if ($op.kind -eq 'text') { $cell.NumberFormat = '@'; $cell.Value2 = [string]$op.value }
                elseif ($op.kind -eq 'number') { $cell.Value2 = [double]::Parse([string]$op.value, $inv) }
                elseif ($op.kind -eq 'formula') {
                    # a formula typed into a text-formatted cell would stay as plain text
                    # (the name of the General format depends on the Excel language, so borrow it from an unused cell)
                    if ([string]$cell.Formula -ne [string]$op.value) {
                        if ([string]$cell.NumberFormat -eq '@') { $cell.NumberFormat = $ws.Range('XFD1048576').NumberFormat }
                        $cell.Formula = [string]$op.value
                    }
                }
                else { $cell.Value2 = [string]$op.value }
            }
            else { throw "unknown op: $($op.op)" }
        }
        $xl.CalculateFull()
        # Leftover circular formulas in the template make Excel warn every time the file is opened.
        # Outside the print area they are not part of the document: clear them. Inside it: leave and report.
        foreach ($name in $j.pdf_sheets) {
            $ws = $wb.Worksheets.Item([string]$name)
            for ($i = 0; $i -lt 20; $i++) {
                $c = $null
                try { $c = $ws.CircularReference } catch { $c = $null }
                if ($null -eq $c) { break }
                $area = [string]$ws.PageSetup.PrintArea
                $inside = $true
                if ($area -ne '') {
                    $inside = $false
                    foreach ($part in $ws.Range($area).Areas) {
                        $rowOk = ($c.Row -ge $part.Row) -and ($c.Row -le ($part.Row + $part.Rows.Count - 1))
                        $colOk = ($c.Column -ge $part.Column) -and ($c.Column -le ($part.Column + $part.Columns.Count - 1))
                        if ($rowOk -and $colOk) { $inside = $true }
                    }
                }
                if ($inside) {
                    Write-Output ("CIRCULAR: " + [string]$name + "!" + $c.Address($false, $false))
                    break
                }
                $target = $c
                if ($c.HasArray -eq $true) { $target = $c.CurrentArray }
                $where = [string]$name + "!" + $target.Address($false, $false)
                [void]$target.ClearContents()
                Write-Output ("CLEARED: " + $where)
                $xl.Calculate()
            }
        }
        $first = $true
        foreach ($name in $j.pdf_sheets) {
            $sheet = $wb.Worksheets.Item([string]$name)
            if ($first) { [void]$sheet.Select(); $first = $false } else { [void]$sheet.Select($false) }
        }
        $xl.ActiveSheet.ExportAsFixedFormat(0, [string]$j.pdf)
        [void]$wb.Worksheets.Item([string]$j.pdf_sheets[0]).Select()
        $wb.Save()
    }
    finally {
        $wb.Close($false)
    }
}
catch {
    Write-Output "ERROR: $($_.Exception.Message)"
    $exit = 1
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
exit $exit
