# Writes an .xlsx file without Excel. Used by New-VcfFirewallOverview.ps1 and the scripts that test on the ESX hosts.
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$MainNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$RelNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

function ConvertTo-CellText([string]$Text) {
    $clean = $Text -replace '[\x00-\x08\x0B\x0C\x0E-\x1F]', ''
    if ($clean.Length -gt 32767) { $clean = $clean.Substring(0, 32764) + '...' }   # Excel's limit for a cell
    return [System.Security.SecurityElement]::Escape($clean)
}
function ConvertTo-ColumnName([int]$Number) { $name = ''; while ($Number -gt 0) { $Number--; $name = [string][char](65 + $Number % 26) + $name; $Number = [math]::Floor($Number / 26) }; return $name }

function New-SheetXml($Sheet) {
    # Rows are arrays of values. A value is text, a number or @{ Text; Style }. Styles are in $StylesXml.
    $xml = New-Object System.Text.StringBuilder
    [void]$xml.Append("<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><worksheet xmlns=""$MainNs""><sheetPr><pageSetUpPr fitToPage=""1""/></sheetPr><sheetViews><sheetView showGridLines=""0"" workbookViewId=""0"">")
    if ($Sheet.HeaderRow) { [void]$xml.Append("<pane ySplit=""1"" topLeftCell=""A2"" activePane=""bottomLeft"" state=""frozen""/>") }
    [void]$xml.Append('</sheetView></sheetViews><cols>')
    for ($i = 0; $i -lt $Sheet.Widths.Count; $i++) { [void]$xml.Append("<col min=""$($i + 1)"" max=""$($i + 1)"" width=""$($Sheet.Widths[$i])"" customWidth=""1""/>") }
    [void]$xml.Append('</cols><sheetData>')
    $r = 0
    foreach ($row in $Sheet.Rows) {
        $r++; $c = 0
        [void]$xml.Append("<row r=""$r"">")
        foreach ($value in $row) {
            $c++
            $style = if ($Sheet.HeaderRow -and $r -eq 1) { 2 } elseif ($Sheet.HeaderRow) { 1 } else { 0 }
            if ($value -is [hashtable]) { $style = $value.Style; $value = $value.Text }
            $ref = "$(ConvertTo-ColumnName $c)$r"
            if ($value -is [int]) { [void]$xml.Append("<c r=""$ref"" s=""$style""><v>$value</v></c>") }
            elseif ("$value" -ne '') { [void]$xml.Append("<c r=""$ref"" s=""$style"" t=""inlineStr""><is><t xml:space=""preserve"">$(ConvertTo-CellText $value)</t></is></c>") }
            else { [void]$xml.Append("<c r=""$ref"" s=""$style""/>") }
        }
        [void]$xml.Append('</row>')
    }
    [void]$xml.Append('</sheetData>')
    if ($Sheet.HeaderRow) { [void]$xml.Append("<autoFilter ref=""A1:$(ConvertTo-ColumnName $Sheet.Widths.Count)$r""/>") }
    [void]$xml.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="8" orientation="landscape" fitToHeight="0"/></worksheet>')
    return $xml.ToString()
}

# Cell styles: 0 text, 1 table cell, 2 table header, 3 title, 4 heading, 5 green, 6 yellow, 7 orange
$StylesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="$MainNs">
<fonts count="4"><font><sz val="10"/><name val="Calibri"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="16"/><name val="Calibri"/></font><font><b/><sz val="12"/><name val="Calibri"/></font></fonts>
<fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F3A5F"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDEFDD"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2C4"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFAD9B8"/></patternFill></fill></fills>
<borders count="2"><border/><border><left style="thin"><color rgb="FFD0D0D0"/></left><right style="thin"><color rgb="FFD0D0D0"/></right><top style="thin"><color rgb="FFD0D0D0"/></top><bottom style="thin"><color rgb="FFD0D0D0"/></bottom></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="8">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left" vertical="top"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
</cellXfs></styleSheet>
"@

function Write-Xlsx([string]$Path, $Sheets) {
    $types = ''; $list = ''; $rels = ''; $filters = ''; $files = [ordered]@{}
    $n = 0
    foreach ($sheet in $Sheets) {
        $n++
        $types += "<Override PartName=""/xl/worksheets/sheet$n.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>"
        $list += "<sheet name=""$($sheet.Name)"" sheetId=""$n"" r:id=""rId$n""/>"
        $rels += "<Relationship Id=""rId$n"" Type=""$RelNs/worksheet"" Target=""worksheets/sheet$n.xml""/>"
        if ($sheet.HeaderRow) {
            $filters += "<definedName name=""_xlnm._FilterDatabase"" localSheetId=""$($n - 1)"" hidden=""1"">'$($sheet.Name)'!`$A`$1:`$$(ConvertTo-ColumnName $sheet.Widths.Count)`$$($sheet.Rows.Count)</definedName>"
            $filters += "<definedName name=""_xlnm.Print_Titles"" localSheetId=""$($n - 1)"">'$($sheet.Name)'!`$1:`$1</definedName>"
        }
        $files["xl/worksheets/sheet$n.xml"] = New-SheetXml $sheet
    }
    $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    $relType = 'http://schemas.openxmlformats.org/package/2006/relationships'
    $files['[Content_Types].xml'] = "$head<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types""><Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/><Default Extension=""xml"" ContentType=""application/xml""/><Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/><Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>$types</Types>"
    $files['_rels/.rels'] = "$head<Relationships xmlns=""$relType""><Relationship Id=""rId1"" Type=""$RelNs/officeDocument"" Target=""xl/workbook.xml""/></Relationships>"
    $files['xl/workbook.xml'] = "$head<workbook xmlns=""$MainNs"" xmlns:r=""$RelNs""><sheets>$list</sheets><definedNames>$filters</definedNames></workbook>"
    $files['xl/_rels/workbook.xml.rels'] = "$head<Relationships xmlns=""$relType"">$rels<Relationship Id=""rId$($n + 1)"" Type=""$RelNs/styles"" Target=""styles.xml""/></Relationships>"
    $files['xl/styles.xml'] = $StylesXml
    $zip = [System.IO.Compression.ZipFile]::Open($Path, 'Create')
    try {
        foreach ($file in $files.Keys) {
            $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($file).Open(), (New-Object System.Text.UTF8Encoding($false)))
            try { $writer.Write($files[$file]) } finally { $writer.Dispose() }
        }
    }
    finally { $zip.Dispose() }
}
