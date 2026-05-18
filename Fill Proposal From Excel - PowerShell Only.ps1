param(
    [string]$SiteName = '',
    [switch]$NoPause
)

$ErrorActionPreference = 'Stop'

function Clean-FileName {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return 'Proposal' }
    $clean = $Value -replace '[\[\]]', ''
    $clean = $clean -replace '[<>:"/\\|?*]+', '-'
    $clean = $clean -replace '\s+', ' '
    $clean = $clean.Trim()
    if ([string]::IsNullOrWhiteSpace($clean)) { return 'Proposal' }
    return $clean
}

function Format-CurrencyText {
    param($Value)
    if ($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)) { return '' }
    try {
        return ([double]$Value).ToString('C2')
    } catch {
        return [string]$Value
    }
}

function Format-PlainText {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [datetime]) { return $Value.ToString('MMMM d, yyyy') }
    return [string]$Value
}

function ConvertTo-XmlText {
    param(
        [AllowNull()] [string]$Value
    )
    if ($null -eq $Value) { return '' }
    return [System.Security.SecurityElement]::Escape($Value)
}

function Update-DocxPlaceholders {
    param(
        [Parameter(Mandatory=$true)] [string]$TemplatePath,
        [Parameter(Mandatory=$true)] [string]$OutputPath,
        [Parameter(Mandatory=$true)] [hashtable]$Replacements
    )

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    if (Test-Path -LiteralPath $OutputPath) {
        Remove-Item -LiteralPath $OutputPath -Force
    }
    Copy-Item -LiteralPath $TemplatePath -Destination $OutputPath -Force

    $zip = [System.IO.Compression.ZipFile]::Open($OutputPath, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        $entries = @($zip.Entries | Where-Object {
            $_.FullName -like 'word/*.xml' -or $_.FullName -like 'word/_rels/*.rels'
        })
        foreach ($entry in $entries) {
            $reader = New-Object System.IO.StreamReader($entry.Open())
            $xml = $reader.ReadToEnd()
            $reader.Close()

            $updated = $xml
            foreach ($placeholder in $Replacements.Keys) {
                $updated = $updated.Replace($placeholder, (ConvertTo-XmlText $Replacements[$placeholder]))
            }

            if ($updated -ne $xml) {
                $stream = $entry.Open()
                $stream.SetLength(0)
                $writer = New-Object System.IO.StreamWriter($stream, [System.Text.Encoding]::UTF8)
                $writer.Write($updated)
                $writer.Close()
            }
        }
    } finally {
        $zip.Dispose()
    }
}

function Read-SiteRows {
    param(
        [Parameter(Mandatory=$true)] $Worksheet
    )

    $used = $Worksheet.UsedRange
    $rowCount = $used.Rows.Count
    $colCount = $used.Columns.Count
    $headers = @{}

    for ($col = 1; $col -le $colCount; $col++) {
        $header = [string]$Worksheet.Cells.Item(1, $col).Text
        if (-not [string]::IsNullOrWhiteSpace($header)) {
            $headers[$header.Trim()] = $col
        }
    }

    $required = @(
        'Site Name',
        'Proposal Document Name',
        'Client / Customer',
        'Proposal Title',
        'Proposal Date',
        'Prepared By'
    )
    foreach ($name in $required) {
        if (-not $headers.ContainsKey($name)) {
            throw "Missing required Excel column: $name"
        }
    }

    $rows = @()
    for ($row = 2; $row -le $rowCount; $row++) {
        $siteName = [string]$Worksheet.Cells.Item($row, $headers['Site Name']).Text
        if ([string]::IsNullOrWhiteSpace($siteName)) { continue }
        $rows += [PSCustomObject]@{
            RowNumber = $row
            SiteName = $siteName.Trim()
        }
    }
    return [PSCustomObject]@{
        Headers = $headers
        Rows = $rows
    }
}

function Get-CellValue {
    param($Worksheet, [hashtable]$Headers, [int]$Row, [string]$HeaderName)
    if (-not $Headers.ContainsKey($HeaderName)) { return $null }
    return $Worksheet.Cells.Item($Row, $Headers[$HeaderName]).Value2
}

function Get-CellText {
    param($Worksheet, [hashtable]$Headers, [int]$Row, [string]$HeaderName)
    if (-not $Headers.ContainsKey($HeaderName)) { return '' }
    return [string]$Worksheet.Cells.Item($Row, $Headers[$HeaderName]).Text
}

$kit = Split-Path -Parent $MyInvocation.MyCommand.Path
$workbookPath = Join-Path $kit 'Proposal Pricing Workbook.xlsx'
$templatePath = Join-Path $kit 'Proposal Pricing Template.docx'
$outputDir = Join-Path $kit 'Generated Proposals'

if (-not (Test-Path -LiteralPath $workbookPath)) { throw "Workbook not found: $workbookPath" }
if (-not (Test-Path -LiteralPath $templatePath)) { throw "Word template not found: $templatePath" }
New-Item -ItemType Directory -Force -Path $outputDir | Out-Null

$excel = $null
$workbook = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Open($workbookPath)
    $worksheet = $workbook.Worksheets.Item('Site Pricing Data')
    $siteData = Read-SiteRows -Worksheet $worksheet

    Write-Host ''
    Write-Host 'Available site names:'
    foreach ($site in $siteData.Rows) {
        Write-Host "- $($site.SiteName)"
    }
    Write-Host ''
    if ([string]::IsNullOrWhiteSpace($SiteName)) {
        $selectedSite = Read-Host 'Type the exact Site Name to fill, or press Enter to use the first site row'
    } else {
        $selectedSite = $SiteName
        Write-Host "Selected site from command line: $selectedSite"
    }

    if ([string]::IsNullOrWhiteSpace($selectedSite)) {
        $selected = $siteData.Rows | Select-Object -First 1
    } else {
        $selected = $siteData.Rows | Where-Object { $_.SiteName.ToLowerInvariant() -eq $selectedSite.Trim().ToLowerInvariant() } | Select-Object -First 1
    }

    if ($null -eq $selected) {
        throw "Site not found: $selectedSite"
    }

    $headers = $siteData.Headers
    $row = [int]$selected.RowNumber

    $subtotalValue = Get-CellValue $worksheet $headers $row 'Subtotal'
    if ($null -eq $subtotalValue -or [string]::IsNullOrWhiteSpace([string]$subtotalValue)) {
        $subtotalValue = 0
        for ($i = 1; $i -le 6; $i++) {
            $price = Get-CellValue $worksheet $headers $row "Pricing Item $i Price"
            try {
                if ($null -ne $price -and -not [string]::IsNullOrWhiteSpace([string]$price)) {
                    $subtotalValue += [double]$price
                }
            } catch {}
        }
    }

    $replacements = @{}
    $replacements['[[SITE_NAME]]'] = Get-CellText $worksheet $headers $row 'Site Name'
    $replacements['[[PROPOSAL_DOCUMENT_NAME]]'] = Get-CellText $worksheet $headers $row 'Proposal Document Name'
    $replacements['[[CLIENT_NAME]]'] = Get-CellText $worksheet $headers $row 'Client / Customer'
    $replacements['[[PROPOSAL_TITLE]]'] = Get-CellText $worksheet $headers $row 'Proposal Title'
    $replacements['[[PROPOSAL_DATE]]'] = Get-CellText $worksheet $headers $row 'Proposal Date'
    $replacements['[[PREPARED_BY]]'] = Get-CellText $worksheet $headers $row 'Prepared By'
    $replacements['[[SUBTOTAL]]'] = Format-CurrencyText $subtotalValue
    $replacements['[[NOTES]]'] = Get-CellText $worksheet $headers $row 'Notes'
    $replacements['[[SCOPE_OF_WORK]]'] = '[Scope of work placeholder]'
    $replacements['[[OPEN_ITEM_1]]'] = '[Open item placeholder]'
    $replacements['[[OPEN_ITEM_2]]'] = '[Open item placeholder]'
    $replacements['[[OPEN_ITEM_3]]'] = '[Open item placeholder]'

    for ($i = 1; $i -le 6; $i++) {
        $label = Get-CellText $worksheet $headers $row "Pricing Item $i Label"
        if ([string]::IsNullOrWhiteSpace($label)) { $label = "[Pricing Item $i]" }
        $replacements["[[ITEM_${i}_LABEL]]"] = $label
        $price = Get-CellValue $worksheet $headers $row "Pricing Item $i Price"
        $replacements["[[ITEM_${i}_PRICE]]"] = Format-CurrencyText $price
    }

    $siteName = Clean-FileName $replacements['[[SITE_NAME]]']
    $proposalTitle = Clean-FileName $replacements['[[PROPOSAL_TITLE]]']
    $stamp = Get-Date -Format 'yyyyMMdd-HHmm'
    $outputPath = Join-Path $outputDir "$siteName - $proposalTitle - Filled Proposal $stamp.docx"

    Update-DocxPlaceholders -TemplatePath $templatePath -OutputPath $outputPath -Replacements $replacements
    Write-Host ''
    Write-Host "Created proposal:"
    Write-Host $outputPath
} finally {
    if ($workbook -ne $null) {
        $workbook.Close($false) | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null
    }
    if ($excel -ne $null) {
        $excel.Quit() | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

Write-Host ''
if (-not $NoPause) {
    Read-Host 'Press Enter to close'
}
