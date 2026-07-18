param(
    [string]$ConfigPath = ""
)

$ErrorActionPreference = "Stop"
$PackageRoot = Split-Path -Parent $PSScriptRoot
if (-not $ConfigPath) { $ConfigPath = Join-Path $PackageRoot "config_satker.json" }
if (-not [IO.Path]::IsPathRooted($ConfigPath)) { $ConfigPath = Join-Path $PackageRoot $ConfigPath }

function Clean-Text($Value) {
    if ($null -eq $Value) { return "" }
    $s = ([string]$Value).Trim() -replace '\s+', ' '
    if ($s -eq "-") { return "" }
    return $s
}

function Resolve-PackagePath([string]$Value) {
    if ([string]::IsNullOrWhiteSpace($Value)) { return "" }
    if ([IO.Path]::IsPathRooted($Value)) { return $Value }
    return Join-Path $PackageRoot $Value
}

function Get-ZipText($Zip, [string]$EntryName) {
    $entry = $Zip.GetEntry($EntryName.Replace('\', '/'))
    if ($null -eq $entry) { return $null }
    $reader = [IO.StreamReader]::new($entry.Open())
    try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Get-CellColumn([string]$Reference) {
    $letters = [regex]::Match($Reference, '^[A-Z]+').Value
    $n = 0
    foreach ($ch in $letters.ToCharArray()) { $n = ($n * 26) + ([int]$ch - [int][char]'A' + 1) }
    return $n - 1
}

function Read-XlsxTable([string]$Path, [string]$PreferredSheet) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $shared = @()
        $sharedText = Get-ZipText $zip 'xl/sharedStrings.xml'
        if ($sharedText) {
            [xml]$sharedXml = $sharedText
            foreach ($si in $sharedXml.SelectNodes("//*[local-name()='si']")) {
                $parts = @($si.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText })
                $shared += ($parts -join '')
            }
        }

        [xml]$workbookXml = Get-ZipText $zip 'xl/workbook.xml'
        [xml]$relsXml = Get-ZipText $zip 'xl/_rels/workbook.xml.rels'
        $sheets = @($workbookXml.SelectNodes("//*[local-name()='sheet']"))
        $sheet = $null
        if ($PreferredSheet) { $sheet = $sheets | Where-Object { $_.name -eq $PreferredSheet } | Select-Object -First 1 }
        if ($null -eq $sheet) { $sheet = $sheets | Select-Object -First 1 }
        if ($null -eq $sheet) { throw "Workbook tidak memiliki sheet." }
        $rid = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $rel = $relsXml.SelectNodes("//*[local-name()='Relationship']") | Where-Object { $_.Id -eq $rid } | Select-Object -First 1
        if ($null -eq $rel) { throw "Relasi sheet '$($sheet.name)' tidak ditemukan." }
        $target = [string]$rel.Target
        $sheetEntry = if ($target.StartsWith('/')) { $target.TrimStart('/') } else { 'xl/' + $target.TrimStart('./') }
        [xml]$sheetXml = Get-ZipText $zip $sheetEntry
        $result = [Collections.Generic.List[object]]::new()

        foreach ($rowNode in $sheetXml.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")) {
            $cells = @{}
            foreach ($cell in $rowNode.SelectNodes("./*[local-name()='c']")) {
                $index = Get-CellColumn ([string]$cell.r)
                $type = [string]$cell.t
                $valueNode = $cell.SelectSingleNode("./*[local-name()='v']")
                $value = if ($valueNode) { [string]$valueNode.InnerText } else { "" }
                if ($type -eq 's' -and $value -match '^\d+$') { $value = $shared[[int]$value] }
                elseif ($type -eq 'inlineStr') {
                    $value = (@($cell.SelectNodes(".//*[local-name()='t']") | ForEach-Object { $_.InnerText }) -join '')
                }
                $cells[$index] = $value
            }
            if ($cells.Count -eq 0) { continue }
            $max = ($cells.Keys | Measure-Object -Maximum).Maximum
            $values = for ($i = 0; $i -le $max; $i++) { if ($cells.ContainsKey($i)) { $cells[$i] } else { "" } }
            $result.Add([pscustomobject]@{ RowNumber = [int]$rowNode.r; Values = @($values) })
        }
        return [pscustomobject]@{ SheetName = [string]$sheet.name; Rows = $result }
    } finally { $zip.Dispose() }
}

function Normalize-Header([string]$Header) { return (($Header.ToLowerInvariant()) -replace '[^a-z0-9]', '') }

function Get-HeaderIndex($Headers, [string[]]$Aliases) {
    $normalized = @($Headers | ForEach-Object { Normalize-Header ([string]$_) })
    foreach ($alias in $Aliases) {
        $target = Normalize-Header $alias
        for ($i = 0; $i -lt $normalized.Count; $i++) { if ($normalized[$i] -eq $target) { return $i } }
    }
    return -1
}

function Get-Value($Values, [int]$Index) {
    if ($Index -lt 0 -or $Index -ge $Values.Count) { return "" }
    return Clean-Text $Values[$Index]
}

function To-Number($Value) {
    $s = Clean-Text $Value
    if (-not $s) { return 0 }
    $n = 0.0
    if ([double]::TryParse($s, [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { return [int][math]::Round($n) }
    return 0
}

if (-not (Test-Path -LiteralPath $ConfigPath)) { throw "Config tidak ditemukan: $ConfigPath" }
$config = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
$sourcePath = Resolve-PackagePath $config.source_file
$masterPath = Resolve-PackagePath $config.master_file
$overridePath = Resolve-PackagePath $config.override_file
$outputDir = Resolve-PackagePath $config.output_dir
if (-not (Test-Path -LiteralPath $sourcePath)) { throw "Excel web SE tidak ditemukan: $sourcePath" }
if (-not (Test-Path -LiteralPath $masterPath)) { throw "Master wilayah tidak ditemukan: $masterPath" }
New-Item -ItemType Directory -Path $outputDir -Force | Out-Null

Write-Host "Membaca Excel web SE: $sourcePath" -ForegroundColor Cyan
$xlsx = Read-XlsxTable $sourcePath ([string]$config.source_sheet)
if ($xlsx.Rows.Count -lt 2) { throw "Sheet '$($xlsx.SheetName)' tidak memiliki data." }
$headers = @($xlsx.Rows[0].Values)
$idx = @{
    Code = Get-HeaderIndex $headers @('Kode SubSLS','Kode Sub-SLS','KODE_SUBSLS_16','Kode Identitas')
    Sls = Get-HeaderIndex $headers @('Nama SLS','Nama SubSLS','SLS')
    Ppl = Get-HeaderIndex $headers @('Nama PPL','PPL')
    EmailPpl = Get-HeaderIndex $headers @('Email PPL','EmailPPL')
    Pml = Get-HeaderIndex $headers @('Nama PML','PML')
    EmailPml = Get-HeaderIndex $headers @('Email PML','EmailPML')
    StatusSobat = Get-HeaderIndex $headers @('Status PPL Sobat','Status Sobat')
    JenisMitra = Get-HeaderIndex $headers @('Jenis Mitra','Jenis Petugas')
    Capaian = Get-HeaderIndex $headers @('Capaian','Progress','Progres')
    Target = Get-HeaderIndex $headers @('Target (Prelist Awal)','Target Prelist','Prelist','Target')
    Link = Get-HeaderIndex $headers @('Link Assignment PPL','Link Assignment','Assignment')
}
foreach ($required in @('Code','Sls','Ppl','EmailPpl','Pml','EmailPml','Target')) {
    if ($idx[$required] -lt 0) { throw "Kolom wajib '$required' tidak ditemukan. Header tersedia: $($headers -join ', ')" }
}

$masterRows = @(Import-Csv -LiteralPath $masterPath -Encoding UTF8)
$masterByCode = @{}
foreach ($m in $masterRows) {
    $code = Clean-Text $m.KODE_SUBSLS_16
    if ($code -match '^\d{16}$') { $masterByCode[$code] = $m }
}
$overrideByCode = @{}
if ($overridePath -and (Test-Path -LiteralPath $overridePath)) {
    foreach ($o in @(Import-Csv -LiteralPath $overridePath -Encoding UTF8)) {
        $code = Clean-Text $o.KODE_SUBSLS_16
        if ($code -match '^\d{16}$') { $overrideByCode[$code] = $o }
    }
}

$records = [Collections.Generic.List[object]]::new()
$invalidCodes = [Collections.Generic.List[string]]::new()
$seen = @{}
$duplicates = [Collections.Generic.List[string]]::new()
$dummyCode = ([string]$config.satker_code) + '000000000000'

foreach ($sourceRow in @($xlsx.Rows | Select-Object -Skip 1)) {
    $v = @($sourceRow.Values)
    $code = (Get-Value $v $idx.Code) -replace '\.0$', ''
    if (-not $code) { continue }
    if ($code -eq $dummyCode) { continue }
    if ($code -notmatch '^\d{16}$') { $invalidCodes.Add("baris $($sourceRow.RowNumber): $code"); continue }
    if ($seen.ContainsKey($code)) { $duplicates.Add($code); continue }
    $seen[$code] = $true
    $m = if ($masterByCode.ContainsKey($code)) { $masterByCode[$code] } else { $null }
    $o = if ($overrideByCode.ContainsKey($code)) { $overrideByCode[$code] } else { $null }
    $sourcePpl = Get-Value $v $idx.Ppl
    $sourceEmailPpl = (Get-Value $v $idx.EmailPpl).ToLowerInvariant()
    $sourcePml = Get-Value $v $idx.Pml
    $sourceEmailPml = (Get-Value $v $idx.EmailPml).ToLowerInvariant()
    $ppl = if ($o -and (Clean-Text $o.PPL_AKTIF)) { Clean-Text $o.PPL_AKTIF } elseif ($sourcePpl) { $sourcePpl } else { Clean-Text $m.PPL_AKTIF }
    $emailPpl = if ($o -and (Clean-Text $o.EMAIL_PPL)) { (Clean-Text $o.EMAIL_PPL).ToLowerInvariant() } elseif ($sourceEmailPpl) { $sourceEmailPpl } else { (Clean-Text $m.EMAIL_PPL).ToLowerInvariant() }
    $pml = if ($o -and (Clean-Text $o.PML_AKTIF)) { Clean-Text $o.PML_AKTIF } elseif ($sourcePml) { $sourcePml } else { Clean-Text $m.PML_AKTIF }
    $emailPml = if ($o -and (Clean-Text $o.EMAIL_PML)) { (Clean-Text $o.EMAIL_PML).ToLowerInvariant() } elseif ($sourceEmailPml) { $sourceEmailPml } else { (Clean-Text $m.EMAIL_PML).ToLowerInvariant() }
    $sourceAllocation = if ($o) { 'OVERRIDE_PETUGAS' } elseif ((-not $sourcePpl -or -not $sourcePml) -and $m) { 'SLS_MASTER' } else { 'EXCEL' }
    $records.Add([pscustomobject][ordered]@{
        kodeSatker = $code.Substring(0,4); namaSatker = [string]$config.satker_name
        kode14 = $code.Substring(0,14); kode16 = $code
        kec = Clean-Text $m.KECAMATAN; desa = Clean-Text $m.DESA
        sls = $(if (Get-Value $v $idx.Sls) { Get-Value $v $idx.Sls } else { Clean-Text $m.NAMA_SLS })
        prelist = To-Number (Get-Value $v $idx.Target)
        ppl = $ppl; emailPpl = $emailPpl; pml = $pml; emailPml = $emailPml
        korwil = Clean-Text $m.KORWIL
        statusAktif = $(if (Clean-Text $m.STATUS_AKTIF) { Clean-Text $m.STATUS_AKTIF } else { 'AKTIF' })
        sumberAlokasi = $sourceAllocation
        pplSumberExcel = $sourcePpl; pmlSumberExcel = $sourcePml
        statusPplSobat = Get-Value $v $idx.StatusSobat
        jenisMitra = Get-Value $v $idx.JenisMitra
        capaianSumber = To-Number (Get-Value $v $idx.Capaian)
        linkAssignment = Get-Value $v $idx.Link
        catatan = $(if ($o) { Clean-Text $o.CATATAN } else { '' })
    })
}

$missingMaster = @($records | Where-Object { -not $_.kec -or -not $_.desa })
$missingPpl = @($records | Where-Object { -not $_.ppl })
$missingPml = @($records | Where-Object { -not $_.pml })
$missingEmailPpl = @($records | Where-Object { -not $_.emailPpl })
$missingEmailPml = @($records | Where-Object { -not $_.emailPml })
$wrongSatker = @($records | Where-Object { $_.kodeSatker -ne [string]$config.satker_code })
$totalPrelist = ($records | Measure-Object -Property prelist -Sum).Sum
$errors = @()
if ($invalidCodes.Count) { $errors += "Kode tidak valid: $($invalidCodes.Count)" }
if ($duplicates.Count) { $errors += "Kode duplikat: $($duplicates.Count)" }
if ($missingMaster.Count) { $errors += "Master wilayah tidak lengkap: $($missingMaster.Count)" }
if ($missingPpl.Count) { $errors += "PPL kosong: $($missingPpl.Count)" }
if ($missingPml.Count) { $errors += "PML kosong: $($missingPml.Count)" }
if ($wrongSatker.Count) { $errors += "Kode di luar satker: $($wrongSatker.Count)" }

$summary = [pscustomobject][ordered]@{
    generated_at = (Get-Date).ToString('yyyy-MM-ddTHH:mm:sszzz')
    satker_code = [string]$config.satker_code; satker_name = [string]$config.satker_name
    source_file = [IO.Path]::GetFileName($sourcePath); source_sheet = $xlsx.SheetName
    jumlah_subsls = $records.Count; total_prelist = [int]$totalPrelist
    jumlah_override = $overrideByCode.Count; jumlah_fallback_master = @($records | Where-Object { $_.sumberAlokasi -eq 'SLS_MASTER' }).Count
    kode_invalid = $invalidCodes.Count; kode_duplikat = $duplicates.Count; master_wilayah_kosong = $missingMaster.Count
    ppl_kosong = $missingPpl.Count; pml_kosong = $missingPml.Count
    email_ppl_kosong = $missingEmailPpl.Count; email_pml_kosong = $missingEmailPml.Count
    kode_di_luar_satker = $wrongSatker.Count; status = $(if ($errors.Count) { 'GAGAL' } else { 'SIAP' }); errors = $errors
}

$records | Export-Csv -LiteralPath (Join-Path $outputDir 'mapping_petugas.csv') -NoTypeInformation -Encoding UTF8
$records | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $outputDir 'mapping_petugas.json') -Encoding UTF8
$js = 'window.SATKER_CONFIG = ' + ($summary | ConvertTo-Json -Depth 5 -Compress) + ';' + [Environment]::NewLine +
      'window.SATKER_MAPPING = ' + ($records | ConvertTo-Json -Depth 5 -Compress) + ';' + [Environment]::NewLine
Set-Content -LiteralPath (Join-Path $outputDir 'mapping_petugas.js') -Value $js -Encoding UTF8
$summary | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $outputDir 'laporan_validasi.json') -Encoding UTF8

Write-Host "Sub-SLS: $($records.Count) | Prelist: $([int]$totalPrelist) | Override: $($overrideByCode.Count)" -ForegroundColor Cyan
Write-Host "Validasi: $($summary.status)" -ForegroundColor $(if ($errors.Count) { 'Red' } else { 'Green' })
if ($missingEmailPpl.Count -or $missingEmailPml.Count) { Write-Warning "Email belum lengkap: PPL $($missingEmailPpl.Count), PML $($missingEmailPml.Count)." }
if ($errors.Count) { $errors | ForEach-Object { Write-Host "- $_" -ForegroundColor Red }; exit 2 }
Write-Host "Output: $outputDir" -ForegroundColor Green
