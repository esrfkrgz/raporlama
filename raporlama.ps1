param(
    [int]$Port = 0,
    [switch]$NoBrowser
)

$ErrorActionPreference = "Stop"

$script:BaseDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location -LiteralPath $script:BaseDir

$script:DataDir = $env:RAPORLAMA_DATA_DIR
if ([string]::IsNullOrWhiteSpace($script:DataDir)) {
    $script:DataDir = Join-Path $script:BaseDir "data"
}
$script:DataDir = [IO.Path]::GetFullPath($script:DataDir)

$script:ReportsFile = Join-Path $script:DataDir "reports.json"
$script:UsersFile = Join-Path $script:DataDir "users.json"
$script:ExcelFile = Join-Path $script:DataDir "raporlar.xlsx"
$script:CsvFile = Join-Path $script:DataDir "raporlar.csv"
$script:ExcelPendingFile = Join-Path $script:DataDir "raporlar_guncel.xlsx"
$script:CsvPendingFile = Join-Path $script:DataDir "raporlar_guncel.csv"
$script:UserFilesDir = Join-Path $script:DataDir "kisi_dosyalari"
$script:OutlookScript = Join-Path $script:BaseDir "outlook_send.ps1"
$script:TemplatesDir = Join-Path $script:BaseDir "sablonlar"
$script:PersonTemplatePath = Join-Path $script:TemplatesDir "kisi.html"
$script:AdminTemplatePath = Join-Path $script:TemplatesDir "admin.html"

$script:TableHeaders = @(
    "ID",
    "Kayit Zamani",
    "Kisi",
    "Baslangic Tarihi",
    "Bitis Tarihi",
    "Rapor"
)

if ($Port -gt 0) {
    $script:Port = $Port
} elseif (-not [string]::IsNullOrWhiteSpace($env:RAPORLAMA_PORT)) {
    $script:Port = [int]$env:RAPORLAMA_PORT
} else {
    $script:Port = 5000
}


function Write-Info([string]$Message) {
    Write-Host $Message
}

function Get-Prop($Object, [string]$Name, $Default = $null) {
    if ($null -eq $Object) { return $Default }
    $prop = $Object.PSObject.Properties[$Name]
    if ($null -ne $prop) { return $prop.Value }
    return $Default
}

function Read-JsonFile([string]$Path, $Fallback) {
    try {
        if (-not (Test-Path -LiteralPath $Path)) { return $Fallback }
        $text = [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8)
        if ([string]::IsNullOrWhiteSpace($text)) { return $Fallback }
        return (ConvertFrom-Json -InputObject $text)
    } catch {
        return $Fallback
    }
}

function Write-JsonFile([string]$Path, $Value) {
    $json = ConvertTo-Json -InputObject $Value -Depth 10
    [IO.File]::WriteAllText($Path, $json, (New-Object Text.UTF8Encoding($false)))
}

function Get-Reports {
    $raw = Read-JsonFile $script:ReportsFile @()
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($item in @($raw)) {
        if ($null -ne $item) { $list.Add($item) }
    }
    return $list.ToArray()
}

function Get-UserRecords {
    $raw = Read-JsonFile $script:UsersFile @()
    $unique = @{}
    foreach ($item in @($raw)) {
        if ($null -eq $item) { continue }
        $name = ""
        $email = ""
        if ($item -is [string]) {
            $name = [string]$item
        } else {
            $name = [string](Get-Prop $item "name" "")
            $email = [string](Get-Prop $item "email" "")
        }
        $name = $name.Trim()
        if ($name) {
            $unique[$name] = [pscustomobject]@{ name = $name; email = $email.Trim() }
        }
    }
    return @($unique.Values | Sort-Object -Property name)
}

function Get-Users {
    return @(Get-UserRecords | ForEach-Object { $_.name })
}

function Get-SafeFilename([string]$Value) {
    $builder = New-Object Text.StringBuilder
    foreach ($ch in $Value.Trim().ToCharArray()) {
        $code = [int][char]$ch
        switch ($code) {
            231 { [void]$builder.Append('c') }
            287 { [void]$builder.Append('g') }
            305 { [void]$builder.Append('i') }
            246 { [void]$builder.Append('o') }
            351 { [void]$builder.Append('s') }
            252 { [void]$builder.Append('u') }
            199 { [void]$builder.Append('C') }
            286 { [void]$builder.Append('G') }
            304 { [void]$builder.Append('I') }
            214 { [void]$builder.Append('O') }
            350 { [void]$builder.Append('S') }
            220 { [void]$builder.Append('U') }
            default {
                if (($code -ge 48 -and $code -le 57) -or ($code -ge 65 -and $code -le 90) -or ($code -ge 97 -and $code -le 122)) {
                    [void]$builder.Append($ch)
                } else {
                    [void]$builder.Append('_')
                }
            }
        }
    }
    $cleaned = $builder.ToString()
    $cleaned = (@($cleaned -split '_' | Where-Object { $_ }) -join '_')
    if ([string]::IsNullOrEmpty($cleaned)) { return "kisi" }
    return $cleaned
}

function Get-UserFilePath([string]$Person) {
    return (Join-Path $script:UserFilesDir ((Get-SafeFilename $Person) + "_raporlama.html"))
}

function Get-PersonHtml([string]$Person, [string]$ApiBase = "") {
    $personEscaped = [System.Net.WebUtility]::HtmlEncode($Person)
    $personJson = ConvertTo-Json -InputObject $Person -Compress
    $apiJson = ConvertTo-Json -InputObject ($ApiBase.TrimEnd('/')) -Compress
    return $script:PersonTemplateText.Replace("__PERSON__", $personEscaped).Replace("__PERSON_JSON__", $personJson).Replace("__API_BASE_JSON__", $apiJson)
}

function Write-UserFile([string]$Person) {
    if (-not (Test-Path -LiteralPath $script:UserFilesDir)) {
        New-Item -ItemType Directory -Force -Path $script:UserFilesDir | Out-Null
    }
    $path = Get-UserFilePath $Person
    $html = Get-PersonHtml $Person $script:ServerBaseUrl
    [IO.File]::WriteAllText($path, $html, (New-Object Text.UTF8Encoding($false)))
    return (Get-Item -LiteralPath $path)
}

function Get-LocalIp {
    $override = $env:RAPORLAMA_HOST_IP
    if (-not [string]::IsNullOrWhiteSpace($override)) { return $override.Trim() }

    $candidates = New-Object System.Collections.Generic.List[string]
    try {
        $socket = New-Object System.Net.Sockets.Socket([System.Net.Sockets.AddressFamily]::InterNetwork, [System.Net.Sockets.SocketType]::Dgram, [System.Net.Sockets.ProtocolType]::Udp)
        try {
            $socket.Connect([System.Net.IPAddress]::Parse("8.8.8.8"), 80)
            $endpoint = $socket.LocalEndPoint
            if ($endpoint) { $candidates.Add($endpoint.Address.ToString()) }
        } finally {
            $socket.Close()
        }
    } catch {
    }
    try {
        $hostEntry = [System.Net.Dns]::GetHostEntry([System.Net.Dns]::GetHostName())
        foreach ($address in $hostEntry.AddressList) {
            if ($address.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork) {
                $candidates.Add($address.ToString())
            }
        }
    } catch {
    }
    foreach ($ip in $candidates) {
        if ($ip -and -not $ip.StartsWith("127.") -and -not $ip.StartsWith("169.254.")) { return $ip }
    }
    foreach ($ip in $candidates) {
        if ($ip -and -not $ip.StartsWith("127.")) { return $ip }
    }
    return "localhost"
}

function Normalize-Date([string]$Value) {
    if ([string]::IsNullOrWhiteSpace($Value)) {
        return (Get-Date).ToString("yyyy-MM-dd")
    }
    return $Value
}

function Test-Weekday([string]$Value) {
    try {
        $date = [datetime]::ParseExact($Value, "yyyy-MM-dd", [Globalization.CultureInfo]::InvariantCulture)
        return ($date.DayOfWeek -ne [DayOfWeek]::Saturday -and $date.DayOfWeek -ne [DayOfWeek]::Sunday)
    } catch {
        return $false
    }
}

function Test-DateInReport($Item, [string]$TargetDate) {
    $start = [string](Get-Prop $Item "start_date" "")
    $end = [string](Get-Prop $Item "end_date" "")
    if ([string]::IsNullOrEmpty($end)) { $end = $start }
    if ([string]::IsNullOrEmpty($start)) { return $false }
    return ([string]::CompareOrdinal($start, $TargetDate) -le 0 -and [string]::CompareOrdinal($TargetDate, $end) -le 0)
}

function Get-MissingDatesForPerson([string]$Person, [string]$UpTo = "", [int]$Days = 21) {
    $target = $UpTo
    if ([string]::IsNullOrWhiteSpace($target)) {
        $target = (Get-Date).ToString("yyyy-MM-dd")
    }
    try {
        $end = [datetime]::ParseExact($target, "yyyy-MM-dd", [Globalization.CultureInfo]::InvariantCulture)
    } catch {
        $end = Get-Date
    }

    $items = @(Get-Reports | Where-Object { [string](Get-Prop $_ "person" "") -eq $Person })
    $missing = New-Object System.Collections.Generic.List[string]
    $cursor = $end
    $scanned = 0
    while ($scanned -lt $Days) {
        if ($cursor.DayOfWeek -ne [DayOfWeek]::Saturday -and $cursor.DayOfWeek -ne [DayOfWeek]::Sunday) {
            $dayText = $cursor.ToString("yyyy-MM-dd")
            $found = $false
            foreach ($item in $items) {
                if (Test-DateInReport $item $dayText) {
                    $found = $true
                    break
                }
            }
            if (-not $found) { $missing.Add($dayText) }
        }
        $cursor = $cursor.AddDays(-1)
        $scanned++
    }
    return @($missing)
}

function Get-MissingReportUsers([string]$TargetDate) {
    if (-not (Test-Weekday $TargetDate)) { return @() }
    $reported = @{}
    foreach ($item in @(Get-Reports)) {
        if (Test-DateInReport $item $TargetDate) {
            $reported[[string](Get-Prop $item "person" "")] = $true
        }
    }
    $result = New-Object System.Collections.Generic.List[object]
    foreach ($user in @(Get-UserRecords)) {
        if (-not $reported.ContainsKey($user.name)) {
            $result.Add($user)
        }
    }
    return @($result.ToArray())
}

function Add-User([string]$Name, [string]$Email = "") {
    $records = @(Get-UserRecords)
    $existingEmail = ""
    foreach ($record in $records) {
        if ($record.name -eq $Name) { $existingEmail = [string]$record.email }
    }
    if ([string]::IsNullOrWhiteSpace($Email)) { $Email = $existingEmail }

    $list = New-Object System.Collections.Generic.List[object]
    foreach ($record in $records) {
        if ($record.name -ne $Name) { $list.Add($record) }
    }
    if (-not [string]::IsNullOrWhiteSpace($Name)) {
        $list.Add([pscustomobject]@{ name = $Name.Trim(); email = $Email.Trim() })
    }
    Write-JsonFile $script:UsersFile @($list.ToArray())
}

function Rename-User([string]$OldName, [string]$NewName, [string]$Email = "") {
    $records = New-Object System.Collections.Generic.List[object]
    foreach ($record in @(Get-UserRecords)) {
        if ($record.name -ne $OldName -and $record.name -ne $NewName) {
            $records.Add($record)
        }
    }
    $records.Add([pscustomobject]@{ name = $NewName.Trim(); email = $Email.Trim() })
    Write-JsonFile $script:UsersFile @($records.ToArray())

    $items = New-Object System.Collections.Generic.List[object]
    foreach ($item in @(Get-Reports)) {
        if ([string](Get-Prop $item "person" "") -eq $OldName) {
            $item | Add-Member -NotePropertyName person -NotePropertyValue $NewName -Force
        }
        $items.Add($item)
    }
    Write-JsonFile $script:ReportsFile @($items.ToArray())
    Sync-Exports | Out-Null
    return (Write-UserFile $NewName)
}

function Delete-User([string]$Name) {
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($record in @(Get-UserRecords)) {
        if ($record.name -ne $Name) { $list.Add($record) }
    }
    Write-JsonFile $script:UsersFile @($list.ToArray())
}

function Delete-Report([string]$Id) {
    $list = New-Object System.Collections.Generic.List[object]
    $removed = $false
    foreach ($item in @(Get-Reports)) {
        if ([string](Get-Prop $item "id" "") -eq $Id) {
            $removed = $true
            continue
        }
        $list.Add($item)
    }
    if (-not $removed) { return $false }
    Write-JsonFile $script:ReportsFile @($list.ToArray())
    Sync-Exports | Out-Null
    return $true
}

function ConvertTo-CsvField([string]$Value) {
    $text = [string]$Value
    if ($text -match '[;"]' -or $text.Contains("`r") -or $text.Contains("`n")) {
        return '"' + $text.Replace('"', '""') + '"'
    }
    return $text
}

function Write-CsvFile([string]$Path, $Reports) {
    $builder = New-Object Text.StringBuilder
    [void]$builder.AppendLine((@($script:TableHeaders | ForEach-Object { ConvertTo-CsvField $_ }) -join ';'))
    foreach ($item in @($Reports)) {
        $rowValues = @(
            [string](Get-Prop $item "id" ""),
            [string](Get-Prop $item "created_at" ""),
            [string](Get-Prop $item "person" ""),
            [string](Get-Prop $item "start_date" ""),
            [string](Get-Prop $item "end_date" ""),
            [string](Get-Prop $item "report" "")
        )
        $row = @($rowValues | ForEach-Object { ConvertTo-CsvField $_ })
        [void]$builder.AppendLine(($row -join ';'))
    }
    [IO.File]::WriteAllText($Path, $builder.ToString(), (New-Object Text.UTF8Encoding($true)))
}

function ConvertTo-XmlText([string]$Value) {
    return [System.Security.SecurityElement]::Escape($Value)
}

function Get-ColumnName([int]$Index) {
    $name = ""
    while ($Index -gt 0) {
        $remainder = ($Index - 1) % 26
        $name = [string][char](65 + $remainder) + $name
        $Index = [int](($Index - $remainder - 1) / 26)
    }
    return $name
}

function Add-ZipEntry($Zip, [string]$Name, [string]$Content) {
    $entry = $Zip.CreateEntry($Name, [System.IO.Compression.CompressionLevel]::Optimal)
    $stream = $entry.Open()
    try {
        $writer = New-Object System.IO.StreamWriter($stream, (New-Object Text.UTF8Encoding($false)))
        $writer.Write($Content)
        $writer.Dispose()
    } finally {
        $stream.Dispose()
    }
}

function Write-XlsxFile([string]$Path, $Reports) {
    Add-Type -AssemblyName System.IO.Compression | Out-Null
    Add-Type -AssemblyName System.IO.Compression.FileSystem | Out-Null

    $rows = New-Object System.Collections.Generic.List[object]
    $rows.Add(@($script:TableHeaders))
    foreach ($item in @($Reports)) {
        $rows.Add(@(
            [string](Get-Prop $item "id" ""),
            [string](Get-Prop $item "created_at" ""),
            [string](Get-Prop $item "person" ""),
            [string](Get-Prop $item "start_date" ""),
            [string](Get-Prop $item "end_date" ""),
            [string](Get-Prop $item "report" "")
        ))
    }

    $sheet = New-Object Text.StringBuilder
    [void]$sheet.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sheet.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    [void]$sheet.Append('<cols><col width="38" customWidth="1" min="1" max="1"/><col width="20" customWidth="1" min="2" max="2"/><col width="22" customWidth="1" min="3" max="3"/><col width="16" customWidth="1" min="4" max="4"/><col width="14" customWidth="1" min="5" max="5"/><col width="60" customWidth="1" min="6" max="6"/></cols>')
    [void]$sheet.Append('<sheetData>')
    for ($rowIndex = 0; $rowIndex -lt $rows.Count; $rowIndex++) {
        $rowNumber = $rowIndex + 1
        [void]$sheet.Append('<row r="' + $rowNumber + '">')
        $cells = $rows[$rowIndex]
        for ($columnIndex = 0; $columnIndex -lt $cells.Count; $columnIndex++) {
            $cellRef = (Get-ColumnName ($columnIndex + 1)) + $rowNumber
            $style = ""
            if ($rowNumber -eq 1) { $style = ' s="1"' }
            $value = ConvertTo-XmlText ([string]$cells[$columnIndex])
            [void]$sheet.Append('<c r="' + $cellRef + '"' + $style + ' t="inlineStr"><is><t xml:space="preserve">' + $value + '</t></is></c>')
        }
        [void]$sheet.Append('</row>')
    }
    [void]$sheet.Append('</sheetData></worksheet>')

    $contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        '</Types>'

    $rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '</Relationships>'

    $workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets><sheet name="Raporlar" sheetId="1" r:id="rId1"/></sheets>' +
        '</workbook>'

    $workbookRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        '</Relationships>'

    $styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Calibri"/></font></fonts>' +
        '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF2F5597"/><bgColor indexed="64"/></patternFill></fill></fills>' +
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>' +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
        '</styleSheet>'

    $fileStream = [IO.File]::Open($Path, [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::None)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fileStream, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            Add-ZipEntry $zip "[Content_Types].xml" $contentTypes
            Add-ZipEntry $zip "_rels/.rels" $rootRels
            Add-ZipEntry $zip "xl/workbook.xml" $workbook
            Add-ZipEntry $zip "xl/_rels/workbook.xml.rels" $workbookRels
            Add-ZipEntry $zip "xl/styles.xml" $styles
            Add-ZipEntry $zip "xl/worksheets/sheet1.xml" $sheet.ToString()
        } finally {
            $zip.Dispose()
        }
    } finally {
        $fileStream.Dispose()
    }
}

function Move-PendingFile([string]$Pending, [string]$Target) {
    try {
        Move-Item -LiteralPath $Pending -Destination $Target -Force
        return $Target
    } catch {
        return $Pending
    }
}

function Sync-Exports {
    if (-not (Test-Path -LiteralPath $script:DataDir)) {
        New-Item -ItemType Directory -Force -Path $script:DataDir | Out-Null
    }
    $current = @(Get-Reports)

    $csvPath = $script:CsvFile
    try {
        Write-CsvFile $script:CsvPendingFile $current
        $csvPath = Move-PendingFile $script:CsvPendingFile $script:CsvFile
    } catch {
        $csvPath = $script:CsvPendingFile
    }

    $excelPath = $csvPath
    try {
        Write-XlsxFile $script:ExcelPendingFile $current
        $excelPath = Move-PendingFile $script:ExcelPendingFile $script:ExcelFile
    } catch {
        $excelPath = $csvPath
    }

    return [pscustomobject]@{ Excel = $excelPath; Csv = $csvPath }
}

function Invoke-OutlookScript([string]$PayloadPath) {
    $processInfo = New-Object System.Diagnostics.ProcessStartInfo
    $processInfo.FileName = "powershell.exe"
    $processInfo.Arguments = '-NoProfile -Sta -ExecutionPolicy Bypass -File "' + $script:OutlookScript + '" "' + $PayloadPath + '"'
    $processInfo.UseShellExecute = $false
    $processInfo.RedirectStandardOutput = $true
    $processInfo.RedirectStandardError = $true
    $processInfo.CreateNoWindow = $true

    $process = New-Object System.Diagnostics.Process
    $process.StartInfo = $processInfo
    [void]$process.Start()
    if (-not $process.WaitForExit(30000)) {
        try { $process.Kill() } catch {
        }
        $process.Dispose()
        return [pscustomobject]@{ Timeout = $true; ExitCode = -1; StdOut = ""; StdErr = "" }
    }
    $stdout = $process.StandardOutput.ReadToEnd()
    $stderr = $process.StandardError.ReadToEnd()
    $exitCode = $process.ExitCode
    $process.Dispose()
    return [pscustomobject]@{ Timeout = $false; ExitCode = $exitCode; StdOut = $stdout; StdErr = $stderr }
}

function Send-OutlookReminders([string]$TargetDate, $SelectedNames) {
    $missing = @(Get-MissingReportUsers $TargetDate)
    if ($null -ne $SelectedNames) {
        $selected = @{}
        foreach ($name in @($SelectedNames)) {
            $selected[[string]$name] = $true
        }
        $missing = @($missing | Where-Object { $selected.ContainsKey([string]$_.name) })
    }

    $items = New-Object System.Collections.Generic.List[object]
    $skipped = New-Object System.Collections.Generic.List[object]
    foreach ($user in $missing) {
        $email = ([string]$user.email).Trim()
        if (-not $email) {
            $skipped.Add([pscustomobject]@{ name = $user.name; reason = "E-posta yok" })
            continue
        }
        $body = "Merhaba $($user.name),`r`n`r`n$TargetDate tarihli raporunuz henuz sisteme girilmemis gorunuyor.`r`nLutfen size verilen raporlama dosyasindan raporunuzu kaydediniz.`r`n`r`nRaporlama Sistemi"
        $items.Add([pscustomobject]@{ name = $user.name; email = $email; body = $body })
    }

    if ($items.Count -eq 0) {
        return [pscustomobject]@{ ok = $true; sent = @(); skipped = @($skipped.ToArray()); missing = @($missing) }
    }

    $payloadPath = Join-Path $script:DataDir ("outlook_payload_" + [guid]::NewGuid().ToString("N") + ".json")
    Write-JsonFile $payloadPath ([pscustomobject]@{ subject = "Raporlama hatirlatma"; items = @($items.ToArray()) })
    try {
        $result = Invoke-OutlookScript $payloadPath
    } finally {
        Remove-Item -LiteralPath $payloadPath -Force -ErrorAction SilentlyContinue
    }

    if ($result.Timeout) {
        return [pscustomobject]@{
            ok = $false
            error = "Outlook yanit vermedi. Klasik Outlook'u tamamen kapatip yeniden acin, hesabinizin acik oldugunu kontrol edin ve tekrar deneyin."
            sent = @()
            skipped = @($skipped.ToArray())
            missing = @($missing)
        }
    }
    if ($result.ExitCode -ne 0) {
        $errorText = $result.StdErr
        if ([string]::IsNullOrWhiteSpace($errorText)) { $errorText = $result.StdOut }
        if ([string]::IsNullOrWhiteSpace($errorText)) { $errorText = "Outlook gonderimi basarisiz." }
        return [pscustomobject]@{ ok = $false; error = $errorText.Trim(); sent = @(); skipped = @($skipped.ToArray()); missing = @($missing) }
    }

    $outlookResult = $null
    try {
        $outlookResult = ConvertFrom-Json -InputObject $result.StdOut
    } catch {
        $outlookResult = $null
    }

    $sent = @()
    $errors = @()
    if ($null -ne $outlookResult) {
        $sent = @(Get-Prop $outlookResult "sent" @())
        $errors = @(Get-Prop $outlookResult "errors" @())
    } else {
        $sent = @($items | ForEach-Object { $_.name })
    }

    $response = [pscustomobject]@{ ok = ($errors.Count -eq 0); sent = @($sent); skipped = @($skipped.ToArray()); errors = @($errors); missing = @($missing) }
    if ($errors.Count -gt 0) {
        $first = $errors[0]
        $message = "Outlook bir veya daha fazla maili gonderemedi."
        if ($first -is [string]) {
            $message = $first
        } else {
            $detailed = Get-Prop $first "error" $null
            if ($null -ne $detailed) { $message = [string]$detailed }
        }
        $response | Add-Member -NotePropertyName error -NotePropertyValue $message -Force
    }
    return $response
}

function Send-UserHtmlFilesViaOutlook {
    $items = New-Object System.Collections.Generic.List[object]
    $skipped = New-Object System.Collections.Generic.List[object]
    foreach ($user in @(Get-UserRecords)) {
        $email = ([string]$user.email).Trim()
        if (-not $email) {
            $skipped.Add([pscustomobject]@{ name = $user.name; reason = "E-posta yok" })
            continue
        }
        $htmlFile = Write-UserFile $user.name
        $body = "Merhaba $($user.name),`r`n`r`nGuncel raporlama dosyaniz ekte yer almaktadir.`r`nLutfen gunluk raporlarinizi bu HTML dosyasini acarak kaydediniz.`r`n`r`nRaporlama Sistemi"
        $items.Add([pscustomobject]@{ name = $user.name; email = $email; body = $body; attachment = [string]$htmlFile })
    }

    if ($items.Count -eq 0) {
        return [pscustomobject]@{ ok = $true; sent = @(); skipped = @($skipped.ToArray()); errors = @() }
    }

    $payloadPath = Join-Path $script:DataDir ("outlook_html_payload_" + [guid]::NewGuid().ToString("N") + ".json")
    Write-JsonFile $payloadPath ([pscustomobject]@{ subject = "Guncel raporlama dosyaniz"; items = @($items.ToArray()) })
    try {
        $result = Invoke-OutlookScript $payloadPath
    } finally {
        Remove-Item -LiteralPath $payloadPath -Force -ErrorAction SilentlyContinue
    }

    if ($result.Timeout) {
        return [pscustomobject]@{
            ok = $false
            error = "Outlook yanit vermedi. Klasik Outlook'u tamamen kapatip yeniden acin, hesabinizin acik oldugunu kontrol edin ve tekrar deneyin."
            sent = @()
            skipped = @($skipped.ToArray())
            errors = @()
        }
    }
    if ($result.ExitCode -ne 0) {
        $errorText = $result.StdErr
        if ([string]::IsNullOrWhiteSpace($errorText)) { $errorText = $result.StdOut }
        if ([string]::IsNullOrWhiteSpace($errorText)) { $errorText = "Outlook HTML dosyasi gonderimi basarisiz." }
        return [pscustomobject]@{ ok = $false; error = $errorText.Trim(); sent = @(); skipped = @($skipped.ToArray()); errors = @() }
    }

    $outlookResult = $null
    try {
        $outlookResult = ConvertFrom-Json -InputObject $result.StdOut
    } catch {
        $outlookResult = $null
    }

    $sent = @()
    $errors = @()
    if ($null -ne $outlookResult) {
        $sent = @(Get-Prop $outlookResult "sent" @())
        $errors = @(Get-Prop $outlookResult "errors" @())
    } else {
        $sent = @($items | ForEach-Object { $_.name })
    }

    $response = [pscustomobject]@{ ok = ($errors.Count -eq 0); sent = @($sent); skipped = @($skipped.ToArray()); errors = @($errors) }
    if ($errors.Count -gt 0) {
        $first = $errors[0]
        $message = "Outlook bir veya daha fazla maili gonderemedi."
        if ($first -is [string]) {
            $message = $first
        } else {
            $detailed = Get-Prop $first "error" $null
            if ($null -ne $detailed) { $message = [string]$detailed }
        }
        $response | Add-Member -NotePropertyName error -NotePropertyValue $message -Force
    }
    return $response
}


function New-TextResponse([int]$StatusCode, [string]$ContentType, [string]$Text) {
    $bytes = [Text.Encoding]::UTF8.GetBytes($Text)
    return [pscustomobject]@{ StatusCode = $StatusCode; ContentType = $ContentType; Bytes = $bytes; Headers = @{} }
}

function New-JsonResponse($Payload, [int]$StatusCode = 200) {
    $json = ConvertTo-Json -InputObject $Payload -Depth 10 -Compress
    $bytes = [Text.Encoding]::UTF8.GetBytes($json)
    $headers = @{
        "Access-Control-Allow-Origin" = "*"
        "Access-Control-Allow-Headers" = "Content-Type"
        "Access-Control-Allow-Methods" = "GET, POST, PUT, DELETE, OPTIONS"
    }
    return [pscustomobject]@{ StatusCode = $StatusCode; ContentType = "application/json; charset=utf-8"; Bytes = $bytes; Headers = $headers }
}

function New-ErrorResponse([string]$Message, [int]$StatusCode = 400) {
    return (New-JsonResponse ([pscustomobject]@{ ok = $false; error = $Message }) $StatusCode)
}

function New-EmptyResponse([int]$StatusCode = 204) {
    return [pscustomobject]@{ StatusCode = $StatusCode; ContentType = $null; Bytes = (New-Object byte[] 0); Headers = @{} }
}

function New-RedirectResponse([string]$Location) {
    return [pscustomobject]@{ StatusCode = 302; ContentType = "text/plain; charset=utf-8"; Bytes = (New-Object byte[] 0); Headers = @{ "Location" = $Location } }
}

function New-FileResponse([string]$Path, [string]$FileName, [string]$ContentType) {
    $bytes = [IO.File]::ReadAllBytes($Path)
    $headers = @{ "Content-Disposition" = 'attachment; filename="' + $FileName + '"' }
    return [pscustomobject]@{ StatusCode = 200; ContentType = $ContentType; Bytes = $bytes; Headers = $headers }
}

function Get-StatusText([int]$Code) {
    switch ($Code) {
        200 { return "OK" }
        204 { return "No Content" }
        302 { return "Found" }
        400 { return "Bad Request" }
        404 { return "Not Found" }
        500 { return "Internal Server Error" }
        default { return "OK" }
    }
}

function Send-HttpResponse($Stream, $Response) {
    $statusText = Get-StatusText $Response.StatusCode
    $header = New-Object Text.StringBuilder
    [void]$header.Append("HTTP/1.1 $($Response.StatusCode) $statusText`r`n")
    [void]$header.Append("Connection: close`r`n")
    if ($Response.ContentType) {
        [void]$header.Append("Content-Type: $($Response.ContentType)`r`n")
    }
    foreach ($key in $Response.Headers.Keys) {
        [void]$header.Append("$key`: $($Response.Headers[$key])`r`n")
    }
    $length = 0
    if ($null -ne $Response.Bytes) { $length = $Response.Bytes.Length }
    [void]$header.Append("Content-Length: $length`r`n")
    [void]$header.Append("`r`n")

    $headerBytes = [Text.Encoding]::ASCII.GetBytes($header.ToString())
    $Stream.Write($headerBytes, 0, $headerBytes.Length)
    if ($length -gt 0) {
        $Stream.Write($Response.Bytes, 0, $length)
    }
    $Stream.Flush()
}

function Read-HttpRequest($Stream) {
    $buffer = New-Object byte[] 1
    $headerBytes = New-Object System.Collections.Generic.List[byte]
    $terminator = 0
    while ($true) {
        $read = $Stream.Read($buffer, 0, 1)
        if ($read -le 0) { break }
        $value = $buffer[0]
        $headerBytes.Add($value)
        if ($terminator -eq 0 -and $value -eq 13) {
            $terminator = 1
        } elseif ($terminator -eq 1 -and $value -eq 10) {
            $terminator = 2
        } elseif ($terminator -eq 2 -and $value -eq 13) {
            $terminator = 3
        } elseif ($terminator -eq 3 -and $value -eq 10) {
            break
        } else {
            $terminator = 0
        }
        if ($headerBytes.Count -gt 65536) { break }
    }
    if ($headerBytes.Count -eq 0) { return $null }

    $headerText = [Text.Encoding]::UTF8.GetString($headerBytes.ToArray())
    $lines = $headerText -split "`r`n"
    if ($lines.Count -eq 0 -or [string]::IsNullOrWhiteSpace($lines[0])) { return $null }

    $parts = $lines[0] -split ' ', 3
    if ($parts.Count -lt 2) { return $null }
    $method = $parts[0].ToUpperInvariant()
    $target = $parts[1]

    $headers = @{}
    for ($index = 1; $index -lt $lines.Count; $index++) {
        $line = $lines[$index]
        $separator = $line.IndexOf(':')
        if ($separator -gt 0) {
            $name = $line.Substring(0, $separator).Trim()
            $value = $line.Substring($separator + 1).Trim()
            $headers[$name] = $value
        }
    }

    $length = 0
    if ($headers.ContainsKey("Content-Length")) {
        [void][int]::TryParse($headers["Content-Length"], [ref]$length)
    }
    $body = ""
    if ($length -gt 0) {
        $bodyBytes = New-Object byte[] $length
        $offset = 0
        while ($offset -lt $length) {
            $read = $Stream.Read($bodyBytes, $offset, $length - $offset)
            if ($read -le 0) { break }
            $offset += $read
        }
        $body = [Text.Encoding]::UTF8.GetString($bodyBytes, 0, $offset)
    }

    return [pscustomobject]@{ Method = $method; Target = $target; Headers = $headers; Body = $body }
}

function Parse-Target([string]$Target) {
    $uri = $null
    if ($Target -match '^[a-zA-Z][a-zA-Z0-9+.-]*://') {
        $uri = [Uri]$Target
    } else {
        $uri = [Uri]("http://localhost" + $Target)
    }

    $path = [Uri]::UnescapeDataString($uri.AbsolutePath)
    $query = @{}
    if (-not [string]::IsNullOrEmpty($uri.Query)) {
        $queryText = $uri.Query.TrimStart('?')
        foreach ($pair in $queryText -split '&') {
            if (-not $pair) { continue }
            $keyValue = $pair -split '=', 2
            $key = [Uri]::UnescapeDataString($keyValue[0].Replace('+', ' '))
            $value = ""
            if ($keyValue.Count -gt 1) {
                $value = [Uri]::UnescapeDataString($keyValue[1].Replace('+', ' '))
            }
            $query[$key] = $value
        }
    }
    return [pscustomobject]@{ Path = $path; Query = $query }
}

function Invoke-Route($Request) {
    $method = $Request.Method
    $parsed = Parse-Target $Request.Target
    $path = $parsed.Path
    $query = $parsed.Query

    if ($method -eq "OPTIONS") {
        $headers = @{
            "Access-Control-Allow-Origin" = "*"
            "Access-Control-Allow-Headers" = "Content-Type"
            "Access-Control-Allow-Methods" = "GET, POST, PUT, DELETE, OPTIONS"
        }
        return [pscustomobject]@{ StatusCode = 204; ContentType = $null; Bytes = (New-Object byte[] 0); Headers = $headers }
    }

    if ($method -eq "GET" -and $path -eq "/favicon.ico") {
        return (New-EmptyResponse 204)
    }
    if ($method -eq "GET" -and $path -eq "/") {
        return (New-RedirectResponse "/admin")
    }
    if ($method -eq "GET" -and $path -eq "/admin") {
        return (New-TextResponse 200 "text/html; charset=utf-8" $script:AdminTemplateText)
    }
    if ($method -eq "GET" -and $path.StartsWith("/kisi/")) {
        $person = $path.Substring(6).Trim()
        if ([string]::IsNullOrWhiteSpace($person)) {
            return (New-ErrorResponse "Kisi bulunamadi." 404)
        }
        Add-User $person
        return (New-TextResponse 200 "text/html; charset=utf-8" (Get-PersonHtml $person ""))
    }

    if ($method -eq "GET" -and $path -eq "/api/reports") {
        $person = ""
        if ($query.ContainsKey("person")) { $person = [string]$query["person"] }
        $items = @(Get-Reports)
        if ($person) {
            $items = @($items | Where-Object { [string](Get-Prop $_ "person" "") -eq $person })
        }
        return (New-JsonResponse ([pscustomobject]@{
            ok = $true
            items = @($items)
            users = @(Get-Users)
            user_records = @(Get-UserRecords)
            server_base_url = $script:ServerBaseUrl
        }))
    }

    if ($method -eq "GET" -and $path -eq "/api/person-status") {
        $person = ""
        if ($query.ContainsKey("person")) { $person = [string]$query["person"] }
        $items = @(Get-Reports | Where-Object { [string](Get-Prop $_ "person" "") -eq $person })
        return (New-JsonResponse ([pscustomobject]@{
            ok = $true
            items = @($items)
            missing_dates = @(Get-MissingDatesForPerson $person)
        }))
    }

    if ($method -eq "GET" -and $path -eq "/api/reminders") {
        $targetDate = (Get-Date).ToString("yyyy-MM-dd")
        if ($query.ContainsKey("date") -and -not [string]::IsNullOrWhiteSpace($query["date"])) {
            $targetDate = [string]$query["date"]
        }
        return (New-JsonResponse ([pscustomobject]@{
            ok = $true
            missing = @(Get-MissingReportUsers $targetDate)
        }))
    }

    if ($method -eq "GET" -and $path -eq "/excel") {
        $exports = Sync-Exports
        $exportPath = [string]$exports.Excel
        if ([IO.Path]::GetExtension($exportPath).ToLowerInvariant() -eq ".csv") {
            return (New-FileResponse $exportPath "raporlar.csv" "text/csv; charset=utf-8")
        }
        return (New-FileResponse $exportPath "raporlar.xlsx" "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    }

    if ($method -eq "GET" -and $path.StartsWith("/dosya/")) {
        $fileName = $path.Substring(7)
        $basePath = [IO.Path]::GetFullPath($script:UserFilesDir).TrimEnd('\') + '\'
        $fullPath = [IO.Path]::GetFullPath((Join-Path $script:UserFilesDir $fileName))
        if ($fullPath.StartsWith($basePath, [StringComparison]::OrdinalIgnoreCase) -and (Test-Path -LiteralPath $fullPath -PathType Leaf)) {
            return (New-FileResponse $fullPath ([IO.Path]::GetFileName($fullPath)) "text/html; charset=utf-8")
        }
        return (New-ErrorResponse "Dosya bulunamadi." 404)
    }

    if ($method -eq "POST" -and $path -eq "/api/users") {
        $payload = $null
        try { $payload = ConvertFrom-Json -InputObject $Request.Body } catch { $payload = $null }
        $name = ([string](Get-Prop $payload "name" "")).Trim()
        $email = ([string](Get-Prop $payload "email" "")).Trim()
        if (-not $name) {
            return (New-ErrorResponse "Isim bos olamaz." 400)
        }
        Add-User $name $email
        $htmlFile = Write-UserFile $name
        return (New-JsonResponse ([pscustomobject]@{
            ok = $true
            url = $script:ServerBaseUrl + "/kisi/" + [Uri]::EscapeDataString($name)
            file_url = "/dosya/" + [Uri]::EscapeDataString($htmlFile.Name)
            file_name = $htmlFile.Name
            users = @(Get-Users)
            user_records = @(Get-UserRecords)
        }))
    }

    if ($method -eq "POST" -and $path -eq "/api/reports") {
        $payload = $null
        try { $payload = ConvertFrom-Json -InputObject $Request.Body } catch { $payload = $null }
        $person = ([string](Get-Prop $payload "person" "")).Trim()
        if (-not $person) {
            return (New-ErrorResponse "Kisi bilgisi yok." 400)
        }
        $item = [pscustomobject]@{
            id = [guid]::NewGuid().ToString()
            created_at = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
            person = $person
            start_date = Normalize-Date ([string](Get-Prop $payload "start_date" ""))
            end_date = Normalize-Date ([string](Get-Prop $payload "end_date" ""))
            report = ([string](Get-Prop $payload "report" "")).Trim()
        }
        $items = @(Get-Reports)
        $items += $item
        Write-JsonFile $script:ReportsFile @($items)
        Sync-Exports | Out-Null
        return (New-JsonResponse ([pscustomobject]@{ ok = $true; item = $item }))
    }

    if ($method -eq "POST" -and $path -eq "/api/outlook-reminders") {
        $payload = $null
        try { $payload = ConvertFrom-Json -InputObject $Request.Body } catch { $payload = $null }
        $targetDate = ([string](Get-Prop $payload "date" "")).Trim()
        if (-not $targetDate) { $targetDate = (Get-Date).ToString("yyyy-MM-dd") }
        $recipients = $null
        $recipientsValue = Get-Prop $payload "recipients" $null
        if ($null -ne $recipientsValue) {
            $recipients = @($recipientsValue | ForEach-Object { [string]$_ })
        }
        return (New-JsonResponse (Send-OutlookReminders $targetDate $recipients))
    }

    if ($method -eq "POST" -and $path -eq "/api/outlook-user-files") {
        return (New-JsonResponse (Send-UserHtmlFilesViaOutlook))
    }

    if ($method -eq "POST" -and $path -eq "/api/refresh-html") {
        $script:LocalIp = Get-LocalIp
        $script:ServerBaseUrl = "http://$($script:LocalIp):$($script:Port)"
        $files = New-Object System.Collections.Generic.List[object]
        foreach ($user in @(Get-UserRecords)) {
            $htmlFile = Write-UserFile $user.name
            $files.Add([pscustomobject]@{ name = $user.name; file_name = $htmlFile.Name })
        }
        $fileList = @($files.ToArray())
        return (New-JsonResponse ([pscustomobject]@{
            ok = $true
            refreshed = $fileList.Count
            server_base_url = $script:ServerBaseUrl
            files = $fileList
        }))
    }

    if ($method -eq "POST" -and $path -eq "/api/reset-reports") {
        $deleted = @(Get-Reports).Count
        Write-JsonFile $script:ReportsFile @()
        Sync-Exports | Out-Null
        return (New-JsonResponse ([pscustomobject]@{ ok = $true; deleted = $deleted }))
    }

    if ($method -eq "PUT" -and $path -eq "/api/users") {
        $payload = $null
        try { $payload = ConvertFrom-Json -InputObject $Request.Body } catch { $payload = $null }
        $oldName = ([string](Get-Prop $payload "old_name" "")).Trim()
        $newName = ([string](Get-Prop $payload "new_name" "")).Trim()
        $email = ([string](Get-Prop $payload "email" "")).Trim()
        if (-not $oldName -or -not $newName) {
            return (New-ErrorResponse "Eski ve yeni isim gerekli." 400)
        }
        $htmlFile = Rename-User $oldName $newName $email
        return (New-JsonResponse ([pscustomobject]@{
            ok = $true
            file_url = "/dosya/" + [Uri]::EscapeDataString($htmlFile.Name)
            file_name = $htmlFile.Name
            users = @(Get-Users)
            user_records = @(Get-UserRecords)
        }))
    }

    if ($method -eq "DELETE" -and $path -eq "/api/reports") {
        $payload = $null
        try { $payload = ConvertFrom-Json -InputObject $Request.Body } catch { $payload = $null }
        $reportId = ([string](Get-Prop $payload "id" "")).Trim()
        if (-not $reportId) {
            return (New-ErrorResponse "Silinecek kayit gerekli." 400)
        }
        if (-not (Delete-Report $reportId)) {
            return (New-ErrorResponse "Kayit bulunamadi." 404)
        }
        return (New-JsonResponse ([pscustomobject]@{ ok = $true }))
    }

    if ($method -eq "DELETE" -and $path -eq "/api/users") {
        $payload = $null
        try { $payload = ConvertFrom-Json -InputObject $Request.Body } catch { $payload = $null }
        $name = ([string](Get-Prop $payload "name" "")).Trim()
        if (-not $name) {
            return (New-ErrorResponse "Silinecek kisi gerekli." 400)
        }
        Delete-User $name
        return (New-JsonResponse ([pscustomobject]@{ ok = $true; users = @(Get-Users); user_records = @(Get-UserRecords) }))
    }

    return (New-ErrorResponse "Bulunamadi." 404)
}

function Handle-Client($Client) {
    $stream = $Client.GetStream()
    $stream.ReadTimeout = 10000
    $stream.WriteTimeout = 10000
    try {
        $request = Read-HttpRequest $stream
        if ($null -eq $request) { return }
        $response = $null
        try {
            $response = Invoke-Route $request
        } catch {
            $response = New-JsonResponse ([pscustomobject]@{ ok = $false; error = $_.Exception.Message }) 500
        }
        Send-HttpResponse $stream $response
    } catch {
    } finally {
        try { $stream.Close() } catch {
        }
    }
}

function Ensure-Store {
    if (-not (Test-Path -LiteralPath $script:DataDir)) {
        New-Item -ItemType Directory -Force -Path $script:DataDir | Out-Null
    }
    if (-not (Test-Path -LiteralPath $script:UserFilesDir)) {
        New-Item -ItemType Directory -Force -Path $script:UserFilesDir | Out-Null
    }
    if (-not (Test-Path -LiteralPath $script:UsersFile)) {
        Write-JsonFile $script:UsersFile @([pscustomobject]@{ name = "Demo Kullanici"; email = "" })
    }
    if (-not (Test-Path -LiteralPath $script:ReportsFile)) {
        Write-JsonFile $script:ReportsFile @()
    }
    Sync-Exports | Out-Null
}

function Start-Raporlama {
    if (-not (Test-Path -LiteralPath $script:PersonTemplatePath) -or -not (Test-Path -LiteralPath $script:AdminTemplatePath)) {
        Write-Info "sablonlar klasoru eksik. sablonlar\kisi.html ve sablonlar\admin.html dosyalari gerekli."
        exit 1
    }
    if (-not (Test-Path -LiteralPath $script:OutlookScript)) {
        Write-Info "outlook_send.ps1 bulunamadi. Outlook ozellikleri calismayacak."
    }

    $script:PersonTemplateText = [IO.File]::ReadAllText($script:PersonTemplatePath, [Text.Encoding]::UTF8)
    $script:AdminTemplateText = [IO.File]::ReadAllText($script:AdminTemplatePath, [Text.Encoding]::UTF8)

    Ensure-Store

    $script:LocalIp = Get-LocalIp
    $script:ServerBaseUrl = "http://$($script:LocalIp):$($script:Port)"

    $listener = $null
    try {
        $listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Any, $script:Port)
        $listener.Start()
    } catch {
        Write-Info ("Port " + $script:Port + " kullanilamiyor.")
        Write-Info "Baska bir program bu portu kullaniyor olabilir. O programi kapatip tekrar deneyin."
        exit 1
    }

    $url = "http://localhost:$($script:Port)/admin"
    $networkUrl = "$($script:ServerBaseUrl)/admin"
    Write-Info "Raporlama acildi: $url"
    Write-Info "Ag adresi: $networkUrl"

    if (-not $NoBrowser -and $env:RAPORLAMA_NO_BROWSER -ne "1") {
        try { Start-Process $url | Out-Null } catch {
        }
    }

    try {
        while ($true) {
            $client = $listener.AcceptTcpClient()
            Handle-Client $client
            $client.Close()
        }
    } finally {
        if ($listener) {
            try { $listener.Stop() } catch {
            }
        }
    }
}

Start-Raporlama
