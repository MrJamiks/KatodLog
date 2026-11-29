# Проверка: что уходит на принтер при нажатии "保存" в китайской программе. Ничего не меняет.
# Запуск: двойной клик по probe_print.bat (лежит рядом).
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }
$report = New-Object System.Collections.Generic.List[string]
function Say([string]$s) { Write-Host $s; [void]$script:report.Add($s) }
function Finish {
    $p = Join-Path (Get-Location) 'probe_print_report.txt'
    [System.IO.File]::WriteAllLines($p, $script:report.ToArray(), (New-Object System.Text.UTF8Encoding($true)))
    Write-Host ""
    Write-Host "Otchet sohranen / Отчёт сохранён: $p"
    [void](Read-Host "Nazhmi Enter, chtoby zakryt okno / Нажми Enter, чтобы закрыть окно")
}
function Analyze([byte[]]$b) {
    $o = New-Object System.Collections.Generic.List[string]
    $n = [Math]::Min(47, $b.Length - 1)
    $hex = ($b[0..$n] | ForEach-Object { '{0:x2}' -f $_ }) -join ' '
    [void]$o.Add("Размер: $($b.Length) байт, начало: $hex")
    $kinds = @()
    if ($b.Length -gt 44 -and [System.Text.Encoding]::ASCII.GetString($b, 40, 4) -eq ' EMF') {
        $kinds += 'EMF (графика через драйвер, ZPL внутри нет)'
    }
    $texts = @{}
    $texts['ascii/gbk'] = [System.Text.Encoding]::GetEncoding(936).GetString($b)
    $texts['utf-16'] = [System.Text.Encoding]::Unicode.GetString($b)
    foreach ($name in $texts.Keys) {
        $t = $texts[$name]
        $zpl = [regex]::Matches($t, '\^XA.*?\^XZ', 'Singleline')
        if ($zpl.Count -gt 0) { $kinds += "ZPL ($name)" }
        $i = 0
        foreach ($m in $zpl) {
            $i++
            if ($i -gt 3) { break }
            [void]$o.Add("--- ZPL #$i ($name), $($m.Value.Length) симв. ---")
            $v = $m.Value
            if ($v.Length -gt 3000) { $v = $v.Substring(0, 3000) }
            [void]$o.Add($v)
        }
        $d = [regex]::Matches($t, '20\d\d-\d\d-\d\d \d\d:\d\d:\d\d') | ForEach-Object { $_.Value } | Select-Object -Unique -First 5
        if ($d) { [void]$o.Add("Даты-время ($name): $($d -join ', ')") }
        $bt = [regex]::Matches($t, '\d{6,10}-\d{1,3}-\d{1,3}') | ForEach-Object { $_.Value } | Select-Object -Unique -First 5
        if ($bt) { [void]$o.Add("Похоже на партия-пачка-листы ($name): $($bt -join ', ')") }
        foreach ($kw in 'admin') {
            if ($t.Contains($kw)) { [void]$o.Add("Найдено '$kw' ($name)") }
        }
    }
    $k = 'не распознан'
    if ($kinds.Count -gt 0) { $k = ($kinds -join ', ') }
    [void]$o.Insert(1, "Тип: $k")
    return $o
}

Say "probe_print.ps1, PowerShell $($PSVersionTable.PSVersion), $([Environment]::OSVersion.VersionString)"
try { $printers = @(Get-Printer -ErrorAction Stop | Select-Object -ExpandProperty Name) }
catch { Say "Не удалось получить список принтеров: $($_.Exception.Message)"; Finish; return }
if ($printers.Count -eq 0) { Say "Принтеров нет"; Finish; return }
$guess = 0
for ($i = 0; $i -lt $printers.Count; $i++) {
    if ($printers[$i] -match '(?i)ZT|Zebra|ZDesigner') { $guess = $i + 1; break }
    }
Say ("Принтеры: " + (($printers | ForEach-Object -Begin { $k = 0 } -Process { $k++; "$k) $_" }) -join '; '))
$ans = Read-Host "Номер принтера с этикетками [$guess]"
if ($ans -match '^\d+$') { $idx = [int]$ans } else { $idx = $guess }
if ($idx -lt 1 -or $idx -gt $printers.Count) { Say "Принтер не выбран"; Finish; return }
$name = $printers[$idx - 1]
Say "Слежу за очередью: $name"
Say "Сделайте взвешивание и нажмите 保存 в китайской программе. Жду 3 минуты..."

$spool = Join-Path $env:SystemRoot 'System32\spool\PRINTERS'
$jobs = @{}
$denied = $false
$end = (Get-Date).AddSeconds(180)
while ((Get-Date) -lt $end) {
    $list = @(Get-PrintJob -PrinterName $name -ErrorAction SilentlyContinue)
    foreach ($j in $list) {
        $id = [int]$j.Id
        if (-not $jobs.ContainsKey($id)) {
            $jobs[$id] = @{ data = $null }
            Say ("Задание {0}: документ='{1}', размер={2}, статус={3}, пользователь={4}" -f $id, $j.DocumentName, $j.Size, $j.JobStatus, $j.UserName)
        }
        $f = Join-Path $spool ('{0:D5}.SPL' -f $id)
        try {
            $fs = [System.IO.File]::Open($f, 'Open', 'Read', 'ReadWrite')
            try {
                $ms = New-Object System.IO.MemoryStream
                $fs.CopyTo($ms)
                $bytes = $ms.ToArray()
            } finally { $fs.Dispose() }
            if ($null -eq $jobs[$id].data -or $bytes.Length -ge $jobs[$id].data.Length) { $jobs[$id].data = $bytes }
        } catch [System.UnauthorizedAccessException] {
            if (-not $denied) {
                $denied = $true
                Say "Нет прав читать файл очереди. Запустите probe_print.bat от имени администратора (правый клик -> Запуск от имени администратора)."
            }
        } catch { }
    }
    Start-Sleep -Milliseconds 150
}

if ($jobs.Count -eq 0) {
    Say "За 3 минуты заданий печати не появилось. Этикетка печаталась? Возможно, печать идёт не через очередь Windows."
}
foreach ($id in $jobs.Keys) {
    Say ""
    Say "=== Задание $id ==="
    $data = $jobs[$id].data
    if ($null -ne $data -and $data.Length -gt 0) {
        $p = Join-Path (Get-Location) "probe_job_$id.spl"
        [System.IO.File]::WriteAllBytes($p, $data)
        Say "Сохранено: $p"
        foreach ($line in (Analyze $data)) { Say $line }
    } else {
        Say "Содержимое прочитать не удалось (задание успело исчезнуть или нет прав)."
    }
}
Finish
