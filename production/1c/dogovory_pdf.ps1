param([string]$Dir, [int]$MaxPages = 10, [int]$MaxSeconds = 180)
# Распознавание договоров аренды в PDF без интернета: Windows сам рисует страницы PDF
# (Windows.Data.Pdf) и распознаёт текст (Windows.Media.Ocr). Работает и для PDF из Word, и для сканов.
# Для каждого файла *.pdf в папке пишет рядом *.pdf.txt (текст) и *.pdf.json (найденные показатели).
# Этот файл встраивается в обработку «Ежедневный отчёт» (1c_tools/embed_ps.py), отдельно запускать не нужно.
$ErrorActionPreference = 'Stop'
$log = Join-Path $Dir 'log.txt'
function Log([string]$t) { [IO.File]::AppendAllText($log, $t + "`r`n", [Text.Encoding]::UTF8) }

try {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType = WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics, ContentType = WindowsRuntime]
    $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
    $null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]
} catch {
    Log ('ОШИБКА: в этой Windows нет встроенного распознавания PDF (нужна Windows 10/11 или Server 2019+): ' + $_.Exception.Message)
    exit 2
}

$ext = [System.WindowsRuntimeSystemExtensions].GetMethods()
$asTaskOp = $ext | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
$asTaskAct = $ext | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
function Await($op, [Type]$type) { $t = $asTaskOp.MakeGenericMethod($type).Invoke($null, @($op)); $t.Wait(-1) | Out-Null; $t.Result }
function AwaitAction($op) { $t = $asTaskAct.Invoke($null, @($op)); $t.Wait(-1) | Out-Null }

$engine = $null
foreach ($tag in @('ru', 'ru-RU')) {
    if ($engine -eq $null) { $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage((New-Object Windows.Globalization.Language($tag))) }
}
$noOcr = 'в Windows не установлено распознавание текста для русского языка (Параметры - Время и язык - Язык - Русский - Параметры - Распознавание текста); договоры-сканы не распознаются, договоры из Word читаются'
if ($engine -eq $null) { Log ('ВНИМАНИЕ: ' + $noOcr) }

# ---------- поиск показателей в тексте ----------
# число: «1 500 000,00», «1500 000» (распознавание часто теряет пробел), «150000.00»
$NUM = '(\d{1,4}(?:[  ]\d{3})+(?:[.,]\d{1,2})?|\d+(?:[.,]\d{1,2})?)'
$M2 = '(?:кв\.?\s*м\b\.?|кв\.?\s*м\.|кв\.?\s*метр\w*|м\.?\s*кв\.?|м\s?2\b|м²|квадратн\w*\s+метр\w*)'
$RUB = '(?:руб\w*\.?|₽|р\.|rub\b|rur\b)'
$MONTH = '(\d{1,2}|январ[ья]|феврал[ья]|марта?|апрел[ья]|мая|май|июн[ья]|июл[ья]|августа?|сентябр[ья]|октябр[ья]|ноябр[ья]|декабр[ья]|янв|фев|мар|апр|июн|июл|авг|сен|сент|окт|ноя|дек)'
$DATE = '(?:[«"]\s?)?(\d{1,2})(?:\s?[»«"])?(?:\s*(?:[./\-]|\s)\s*|(?<=[»«"]))' + $MONTH + '\.?\s*(?:[./\-]|\s)\s*(\d{4})'

function ToNum([string]$s) {
    $t = ($s -replace '[\s ]', '') -replace ',', '.'
    $v = 0.0
    if ([double]::TryParse($t, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { return $v }
    return $null
}
function ToDate([string]$d, [string]$m, [string]$y) {
    # месяц словом — по первым трём буквам («марта», «мар.», «сент.»)
    $names = @('янв', 'фев', 'мар', 'апр', 'ма', 'июн', 'июл', 'авг', 'сен', 'окт', 'ноя', 'дек')
    $mm = 0
    if ($m -match '^\d+$') { $mm = [int]$m } else {
        $low = $m.ToLower()
        for ($i = 0; $i -lt 12; $i++) { if ($low.StartsWith($names[$i]) -and -not ($i -eq 4 -and $low.StartsWith('мар'))) { $mm = $i + 1; break } }
    }
    if ($mm -lt 1 -or $mm -gt 12 -or [int]$d -lt 1 -or [int]$d -gt 31) { return '' }
    try { return (Get-Date -Year ([int]$y) -Month $mm -Day ([int]$d)).ToString('yyyy-MM-dd') } catch { return '' }
}
# сумма прописью: «(Сто пятьдесят тысяч)» -> 150000; 0, если слов-чисел нет
$WORDS = [ordered]@{
    'одиннадцат' = 11; 'двенадцат' = 12; 'тринадцат' = 13; 'четырнадцат' = 14; 'пятнадцат' = 15; 'шестнадцат' = 16
    'семнадцат' = 17; 'восемнадцат' = 18; 'девятнадцат' = 19; 'двадцат' = 20; 'тридцат' = 30; 'сорок' = 40
    'пятьдесят' = 50; 'шестьдесят' = 60; 'семьдесят' = 70; 'восемьдесят' = 80; 'девяност' = 90
    'двест' = 200; 'трист' = 300; 'четырест' = 400; 'пятьсот' = 500; 'шестьсот' = 600; 'семьсот' = 700
    'восемьсот' = 800; 'девятьсот' = 900; 'десят' = 10; 'четыре' = 4; 'шесть' = 6; 'семь' = 7; 'восемь' = 8
    'девять' = 9; 'пять' = 5; 'один' = 1; 'одна' = 1; 'одно' = 1; 'два' = 2; 'две' = 2; 'три' = 3
}
function WordsToNum([string]$s) {
    if ($s -match '(?i)цел\w*|десятых|сотых') { return 0 }  # дробные прописью («целых … десятых») не разбираем
    $total = 0.0; $group = 0.0; $any = $false
    foreach ($w in (($s.ToLower() -replace 'ё', 'е') -split '[^а-я]+')) {
        if ($w -eq '') { continue }
        if ($w -eq 'сто') { $group += 100; $any = $true; continue }
        if ($w.StartsWith('тысяч')) { $total += [Math]::Max(1, $group) * 1000; $group = 0; $any = $true; continue }
        if ($w.StartsWith('миллион')) { $total += [Math]::Max(1, $group) * 1000000; $group = 0; $any = $true; continue }
        if ($w.StartsWith('миллиард')) { $total += [Math]::Max(1, $group) * 1000000000; $group = 0; $any = $true; continue }
        if ($w.StartsWith('руб') -or $w.StartsWith('коп')) { break }
        foreach ($k in $WORDS.Keys) { if ($w.StartsWith($k)) { $group += $WORDS[$k]; $any = $true; break } }
    }
    if (-not $any) { return 0 }
    return $total + $group
}
# пропись подменяет цифры, только если в ней столько же разрядов: OCR в цифрах путает знаки, но не теряет разряды,
# а испорченная пропись («… тысяч …» без распознанных слов) давала 1000 вместо 235 375
function WordsOk($words, $digits) {
    if ($digits -eq $null) { return $true }
    return ([string][Math]::Floor($words)).Length -eq ([string][Math]::Floor($digits)).Length
}
# цифры, сверенные с суммой прописью в скобках сразу после них: при расхождении верим прописи
# (в цифрах распознавание ошибается чаще: пропущенный пробел, «3» вместо «8»)
function Checked([string]$flat, $m, [int]$grp) {
    $g = $m.Groups[$grp]
    $digits = ToNum $g.Value
    $after = $flat.Substring($g.Index + $g.Length, [Math]::Min(260, $flat.Length - $g.Index - $g.Length))
    $w = [regex]::Match($after, '^\s*(?:руб\w*\.?\s*)?\(([^)]{3,250})\)')
    if ($w.Success) {
        $words = WordsToNum $w.Groups[1].Value
        if ($words -gt 0 -and ($digits -eq $null -or [Math]::Abs($words - [Math]::Floor($digits)) -gt 0.5) -and (WordsOk $words $digits)) { return @($words, 'по сумме прописью') }
    }
    return @($digits, '')
}
function Quote([string]$flat, $m) {
    $a = [Math]::Max(0, $m.Index - 60)
    $b = [Math]::Min($flat.Length, $m.Index + $m.Length + 40)
    return ('…' + $flat.Substring($a, $b - $a).Trim() + '…')
}
# числа: «150.000,00» -> «150 000,00» (точка как разделитель тысяч), «1 500 000-00» -> «1 500 000,00»
function NormNums([string]$t) {
    $t = [regex]::Replace($t, '(?<![\d.,])(\d{1,3})\.(\d{3})(?:\.(\d{3}))?,(\d{2})(?![\d])', { param($m) $v = $m.Groups[1].Value + ' ' + $m.Groups[2].Value; if ($m.Groups[3].Success) { $v += ' ' + $m.Groups[3].Value }; return $v + ',' + $m.Groups[4].Value })
    $t = [regex]::Replace($t, '(\d)-(\d{2})(?=\s*(?:\(|руб|р\.|₽|$))', '$1,$2')
    # OCR: буквы «О» вместо нулей в группе разрядов: «574 ООО рублей» -> «574 000 рублей»
    $t = [regex]::Replace($t, '(?<=\d[  ])[ОOоo]{3}(?![А-Яа-яЁёA-Za-z\d])', '000')
    # «1 500 000-00» отдельной ячейкой таблицы; «фр. 20-40», «ГОСТ 10704-91» внутри наименования не трогаем
    $t = [regex]::Replace($t, '(?<=\|\s)(\d{1,3}(?:[  ]\d{3})*)-(\d{2})(?=\s\|)', '$1,$2')
    return $t
}
# приведение текста к единому виду перед поиском
# латинские буквы-двойники внутри русских слов (OCR: «Cрок», «пoставки», «Hомер») -> кириллица; слово только из латиницы не трогаем
$LATIN_LA = 'ABCEHKMOPTXaceopxy'; $LATIN_CY = 'АВСЕНКМОРТХасеорху'
function LatFix([string]$t) {
    return [regex]::Replace($t, '(?<![\wА-Яа-яЁё])(?=[A-Za-zА-Яа-яЁё]*[А-Яа-яЁё])(?=[A-Za-zА-Яа-яЁё]*[ABCEHKMOPTXaceopxy])[ABCEHKMOPTXaceopxyА-Яа-яЁё]+(?![\wА-Яа-яЁё])', {
            param($m)
            $ch = $m.Value.ToCharArray()
            for ($i = 0; $i -lt $ch.Length; $i++) { $k = $LATIN_LA.IndexOf($ch[$i]); if ($k -ge 0) { $ch[$i] = $LATIN_CY[$k] } }
            return (-join $ch)
        })
}
function Normalize([string]$t) {
    $t = $t -replace [char]0x00AD, ''                                   # мягкий перенос
    $t = [regex]::Replace($t, '([А-Яа-яЁё])-\s*\r?\n\s*([а-яё])', '$1$2')  # перенос слова по слогам
    $t = $t -replace '[“”„‟]', '"' -replace '[\u2018\u2019\u201A\u201B]', "'" -replace '[–—―−]', '-'
    $t = LatFix $t
    $t = $t -replace '\s+', ' '
    # дата с «З» вместо «3» и лишним пробелом: «З 1/03/2022», «з 1.05.2022», «З 1 /08/2021», «31 /08/2021» -> «31/08/2021»
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё\d])[Зз3]\s?([01])\s?([./])\s?(\d{2})\s?\2\s?(\d{4})(?!\d)', '3$1$2$3$2$4')
    $t = [regex]::Replace($t, '(?<![\d.,])(\d{1,2})\s([./])(\d{2})\2(\d{4})(?!\d)', '$1$2$3$2$4')
    # ноль, распознанный как скобки: «5() %» = «50 %»
    $t = [regex]::Replace($t, '(?<=\d)\(\)(?=\s*%)', '0')
    # OCR в сроках: «рабочих дией» = «дней»; «в течениеЗО (рабочих)» = «в течение 30»
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])ди[её]й(?![А-Яа-яЁё])', 'дней')
    $t = [regex]::Replace($t, '(?i)(течени[еия])\s*([ЗзОо3][ЗзОо0-9]?)(?=\s*\()', { param($m) $m.Groups[1].Value + ' ' + ($m.Groups[2].Value -replace '[Зз]', '3' -replace '[Оо]', '0') })
    # знак № перед номером с буквы: «N2 А/1/2026»
    $t = [regex]::Replace($t, '(?<![A-Za-zА-Яа-яЁё0-9])\.?N[29Q](?=\s+[А-ЯЁA-Z]{1,3}[/\-]\d)', '№')
    # знак № в распознавании: «N2 15», «.N9 1», «NQ 3», «Jf2 48»; слитно после «помещение», «договор» и т. п.: «помещение N21» = «№1»
    $t = [regex]::Replace($t, '(?<![A-Za-zА-Яа-яЁё0-9])(?:\.?N[29Q]|\.?NQ|Jf2|ЈУ2|Л\})(?=\s+\d)', '№')
    $t = [regex]::Replace($t, '(?i)(?<=(?:помещени|склад|цех|корпус|комнат|кабинет|бокс|договор|приложени|соглашени|спецификаци)[а-яё]*\s*)\.?(?:N2|N9|NQ|Х2|У2|Уд)(?=\d)', '№')
    # процент в распознавании: «НДС 200/0» = «20%», «0,50/0» = «0,5%»
    $t = [regex]::Replace($t, '(?<!\d)(\d{1,2}(?:[.,]\d)?)0/0(?!\d)', '$1%')
    # площадь с пробелом после запятой: «59, 4 кв.м.»
    $t = [regex]::Replace($t, '(\d),\s(\d{1,2})(?=\s*(?:кв|м2|м²))', '$1,$2')
    $t = NormNums $t
    return $t
}
# ---------- таблица спецификации: строки « | »-ячеек после шапки «наименование / кол-во / цена / сумма / срок» ----------
$HDR = [ordered]@{
    'Name' = 'наимен|товар|продукц|номенкл|издели|материал|предмет'
    'Qty' = 'кол-?во|колич|кол\.'
    'Unit' = 'ед\.?\s*изм|ед\.|единиц'
    'Price' = 'цена|стоимость\s+(?:за\s+)?ед'
    'Sum' = 'сумм|стоимост'
    'Term' = 'срок|дата\s+(?:постав|отгруз)|период|график'
}
function Fmt([double]$v) { return $v.ToString('#,0.##', [Globalization.CultureInfo]::GetCultureInfo('ru-RU')) }
function HdrKeys([string]$ln) { $k = 0; foreach ($p in $HDR.Values) { if ($ln -match $p) { $k++ } }; return $k }
function CellNumber([string]$c) {
    $c = $c -replace '(\d)\s*(?:руб\w*\.?|р\.)\s*(\d{2})\s*коп\w*\.?', '$1,$2'   # «1 240 руб. 50 коп.» -> «1 240,50»
    $t = ($c -replace '(?i)(руб\w*\.?|р\.|₽)', '').Trim().TrimEnd('.', '_', ',', ';', ':').Trim()   # «110 000,00.» — хвост линии таблицы при распознавании
    if ($t -match '^\d{1,3}(?:[  ]\d{3})+(?:[.,]\d{1,4})?$' -or $t -match '^\d+(?:[.,]\d{1,4})?$') { return ToNum $t }
    return $null
}
function CellTerm([string]$c) {
    # период «01.12.2026 - 31.12.2026» — самая поздняя дата
    $best = ''
    foreach ($m in [regex]::Matches($c, $DATE, 'IgnoreCase')) { $d = ToDate $m.Groups[1].Value $m.Groups[2].Value $m.Groups[3].Value; if ($d -and $d -gt $best) { $best = $d } }
    if ($best) { return @{ Text = $c.Trim(); Date = $best; Days = 0; Type = '' } }
    $m = [regex]::Match($c, '(\d{1,3})\s*(?:\([^)]{0,30}\)\s*)?(рабоч\w*|раб\.?|р\.|календарн\w*|кал\.?|к\.)?\s*(дн(?:ей|я|и)?\.?(?!\w)|день|д\.|недел\w*|месяц\w*|мес\.)(?!\s*\d)', 'IgnoreCase')
    if ($m.Success) {
        $n = [int]$m.Groups[1].Value; $u = $m.Groups[3].Value.ToLower(); $tp = 'календарных'
        if ($u.StartsWith('недел')) { $n = $n * 7 } elseif ($u.StartsWith('мес')) { $n = $n * 30 } elseif ($m.Groups[2].Value.ToLower().StartsWith('р')) { $tp = 'рабочих' }
        return @{ Text = $c.Trim(); Date = ''; Days = $n; Type = $tp }
    }
    return $null
}
# срок числительным словами перед «дней / недель / месяцев»: «пяти рабочих», «ста двадцати календарных», «одного рабочего дня» -> цифры
$TW_NUM = '(?:сто|ста|двухсот|двести|тр[её]хсот|триста|одиннадцат\w*|двенадцат\w*|тринадцат\w*|четырнадцат\w*|пятнадцат\w*|шестнадцат\w*|семнадцат\w*|восемнадцат\w*|девятнадцат\w*|двадцат\w*|тридцат\w*|сорок\w*|пятьдесят|пятидесят\w*|шестьдесят|шестидесят\w*|семьдесят|семидесят\w*|восемьдесят|восьмидесят\w*|девяност\w*|десят\w*|один|одного|одному|одна|одной|два|двух|две|три|тр[её]х|четыре|четыр[её]х|пять|пяти|шесть|шести|семь|семи|восемь|восьми|девять|девяти)'
$TWV = @(@('одиннадцат', 11), @('двенадцат', 12), @('тринадцат', 13), @('четырнадцат', 14), @('пятнадцат', 15), @('шестнадцат', 16), @('семнадцат', 17), @('восемнадцат', 18), @('девятнадцат', 19), @('двадцат', 20), @('тридцат', 30), @('сорок', 40), @('пятьдесят', 50), @('пятидесят', 50), @('шестьдесят', 60), @('шестидесят', 60), @('семьдесят', 70), @('семидесят', 70), @('восемьдесят', 80), @('восьмидесят', 80), @('девяност', 90), @('двухсот', 200), @('двест', 200), @('трехсот', 300), @('трист', 300), @('десят', 10), @('один', 1), @('одн', 1), @('двух', 2), @('два', 2), @('две', 2), @('трех', 3), @('три', 3), @('четыр', 4), @('пят', 5), @('шест', 6), @('сем', 7), @('восем', 8), @('восьм', 8), @('девят', 9))
function TermWords([string]$t) {
    $rx = '(?<![\w])(' + $TW_NUM + '(?:\s+' + $TW_NUM + '){0,2})(?![\w])(?=\s*(?:\(\s*\d{1,3}\s*\)\s*)?(?:рабоч|календарн|банковск|раб\.|кал\.|банк\.|дн|день|недел|месяц|мес\.))'
    return [regex]::Replace($t, $rx, {
            param($m)
            $n = 0
            foreach ($w in (($m.Groups[1].Value.ToLower() -replace 'ё', 'е') -split '\s+')) {
                if ($w -eq 'сто' -or $w -eq 'ста') { $n += 100; continue }
                foreach ($p in $TWV) { if ($w.StartsWith($p[0])) { $n += $p[1]; break } }
            }
            if ($n -gt 0) { return [string]$n } else { return $m.Value }
        }, [Text.RegularExpressions.RegexOptions]::IgnoreCase)
}
function SpecItems([string]$text) {
    $res = New-Object Collections.ArrayList
    $lines = @($text -split "\r?\n")
    $start = -1
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $ln = $lines[$i].ToLower()
        if ($ln.IndexOf(' | ') -lt 0) { continue }
        if (((HdrKeys $ln) -ge 3 -and $ln -match $HDR['Name']) -or (HdrKeys $ln) -ge 4) { $start = $i + 1; break }   # 4 признака — шапка и без «наименования» («Марка кабеля | Сечение | Ед. изм. | Кол-во | Цена | Сумма»)
        # шапка в две строки
        if ((HdrKeys $ln) -ge 2 -and $i + 1 -lt $lines.Count) {
            $ln2 = $ln + ' ' + $lines[$i + 1].ToLower()
            if (((HdrKeys $ln2) -ge 3 -and $ln2 -match $HDR['Name']) -or (HdrKeys $ln2) -ge 4) { $start = $i + 2; break }
        }
    }
    if ($start -lt 0) { return , $res }
    $hl = $lines[$start - 1].ToLower(); if ($start -ge 2 -and (HdrKeys $hl) -lt 3) { $hl = $lines[$start - 2].ToLower() + ' ' + $hl }
    $hdrUnit = ''; $hu = [regex]::Match($hl, '(?:кол-?во|количество|кол\.)\s*,?\s*\(?\s*(шт|штук|кг|тонн|тн|т|км|м2|м²|м3|м³|пог\.?\s*м|п\.?\s*м|м|л|компл|упак)(?![а-яёa-z\d])', 'IgnoreCase')
    if ($hu.Success -and $hl -notmatch 'вес|масс|объ[её]м') { $hdrUnit = $hu.Groups[1].Value }
    $miss = 0
    $prevLine = ''
    $pendName = ''; $pendUnit = ''   # «Материал ПМ-1 | кг» строкой выше, а «1 | 10 | 100,00 | 1 000,00» — ниже
    for ($j = $start; $j -lt $lines.Count; $j++) {
        $line = (NormNums (LatFix $lines[$j])).Trim().Trim([char[]]' |').Trim()   # пустые крайние ячейки Word («… | 482 000,00 |  | »)
        if ($line -eq '') { continue }
        # та же строка второй раз — стык половинок страницы при распознавании
        if ($line -eq $prevLine) { continue }
        $prevLine = $line
        if ($line -match '^(?i)(?:\|\s*)*(итого|всего|сумма\s+ндс|в\s+т\.?\s*ч|ндс\b|без\s+ндс|общая\s+(?:сумма|стоимость)|к\s+оплате)') { break }
        $cells = @($line -split '\s\|\s' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
        # соседние числовые ячейки, склеенные в одну («1 500,00 180 000,00») — разделяем
        $exp = New-Object Collections.ArrayList
        foreach ($cl in $cells) {
            if ($cl -match '^[\d\s\u00a0.,]+$' -and $cl -match '\s' -and $cl -notmatch '^\d{1,2}[./]\d{1,2}[./]\d{2,4}$') {   # дата «10.12.2026» и код «26.20.15.000» (ОКПД2, артикул) — не числа
                $parts = [regex]::Matches($cl, '\d{1,3}(?:[ \u00a0]\d{3})+(?:[.,]\d{1,4})?|\d+(?:[.,]\d{1,4})?')
                if ($parts.Count -gt 1) { foreach ($x in $parts) { [void]$exp.Add($x.Value) }; continue }
            }
            [void]$exp.Add($cl)
        }
        $cells = @($exp)
        if ($cells.Count -lt 2) {
            # продолжение наименования предыдущей позиции на следующей строке
            if ($res.Count -gt 0 -and $cells.Count -eq 1 -and $cells[0] -match '[А-Яа-яЁё]{3,}' -and $cells[0] -notmatch '^\s*\d' -and $cells[0] -notmatch '^(?i)(?:срок|оплат|поставк|услови|покупател|поставщик|цена|стоимость|общая|настоящ)') { $res[$res.Count - 1].Name += ' ' + $cells[0]; continue }
            $miss++
            if ($miss -gt 2) { break }
            continue
        }
        $miss = 0
        $name = ''; $unit = ''; $term = $null; $nums = New-Object Collections.ArrayList; $srcs = New-Object Collections.ArrayList; $numbered = $false
        for ($c = 0; $c -lt $cells.Count; $c++) {
            $cell = $cells[$c]
            # № п/п (и в строке-разделе «1. | Раздел 1. Оборудование»)
            if ($c -eq 0 -and $cell -match '^\d{1,3}\.?$' -and ($cells.Count -ge 3 -or ($cells.Count -eq 2 -and $cells[1] -notmatch '^[\d\s\u00a0.,]+$'))) { $numbered = $true; continue }
            if ($cell -match '^(?:%|(?:ндс\s*)?\d{1,2}(?:[.,]\d{1,2})?\s*%|без\s+ндс)$') { continue }   # ставка НДС / скидка; «Кислота 22-24%» — наименование
            $tt = CellTerm $cell
            # «Лицензия … на 12 месяцев» — наименование, а не срок: ячейка начинается со слова (не «до / в течение / не позднее …»), наименования ещё нет
            $nameLike = $name -eq '' -and $cell -match '^[^\d]*[А-Яа-яЁёA-Za-z]{3}' -and $cell -notmatch '^\W*(?:до|не|в|во|по|с|со|срок\w*|через|поставк\w*|отгрузк\w*|дата|после|парти\w*|течени\w*|ориентир\w*|ежемес\w*)\b'
            if ($tt -ne $null -and $cell -notmatch '^\d+(?:[.,]\d+)?$' -and -not $nameLike) { $term = $tt; continue }
            # количество с единицей в одной ячейке: «12,5 т», «40 000 шт»
            if ($cell -match '^(\d{1,3}(?:[ \u00a0]\d{3})+(?:[.,]\d{1,4})?|\d+(?:[.,]\d{1,4})?)\s*(шт|штук\w*|кг|т|тн|тонн\w*|м|м2|м²|м3|м³|пог\.?\s*м|п\.?\s*м|компл\w*|к-т|упак\w*|уп|л|рул\w*|лист\w*|пар\w*)\.?$') { [void]$nums.Add([double](ToNum $Matches[1])); [void]$srcs.Add($Matches[1]); $unit = $Matches[2]; continue }
            $v = CellNumber $cell
            if ($v -ne $null) { [void]$nums.Add([double]$v); [void]$srcs.Add($cell); continue }
            if ($cell -match '^(?i)(шт|штук\w*|кг|т|тн|тонн\w*|м|м2|м²|м3|м³|кв\.?\s*м|пог\.?\s*м|п\.?\s*м|компл\w*|к-т|упак\w*|уп|л|рул\w*|лист\w*|ед)\.?$') { $unit = $cell; continue }
            if ($cell -match '[А-Яа-яЁёA-Za-z]{2,}') { $name = ($name + ' ' + $cell).Trim() }
        }
        # обрывок шапки «изм. | без НДС | 6 | 6» — не позиция
        if ($name -ne '' -and ($name -replace '(?i)изм|ед(?:иниц\w*)?|без\s*н[дл]?с|безнс|с\s*ндс|руб|кол-?во|[\s.,]', '') -eq '') { continue }
        if ($nums.Count -eq 0 -and $numbered) { continue }   # строка-раздел «2. | Раздел 2. Материалы»
        if ($nums.Count -eq 0 -and $name -ne '' -and $unit -ne '' -and $term -eq $null) { $pendName = $name; $pendUnit = $unit; continue }
        if ($nums.Count -eq 0 -and $name -ne '' -and $res.Count -gt 0 -and $term -eq $null) { $res[$res.Count - 1].Name += ' ' + $name; continue }
        if ($nums.Count -eq 0) { continue }
        if ($name -eq '' -and $pendName -ne '') { $name = $pendName; if ($unit -eq '') { $unit = $pendUnit } }
        $pendName = ''; $pendUnit = ''
        # строка с номерами столбцов «1 | 2 | 3 | 4 | 5» — не позиция
        if ($name -eq '' -and $term -eq $null) {
            $small = $true; foreach ($v in $nums) { if ($v -ne [Math]::Floor($v) -or $v -gt 30) { $small = $false } }
            if ($small) { continue }
        }
        $qty = $null; $price = $null; $sum = $null
        # количество × цена = сумма: тройка чисел по порядку столбцов
        for ($a = 0; $a -lt $nums.Count -and $sum -eq $null; $a++) {
            for ($b = $a + 1; $b -lt $nums.Count -and $sum -eq $null; $b++) {
                for ($d = $b + 1; $d -lt $nums.Count -and $sum -eq $null; $d++) {
                    if ([Math]::Abs($nums[$a] * $nums[$b] - $nums[$d]) -le [Math]::Max(0.005 * $nums[$d], 0.05)) { $qty = $nums[$a]; $price = $nums[$b]; $sum = $nums[$d] }
                }
            }
        }
        for ($k = 0; $k -lt $nums.Count -and $sum -eq $null; $k++) {
            # склеенные при распознавании «количество цена»: «200 210,00» -> 200 и 210,00 — только если так сходится количество × цена = сумма
            $f = [regex]::Match($srcs[$k], '^(\d{1,3})[ \u00a0](\d{3}(?:[.,]\d{1,4})?)$')
            if (-not $f.Success) { continue }
            $alt = @(); for ($i = 0; $i -lt $nums.Count; $i++) { if ($i -eq $k) { $alt += (ToNum $f.Groups[1].Value); $alt += (ToNum $f.Groups[2].Value) } else { $alt += $nums[$i] } }
            for ($a = 0; $a -lt $alt.Count -and $sum -eq $null; $a++) {
                for ($b = $a + 1; $b -lt $alt.Count -and $sum -eq $null; $b++) {
                    for ($d = $b + 1; $d -lt $alt.Count -and $sum -eq $null; $d++) {
                        if ([Math]::Abs($alt[$a] * $alt[$b] - $alt[$d]) -le [Math]::Max(0.005 * $alt[$d], 0.05)) { $qty = $alt[$a]; $price = $alt[$b]; $sum = $alt[$d] }
                    }
                }
            }
        }
        if ($sum -eq $null) {
            if ($nums.Count -ge 3) { $qty = $nums[0]; $price = $nums[1]; $sum = $nums[$nums.Count - 1] }
            elseif ($nums.Count -eq 2) { $qty = $nums[0]; $sum = $nums[1] }
            # одно число с копейками («227,82») при столбце цены — это цена (спецификация без количества: цены на год)
            elseif ($srcs[0] -match '[.,]\d{2}$' -and $hl -match 'цен') { $price = $nums[0] }
            else { $qty = $nums[0] }
        }
        if ($unit -eq '' -and $hdrUnit) { $unit = $hdrUnit }
        [void]$res.Add([pscustomobject]@{
                Name = $name; Qty = $qty; Unit = $unit; Price = $price; Sum = $sum
                Term = $(if ($term) { $term.Text } else { '' }); TermDate = $(if ($term) { $term.Date } else { '' })
                TermDays = $(if ($term) { $term.Days } else { 0 }); TermType = $(if ($term) { $term.Type } else { '' })
            })
        if ($res.Count -ge 60) { break }
    }
    return , $res
}
# ---------- вид объекта аренды: первое (или последнее — для текста перед площадью) упоминание ----------
function ObjKind([string]$t, [string]$which = 'first') {
    $kinds = @(
        @('земельный участок', 'земельн\w*\s+участ|площадк\w*\s+с\s+тв[её]рд|тв[её]рд\w*\s+покрыти|открыт\w*\s+площадк|вагоном\w*|стоянк\w*|парковк\w*|асфальтов\w*\s+площадк'),
        @('неотапливаемое', 'неотаплива\w*|без\s+отоплени\w*|навес\w*|холодн(?>\w*)(?!\s+вод)|ангар\w*'),
        @('отапливаемое', 'помещени\w*|цех\w*|офис\w*|кабинет\w*|склад\w*|здани\w*|столов\w*|прачечн\w*|корпус\w*|бокс\w*'))
    # «неотапливаемое помещение», «холодный склад», «склад на площадке с твёрдым покрытием» — одно слово, чтобы «помещение» / «склад» не перебили
    $t = [regex]::Replace($t, '(?i)(неотаплива\w*|холодн\w*)\s+(?:нежил\w*\s+)?(?:помещени\w*|склад\w*)', '$1')
    $best = ''; $bi = -1
    foreach ($k in $kinds) {
        foreach ($x in [regex]::Matches($t, $k[1], 'IgnoreCase')) {
            if ($which -eq 'last') { if ($x.Index -gt $bi) { $bi = $x.Index; $best = $k[0] } }
            elseif ($bi -lt 0 -or $x.Index -lt $bi) { $bi = $x.Index; $best = $k[0] }
            # «неотапливаемое помещение»: «помещение» стоит позже — побеждает раннее «неотапливаемое»
        }
    }
    if ($best -eq '') { $best = 'отапливаемое' }
    return $best
}
# ---------- график поставки по месяцам: шапка «… | ноябрь 2026 г. | декабрь 2026 г.», ниже строки с количеством по месяцам ----------
function SpecSchedule([string]$text) {
    $res = New-Object Collections.ArrayList
    $lines = @($text -split "\r?\n")
    $mn = @('январ', 'феврал', 'март', 'апрел', 'ма', 'июн', 'июл', 'август', 'сентябр', 'октябр', 'ноябр', 'декабр')
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $ln = LatFix $lines[$i]
        if ($ln.IndexOf(' | ') -lt 0) { continue }
        $cells = @($ln -split '\s\|\s' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
        $months = New-Object Collections.ArrayList
        foreach ($c in $cells) {
            $x = [regex]::Match($c, '^\W*(январ\w*|феврал\w*|март\w*|апрел\w*|ма[йя]\w*|июн\w*|июл\w*|август\w*|сентябр\w*|октябр\w*|ноябр\w*|декабр\w*)[\s.,]*(\d{4})\s*(?:г\b\.?|года)?\W*$', 'IgnoreCase')
            if (-not $x.Success) { continue }
            $low = $x.Groups[1].Value.ToLower(); $mm = 0
            for ($k = 0; $k -lt 12; $k++) { if ($low.StartsWith($mn[$k]) -and -not ($k -eq 4 -and $low.StartsWith('мар'))) { $mm = $k + 1; break } }
            if ($mm -gt 0) { [void]$months.Add(@([int]$x.Groups[2].Value, $mm)) }
        }
        if ($months.Count -eq 0) { continue }
        # один месяц в строке — только в шапке («Наименование | Ед. | декабрь 2026»), а не в строке позиции со сроком
        if ($months.Count -eq 1 -and $ln -notmatch '(?i)наимен|товар|продукц|месяц|период|срок|ед\.?\s*изм') { continue }
        $qty = New-Object 'double[]' $months.Count; $found = 0
        for ($j = $i + 1; $j -lt [Math]::Min($i + 14, $lines.Count); $j++) {
            $l2 = (NormNums (LatFix $lines[$j])).Trim().Trim([char[]]' |').Trim()
            if ($l2 -match '(?i)^(?:\|\s*)*(?:итого|всего)') { break }
            if ($l2.IndexOf(' | ') -lt 0) { if ($found -gt 0 -and $l2 -match '^\s*\d{1,2}\.\s*[А-ЯЁ]') { break }; continue }
            $c2 = @($l2 -split '\s\|\s' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
            $nums = New-Object Collections.ArrayList
            for ($k = $c2.Count - 1; $k -ge 0 -and $nums.Count -lt $months.Count; $k--) {
                if ($c2[$k] -match '^[-–—]$') { $nums.Insert(0, 0.0); continue }
                $v = CellNumber $c2[$k]
                if ($v -eq $null) { break }
                $nums.Insert(0, [double]$v)
            }
            if ($nums.Count -ne $months.Count -or $c2.Count -le $months.Count) { if ($found -gt 0) { break }; continue }
            for ($k = 0; $k -lt $months.Count; $k++) { $qty[$k] += $nums[$k] }
            $found++
        }
        if ($found -eq 0) { continue }
        for ($k = 0; $k -lt $months.Count; $k++) { [void]$res.Add([pscustomobject]@{ Year = $months[$k][0]; Month = $months[$k][1]; Qty = $qty[$k] }) }
        break
    }
    return , $res
}
# ---------- разделы договора: число оценивается по тому, в каком разделе оно стоит ----------
# «1. Предмет договора», «3. АРЕНДНАЯ ПЛАТА», «Ответственность сторон», «Приложение № 1» и т. п.
$SECT_WORDS = 'ПРЕДМЕТ|Предмет|ОБЩИ|Общи|СРОК|Срок|АРЕНДН|Арендн|РАЗМЕР|Размер|ПОРЯДОК|Порядок|СТОИМОСТ|Стоимост|ЦЕН|Цен|ПЛАТ|Плат|РАСЧ|Расч|ОТВЕТСТВЕН|Ответствен|ПРАВА|Права|ОБЯЗАН|Обязан|ОБЕСПЕЧ|Обеспеч|ГАРАНТ|Гарант|ФОРС|Форс|ОБСТОЯТЕЛЬСТВ|Обстоятельств|РАСТОРЖ|Расторж|ИЗМЕНЕН|Изменен|ПРОЧИ|Прочи|ЗАКЛЮЧИТ|Заключит|РЕКВИЗИТ|Реквизит|АДРЕС|Адрес|ОСОБ|Особ|УСЛОВИ|Услови|СПОР|Спор|КОНФИДЕНЦ|Конфиденц|ПЕРЕДАЧ|Передач|ВОЗВРАТ|Возврат|УЛУЧШЕН|Улучшен|СТРАХОВ|Страхов|СУБАРЕНД|Субаренд|ПОДПИС|Подпис|ЭКСПЛУАТАЦ|Эксплуатац|КОММУНАЛ|Коммунал'
$SECT_CAPS = 'ПРЕДМЕТ ДОГОВОРА|СРОК АРЕНДЫ|СРОК ДЕЙСТВИЯ ДОГОВОРА|СРОК ДОГОВОРА|АРЕНДНАЯ ПЛАТА|РАЗМЕР АРЕНДНОЙ ПЛАТЫ|ПОРЯДОК РАСЧ[ЕЁ]ТОВ|ПЛАТЕЖИ И РАСЧ[ЕЁ]ТЫ|ОТВЕТСТВЕННОСТЬ СТОРОН|ПРАВА И ОБЯЗАННОСТИ|ОБЕСПЕЧИТЕЛЬНЫЙ ПЛАТ[ЕЁ]Ж|ФОРС-МАЖОР|ОБСТОЯТЕЛЬСТВА НЕПРЕОДОЛИМОЙ СИЛЫ|ИЗМЕНЕНИЕ И РАСТОРЖЕНИЕ|РАСТОРЖЕНИЕ ДОГОВОРА|ПРОЧИЕ УСЛОВИЯ|ЗАКЛЮЧИТЕЛЬНЫЕ ПОЛОЖЕНИЯ|РЕКВИЗИТЫ|АДРЕСА И РЕКВИЗИТЫ|АКТ ПРИ[ЕЁ]МА|РАСЧ[ЕЁ]Т АРЕНДНОЙ ПЛАТЫ'
function SectionKind([string]$title) {
    $t = $title.ToLower().Trim()
    if ($t -match '^(?:приложени|акт\s|акт$|расч[её]т\s+аренд)') { return 'приложение' }
    # пункт короткого договора без заголовков: «2. Арендная плата составляет …, включая коммунальные платежи»,
    # «3. Срок действия договора — 1 год с момента подписания» — раздел по первым словам, а не по «коммунал» / «подпис» дальше
    if ($t -match '^(?:арендн\w*\s+плат|плат[аы]\s+(?!за\s+коммун)|стоимост\w*\s+аренд)') { return 'плата' }
    if ($t -match '^срок\w*\s+(?:аренд|действ|договор|субаренд|найма)|^срок\s*[-:]') { return 'срок' }
    if ($t -match 'ответствен|штраф|неустойк') { return 'ответственность' }
    if ($t -match 'обеспеч|гарант') { return 'обеспечение' }
    if ($t -match 'реквизит|адрес|подпис') { return 'реквизиты' }
    if ($t -match '^срок|срок\w*\s+(?:аренд|действ|договор)') { return 'срок' }
    if ($t -match 'коммунал|эксплуатац') { return 'обязанности' }
    if ($t -match 'аренд\w*\s+плат|размер|стоимост|цен|плат|расч[её]т') { return 'плата' }
    if ($t -match 'предмет|общ') { return 'предмет' }
    if ($t -match 'прав|обязан|передач|возврат|улучшен|субаренд|страхов') { return 'обязанности' }
    return 'прочее'
}
function Sections([string]$flat) {
    $list = New-Object Collections.ArrayList
    [void]$list.Add([pscustomobject]@{ Start = 0; Kind = 'преамбула'; Title = 'начало договора' })
    foreach ($m in [regex]::Matches($flat, '(?<![\d.,])(?<!(?:\b(?:д|дом|стр|корп|кв|оф|пом|лит|эт|каб)\.?|№)\s{0,2})([1-9]\d?)\.\s{0,3}((?:' + $SECT_WORDS + ')[^.;:]{0,70})')) {
        $title = ($m.Groups[2].Value -replace '\s+\d+$', '').Trim()
        [void]$list.Add([pscustomobject]@{ Start = $m.Index; Kind = (SectionKind $title); Title = ($m.Groups[1].Value + '. ' + $title) })
    }
    foreach ($m in [regex]::Matches($flat, '(?<![А-ЯЁA-Za-zа-яё])(?:' + $SECT_CAPS + ')')) {
        [void]$list.Add([pscustomobject]@{ Start = $m.Index; Kind = (SectionKind $m.Value); Title = $m.Value })
    }
    foreach ($m in [regex]::Matches($flat, '(?<![а-яёА-ЯЁ])(?:Приложение|ПРИЛОЖЕНИЕ)\s*№\s*\d+[^.]{0,60}')) {
        [void]$list.Add([pscustomobject]@{ Start = $m.Index; Kind = 'приложение'; Title = $m.Value.Trim() })
    }
    # короткий договор из пунктов без заголовков: «4. Договор заключен на срок …», «3. Настоящий договор действует до …» —
    # пункт о сроке, а не продолжение предыдущего «3. Плата вносится …»
    foreach ($m in [regex]::Matches($flat, '(?<![\d.,])(?<!(?:\b(?:д|дом|стр|корп|кв|оф|пом|лит|эт|каб)\.?|№)\s{0,2})([1-9]\d?)\.\s{0,3}((?:(?:Настоящий|НАСТОЯЩИЙ)\s+(?:договор|ДОГОВОР)|Договор|ДОГОВОР)\w*\s+(?:аренды\s+|АРЕНДЫ\s+)?(?:заключ|действ|вступа|ЗАКЛЮЧ|ДЕЙСТВ|ВСТУПА)[^.;:]{0,60})')) {
        [void]$list.Add([pscustomobject]@{ Start = $m.Index; Kind = 'срок'; Title = ($m.Groups[1].Value + '. ' + $m.Groups[2].Value.Trim()) })
    }
    return , @($list | Sort-Object Start)
}
function SectionAt($secs, [int]$idx) {
    $k = $secs[0]
    foreach ($x in $secs) { if ($x.Start -le $idx) { $k = $x } else { break } }
    return $k
}
# цитата с разделом, откуда взято число
function QuoteS([string]$flat, $m, $secs) {
    $sec = SectionAt $secs $m.Index
    $t = $sec.Title; if ($t.Length -gt 45) { $t = $t.Substring(0, 45) + '…' }
    return '[' + $t + '] ' + (Quote $flat $m)
}
# поправка к оценке по разделу: площадь — из предмета договора и акта; плата — из раздела об арендной плате и расчёта в приложении
$AREA_BONUS = @{ 'предмет' = 3; 'приложение' = 2; 'преамбула' = 1; 'плата' = 0; 'срок' = -1; 'обязанности' = -2; 'обеспечение' = -6; 'ответственность' = -6; 'прочее' = -4; 'реквизиты' = -8 }
$MONEY_BONUS = @{ 'плата' = 4; 'приложение' = 2; 'предмет' = 1; 'преамбула' = 0; 'срок' = -1; 'обязанности' = -4; 'обеспечение' = -10; 'ответственность' = -10; 'прочее' = -6; 'реквизиты' = -10 }
$NO_TERM = @('плата', 'обязанности', 'обеспечение', 'ответственность', 'реквизиты')

function Find([string]$text) {
    $r = [ordered]@{}
    # для поиска показателей — сплошной текст (границы ячеек « | » нужны только разбору таблицы позиций)
    $flat = Normalize ($text -replace ' \| ', ' ')
    # то же, но границы ячеек сохранены знаком ¦ — для строки «Итого» в таблице (чтобы ячейки не слиплись в одно число)
    $flatC = Normalize ($text -replace ' \| ', ' ¦ ')
    $opt = [Text.RegularExpressions.RegexOptions]::IgnoreCase
    $secs = Sections $flat
    $titles = @(); foreach ($x in $secs) { if ($x.Start -gt 0 -and $titles -notcontains $x.Title) { $titles += $x.Title } }
    if ($titles.Count -gt 0) { $t = $titles -join '; '; if ($t.Length -gt 400) { $t = $t.Substring(0, 400) + '…' }; $r['Разделы'] = $t }

    # номер и дата договора
    # «Договор N 12/26-О» (Консультант пишет N вместо №); «№ ___» (пустой бланк) и «N 135-ФЗ» — не номер
    # 1) заголовок: «ДОГОВОР № 20», «ДОГОВОР | 20» (знак № потерян), «ДОГОВОР У265» (№ распознан как «У2»)
    $ttl = [regex]::Match($flat.Substring(0, [Math]::Min(160, $flat.Length)), '^\W*(договор|дополнительн\w*\s+соглашени\w*|соглашени\w*)\w*\s*(?:(?:аренды|поставки|купли[\s-]*продажи|перевозки|подряда|займа)\s*)?(?:№\s*|(?:ЈУ2|J?[УХ]2|Jf2|Уд|У!|\.?N[29Q]|NQ)\s*)?(\d[\w\-/]*)', $opt)
    $isAdd = $flat.Substring(0, [Math]::Min(200, $flat.Length)) -match '(?i)^\W*(?:дополнительн\w*\s+)?соглашени'
    # «Договор аренды вагономеста № А/1/2026» — номер с буквы
    $ttlL = [regex]::Match($flat.Substring(0, [Math]::Min(160, $flat.Length)), '^\W*договор[^№]{0,60}?№\s*([А-ЯЁA-Z]{1,3}[/\-]\d[\w\-/]*)', $opt)
    if ($isAdd) {
        # дополнительное соглашение: номер договора, к которому оно («… к договору аренды № 17 от 03.07.2026»)
        $m = [regex]::Match($flat.Substring(0, [Math]::Min(400, $flat.Length)), 'к\s+договор\w*[^№]{0,60}№\s*([\w\-/.]+)', $opt)
        # знак № потерян: «к договору аренды нежилого помещения | 2 от 01.02.2026г.»
        if (-not $m.Success) { $m = [regex]::Match($flat.Substring(0, [Math]::Min(400, $flat.Length)), 'к\s+договор\w*(?:\s+[а-яё]+){0,3}?\s+(\d[\w\-/]*)\s+от\s', $opt) }
        if ($m.Success) { $r['Номер'] = $m.Groups[1].Value.TrimEnd('.') }
        $r['Проверить'] = 'это дополнительное соглашение, а не сам договор — условия взяты из него'
    }
    elseif ($ttlL.Success) { $r['Номер'] = $ttlL.Groups[1].Value.TrimEnd('.') }
    elseif ($ttl.Success) { $r['Номер'] = $ttl.Groups[2].Value.TrimEnd('.') }
    else {
        # 2) в начале текста; «… Договора (Приложение № 1)», «запись регистрации № …» — не номер договора
        $m = [regex]::Match($flat.Substring(0, [Math]::Min(500, $flat.Length)), 'договор\w*(?:\s+аренды)?((?:(?!(?<![A-Za-z])(?-i:N)\s*\d)[^№]){0,60})(?:№|(?<![A-Za-z])(?-i:N)(?=\s*\d))\s*(?!\d+-?ФЗ)([^\W_][\w\-/.]*)', $opt)
        if ($m.Success -and $m.Groups[1].Value -notmatch '(?i)приложени|пункт|п\.\s*$|регистрац|запис') { $r['Номер'] = $m.Groups[2].Value.TrimEnd('.') }
    }
    # «№17от 03.07.2026» — «от» прилипло к номеру
    if ($r['Номер']) { $r['Номер'] = $r['Номер'] -replace '(?<=\d)(?:от|г)$', '' }
    # не договор аренды по заголовку (поставка, перевозка, купля-продажа) — показать на проверку
    if (-not $isAdd -and $flat.Substring(0, [Math]::Min(250, $flat.Length)) -notmatch '(?i)аренд|субаренд|найм|спецификац' -and
        $flat.Substring(0, [Math]::Min(250, $flat.Length)) -match '(?i)договор\w*\s+(?:\S+\s+){0,4}?(поставк\w*|перевозк\w*|купли|подряд\w*|оказани\w*\s+услуг)') {
        $r['ВидПоЗаголовку'] = $matches[1]
    }
    $head = $flat.Substring(0, [Math]::Min(800, $flat.Length))
    # дата договора — не из номера («№ 05/11-2024»)
    # … и не дата ОГРН / регистрации / доверенности / закона, не дата срока («с 01.12.2026» при пустой «« __ » ____ 2026 г.»)
    foreach ($m in [regex]::Matches($head, '(?<!№\s*[\w/\-]*)(?<![\d/\-])' + $DATE, $opt)) {
        if ($head.Substring([Math]::Max(0, $m.Index - 30), [Math]::Min(30, $m.Index)) -match 'огрн|регистрац|зарегистр|доверенн|выдан|паспорт|рождени|свидетельств|закон|(?<![а-яё])(?:с|по|до)\s*$') { continue }
        $r['ДатаДоговора'] = ToDate $m.Groups[1].Value $m.Groups[2].Value $m.Groups[3].Value; break
    }

    # площадь: все «… кв. м» в тексте, с оценкой по окружению: «общей площадью», «арендуем/передаваем помещени» — да;
    # площадь здания, участка, «в том числе», «из них» — нет. Лучшую потом сверяем с платой и ставкой.
    $areas = New-Object Collections.ArrayList
    # договор аренды земельного участка: площадь участка — это и есть арендуемая площадь
    $isLand = ($flat.Substring(0, [Math]::Min(300, $flat.Length)) -match 'аренды\s+земельн\w*\s+участ') -or ($flat.Substring(0, [Math]::Min(1500, $flat.Length)) -match 'переда\w*\s+(?:[^\s.;]+\s+){0,8}?земельн\w*\s+участ')
    $BLD = 'здани|строени|сооружени|корпус|цех|земельн|участ|территор'; if ($isLand) { $BLD = 'здани|строени|сооружени|корпус|цех|территор' }
    foreach ($m in [regex]::Matches($flat, $NUM + '\s*(?:\([^)]{0,80}\)\s*)?' + $M2, $opt)) {
        $val = (Checked $flat $m 1)[0]
        if ($val -eq $null -or $val -le 0 -or $val -gt 1000000) { continue }
        if ($val -lt 5 -and $flat.Substring([Math]::Max(0, $m.Index - 25), [Math]::Min(25, $m.Index)) -notmatch '(?i)площад\w*\s*[:\-]?\s*$') { continue }
        # «500 руб. за 1 кв. м» — это ставка, «1 кв. м» — единица, не площадь
        $bs = [Math]::Max(0, $m.Index - 160)
        $before = $flat.Substring($bs, $m.Index - $bs).ToLower()
        $near = $before.Substring([Math]::Max(0, $before.Length - 70))
        $near40 = $before.Substring([Math]::Max(0, $before.Length - 40))
        if ($near -match '(?:за|/)\s*$' -or $val -eq 1 -or $near -match 'руб\w*\.?\s*(?:\d{1,2}\s*коп\w*\.?\s*)?(?:\([^)]*\)\s*)?(?:за|/)\s*$') { continue }
        $score = 0
        $kind = ''
        if ($near -match 'площад|\bs\s*=') { $score += 2 }
        if ($near -match 'общ\w*\s+площад') { $score += 2 }
        if ($before -match 'аренд|передава|переда\w+\s+в\s+аренд|помещени|нежил|объект\w*\s+аренд') { $score += 2 }
        # итог по помещениям или «площадь арендуемого / передаваемого помещения» — лучший кандидат
        if ($near -match 'итого|всего|общ\w*\s+площад\w*\s+(?:арендуем|передава|помещени|объект)|площад\w*\s+(?:арендуем|передава)\w*') { $score += 4; $kind = 'итог' }
        # части помещения («в том числе», «из них»)
        if ($near -match 'в\s+том\s+числе|в\s+т\.\s*ч\.|из\s+них|основн\w*\s+площад|вспомогат') { $score -= 3; $kind = 'часть' }
        # здание, строение, участок, территория, этаж целиком — не арендуемая площадь
        # «часть помещения площадью 12 кв. м, входящую в состав помещения № 3 площадью 150 кв. м» — 150 не арендуется
        if ($near -match 'входящ\w*\s+в\s+состав|в\s+составе\s+(?:нежил\w+\s+)?помещени|расположенн\w*\s+в\s+(?:нежил\w+\s+)?помещени') { $score -= 6; $kind = 'здание' }
        # но «передает в аренду нежилое здание площадью 820 кв. м», «часть кровли здания площадью 30 кв. м» — это и есть арендуемая площадь
        $own = $near -match '(?:переда\w*|предоставл\w*|аренду|принима\w*|сда\w*|част\w*)\s+(?:(?!помещени|в\s|на\s)\S+\s+){0,4}?(?:здани|строени|сооружени|крыш|кровл|цех)\w*\s+(?:(?!помещени)\S+\s+){0,2}?(?:\([^)]{0,40}\)\s*)?(?:общ\w*\s+)?площад\w*\s*(?:[-:]|составляет)?\s*$'
        if (-not $own -and $near40 -match '(?:' + $BLD + ')|этаж\w*\s+(?:общ|площад)') { $score -= 6; $kind = 'здание' }
        # какое слово ближе к числу: «помещение» или «здание / участок / комплекс». «Помещение в здании …, общей площадью 25 000 кв. м» — площадь здания.
        $lastB = -1; foreach ($x in [regex]::Matches($before, '(?:' + $BLD + ')|комплекс|имущественн|площадк')) { $lastB = $x.Index }
        $lastP = -1; foreach ($x in [regex]::Matches($before, 'помещени|комнат|кабинет|бокс|офис|арендуем|передава|объект\w*\s+аренд|итого|всего')) { $lastP = $x.Index }
        if (-not $own -and $kind -ne 'здание' -and $lastB -gt $lastP) { $score -= 6; $kind = 'здание' }
        # отдельное помещение из перечня («помещение № 12 площадью …»)
        # номер ближайшего перед площадью помещения (последнее упоминание)
        $nums = [regex]::Matches($before, '(?:помещени\w*|комнат\w*|кабинет\w*|бокс\w*|секци\w*)\s*(?:№|n\b|номер)\s*([\w\-/]+)')
        if ($kind -eq '' -and $nums.Count -gt 0) { $kind = 'помещение ' + $nums[$nums.Count - 1].Groups[1].Value }
        # раздел договора: площадь из «Предмета» и акта приёма-передачи — да; из «Ответственности», реквизитов — нет
        $score += $AREA_BONUS[(SectionAt $secs $m.Index).Kind]
        [void]$areas.Add([pscustomobject]@{ M = $m; Val = $val; Score = $score; Index = $m.Index; Kind = $kind })
    }
    $best = $null
    foreach ($a in $areas) { if ($best -eq $null -or $a.Score -gt $best.Score) { $best = $a } }
    if ($best -ne $null -and $best.Score -ge 2) { $r['Площадь'] = $best.Val; $r['ЦитатаПлощадь'] = QuoteS $flat $best.M $secs }
    # несколько разных помещений по номерам и нет итоговой площади — складываем
    if ($best -ne $null -and $best.Kind -ne 'итог') {
        $rooms = @{}
        foreach ($a in $areas) { if ($a.Kind.StartsWith('помещение ') -and $a.Score -ge 2 -and -not $rooms.ContainsKey($a.Kind)) { $rooms[$a.Kind] = $a.Val } }
        if ($rooms.Count -ge 2) {
            $sum = 0.0; $parts = @()
            foreach ($k in $rooms.Keys) { $sum += $rooms[$k]; $parts += ($k + ' — ' + $rooms[$k]) }
            $r['Площадь'] = [Math]::Round($sum, 2)
            $r['ЦитатаПлощадь'] = 'сумма помещений: ' + ($parts -join '; ')
        }
    }

    # ---- цены: все суммы в рублях с окружением, лучшая ставка за м² и лучшая плата за помещение ----
    # сумма: цифры, затем (необязательно) пропись в скобках, «руб.», копейки и снова пропись
    # сумма не начинается внутри числа или даты («… по 31.01.2027 | 450 000 руб.» — не «2027 450 000»)
    $MONEY = '(?<![\d.,])' + $NUM + '\s*(?:\(([^)]{2,250})\)\s*)?' + $RUB + '(?:\s*(?<kop>\d{1,2})\s*коп\w*\.?)?(?:\s*\(([^)]{2,200})\))?'
    # не облагается НДС: УСН, ст. 145 / 149 НК, «не является плательщиком НДС» (проверяется раньше «без НДС»: «без НДС в связи с применением УСН»)
    $VAT_EX = 'ндс\s+не\s+(?:облага|начисля|предусм)|не\s+облага\w*\s+ндс|без\s+ндс\s+в\s+связи|упрощенн|(?<![а-яё])усн(?![а-яё])|не\s+(?:является|являющ\w*)\s+плательщик\w*\s+ндс|освобожд\w*\s+от\s+(?:уплаты\s+)?ндс'
    $BAD = 'обеспечител|залог|гарантийн|депозит|штраф|пени|неустойк|коммунал|возмещ|переменн|электроэнерг|водоснабж|теплоснабж|страхов|госпошлин|задат|эксплуатацион|парков'
    $bestRate = $null; $bestTotal = $null
    $script:perDayRent = $false
    $totals = New-Object Collections.ArrayList
    foreach ($m in [regex]::Matches($flat, $MONEY, $opt)) {
        $val = ToNum $m.Groups[1].Value
        if ($val -eq $null -or $val -le 0) { continue }
        $words = 0
        foreach ($gi in 2, 3) { if ($words -eq 0 -and $m.Groups[$gi].Success) { $words = WordsToNum $m.Groups[$gi].Value } }
        $viaWords = $false
        if ($words -gt 0 -and [Math]::Abs($words - [Math]::Floor($val)) -gt 0.5 -and (WordsOk $words $val)) { $val = $words; $viaWords = $true }
        if ($m.Groups['kop'].Success -and -not $viaWords -and $val -eq [Math]::Floor($val)) { $val += [int]$m.Groups['kop'].Value / 100 }
        $bStart = [Math]::Max(0, $m.Index - 220)
        $before = $flat.Substring($bStart, $m.Index - $bStart).ToLower()
        $near = $before.Substring([Math]::Max(0, $before.Length - 90))
        $after = $flat.Substring($m.Index + $m.Length, [Math]::Min(160, $flat.Length - $m.Index - $m.Length)).ToLower()
        $after60 = $after.Substring(0, [Math]::Min(60, $after.Length))
        # сумма НДС («в т.ч. НДС 20% — 37 500 руб.») — не цена
        # сумма НДС («в т.ч. НДС 22% — 37 500 руб.») — не цена; «плата без учёта НДС составляет …» — цена
        if ($near -match 'ндс\s*\(?\s*\d{1,2}\s*%\s*\)?[^а-яё]{0,15}(?:в\s+размере|составляет|сумм\w*)?[^а-яё]{0,15}$' -or $near -match '(?:в\s*т\.?\s*ч\.?|в\s+том\s+числе|кроме\s+того,?|сумм\w*|плюс|^|[.;]\s*)\s*ндс[^а-яё]{0,15}(?:в\s+размере|составляет|сумм\w*)?[^а-яё]{0,15}$') { continue }
        # ставка за м²: «… руб. за 1 кв. м», «Стоимость аренды 1 кв. м в месяц составляет …»; но не итог после неё
        # («… за кв. метр в месяц. Итого 300 000 руб.», «… что составляет 75 000 руб.», «Ежемесячная арендная плата — …»)
        $perM2 = ($after -match ('^\s*(?:\S+\s+){0,3}?(?:за|/|в)\s*(?:1\s*|один\s+|одн\w+\s+)?(?:\([^)]{0,20}\)\s*)?' + $M2)) -or
            ($near -match ('(?:за|/|(?:стоимост\w*|ставк\w*|цен\w*)(?:\s+аренд\w*(?:\s+плат\w*)?)?(?:\s+за)?)\s*(?:1|один|одн\w+)?\s*(?:\([^)]{0,20}\)\s*)?' + $M2 + '(?:(?!итого|всего|что\s+составля|общ\w*\s+(?:сумм|размер|стоимост)|ежемесячн\w*\s+(?:арендн|плат|сумм)|арендн\w*\s+плат)[^\d=]){0,60}$'))
        # «в год» / «в месяц» — только в своём пункте; «… с 01.04.2025 года» — не годовая плата
        $a60 = [regex]::Replace($after60, '(?:\.\s+\d{1,2}\.\d|;(?=\s)|\.\s+(?:ндс|оплат|арендн|в\s+случае)).*$', '')
        # «… 840 000 рублей. Оплата производится ежемесячно …» — точку конца предложения забрало «руб.»: дальше другое предложение
        if ($m.Value.EndsWith('.') -and $flat.Substring($m.Index + $m.Length, [Math]::Min(3, $flat.Length - $m.Index - $m.Length)) -cmatch '^\s[А-ЯЁ]') { $a60 = '' }
        # «Цена договора за год составляет …», «Арендная плата в год составляет …» — годовая
        $perYear = (($a60 -match 'в\s+год|за\s+год|/\s*год|годов\w*\s+(?:арендн|плат)|ежегодн\w*(?!\s+(?:индекс|увелич|пересм|повыш))') -or ($near -match '(?:годов\w*\s+(?:арендн\w*\s+)?(?:плат|ставк)|плат\w*\s+за\s+(?:1\s+|один\s+)?(?:календарный\s+)?год\b|(?:плат\w*|цен\w*|стоимост\w*)(?:\s+\S+){0,2}?\s+(?:в|за)\s+(?:1\s+|один\s+)?(?:календарный\s+)?год(?![а-яё]))[^.;]{0,60}$')) -and ($a60 -notmatch 'месяц')
        $perMonth = ($a60 + ' ' + $near) -match 'месяц|ежемесячн'
        # посуточная плата («145 руб. в сутки за вагономесто») — помесячно её не посчитать
        $perDay = $a60 -match '(?:в|за)\s+(?:1\s+|одн\w*\s+)?сутки|/\s*сут|посуточн|(?:в|за)\s+(?:1\s+|один\s+)?день(?![а-яё])'
        $perQ = (($a60 -match '(?:за|в)\s+(?:1\s+|один\s+)?(?:календарн\w*\s+)?квартал|/\s*квартал|ежеквартальн\w*\s+(?:арендн|плат)') -or ($near -match '(?:квартальн\w*\s+(?:арендн\w*\s+)?плат|плат\w*\s+за\s+(?:1\s+|один\s+)?(?:календарн\w*\s+)?квартал)[^.;]{0,60}$')) -and ($a60 -notmatch 'месяц')
        $score = 0
        if ($before -match 'арендн\w*\s+плат|плат\w*\s+за\s+(?:аренд|пользован|помещени)|ставк|стоимост\w*\s+аренд|размер\w*\s+(?:арендн|плат)') { $score += 3 }
        if ($perMonth) { $score += 2 }
        # итог («Итого арендная плата …», «Общая арендная плата …») важнее платы за одно место / помещение; «… за весь срок / за 11 месяцев» — не месячная
        if ($near -match '(?:итого|всего|общ\w*\s+(?:сумм\w*|размер\w*|стоимост\w*)|общ\w*\s+(?:ежемесячн\w*\s+)?арендн)(?:(?!за\s+(?:весь|период|срок|\d))[^.;]){0,60}$') { $score += 1 }
        if ($near -match '(?:за|на)\s+(?:весь\s+(?:срок|период)|(?:[2-9]|\d{2,})\s*(?:\([^)]{0,30}\)\s*)?(?:месяц\w*|мес\.)|(?:период|срок)\s+(?:аренд|действ))[^.;\d]{0,40}$') { $score -= 3 }
        if ($perYear -or $perQ) { $score += 1 }
        # свой пункт договора: слова из предыдущего пункта («…в первый месяц 50 000 руб. 3.2. Арендная плата …») не в счёт
        $nS = [Math]::Max(0, $m.Index - 90)
        $nearO = $flat.Substring($nS, $m.Index - $nS)
        $bounds = [regex]::Matches($nearO, '(?:\.\s+(?=\d{1,2}\.\d)|;|\.\s+(?=[А-ЯЁ]))')
        $clause = $nearO
        if ($bounds.Count -gt 0) { $lb = $bounds[$bounds.Count - 1]; $clause = $nearO.Substring($lb.Index + $lb.Length) }
        $clause = $clause.ToLower()
        # коммунальные и т. п. — не плата, если только пункт не говорит, что арендная плата их включает
        $wO = $flat.Substring($bStart, $m.Index - $bStart)
        $wb = [regex]::Matches($wO, '(?:\.\s+(?=\d{1,2}\.\d)|;|\.\s+(?=[А-ЯЁ]))')
        $clauseW = $wO; if ($wb.Count -gt 0) { $xb = $wb[$wb.Count - 1]; $clauseW = $wO.Substring($xb.Index + $xb.Length) }
        $incl = $clauseW -match '(?:арендн\w*\s+плат\w*|плат\w*\s+за\s+(?:аренд|пользован))[^.;]{0,60}?(?:включа\w*|включ\w*\s+в\s+себя|с\s+учет\w*|с\s+учёт\w*|в\s+т\.?\s*ч\.?|в\s+том\s+числе)'
        if ($clause -match 'обеспечител|залог|гарантийн|депозит|штраф|пени|неустойк|переменн|госпошлин|задат' -or ($clause -match $BAD -and -not $incl)) { $score -= 10 }
        # раздел договора: «Арендная плата» и расчёт в приложении — да; «Ответственность» (штрафы, пени), обеспечительный платёж — нет
        $score += $MONEY_BONUS[(SectionAt $secs $m.Index).Kind]
        # арендные каникулы и льготный первый месяц — не обычная плата
        if ($clause -match 'каникул|льготн|перв\w*\s+(?:\d+\s+|\w+\s+)?месяц|скидк') { $score -= 6 }
        # ступенчатая плата: «с 01.01.2027 — 110 000 руб.»
        $from = ''
        $fm = [regex]::Match($clause, '(?:(?<![а-яё])с|начиная\s+с|в\s+период\s+с|за\s+период\s+с)\s+' + $DATE + '(?:\s*(?:г\.?|года)?\s*(?:по|до|-)\s*' + $DATE + ')?[^\d]{0,90}$', $opt)
        if ($fm.Success) { $from = ToDate $fm.Groups[1].Value $fm.Groups[2].Value $fm.Groups[3].Value }
        $vat = ''
        $tail = ($after + ' ' + $near)
        if ($tail -match 'в\s*т(?:ом)?\.?\s*ч(?:исле)?\.?\s*ндс|(?<!не\s)включа\w*\s+(?:в\s+себя\s+)?ндс|(?<!не\s)ндс\s+включ|(?<![а-яё])с\s+учет\w*\s+ндс|(?<![а-яё])с\s+учёт\w*\s+ндс|(?<![а-яё])с\s+ндс|(?<!не\s)ндс\s*\(?\s*\d{1,2}\s*%?\s*\)?\s*(?:в\s+(?:размере|сумме)\s+[\d\s,.]+(?:руб\w*\.?|₽)?\s*)?включ') { $vat = 'с НДС' }
        elseif ($tail -match $VAT_EX) { $vat = 'не облагается' }
        elseif ($tail -match 'не\s+включа\w*\s+(?:в\s+себя\s+)?ндс|кроме\s+того,?\s+ндс|плюс\s+ндс|сверх\s+(?:того\s+)?ндс|\+\s*ндс|ндс\s+(?:\S+\s+){0,2}?(?:сверх|дополнительн)|без\s+(?:учет\w*\s+|учёт\w*\s+)?ндс') { $vat = 'без НДС' }
        if ($perDay) { $score -= 10; $script:perDayRent = $true }
        $c = [pscustomobject]@{ M = $m; Val = $val; Score = $score; Year = $perYear; Vat = $vat; Words = $viaWords; From = $from; PerM2 = $perM2; Q = $perQ }
        [void]$totals.Add($c)
    }
    # ступенчатая плата: из нескольких сумм «с <даты>» берём действующую сейчас (самая поздняя дата не позже сегодняшней)
    $today = (Get-Date).ToString('yyyy-MM-dd')
    $step = ''
    foreach ($isRate in $true, $false) {
        $dated = @($totals | Where-Object { $_.PerM2 -eq $isRate -and $_.From -and $_.Score -ge 2 })
        if ($dated.Count -ge 2) {
            $cur = $null
            foreach ($c in $dated) { if ($c.From -le $today -and ($cur -eq $null -or $c.From -gt $cur.From)) { $cur = $c } }
            if ($cur -ne $null) { $cur.Score += 3; $step = 'ступенчатая плата: взята действующая с ' + $cur.From }
            foreach ($c in $dated) { if ($c.From -gt $today) { $c.Score -= 5 } }
        }
    }
    foreach ($c in $totals) {
        if ($c.PerM2) { if ($bestRate -eq $null -or $c.Score -gt $bestRate.Score) { $bestRate = $c } }
        else { if ($bestTotal -eq $null -or $c.Score -gt $bestTotal.Score) { $bestTotal = $c } }
    }
    if ($bestRate -ne $null -and $bestRate.Score -gt -5) {
        $r['Ставка'] = $bestRate.Val
        if ($bestRate.Year) { $r['Ставка'] = [Math]::Round($bestRate.Val / 12, 2); $r['Проверить'] = 'ставка в договоре за год — пересчитана в месяц' }
        if ($bestRate.Q) { $r['Ставка'] = [Math]::Round($bestRate.Val / 3, 2); $r['Проверить'] = 'ставка в договоре за квартал — пересчитана в месяц' }
        $r['ЦитатаСтавка'] = QuoteS $flat $bestRate.M $secs
        if ($bestRate.Vat -ne '') { $r['НДСставки'] = $bestRate.Vat }
    }
    if ($bestTotal -ne $null -and $bestTotal.Score -ge 2) {
        $r['ВМесяц'] = $bestTotal.Val
        if ($bestTotal.Year) { $r['ВМесяц'] = [Math]::Round($bestTotal.Val / 12, 2); $r['Проверить'] = 'плата в договоре за год — пересчитана в месяц' }
        if ($bestTotal.Q) { $r['ВМесяц'] = [Math]::Round($bestTotal.Val / 3, 2); $r['Проверить'] = 'плата в договоре за квартал — пересчитана в месяц' }
        $r['ЦитатаВМесяц'] = QuoteS $flat $bestTotal.M $secs
        if ($bestTotal.Vat -ne '') { $r['НДС'] = $bestTotal.Vat }
        if ($bestTotal.Words) { $r['Проверить'] = 'плата взята по сумме прописью (цифры распознаны иначе)' }
    }
    # плата только прописью, без цифр
    if (-not $r.Contains('ВМесяц') -and -not $r.Contains('Ставка')) {
        $m = [regex]::Match($flat, '(?:арендн\w*\s+плат\w*|плат\w*\s+за\s+(?:аренд|пользован))[^.;\d]{0,40}?(?:составля\w*|в\s+размере)\s+((?:[а-яё]+\s+){1,8}?)(?:рубл|руб\.)', $opt)
        if ($m.Success -and @('ответственность', 'обеспечение', 'реквизиты') -notcontains (SectionAt $secs $m.Index).Kind) {
            $v = WordsToNum $m.Groups[1].Value
            if ($v -ge 1000) {
                $a = $flat.Substring($m.Index + $m.Length, [Math]::Min(40, $flat.Length - $m.Index - $m.Length))
                if ($a -match 'в\s+год|за\s+год' -and $a -notmatch 'месяц') { $v = [Math]::Round($v / 12, 2) }
                $r['ВМесяц'] = $v; $r['ЦитатаВМесяц'] = QuoteS $flat $m $secs; $r['Проверить'] = 'плата указана только прописью — проверьте'
            }
        }
    }
    # плата в тысячах: «Арендная плата составляет 120 тыс. руб. в месяц»
    if (-not $r.Contains('ВМесяц') -and -not $r.Contains('Ставка')) {
        $m = [regex]::Match($flat, '(?:арендн\w*\s+плат\w*|плат\w*\s+за\s+(?:аренд|пользован))[^.;\d]{0,40}?(?:составля\w*|в\s+размере|[-:])\s+(\d{1,4}(?:[.,]\d{1,3})?)\s*тыс\w*\.?\s*(?:руб|₽|р\.)', $opt)
        if ($m.Success -and @('ответственность', 'обеспечение', 'реквизиты') -notcontains (SectionAt $secs $m.Index).Kind) {
            $v = (ToNum $m.Groups[1].Value) * 1000
            $a = $flat.Substring($m.Index + $m.Length, [Math]::Min(40, $flat.Length - $m.Index - $m.Length))
            if ($a -match 'в\s+год|за\s+год' -and $a -notmatch 'месяц') { $v = [Math]::Round($v / 12, 2) }
            $r['ВМесяц'] = $v; $r['ЦитатаВМесяц'] = QuoteS $flat $m $secs; $r['Проверить'] = 'плата указана в тысячах рублей — проверьте'
        }
    }
    if ($step -and -not $r.Contains('Проверить')) { $r['Проверить'] = $step }
    if (-not $r.Contains('НДС') -and $r.Contains('НДСставки')) { $r['НДС'] = $r['НДСставки'] }
    if (-not $r.Contains('НДС')) {
        if ($flat -match '(?i)ндс\s+не\s+облага|не\s+облага\w*\s+ндс|упрощенн\w*\s+систем|ндс\s+не\s+(?:начисля|предусм)|(?<![а-яё])усн(?![а-яё])|не\s+(?:является|являющ\w*)\s+плательщик\w*\s+ндс|освобожд\w*\s+от\s+(?:уплаты\s+)?ндс') { $r['НДС'] = 'не облагается' }
        elseif ($flat -match '(?i)в\s*т(?:ом)?\.?\s*ч(?:исле)?\.?\s*ндс|(?<!не\s)включа\w*\s+(?:в\s+себя\s+)?ндс|(?<!не\s)ндс\s+включ|(?<![а-яё])с\s+уч[её]т\w*\s+ндс|(?<!не\s)ндс\s*\(?\s*\d{1,2}\s*%?\s*\)?\s*(?:в\s+(?:размере|сумме)\s+[\d\s,.]+(?:руб\w*\.?|₽)?\s*)?включ') { $r['НДС'] = 'с НДС' }
    }
    # ставка НДС — самая частая в тексте («НДС 20%» в одном пункте и «22%» в трёх других — 22); поровну — по году договора (с 2026 г. 22%)
    $vatCnt = @{}
    foreach ($x in [regex]::Matches($flat, 'ндс\D{0,40}?(?<![\d,.])(\d{1,2})\s*%', $opt)) { $v = [int]$x.Groups[1].Value; if (@(0, 5, 7, 10, 18, 20, 22) -contains $v) { $vatCnt[$v] = 1 + [int]$vatCnt[$v] } }
    if ($vatCnt.Count -gt 0) {
        $new = $r['ДатаДоговора'] -and $r['ДатаДоговора'] -ge '2026-01-01'
        $bv = $null
        foreach ($k in $vatCnt.Keys) {
            if ($bv -eq $null -or $vatCnt[$k] -gt $vatCnt[$bv] -or ($vatCnt[$k] -eq $vatCnt[$bv] -and (($new -and $k -gt $bv) -or (-not $new -and $k -lt $bv)))) { $bv = $k }
        }
        $r['СтавкаНДС'] = $bv
    }

    # срок аренды — по приоритету: «срок аренды/действия … по <дата>», «действует до <дата>», «с <дата> по <дата>»,
    # «сроком на N месяцев» (от даты начала или договора); общий «срок … по <дата>» — последним (там бывают сроки оплаты)
    $srok = $null
    foreach ($pat in @(
            '(срок\w*\s+(?:аренды|действия|договора)(?:(?!\.\s+\d{1,2}\.\d|(?<!\d)\.\s+(?-i:[А-ЯЁ]))[^;]){0,200}?)(?<![а-яё])(?:по|до)\s*' + $DATE,
            '(действ(?!овавш|овал)\w*[^;.]{0,60}?)(?<![а-яё])(?:по|до)\s+' + $DATE,
            '((?<![а-яё])с\s+' + $DATE + '\s*(?:г\.?|года)?\s*)(?:по|до)\s+' + $DATE,
            # «Срок аренды: 01.03.2026 - 28.02.2027»
            '(срок\w*\s+(?:аренды|действия(?:\s+договора)?|договора)\s*(?:[:\-]|составляет|устанавливается)?\s*(?:с\s+)?)' + $DATE + '\s*(?:г\.?|года)?\s*-\s*' + $DATE)) {
        foreach ($m in [regex]::Matches($flat, $pat, $opt)) {
            # срок аренды не берём из разделов об оплате, ответственности, обязанностях, обеспечении
            if ($NO_TERM -contains (SectionAt $secs $m.Index).Kind) { continue }
            # срок действия доверенности — не срок договора
            if (($flat.Substring([Math]::Max(0, $m.Index - 80), [Math]::Min(80, $m.Index)) + $m.Groups[1].Value) -match 'доверенн') { continue }
            $srok = $m; break
        }
        if ($srok -ne $null) { break }
    }
    if ($srok -ne $null) {
        $g = $srok.Groups
        if ($g.Count -ge 8) {
            $r['ДатаНачала'] = ToDate $g[2].Value $g[3].Value $g[4].Value
            $r['СрокДо'] = ToDate $g[5].Value $g[6].Value $g[7].Value
        } else {
            $r['СрокДо'] = ToDate $g[2].Value $g[3].Value $g[4].Value
            # «Срок аренды с 01.04.2025 по 31.12.2025» — дата начала тоже
            # «… вступает в силу с 01.06.2026 и действует до …» — дата начала перед «действует»
            $s0 = [regex]::Match($flat.Substring([Math]::Max(0, $srok.Index - 40), [Math]::Min(40, $srok.Index)) + $g[1].Value, '(?<![а-яё])с\s*' + $DATE + '\s*(?:г\.?|года)?\s*(?:и\s+действ\w*\s*)?$', $opt)
            if ($s0.Success) { $r['ДатаНачала'] = ToDate $s0.Groups[1].Value $s0.Groups[2].Value $s0.Groups[3].Value }
        }
        $r['ЦитатаСрок'] = QuoteS $flat $srok $secs
    }
    if (-not $r['СрокДо']) {
        $m = $null
        # «сроком на 11 месяцев», «Срок действия договора: 2 года», «Срок - 11 месяцев», «Срок аренды: 11 мес.», «Срок аренды устанавливается на …»,
        # «Срок аренды исчисляется с даты подписания Акта и составляет 11 месяцев», «Договор … действует 11 месяцев»; «Гарантийный срок: 12 месяцев» — нет
        foreach ($x in [regex]::Matches($flat, '(?:сроком\s+на|на\s+срок|заключ\w*\s+на|действ\w*\s+в\s+течени\w*|(?<=договор[^.;]{0,80})действ\w*|срок\w*\s+(?:аренды|субаренды|найма|действия(?:\s+(?:настоящего\s+)?договора)?|договора)(?:[^.;\d]{0,80}?(?:составля\w*|устанавлива\w*(?:\s+на)?|определ\w*\s+на|-|:))?|(?<![а-яё])(?<!гарантийн\w{0,4}\s)срок\s*[-:])(?:\s*(\d{1,3})|\s+((?:один|два|две|три|четыре|пять|шесть|семь|восемь|девять|десять|одиннадцать|двенадцать|пятнадцать|двадцать|тридцать|сорок)(?:\s+(?:один|два|три|четыре|пять|шесть|семь|восемь|девять))?))\s*(?:\([^)]{0,40}\)\s*)?(?:календарн\w*\s+)?(месяц|мес(?![а-яё])|год|лет)', $opt)) {
            if ($NO_TERM -notcontains (SectionAt $secs $x.Index).Kind) { $m = $x; break }
        }
        if ($m -ne $null) {
            if ($m.Groups[1].Success) { $n = [int]$m.Groups[1].Value } else { $n = [int](WordsToNum $m.Groups[2].Value) }
            if ($m.Groups[3].Value.ToLower() -notlike 'мес*') { $n = $n * 12 }
            $r['СрокМесяцев'] = $n
            if (-not $r['ДатаНачала']) {
                $s0 = [regex]::Match($flat.Substring($m.Index + $m.Length), '^[^.;]{0,40}?(?<![а-яё])с\s+' + $DATE, $opt)
                if ($s0.Success) { $r['ДатаНачала'] = ToDate $s0.Groups[1].Value $s0.Groups[2].Value $s0.Groups[3].Value }
            }
            $from = $r['ДатаНачала']; if (-not $from) { $from = $r['ДатаДоговора'] }
            if ($from) { $r['СрокДо'] = ([datetime]::ParseExact($from, 'yyyy-MM-dd', $null)).AddMonths($n).AddDays(-1).ToString('yyyy-MM-dd') }
            $r['ЦитатаСрок'] = Quote $flat $m
        }
    }
    if (-not $r['СрокДо']) {
        foreach ($m in [regex]::Matches($flat, 'срок\w*(.{0,200}?)(?<![а-яё])(?:по|до)\s+' + $DATE, $opt)) {
            # не срок оплаты и не срок поставки
            if ($m.Groups[1].Value -match 'оплат|плат[её]ж|внесени|перечисл|постав|отгруз|уведом') { continue }
            if ($NO_TERM -contains (SectionAt $secs $m.Index).Kind) { continue }
            $r['СрокДо'] = ToDate $m.Groups[2].Value $m.Groups[3].Value $m.Groups[4].Value; $r['ЦитатаСрок'] = Quote $flat $m
            break
        }
    }
    # «… считается возобновленным (продленным) на неопределенный срок» (ст. 621 ГК) — не бессрочный договор, а продление
    if ($flat -match '(?i)(?<!(?:возобнов|продл)\w*[^.;]{0,60})неопредел\w*\s+срок') { $r['Бессрочный'] = 1 }
    if ($flat -match '(?i)пролонгир|автоматически\s+продл|считается\s+продл\w*|продлевается\s+на\s+(?:тот\s+же|такой\s+же|каждый|следующ|аналогичн|один|1)|возобнов\w*\s+на\s+(?:тех\s+же|неопредел)|автоматическ\w*\s+(?:продл|пролонг)') { $r['Пролонгация'] = 1 }

    # индексация, %
    # «увеличить размер арендной платы … не более чем на 7 %», «плата может быть изменена … на 4 %», «пересматривается … на 10 %»; процент НДС — не индексация
    foreach ($m in [regex]::Matches($flat, '(?:индекс(?:ац|ир)\w*|увеличива\w*\s+(?:арендн\w*\s+)?плат\w*|повыш\w*\s+(?:арендн\w*\s+)?плат\w*|(?:увелич|повыс)\w*\s+(?:размер\w*\s+)?(?:арендн\w*\s+)?плат\w*|плат\w*\s+(?:\S+\s+){0,3}?(?:увелич|повыш|измен|пересматр)\w*)(?:(?!\.\s+\d{1,2}\.\d|(?<!\d)\.\s+(?-i:[А-ЯЁ])|ндс)[^%;]){0,150}?(?<![\d.,])(\d{1,2}(?:[.,]\d{1,2})?)\s*(?:\([^)]{0,30}\)\s*)?(?:%|процент)', $opt)) {
        if (@('ответственность', 'реквизиты', 'обеспечение') -contains (SectionAt $secs $m.Index).Kind) { continue }
        $r['Индексация'] = ToNum $m.Groups[1].Value; $r['ЦитатаИндексация'] = QuoteS $flat $m $secs
        break
    }

    # площадь, которая лучше всего сходится с «плата ÷ ставка» (если в тексте несколько площадей)
    if ($r['ВМесяц'] -gt 0 -and $r['Ставка'] -gt 0 -and $areas.Count -gt 0) {
        $target = $r['ВМесяц'] / $r['Ставка']
        $found = $false
        foreach ($k in 1.0, 1.2, 1.22, (1 / 1.2), (1 / 1.22)) {
            foreach ($a in $areas) {
                if (-not $found -and [Math]::Abs($a.Val * $k - $target) -le $target * 0.02) { $r['Площадь'] = $a.Val; $r['ЦитатаПлощадь'] = Quote $flat $a.M; $found = $true }
            }
        }
    }
    if ($script:perDayRent -and -not $r.Contains('ВМесяц')) { $r['Проверить'] = 'плата посуточная (за сутки) — месячную сумму посчитайте по факту' }
    # плата не сходится с «площадь × ставка» (или не найдена): ищем среди сумм ту, что сходится (в т.ч. если ставка в договоре за год,
    # а «в год» распознавание испортило) — она и есть месячная плата
    $rescue = $null
    if ($r['Площадь'] -gt 0 -and $r['Ставка'] -gt 0) {
        $calc0 = $r['Площадь'] * $r['Ставка']
        $fits = { param($v, $c) foreach ($k in 1.0, 1.2, 1.22, (1 / 1.2), (1 / 1.22)) { if ([Math]::Abs($c * $k - $v) -le $v * 0.02) { return $true } }; return $false }
        if (-not ($r['ВМесяц'] -gt 0 -and (& $fits $r['ВМесяц'] $calc0))) {
            foreach ($c in $totals) {
                if ($c.PerM2 -or $c.Score -lt -2) { continue }
                if (& $fits $c.Val $calc0) { $rescue = $c; break }
                if (& $fits $c.Val ($calc0 / 12)) { $rescue = $c; $r['Ставка'] = [Math]::Round($r['Ставка'] / 12, 2); break }
            }
            if ($rescue -ne $null) {
                $r['ВМесяц'] = $rescue.Val; $r['ЦитатаВМесяц'] = QuoteS $flat $rescue.M $secs
                if ($rescue.Vat -ne '') { $r['НДС'] = $rescue.Vat }
                $r['Проверить'] = 'плата выбрана по совпадению с площадью × ставкой — проверьте цитату'
            }
        }
    }
    # пары «площадь × ставка = плата»: суммы, которые сходятся с какой-то площадью и ставкой из текста.
    # Два помещения с разными ставками («помещение № 1 … 3733 руб./м² в год … 866 678 руб.; помещение № 2 … 1866 руб./м² … 43 990 руб.»),
    # помещение и навес — складываем; одна пара, а выбранные площадь / плата с ней не сходятся — берём пару
    $pairs = New-Object Collections.ArrayList
    $usedA = @{}; $usedT = @{}
    foreach ($c in $totals) {
        if ($c.PerM2 -or $c.Score -lt 2 -or $c.From -or $c.Year -or $c.Q -or $usedT.ContainsKey([string]$c.Val)) { continue }
        $hit = $null
        foreach ($rr in $totals) {
            if (-not $rr.PerM2 -or $rr.Score -lt -2) { continue }
            $rm = $rr.Val; if ($rr.Year) { $rm = $rr.Val / 12 } elseif ($rr.Q) { $rm = $rr.Val / 3 }
            foreach ($a in $areas) {
                if ($hit -ne $null -or $a.Kind -eq 'здание' -or $a.Score -lt 0 -or $usedA.ContainsKey([string]$a.Val)) { continue }
                foreach ($k in 1.0, 1.2, 1.22, (1 / 1.2), (1 / 1.22)) {
                    if ($hit -eq $null -and [Math]::Abs($a.Val * $rm * $k - $c.Val) -le $c.Val * 0.01) { $hit = [pscustomobject]@{ A = $a; T = $c; R = $rr; Rm = $rm } }
                }
            }
        }
        if ($hit -ne $null) { [void]$pairs.Add($hit); $usedA[[string]$hit.A.Val] = 1; $usedT[[string]$c.Val] = 1 }
    }
    if ($pairs.Count -ge 2) {
        $sa = 0.0; $st = 0.0; $parts = @()
        foreach ($pp in $pairs) { $sa += $pp.A.Val; $st += $pp.T.Val; $parts += ((Fmt $pp.A.Val) + ' м² × ' + (Fmt ([Math]::Round($pp.Rm, 2))) + ' = ' + (Fmt $pp.T.Val)) }
        $r['Площадь'] = [Math]::Round($sa, 2); $r['ВМесяц'] = [Math]::Round($st, 2); $r['Ставка'] = [Math]::Round($st / $sa, 2)
        $r['ЦитатаПлощадь'] = 'несколько помещений: ' + ($parts -join '; ')
        $r['ЦитатаВМесяц'] = $r['ЦитатаПлощадь']
        if ($pairs[0].T.Vat -ne '') { $r['НДС'] = $pairs[0].T.Vat }
        $r['Проверить'] = 'несколько помещений с разной ставкой — площадь и плата сложены, ставка средняя: ' + ($parts -join '; ')
    }
    elseif ($pairs.Count -eq 1) {
        $pp = $pairs[0]
        $ok1 = $r['Площадь'] -gt 0 -and $r['Ставка'] -gt 0 -and $r['ВМесяц'] -gt 0 -and [Math]::Abs($r['Площадь'] * $r['Ставка'] - $r['ВМесяц']) -le $r['ВМесяц'] * 0.05
        # «4 м² × 250 = 1 000» сходится, но это мусор, а пара «941,5 м² × 250 = 235 375» — настоящая плата
        if (-not $ok1 -or $pp.T.Val -gt $r['ВМесяц'] * 5) {
            $r['Площадь'] = $pp.A.Val; $r['ЦитатаПлощадь'] = QuoteS $flat $pp.A.M $secs
            $r['ВМесяц'] = $pp.T.Val; $r['ЦитатаВМесяц'] = QuoteS $flat $pp.T.M $secs
            $r['Ставка'] = [Math]::Round($pp.Rm, 2); $r['ЦитатаСтавка'] = QuoteS $flat $pp.R.M $secs
            if ($pp.T.Vat -ne '') { $r['НДС'] = $pp.T.Vat }
            $r['Проверить'] = 'площадь, ставка и плата выбраны по совпадению «площадь × ставка = плата» — проверьте цитаты'
        }
    }
    # вид объекта аренды — по первому упоминанию в заголовке и предмете договора: отапливаемое помещение, неотапливаемое
    # (навес, холодный склад), земельный участок (площадка с твёрдым покрытием, стоянка, вагономесто)
    $r['ВидОбъекта'] = ObjKind ($flat.Substring(0, [Math]::Min(1500, $flat.Length)))
    # несколько помещений с разной ставкой — части по отдельности: «площадь|плата|вид;…» (вид — по словам рядом с площадью)
    if ($pairs.Count -ge 2) {
        $pp2 = @()
        foreach ($pp in $pairs) {
            $a0 = [Math]::Max(0, $pp.A.M.Index - 120)
            $ctx = $flat.Substring($a0, $pp.A.M.Index + $pp.A.M.Length - $a0)
            $pp2 += ('' + $pp.A.Val + '|' + $pp.T.Val + '|' + (ObjKind $ctx 'last'))
        }
        $r['ЧастиАренды'] = $pp2 -join ';'
    }
    # площадь должна сходиться с платой: меньше 30 руб. за м² в месяц не бывает — значит взята площадь здания / участка или ошибка OCR
    # (кроме аренды земельного участка: там и 2 руб./м² в месяц — норма)
    # открытая площадка, навес, вагономесто — там и 15 руб./м² в месяц бывает; площадь, сошедшаяся со ставкой, не отбрасываем
    $openArea = $flat.Substring(0, [Math]::Min(1500, $flat.Length)) -match '(?i)площадк\w*\s+с\s+тверд|открыт\w*\s+площадк|навес|вагоном|стоянк|парковк'
    $agree = $r['Ставка'] -gt 0 -and $r['Площадь'] -gt 0 -and $r['ВМесяц'] -gt 0 -and [Math]::Abs($r['Площадь'] * $r['Ставка'] - $r['ВМесяц']) -le $r['ВМесяц'] * 0.05
    if (-not $isLand -and -not $openArea -and -not $agree -and $r['Площадь'] -gt 0 -and $r['ВМесяц'] -gt 0 -and $r['ВМесяц'] / $r['Площадь'] -lt 30) {
        $was = $r['Площадь']; $alt = $null
        foreach ($a in $areas) {
            $rate = $r['ВМесяц'] / $a.Val
            if ($a.Kind -ne 'здание' -and $a.Score -ge 0 -and $rate -ge 30 -and $rate -le 10000 -and ($alt -eq $null -or $a.Score -gt $alt.Score)) { $alt = $a }
        }
        if ($alt -ne $null) { $r['Площадь'] = $alt.Val; $r['ЦитатаПлощадь'] = Quote $flat $alt.M }
        else { $r['Площадь'] = 0; $r['ЦитатаПлощадь'] = '' }
        $r['Проверить'] = 'площадь ' + $was + ' м² не сходится с платой ' + $r['ВМесяц'] + ' (меньше 30 руб./м²) — отброшена'
    }
    # очень большая площадь без итога — показать на проверку
    if ($r['Площадь'] -gt 5000 -and -not $r.Contains('Проверить')) { $r['Проверить'] = 'очень большая площадь ' + $r['Площадь'] + ' м² — проверьте цитату' }
    # плата против площадь × ставка
    if ($r['Площадь'] -gt 0 -and $r['Ставка'] -gt 0 -and $r['ВМесяц'] -gt 0) {
        $calc = $r['Площадь'] * $r['Ставка']
        # ставка и плата могут быть указаны одна с НДС, другая без — тогда разница ровно на ставку НДС
        $ok = $false
        foreach ($k in 1.0, 1.2, 1.22, (1 / 1.2), (1 / 1.22)) { if ([Math]::Abs($calc * $k - $r['ВМесяц']) -le $r['ВМесяц'] * 0.05) { $ok = $true } }
        if (-not $ok) {
            $r['Проверить'] = 'плата ' + $r['ВМесяц'] + ' не равна площадь × ставка = ' + [Math]::Round($calc, 2)
        }
    }

    # ---- аренда: обеспечительный платёж, число месяца для оплаты, назначение помещения ----
    $m = [regex]::Match($flat, '(?:обеспечительн\w*|гарантийн\w*)\s+(?:платеж\w*|плат[её]ж\w*|взнос\w*|депозит\w*|сумм\w*)(?:(?!\.\s+\d{1,2}\.\s*(?:\d|(?-i:[А-ЯЁ]))|(?<!\d)\.\s+(?-i:[А-ЯЁ]))[^;]){0,160}?(?<![\d.,])' + $MONEY, $opt)
    if ($m.Success) {
        $r['Обеспечительный'] = (Checked $flat $m 1)[0]; $r['ЦитатаОбеспечительный'] = Quote $flat $m
        # несколько помещений: обеспечительный по каждому («866 678 руб. за помещение № 1 … 43 990 руб. за помещение № 2») — складываем
        if ($pairs.Count -ge 2 -and $r['Обеспечительный'] -gt 0) {
            $pv = @(); foreach ($pp in $pairs) { $pv += [double]$pp.T.Val }
            if ($pv -contains [double]$r['Обеспечительный']) {
                $win = $flat.Substring($m.Index, [Math]::Min(700, $flat.Length - $m.Index))
                $found = @(); foreach ($x in [regex]::Matches($win, $NUM)) { $v = ToNum $x.Value; if ($v -ne $null) { $found += [double]$v } }
                $sum = 0.0; $all = $true; foreach ($v in $pv) { if ($found -contains $v) { $sum += $v } else { $all = $false } }
                if ($all) { $r['Обеспечительный'] = $sum; $r['ЦитатаОбеспечительный'] = 'сумма по помещениям: ' + (($pv | ForEach-Object { Fmt $_ }) -join ' + ') }
            }
        }
    }
    # «равен арендной плате за 1 (один) месяц», «в размере месячной арендной платы», «100% месячной …»; «в размере арендной платы за два месяца»
    elseif ($flat -match '(?i)обеспечительн\w*\s+плат[её]ж\w*[^.]{0,80}(?:в\s+размере|равн\w*|равен)\s+(?:(?:одн\w+|1)\s+(?:месячн|ежемесячн)|100\s*%\s*(?:от\s+)?(?:размера\s+)?(?:месячн|ежемесячн)|месячн\w*\s+(?:арендн|плат)|(?:арендн\w*\s+)?плат\w*\s+за\s+(?:1|один|одн\w+)\s*(?:\([^)]{0,15}\)\s*)?(?:календарн\w*\s+)?месяц)') { $r['Обеспечительный'] = -1 }
    elseif ($r['ВМесяц'] -gt 0 -and $flat -match '(?i)обеспечительн\w*\s+плат[её]ж\w*[^.]{0,80}(?:в\s+размере|равн\w*|равен)\s+(?:(двух|тр[её]х|2|3)(?:-?х)?\s*(?:\([^)]{0,15}\)\s*)?(?:месячн|ежемесячн)|(?:арендн\w*\s+)?плат\w*\s+за\s+(два|три|2|3)\s*(?:\([^)]{0,15}\)\s*)?(?:календарн\w*\s+)?месяц)') {
        $k = 2; if (($matches[1] + $matches[2]) -match '^(?:тр|3)') { $k = 3 }
        $r['Обеспечительный'] = [Math]::Round($k * $r['ВМесяц'], 2); $r['ЦитатаОбеспечительный'] = 'равен ' + $k + ' месячным платам'
    }
    $payDay = $null
    # «Арендная плата / Оплата / Плата вносится / плату … до 10-го (15-ого) числа»
    foreach ($m in [regex]::Matches($flat, '(?:арендн\w*\s+плат\w*|оплат\w*|оплач\w*|плат[её]ж\w*|(?<![а-яё])плат[аыу](?![а-яё]))(?:[^.;]|\.(?!\s*\d{1,2}\.\d|\s+(?-i:[А-ЯЁ]))){0,120}?(?:до|не\s+позднее|по)\s+(\d{1,2})\s*(?:-?о?го|-?е|\([^)]{0,20}\))?\s*(?:числ[ао]|дня|календарн\w*\s+дня)', $opt)) {
        $d = [int]$m.Groups[1].Value
        if ($d -lt 1 -or $d -gt 31) { continue }
        $k = (SectionAt $secs $m.Index).Kind
        if (@('ответственность', 'реквизиты', 'обеспечение') -contains $k) { continue }
        if ($payDay -eq $null -or $k -eq 'плата') { $payDay = $d }
        if ($k -eq 'плата') { break }
    }
    if ($payDay -ne $null) { $r['ДеньОплаты'] = $payDay }
    if ($flat -match '(?i)(?:авансом|предоплат\w*|вперед|вперёд|за\s+текущий\s+месяц|числ[ао]\s+(?:текущего|оплачиваемого)\s+(?:календарного\s+)?месяца|месяца,?\s+предшествующ\w*|(?:числ[ао]|дн[яе])\s+(?:текущего|оплачиваемого|предыдущего|предшествующего)\s+(?:календарного\s+)?месяца|месяц\w*,?\s+за\s+который\s+(?:производится|вносится|осуществляется))') { $r['ОплатаВперед'] = 1 }
    $m = [regex]::Match($flat, '(?:для\s+(?:использования|размещения)\s+(?:его\s+)?(?:под|в\s+качестве)?|под\s+(?:размещение|использование)|целевое\s+назначение\s*:?|для\s+целей|(?<=(?:кв\.?\s*м|м2|м²)\.?,?\s{1,3})под|в\s+целях\s+(?:использования|размещения)\s+(?:под\s+|в\s+качестве\s+)?|цел\w*\s+использования\s*:|предоставля\w*\s+(?:\S+\s+)?под\s+(?!охран))\s*([^.,;()]{3,50})', $opt)
    if ($m.Success) { $r['Назначение'] = $m.Groups[1].Value.Trim() }

    # ---- спецификация к договору поставки: номер, дата, срок поставки, сумма, предоплата ----
    $m = [regex]::Match($flat, 'спецификац\w*(?:\s+на\s+поставку(?:\s+товара)?|\s*\((?:заявк\w*|заказ\w*)\))?\s*(?:№|(?:N|No\.?)(?=\s*\d))\s*([\w\-/.]+)', $opt)
    if ($m.Success) {
        $r['НомерСпецификации'] = $m.Groups[1].Value.TrimEnd('.')
        $near = $flat.Substring($m.Index, [Math]::Min(200, $flat.Length - $m.Index))
        # дата спецификации, а не договора: «… к договору поставки № 12-2025 от 15.01.2025 …» убираем
        $near = [regex]::Replace($near, '(?:к|по)\s+договор\w*[^№]{0,40}№\s*[\w\-/.]+\s*(?:от\s*)?(?:[«"]?\d{1,2}[»"]?\s*(?:[./\-]|\s)\s*(?:' + $MONTH.Substring(1) + '\.?\s*(?:[./\-]|\s)\s*\d{4})?', ' ', $opt)
        $d = [regex]::Match($near, $DATE, $opt)
        if ($d.Success) { $r['ДатаСпецификации'] = ToDate $d.Groups[1].Value $d.Groups[2].Value $d.Groups[3].Value }
    }
    if (-not $r['ДатаСпецификации']) {
        # спецификация без номера: «Приложение № 2 к договору … СПЕЦИФИКАЦИЯ от 20.11.2026»
        $d = [regex]::Match($flat, 'спецификац\w*\s*(?:№\s*[\w\-/.]+\s*)?(?:(?:к|по)\s+договор\w*[^№]{0,40}№\s*[\w\-/.]+\s*от\s*[«"]?\d{1,2}[»"]?\s*(?:[./\-]|\s)\s*(?:' + $MONTH.Substring(1) + '\.?\s*(?:[./\-]|\s)\s*\d{4}\s*(?:г\.?|года)?\s*)?от\s*' + $DATE, $opt)
        if ($d.Success) { $r['ДатаСпецификации'] = ToDate $d.Groups[1].Value $d.Groups[2].Value $d.Groups[3].Value }
    }
    # для сроков: строки таблицы разделены «;» (поиск не перескакивает со строки на строку таблицы), числительные словами -> цифры
    $flatKeep = $flat
    $tl = @($text -split "\r?\n"); $sb = New-Object Text.StringBuilder
    for ($i = 0; $i -lt $tl.Count; $i++) {
        if ($i -gt 0) { if ($tl[$i] -match ' \| ' -and $tl[$i - 1] -match ' \| ') { [void]$sb.Append(" ;`n") } else { [void]$sb.Append("`n") } }
        [void]$sb.Append($tl[$i])
    }
    $flat = TermWords (Normalize ($sb.ToString() -replace ' \| ', ' '))
    # ---- СРОК ПОСТАВКИ (не путать со сроком оплаты) ----
    # промежуток между «срок поставки» и значением: без конца предложения («. Оплата…»), точки внутри («шт.», «руб.») допустимы;
    # совпадение не берём, если в промежутке говорится об оплате, и если дни банковские (это всегда срок оплаты)
    $POST = '(?:(?:дата|период)\s+(?:поставки|отгрузки)|срок\w*\s+(?:поставки|отгрузки|изготовления|исполнения\s+заказа|передачи\s+товара)|(?<!стоимост\w{0,4}\s)постав\w*\s+(?:товара\s+|продукции\s+)?(?:осуществля\w*|производ\w*|выполня\w*)|отгруз\w*\s+(?:товара\s+|продукции\s+)?(?:осуществля\w*|производ\w*)|товар\w*\s+(?:должен\s+быть\s+|будет\s+)?(?:поставлен|отгружен|передан)\w*|обязу\w*\s+(?:поставить|отгрузить|передать)|поставить\s+(?:товар|продукци)|(?<!после\s)(?<!факту\s)(?<!момента\s)(?<!даты\s)(?<!дня\s)(?<!мере\s)поставк[аи](?:\s+товара|\s+продукции)?\s*(?:[-:]\s*)?(?=в\s+течени|не\s+позднее|через|в\s+срок\s+(?:до|не\s+позднее)|до\s+[«"]?\d)|(?:товар\w*|поставщик\w*)\s+(?:поставля|отгружа)\w*\s+(?:[^\s,.;]+\s+){0,4}?(?=в\s+течени|не\s+позднее|через|в\s+срок\s+(?:до|не\s+позднее)|до\s+[«"]?\d))'
    $GAP = '((?:(?!(?<!т\.\s?ч)\.\s+(?-i:[А-ЯЁ]))[^;]){0,220}?)'   # «в т.ч. НДС» — не конец предложения
    $PAYWORDS = 'оплат|плат[её]ж|расч[её]т|перечисл|аванс|счет|счёт'
    $MONTHS = @('январ', 'феврал', 'март', 'апрел', 'ма', 'июн', 'июл', 'август', 'сентябр', 'октябр', 'ноябр', 'декабр')
    # 1) до конкретной даты
    foreach ($m in [regex]::Matches($flat, $POST + $GAP + '(?:(?:до|не\s+позднее|по|в\s+срок\s+до)\s+|(?<=(?:поставки|отгрузки|товара|продукции)\s*[:\-]?\s*))' + $DATE, $opt)) {
        if ($m.Groups[1].Value -match $PAYWORDS) { continue }
        $r['СрокПоставкиДо'] = ToDate $m.Groups[2].Value $m.Groups[3].Value $m.Groups[4].Value
        $r['ЦитатаСрокПоставки'] = Quote $flat $m
        # несколько партий в одном предложении / графике («партия 1 - до 10.12.2026, партия 2 - до 25.12.2026») — самая поздняя дата
        $more = $flat.Substring($m.Index + $m.Length, [Math]::Min(200, $flat.Length - $m.Index - $m.Length))
        $stop = [regex]::Match($more, '\.\s+(?-i:[А-ЯЁ])|;|гарант|действ|' + $PAYWORDS, $opt); if ($stop.Success) { $more = $more.Substring(0, $stop.Index) }
        foreach ($x in [regex]::Matches($more, '(?:до|не\s+позднее|по)\s+' + $DATE, $opt)) { $d2 = ToDate $x.Groups[1].Value $x.Groups[2].Value $x.Groups[3].Value; if ($d2 -gt $r['СрокПоставкиДо']) { $r['СрокПоставкиДо'] = $d2 } }
        break
    }
    # 2) месяц или квартал: «декабрь 2026», «IV квартал 2026 г.» — конец месяца / квартала
    if (-not $r['СрокПоставкиДо']) {
        foreach ($m in [regex]::Matches($flat, $POST + $GAP + '(?:(январ\w*|феврал\w*|март\w*|апрел\w*|ма[йя]\w*|июн\w*|июл\w*|август\w*|сентябр\w*|октябр\w*|ноябр\w*|декабр\w*)|(I{1,3}V?|IV|[1-4])\s*(?:-?й\s*)?квартал\w*)\s*(\d{4})', $opt)) {
            if ($m.Groups[1].Value -match $PAYWORDS) { continue }
            # «… от 12 мая 2026» — это дата, а не месяц поставки
            if ($m.Groups[2].Value -and $m.Groups[1].Value -match '\d\s*$') { continue }
            $y = [int]$m.Groups[4].Value
            if ($m.Groups[2].Success -and $m.Groups[2].Value -ne '') {
                $low = $m.Groups[2].Value.ToLower(); $mm = 0
                for ($i = 0; $i -lt 12; $i++) { if ($low.StartsWith($MONTHS[$i]) -and -not ($i -eq 4 -and $low.StartsWith('мар'))) { $mm = $i + 1; break } }
                if ($mm -eq 0) { continue }
            } else {
                $q = $m.Groups[3].Value.ToUpper(); $qn = @{ 'I' = 1; 'II' = 2; 'III' = 3; 'IV' = 4; '1' = 1; '2' = 2; '3' = 3; '4' = 4 }[$q]
                if ($qn -eq $null) { continue }
                $mm = $qn * 3
            }
            # период «декабрь 2026 г. - январь 2027 г.», «III - IV квартал 2027 г.» — конец периода
            $x = [regex]::Match($flat.Substring($m.Index + $m.Length, [Math]::Min(60, $flat.Length - $m.Index - $m.Length)), '^\s*(?:г\.?|года)?\s*(?:-|по|до)\s*(?:(январ\w*|феврал\w*|март\w*|апрел\w*|ма[йя]\w*|июн\w*|июл\w*|август\w*|сентябр\w*|октябр\w*|ноябр\w*|декабр\w*)|(I{1,3}V?|IV|[1-4])\s*(?:-?й\s*)?квартал\w*)\s*(\d{4})', $opt)
            if ($x.Success) {
                $m2 = 0
                if ($x.Groups[1].Success -and $x.Groups[1].Value -ne '') {
                    $low = $x.Groups[1].Value.ToLower()
                    for ($i = 0; $i -lt 12; $i++) { if ($low.StartsWith($MONTHS[$i]) -and -not ($i -eq 4 -and $low.StartsWith('мар'))) { $m2 = $i + 1; break } }
                } else { $q2 = @{ 'I' = 3; 'II' = 6; 'III' = 9; 'IV' = 12; '1' = 3; '2' = 6; '3' = 9; '4' = 12 }[$x.Groups[2].Value.ToUpper()]; if ($q2) { $m2 = $q2 } }
                if ($m2 -gt 0) { $y = [int]$x.Groups[3].Value; $mm = $m2 }
            }
            $r['СрокПоставкиДо'] = (Get-Date -Year $y -Month $mm -Day 1).AddMonths(1).AddDays(-1).ToString('yyyy-MM-dd')
            $r['ЦитатаСрокПоставки'] = Quote $flat $m
            break
        }
    }
    # «до конца 2026 года», «в течение 2027 г.» — 31 декабря
    if (-not $r['СрокПоставкиДо']) {
        foreach ($m in [regex]::Matches($flat, $POST + $GAP + '(?:(?:до\s+)?(?:конца|окончания)|в\s+течение)\s+(\d{4})\s*(?:г\b\.?|год)', $opt)) {
            if ($m.Groups[1].Value -match $PAYWORDS) { continue }
            $r['СрокПоставкиДо'] = $m.Groups[2].Value + '-12-31'
            $r['ЦитатаСрокПоставки'] = Quote $flat $m
            break
        }
    }
    # 3) N дней / недель / месяцев: «30 к.д.», «20 раб. дн.», «45 (сорока пяти) календарных дней», «2 месяца»
    foreach ($m in [regex]::Matches($flat, $POST + $GAP + '(\d{1,3})\)?(?:\s*-?\s*(?:х|ти|ми|и|ух|ех|ёх)\b)?\s*(?:\([^)]{0,40}\)\s*)?(рабоч\w*|раб\.?|р\.|календарн\w*|кал\.?|к\.|банковск\w*|банк\.?)?\s*(дн\w*|день|д\.|недел\w*|месяц\w*|мес\.)', $opt)) {
        if ($m.Groups[1].Value -match $PAYWORDS) { continue }
        if ($m.Groups[1].Value -match '(?:^|\s)за\s*$') { continue }   # «не менее чем за 2 рабочих дня» — заранее, не срок поставки
        $t = $m.Groups[3].Value.ToLower(); $u = $m.Groups[4].Value.ToLower()
        if ($t.StartsWith('банк')) { continue }
        $n = [int]$m.Groups[2].Value
        if ($u.StartsWith('недел')) { $n = $n * 7; $r['ТипДней'] = 'календарных' }
        elseif ($u.StartsWith('мес')) { $n = $n * 30; $r['ТипДней'] = 'календарных' }
        elseif ($t.StartsWith('р')) { $r['ТипДней'] = 'рабочих' }
        else { $r['ТипДней'] = 'календарных' }
        $r['СрокДней'] = $n
        # от какого события: только в этом же предложении и только «с момента / с даты / после …»
        $tail = $flat.Substring($m.Index + $m.Length, [Math]::Min(150, $flat.Length - $m.Index - $m.Length))
        $cut = [regex]::Match($tail, '\.\s+[а-яё]?[А-ЯЁ]|\.\s+\d{1,2}\.|;'); if ($cut.Success) { $tail = $tail.Substring(0, $cut.Index) }
        $tail = $tail.ToLower()
        $r['ОтМомента'] = ''
        if ($tail -match '(?:с\s+(?:момента|даты|дня)|после|со\s+дня)\s+(?:[^\s,;]+\s+){0,3}?(?:пред)?оплат|(?:с\s+(?:момента|даты|дня)|после|со\s+дня)\s+(?:[^\s,;]+\s+){0,3}?(?:аванс|плат[её]ж|поступлени\w*\s+денежн)') { $r['ОтМомента'] = 'оплаты' }
        elseif ($tail -match '(?:с\s+(?:момента|даты|дня)|после|со\s+дня)\s+(?:[^\s,;]+\s+){0,2}?подписани') { $r['ОтМомента'] = 'подписания' }
        elseif ($tail -match '(?:с\s+(?:момента|даты|дня)|после|со\s+дня)\s+(?:[^\s,;]+\s+){0,3}?(?:заявк|(?:согласовани|утвержден)\w*\s+макет)') { $r['ОтМомента'] = 'заявки' }
        if (-not $r.Contains('ЦитатаСрокПоставки')) { $r['ЦитатаСрокПоставки'] = Quote $flat $m }
        break
    }

    # ---- СРОК ОПЛАТЫ (отдельно от поставки) ----
    $payMs = @([regex]::Matches($flat, '(?:оплат\w*|оплач\w*|расч[её]т\w*\s+(?:за\s+товар|производ)|плат[её]ж\w*\s+(?:за\s+товар|производ)|отсрочк\w*(?:\s+(?:платеж|оплат)\w*)?|авансов\w*\s+плат[её]ж\w*)' + $GAP + '(\d{1,3})\)?(?:\s*-?\s*(?:х|ти|ми|и|ух|ех|ёх)\b)?\s*(?:\([^)]{0,40}\)\s*)?(рабоч\w*|раб\.?|р\.|календарн\w*|кал\.?|к\.|банковск\w*|банк\.?|б\.)?\s*(дн\w*|день|д\.)', $opt))
    # «предоплата 50 % в течение 15 дней со счёта. Оставшиеся 50 % — в течение 30 дней с отгрузки»: срок оплаты — остатка (окончательного расчёта)
    $restMs = @($payMs | Where-Object { $flat.Substring([Math]::Max(0, $_.Index - 60), [Math]::Min(60, $_.Index)) -match '(?i)оставш|окончательн|остат' })
    foreach ($m in @($restMs + @($payMs | Where-Object { $restMs -notcontains $_ }))) {
        # «по факту поставки / после поставки в течение 30 дней» — это срок оплаты; другое упоминание поставки в промежутке — срок поставки
        $evRx = '(?:после|по\s+факту|по\s+мере|с\s+(?:момента|даты|дня)|со\s+дня)\s+(?:\S+\s+){0,2}?(?:постав|отгруз)\w*'
        $gev = $m.Groups[1].Value -match $evRx
        if (($m.Groups[1].Value -replace $evRx, ' ') -match 'постав|отгруз|изготов') { continue }
        if ($m.Groups[2].Value -eq '100') { continue }
        $r['СрокОплатыДней'] = [int]$m.Groups[2].Value
        $t = $m.Groups[3].Value.ToLower()
        $r['ТипДнейОплаты'] = 'календарных'; if ($t.StartsWith('р') -or $t.StartsWith('б')) { $r['ТипДнейОплаты'] = 'рабочих' }
        if ($t -eq '' -and $m.Value -match '(?i)\(\s*(?:рабоч|банковск)') { $r['ТипДнейОплаты'] = 'рабочих' }   # «в течение 30 (рабочих) дней»
        $tail = $flat.Substring($m.Index + $m.Length, [Math]::Min(150, $flat.Length - $m.Index - $m.Length))
        $cut = [regex]::Match($tail, '\.\s+[а-яё]?[А-ЯЁ]|\.\s+\d{1,2}\.|;'); if ($cut.Success) { $tail = $tail.Substring(0, $cut.Index) }
        $tail = $tail.ToLower()
        # от какого события — то, что названо первым после срока
        $r['ОплатаОтМомента'] = 'спецификации'
        $bi = [int]::MaxValue
        foreach ($ev in @(@('спецификации', 'подписани\w*\s+(?:настоящей\s+)?спецификац'), @('отгрузки', 'отгрузк|поставк|получени\w*\s+(?:товар|продукц)|передач\w*\s+товар|упд|накладн|при[её]мк|при[её]м[ао]\s*-?\s*(?:передач|сдаточ)|сч[её]т[а-яё]*\s*-?\s*фактур'), @('счёта', 'сч[её]т(?![а-яё]*\s*-?\s*фактур)'))) {
            $x = [regex]::Match($tail, $ev[1])
            if ($x.Success -and $x.Index -lt $bi) { $bi = $x.Index; $r['ОплатаОтМомента'] = $ev[0] }
        }
        if ($gev -and $bi -eq [int]::MaxValue) { $r['ОплатаОтМомента'] = 'отгрузки' }
        $r['ЦитатаСрокОплаты'] = Quote $flat $m
        break
    }
    $flat = $flatKeep
    # ---- СУММА СПЕЦИФИКАЦИИ: «Итого / Всего / Всего с НДС / Общая стоимость …»; рубли после числа не обязательны (в таблицах их нет).
    # Берём наибольшую из итоговых сумм (обычно это «Всего с НДС»).
    # валюта в шапке цены/суммы или в «Итого» (EUR, USD, у.е., юани): сумму как рубли не берём
    $CUR = '(?:eur\b|евро(?![\s-]*\d|\s*класс)|usd\b|долл\w*|у\.\s?е\.|cny\b|юан\w*|€|\$)'
    $fx = [regex]::IsMatch($text, '(?:цен\w*|сумм\w*|стоимост\w*|итого|total|amount|price)[^|\d;\r\n]{0,25}?' + $CUR, $opt)
    if ($fx -and [regex]::IsMatch($text, '(?:цен\w*|сумм\w*|стоимост\w*)\s*[,(]\s*[^|\r\n;]{0,15}?(?:руб|₽|р\.)', $opt)) { $fx = $false }   # «Цена, руб. (эквивалент в USD)» — спецификация в рублях
    $bestSum = $null
    foreach ($m in [regex]::Matches($flatC, '(?:(?:итого|всего)[^\d.;]{0,30}?\d{1,4}\s*(?:наименовани\w*|позици\w*)?[^\d;]{0,20}?на\s+сумму|итого|всего|к\s+оплате|общая\s+(?:сумма|стоимость)|сумма\s+(?:спецификации|настоящей\s+спецификации|по\s+спецификации)|стоимость\s+(?:товара|партии|продукции)|цена\s+(?:товара|продукции|договора|спецификации)(?=\s*(?:по\s+(?:настоящей\s+)?спецификации\s*)?(?:составляет|составит)?\s*[:\-]?\s*\d)(?![^.;]{0,40}?за\s+(?:ед|шт|тонн|т\b|кг|м\b|л\b|литр|1\b|упак|комплект)))([^\d]{0,80}?)' + $NUM, $opt)) {
        $val = (Checked $flatC $m 2)[0]
        if ($val -eq $null -or $val -le 0) { continue }
        $after = $flatC.Substring($m.Index + $m.Length, [Math]::Min(25, $flatC.Length - $m.Index - $m.Length)).ToLower()
        if ($after -match '^\s*(?:%|шт|кг|т\b|м\b|м2|м²|кв|ед|позиц|наимен)') { continue }   # количество, а не деньги
        if ($m.Groups[1].Value -match '(?i)кол\w*|вес|масс|объ[её]м|позиц|мест') { continue }
        if ($fx -and $after -match ('^\s*' + $CUR)) { continue }   # «Итого: 7 125,00 EUR»
        if ($val -eq [Math]::Floor($val)) {   # «105 442 руб. 50 коп.»
            $k = [regex]::Match($flatC.Substring($m.Index + $m.Length, [Math]::Min(30, $flatC.Length - $m.Index - $m.Length)), '^\s*(?:руб\w*\.?|р\.)\s*(\d{2})\s*коп', $opt)
            if ($k.Success) { $val += [int]$k.Groups[1].Value / 100 }
        }
        # строка «Итого» таблицы: следующие ячейки (без НДС | НДС | с НДС) — берём наибольшую
        $row = [regex]::Match($flatC.Substring($m.Index + $m.Length), '^(?:\s*¦\s*(?:\d[\d  .,]*)?)*')
        foreach ($x in [regex]::Matches($row.Value, $NUM)) { $v2 = ToNum $x.Value; if ($v2 -ne $null -and $v2 -gt $val) { $val = $v2 } }
        if ($bestSum -eq $null -or $val -ge $bestSum.Val) { $bestSum = [pscustomobject]@{ M = $m; Val = $val } }
    }
    if ($bestSum -ne $null -and $fx -and $flatC.Substring($bestSum.M.Index, [Math]::Min($bestSum.M.Length + 30, $flatC.Length - $bestSum.M.Index)) -notmatch 'руб|₽|р\.') { $bestSum = $null }
    if ($bestSum -ne $null) {
        $r['СуммаСпецификации'] = $bestSum.Val
        $r['ЦитатаСумма'] = (Quote $flatC $bestSum.M) -replace ' ¦ ', ' '
        $tail = $flatC.Substring([Math]::Max(0, $bestSum.M.Index - 40), [Math]::Min($bestSum.M.Length + 160, $flatC.Length - [Math]::Max(0, $bestSum.M.Index - 40))).ToLower()
        if ($tail -match 'в\s*т(?:ом)?\.?\s*ч(?:исле)?\.?\s*ндс|включая\s+ндс|с\s+ндс|с\s+учет\w*\s+ндс|с\s+учёт\w*\s+ндс|всего\s+с') { $r['СуммаСНДС'] = 1 }
        if ($bestSum.M.Value -match '^всего' -and $flatC.Substring([Math]::Max(0, $bestSum.M.Index - 60), [Math]::Min(60, $bestSum.M.Index)) -match 'ндс[^\dа-яё]{0,15}\d') { $r['СуммаСНДС'] = 1 }
        if (-not $r['СуммаСНДС']) {
            # сумма НДС рядом с итогом: НДС = итог × ставка / (100 + ставка) — итог уже с НДС
            $val = $bestSum.Val; $a = [Math]::Max(0, $bestSum.M.Index - 300)
            $w = $flatC.Substring($a, [Math]::Min($bestSum.M.Index + $bestSum.M.Length + 300, $flatC.Length) - $a)
            foreach ($x in [regex]::Matches($w, 'ндс[^\d¦]{0,12}(?:\d{1,2}(?:[.,]\d+)?\s*%\)?)?[^\d]{0,12}?' + $NUM + '(?!\s*%)', $opt)) {
                $v = ToNum $x.Groups[1].Value
                if ($v) { foreach ($rt in 22, 20, 10, 18, 5, 7) { if ([Math]::Abs($v - $val * $rt / (100 + $rt)) -le [Math]::Max(1.0, $val * 0.0002)) { $r['СуммаСНДС'] = 1 } } }
                if ($r['СуммаСНДС']) { break }
            }
        }
        if (-not $r['СуммаСНДС'] -and $flat -notmatch 'кроме\s+того\s+ндс|ндс\s+сверх|без\s+уч[её]та\s+ндс|ндс\s+(?:\w+\s+){0,2}(?:сверх|дополнительно)|(?:цен\w*|стоимост\w*)\s+(?:\w+\s+)?(?:указан\w*|приведен\w*|даны)\s+без\s+(?:уч[её]та\s+)?ндс') {
            # «Цены включают НДС», «Цена с НДС, руб.» в шапке, «Стоимость … в т.ч. НДС» — только рядом со словом цена/сумма/стоимость
            if ($flatC -match '(?<!от\s)(?:цен\w*|сумм\w*|стоимост\w*)[^;¦]{0,30}?(?:с\s+ндс|включа\w*\s+(?:в\s+себя\s+)?ндс|с\s+уч[её]том\s+ндс|в\s*т(?:ом)?\.?\s*ч(?:исле)?\.?\s*ндс)') { $r['СуммаСНДС'] = 1 }
            # НДС не облагается / УСН — сумма окончательная, НДС сверху не начислять
            elseif ($flat -notmatch 'ндс\s*\(?\d{1,2}\s*%' -and $flat -match 'ндс\s+не\s+(?:облага|предусм|начисл|уплач)|не\s+(?:облага\w*|является\s+плательщик\w*)\s+ндс|без\s+(?:налога\s*)?\(?ндс\)?[\s,(]*(?:усн|упрощ|в\s+связи|на\s+основании|ст\.?\s*1[45]\d)|(?<!(?:указан\w*|цен\w*|стоимост\w*|сумм\w*|определ\w*|итого\w*)\s+)без\s+(?:налога\s*)?\(?ндс\)?\.(?:\s|$)|освобожд\w*\s+от\s+(?:уплаты\s+)?ндс|применени\w*\s+(?:усн|упрощ)') { $r['СуммаСНДС'] = 1 }
        }
    }
    if ($bestSum -eq $null) {
        # сумма только прописью: «Общая стоимость … составляет: Два миллиона триста сорок тысяч рублей 00 копеек»
        $m = [regex]::Match($flat, '(?:итого|всего|общая\s+(?:сумма|стоимость)|сумма\s+(?:настоящей\s+|по\s+)?спецификации|стоимость\s+(?:товара|продукции))[^\d.;]{0,80}?(?:составляет|составит)\s*:?\s*([А-Яа-яЁё\s]{6,200}?)\s*руб', $opt)
        if ($m.Success) {
            $wv = WordsToNum $m.Groups[1].Value
            if ($wv -gt 0) {
                $r['СуммаСпецификации'] = $wv; $r['ЦитатаСумма'] = Quote $flat $m
                if ($flat.Substring($m.Index, [Math]::Min($m.Length + 160, $flat.Length - $m.Index)) -match 'в\s*т(?:ом)?\.?\s*ч(?:исле)?\.?\s*ндс|включая\s+ндс|с\s+ндс|с\s+учет\w*\s+ндс|с\s+учёт\w*\s+ндс') { $r['СуммаСНДС'] = 1 }
            }
        }
    }
    # ---- ТАБЛИЦА СПЕЦИФИКАЦИИ: позиции по строкам и столбцам ----
    $items = SpecItems $text
    if ($items.Count -gt 0) {
        $lines = @(); $sumRows = 0.0; $maxDate = ''; $maxDays = 0; $daysType = ''; $n = 0
        foreach ($it in $items) {
            $n++
            $line = '' + $n + ') ' + $(if ($it.Name) { $it.Name } else { 'без наименования' })
            if ($it.Qty -ne $null) { $line += ' — ' + (Fmt $it.Qty) + $(if ($it.Unit) { ' ' + $it.Unit } else { '' }) }
            if ($it.Price -ne $null) { $line += ' × ' + (Fmt $it.Price) }
            if ($it.Sum -ne $null) { $line += ' = ' + (Fmt $it.Sum); $sumRows += $it.Sum }
            if ($it.Term) { $line += '; срок: ' + $it.Term }
            $lines += $line
            if ($it.TermDate -and ($maxDate -eq '' -or $it.TermDate -gt $maxDate)) { $maxDate = $it.TermDate }
            if ($it.TermDays -gt $maxDays) { $maxDays = $it.TermDays; $daysType = $it.TermType }
        }
        $r['Позиции'] = ($lines -join "`n")
        $r['ПозицийНайдено'] = $items.Count
        # общее количество — если у всех позиций одна единица измерения (иначе складывать нельзя)
        $units = @($items | Where-Object { $_.Qty -ne $null } | ForEach-Object { ($_.Unit -replace '\.$', '').ToLower() } | Select-Object -Unique)
        if ($units.Count -eq 1 -and $units[0] -ne '') {
            $q = 0.0; foreach ($it in $items) { if ($it.Qty -ne $null) { $q += $it.Qty } }
            $r['КоличествоПозиций'] = [Math]::Round($q, 3); $r['ЕдиницаПозиций'] = $units[0]
        }
        $r['СуммаПозиций'] = [Math]::Round($sumRows, 2)
        if (-not $r['СуммаСпецификации'] -and $sumRows -gt 0 -and -not $fx) {
            $r['СуммаСпецификации'] = [Math]::Round($sumRows, 2); $r['ЦитатаСумма'] = 'сумма строк таблицы (' + $items.Count + ' поз.)'
        }
        # срок из шапки столбца «Срок поставки» прочитан по первой строке — заменяем самым поздним по таблице
        $ft = $items | Where-Object { $_.Term } | Select-Object -First 1
        if ($ft -and (($r['СрокДней'] -and $r['СрокДней'] -eq $ft.TermDays) -or ($r['СрокПоставкиДо'] -and $r['СрокПоставкиДо'] -eq $ft.TermDate))) {
            foreach ($k in 'СрокПоставкиДо', 'СрокДней', 'ТипДней', 'ОтМомента') { $r.Remove($k) }
        }
        if (-not $r['СрокПоставкиДо'] -and -not $r['СрокДней']) {
            if ($maxDate) { $r['СрокПоставкиДо'] = $maxDate; $r['ЦитатаСрокПоставки'] = 'из столбца «срок» таблицы — самый поздний' }
            elseif ($maxDays -gt 0) { $r['СрокДней'] = $maxDays; $r['ТипДней'] = $daysType; $r['ЦитатаСрокПоставки'] = 'из столбца «срок» таблицы — самый долгий' }
        }
    }
    # график поставки по месяцам с количеством («ноябрь 2026 | декабрь 2026» и ниже «500 | 500») — для сверки с реализациями
    $sched = SpecSchedule $text
    if ($sched.Count -gt 0) {
        $r['ГрафикПоставки'] = (@($sched | ForEach-Object { '' + $_.Year + '-' + ('{0:D2}' -f $_.Month) + ':' + $_.Qty }) -join ';')
        if (-not $r['СрокПоставкиДо'] -and -not $r['СрокДней']) {
            $last = $sched[$sched.Count - 1]
            $r['СрокПоставкиДо'] = (Get-Date -Year $last.Year -Month $last.Month -Day 1).AddMonths(1).AddDays(-1).ToString('yyyy-MM-dd')
            $r['ЦитатаСрокПоставки'] = 'по графику: ' + (@($sched | ForEach-Object { ('{0:D2}' -f $_.Month) + '.' + $_.Year + ' — ' + (Fmt $_.Qty) }) -join '; ')
        }
    }
    # график поставки отдельной таблицей — конец последнего месяца / последняя дата (до раздела оплаты; даты «от …» не берём)
    if (-not $r['СрокПоставкиДо'] -and -not $r['СрокДней']) {
        $g = [regex]::Match($text, 'график\w*\s+(?:поставки|поставок|отгрузки|отгрузок)|^\s*(?:месяц|период)(?:\s+(?:поставки|отгрузки))?\s*\|', [Text.RegularExpressions.RegexOptions]'IgnoreCase, Multiline')
        if ($g.Success) {
            $w = $text.Substring($g.Index, [Math]::Min(2000, $text.Length - $g.Index))
            $nl = $w.IndexOf("`n")
            if ($nl -ge 0) {
                $c = [regex]::Match($w.Substring($nl), 'оплат|расч[её]т|реквизит|подпис', $opt)
                if ($c.Success) { $w = $w.Substring(0, $nl + $c.Index) }
                $best = ''
                foreach ($x in [regex]::Matches($w, $DATE, $opt)) {
                    if ($w.Substring([Math]::Max(0, $x.Index - 6), [Math]::Min(6, $x.Index)) -match 'от\s*$') { continue }
                    $d = ToDate $x.Groups[1].Value $x.Groups[2].Value $x.Groups[3].Value; if ($d -gt $best) { $best = $d }
                }
                foreach ($x in [regex]::Matches($w, '(январ\w*|феврал\w*|март\w*|апрел\w*|ма[йя]\w*|июн\w*|июл\w*|август\w*|сентябр\w*|октябр\w*|ноябр\w*|декабр\w*)\s*(\d{4})', $opt)) {
                    $low = $x.Groups[1].Value.ToLower(); $mm = 0
                    for ($i = 0; $i -lt 12; $i++) { if ($low.StartsWith($MONTHS[$i]) -and -not ($i -eq 4 -and $low.StartsWith('мар'))) { $mm = $i + 1; break } }
                    if ($mm -gt 0) { $d = (Get-Date -Year ([int]$x.Groups[2].Value) -Month $mm -Day 1).AddMonths(1).AddDays(-1).ToString('yyyy-MM-dd'); if ($d -gt $best) { $best = $d } }
                }
                if ($best) { $r['СрокПоставкиДо'] = $best; $r['ЦитатаСрокПоставки'] = 'из графика поставки — самая поздняя дата' }
            }
        }
    }
    # начало текста — для проверки, что распознано
    $r['НачалоТекста'] = $flat.Substring(0, [Math]::Min(300, $flat.Length))
    # предоплата: «30% предоплата», иначе «предоплата … 30%» (не через НДС и не через конец предложения)
    $m = [regex]::Match($flat, '(?<![\d.,])(\d{1,3})\s*(?:\([^)]{0,30}\)\s*)?(?:%|процент\w*)\s*(?:-\s*)?(?:предоплат|предвар\w*\s+оплат|аванс)', $opt)
    if (-not $m.Success) { $m = [regex]::Match($flat, '(?:предоплат|предвар\w*\s+оплат|авансов\w*\s+платеж|аванс)\w*(?:(?!ндс)[^%.;]){0,100}?(?<![\d.,])(\d{1,3})\s*(?:\([^)]{0,30}\)\s*)?(?:%|процент\w*)', $opt) }
    if ($m.Success) { $r['Предоплата'] = [int]$m.Groups[1].Value }
    elseif ($flat -match '(?i)100\s*%\s*предоплат|предоплат\w*\s+в\s+размере\s+100|предоплат\w*\s+в\s+полном\s+объ[её]ме|полн\w*\s+предоплат|предварительн\w*\s+оплат\w*\s+в\s+полном\s+объ[её]ме') { $r['Предоплата'] = 100 }
    # предоплата этапом: «1-й этап — 40 %», «Первый платёж в размере 30 %», «Этап 1: 50%» (не «1 этап — 50% по факту поставки»)
    if (-not $r['Предоплата']) {
        $m = [regex]::Match($flat, '(?:(?<![\d.,])1\s*-?\s*(?:й|ый|ой)?\s*(?:этап\w*|плат[её]ж\w*|транш\w*)|этап\w*\s*(?:№\s*)?1(?![\d.,])|перв\w*\s+(?:этап\w*|плат[её]ж\w*|транш\w*|част\w*))[^%.;]{0,60}?(?<![\d.,])(\d{1,3})\s*(?:\([^)]{0,30}\)\s*)?(?:%|процент\w*)', $opt)
        if ($m.Success -and [int]$m.Groups[1].Value -lt 100) {
            $a = $flat.Substring($m.Index + $m.Length, [Math]::Min(150, $flat.Length - $m.Index - $m.Length))
            $c = [regex]::Match($a, ';|\.\s|этап|втор', $opt); if ($c.Success) { $a = $a.Substring(0, $c.Index) }
            if ($a -notmatch 'постав|отгруз|получени\w*\s+товар|при[её]мк|факту') { $r['Предоплата'] = [int]$m.Groups[1].Value }
        }
    }

    # адрес помещения
    $m = [regex]::Match($flat, 'по\s+адресу\s*:?\s*(.{10,160}?)(?:;|,\s*(?:общ|кадастр|именуем|для\s|этаж\w*\s+\d|пом\.?\s*\d)|\s\(далее|\.\s+\d+\.\d)', $opt)
    if ($m.Success) { $r['Адрес'] = $m.Groups[1].Value.Trim() }
    # дополнительное соглашение: пометка не затирается пометкой о ставке
    if ($isAdd -and $r['Проверить'] -notlike 'это дополнительное*') {
        $was = $r['Проверить']; $r['Проверить'] = 'это дополнительное соглашение, а не сам договор — условия взяты из него'; if ($was) { $r['Проверить'] += '; ' + $was }
    }
    # что ещё есть в файле и влияет на плату
    $notes = @()
    if ($flat -match '(?i)арендн\w*\s+каникул|не\s+уплачивает\s+арендн\w*\s+плат') { $notes += 'есть арендные каникулы — первые месяцы без платы' }
    if (-not $isAdd -and $flat.Length -gt 400 -and $flat.Substring(400) -cmatch 'Дополнительное\s+соглашение\s*(?:№\s*)?\d') { $notes += 'в файле есть дополнительное соглашение — площадь или плата могли измениться' }
    if ($flat -match '(?i)соглашени\w*\s*(?:№\s*)?(?:\d+\s*)?о\s+расторжени') { $notes += 'в файле есть соглашение о расторжении' }
    if ($flat -match '(?i)(?<![а-яё])(?:с|начиная\s+с)\s+(?:январ|феврал|март|апрел|ма[йя]|июн|июл|август|сентябр|октябр|ноябр|декабр)\w*\s+\d{4}\s*(?:г\.?|года)?\s*(?:фиксированн|арендн|ставк)') { $notes += 'ставка меняется с указанной в договоре даты — проверьте, какая действует сейчас' }
    if ($r['СтавкаНДС'] -eq 20 -and $r['ДатаДоговора'] -ge '2026-01-01') { $notes += 'договор 2026 г. с НДС 20% (с 2026 г. ставка 22%) — проверьте' }
    if ($notes.Count -gt 0 -and -not $r['ВидПоЗаголовку']) {
        $all = @(); if ($r['Проверить']) { $all += $r['Проверить'] }; $r['Проверить'] = (@($all) + $notes) -join '; '
    }
    if ($r['ВидПоЗаголовку']) {
        # не аренда: плата, площадь и обеспечительный из такого текста — случайные числа («лимит наличных расчётов 100 000 руб.»)
        foreach ($k in @('Площадь', 'Ставка', 'ВМесяц', 'Обеспечительный', 'Назначение', 'ОплатаВперед', 'ДеньОплаты', 'ЦитатаПлощадь', 'ЦитатаСтавка', 'ЦитатаВМесяц', 'ЦитатаОбеспечительный')) { if ($r.Contains($k)) { $r.Remove($k) } }
        $r['Проверить'] = 'по заголовку это договор ' + $r['ВидПоЗаголовку'] + ', не аренды: если файл лежит в папке договоров аренды — уберите его оттуда'
    }
    return $r
}

# ---------- текстовый слой PDF (договоры из Word/1С): точный текст без распознавания ----------
$L1 = [Text.Encoding]::GetEncoding(28591)
$RX_S = [Text.RegularExpressions.RegexOptions]::Singleline
function Inflate([byte[]]$b) {
    foreach ($skip in 2, 0) {
        try {
            if ($b.Length -le $skip) { continue }
            $ms = New-Object IO.MemoryStream($b, $skip, $b.Length - $skip)
            $ds = New-Object IO.Compression.DeflateStream($ms, [IO.Compression.CompressionMode]::Decompress)
            $out = New-Object IO.MemoryStream
            $ds.CopyTo($out)
            $ds.Dispose()
            if ($out.Length -gt 0) { return ,$out.ToArray() }
        } catch { }
    }
    return ,([byte[]]@())
}
function A85([byte[]]$b) {
    $t = $L1.GetString($b)
    $e = $t.IndexOf('~>'); if ($e -ge 0) { $t = $t.Substring(0, $e) }
    $t = $t -replace '\s', ''
    if ($t.StartsWith('<~')) { $t = $t.Substring(2) }
    $out = New-Object Collections.Generic.List[byte]
    $grp = New-Object Collections.Generic.List[int]
    foreach ($ch in $t.ToCharArray()) {
        if ($ch -eq 'z' -and $grp.Count -eq 0) { 0..3 | ForEach-Object { $out.Add(0) }; continue }
        $grp.Add([int]$ch - 33)
        if ($grp.Count -eq 5) {
            [uint64]$v = 0; foreach ($d in $grp) { $v = $v * 85 + $d }
            $out.Add([byte](($v -shr 24) -band 255)); $out.Add([byte](($v -shr 16) -band 255)); $out.Add([byte](($v -shr 8) -band 255)); $out.Add([byte]($v -band 255))
            $grp.Clear()
        }
    }
    if ($grp.Count -gt 1) {
        $n = $grp.Count; while ($grp.Count -lt 5) { $grp.Add(84) }
        [uint64]$v = 0; foreach ($d in $grp) { $v = $v * 85 + $d }
        $bytes = @([byte](($v -shr 24) -band 255), [byte](($v -shr 16) -band 255), [byte](($v -shr 8) -band 255), [byte]($v -band 255))
        for ($i = 0; $i -lt $n - 1; $i++) { $out.Add($bytes[$i]) }
    }
    return ,$out.ToArray()
}
function StreamData([string]$body) {
    $m = [regex]::Match($body, 'stream\r?\n')
    if (-not $m.Success) { return '' }
    $e = $body.LastIndexOf('endstream')
    if ($e -lt $m.Index) { return '' }
    $data = $body.Substring($m.Index + $m.Length, $e - $m.Index - $m.Length)
    if ($data.EndsWith("`r`n")) { $data = $data.Substring(0, $data.Length - 2) } elseif ($data.EndsWith("`n")) { $data = $data.Substring(0, $data.Length - 1) }
    $head = $body.Substring(0, $m.Index)
    $b = $L1.GetBytes($data)
    if ($head.Contains('/ASCII85Decode')) { $b = A85 $b }
    if ($head.Contains('/FlateDecode')) { $b = Inflate $b }
    elseif ($head -match '/Filter') { if (-not $head.Contains('/ASCII85Decode')) { return '' } }
    return $L1.GetString($b)
}
function RefObj($objs, [string]$s) {
    $m = [regex]::Match($s, '^\s*(\d+)\s+\d+\s+R')
    if ($m.Success) { $o = $objs[[int]$m.Groups[1].Value]; if ($o -eq $null) { return '' }; return $o }
    return $s
}
function HexToUni([string]$h) {
    if ($h.Length % 2 -eq 1) { $h += '0' }
    $bytes = New-Object byte[] ($h.Length / 2)
    for ($i = 0; $i -lt $bytes.Length; $i++) { $bytes[$i] = [Convert]::ToByte($h.Substring($i * 2, 2), 16) }
    if ($bytes.Length -eq 1) { return [string][char]$bytes[0] }
    return [Text.Encoding]::BigEndianUnicode.GetString($bytes)
}
function ParseCMap([string]$text) {
    $map = @{}; $width = 1
    $m = [regex]::Match($text, 'begincodespacerange\s*<([0-9A-Fa-f]+)>')
    if ($m.Success) { $width = [int]($m.Groups[1].Value.Length / 2) }
    foreach ($blk in [regex]::Matches($text, 'beginbfchar(.*?)endbfchar', $RX_S)) {
        foreach ($p in [regex]::Matches($blk.Groups[1].Value, '<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>')) {
            $map[[Convert]::ToInt32($p.Groups[1].Value, 16)] = HexToUni $p.Groups[2].Value
        }
    }
    foreach ($blk in [regex]::Matches($text, 'beginbfrange(.*?)endbfrange', $RX_S)) {
        foreach ($p in [regex]::Matches($blk.Groups[1].Value, '<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(<[0-9A-Fa-f]+>|\[[^\]]*\])')) {
            $lo = [Convert]::ToInt32($p.Groups[1].Value, 16); $hi = [Convert]::ToInt32($p.Groups[2].Value, 16)
            $dst = $p.Groups[3].Value
            if ($hi - $lo -gt 5000) { continue }
            if ($dst.StartsWith('<')) {
                $base = [Convert]::ToInt32($dst.Substring(1, $dst.Length - 2), 16)
                for ($k = $lo; $k -le $hi; $k++) { $map[$k] = [string][char]($base + $k - $lo) }
            } else {
                $k = $lo
                foreach ($h in [regex]::Matches($dst, '<([0-9A-Fa-f]+)>')) { $map[$k] = HexToUni $h.Groups[1].Value; $k++ }
            }
        }
    }
    return @{ Map = $map; Width = $width }
}
function DecodeStr([string]$s, $font) {
    if ($font -eq $null -or $font.Map.Count -eq 0) { return $s }
    $w = $font.Width; $sb = New-Object Text.StringBuilder
    for ($i = 0; $i + $w -le $s.Length; $i += $w) {
        $code = 0; for ($j = 0; $j -lt $w; $j++) { $code = $code * 256 + [int]$s[$i + $j] }
        $u = $font.Map[$code]; if ($u -ne $null) { [void]$sb.Append($u) }
    }
    return $sb.ToString()
}
function Unescape([string]$s) {
    return [regex]::Replace($s, '\\([0-7]{1,3}|[\s\S])', {
            param($m)
            $c = $m.Groups[1].Value
            if ($c -match '^[0-7]+$') { return [string][char]([Convert]::ToInt32($c, 8) -band 255) }
            switch ($c) { 'n' { return "`n" } 'r' { return "`r" } 't' { return "`t" } 'b' { return "`b" } 'f' { return "`f" } default { return $c } }
        })
}
function PageFonts($objs, [string]$page) {
    $fonts = @{}
    $res = $page
    $m = [regex]::Match($page, '/Resources\s*(\d+\s+\d+\s+R)')
    if ($m.Success) { $res = RefObj $objs $m.Groups[1].Value }
    $fd = $res
    $m = [regex]::Match($res, '/Font\s*(\d+\s+\d+\s+R)')
    if ($m.Success) { $fd = RefObj $objs $m.Groups[1].Value }
    else { $m = [regex]::Match($res, '/Font\s*<<(.*?)>>', $RX_S); if ($m.Success) { $fd = $m.Groups[1].Value } }
    foreach ($f in [regex]::Matches($fd, '/([^\s/<>\[\]()]+)\s+(\d+)\s+\d+\s+R')) {
        $fo = $objs[[int]$f.Groups[2].Value]
        if ($fo -eq $null -or ($fo -notmatch '/Font\b' -and $fo -notmatch '/BaseFont')) { continue }
        $t = [regex]::Match($fo, '/ToUnicode\s+(\d+)\s+\d+\s+R')
        if ($t.Success -and $objs[[int]$t.Groups[1].Value] -ne $null) { $fonts[$f.Groups[1].Value] = ParseCMap (StreamData $objs[[int]$t.Groups[1].Value]) }
        else { $fonts[$f.Groups[1].Value] = $null }
    }
    return $fonts
}
$TOK = [regex]'\((?:\\[\s\S]|[^\\)])*\)|<[0-9A-Fa-f\s]*>|\[|\]|/[^\s/\[\]()<>]+|-?\d*\.?\d+|[A-Za-z''"*]+'
# матрицы PDF [a b c d e f]: точка (x, y) -> (x, y) × M
function MatMul($m, $n) {
    return @(($m[0] * $n[0] + $m[1] * $n[2]), ($m[0] * $n[1] + $m[1] * $n[3]),
        ($m[2] * $n[0] + $m[3] * $n[2]), ($m[2] * $n[1] + $m[3] * $n[3]),
        ($m[4] * $n[0] + $m[5] * $n[2] + $n[4]), ($m[4] * $n[1] + $m[5] * $n[3] + $n[5]))
}
# Текст страницы по координатам: каждый кусок текста получает положение на странице, потом куски раскладываются
# по строкам (по высоте) и внутри строки слева направо; большой промежуток — граница ячейки таблицы « | ».
function PageText($objs, [string]$page) {
    $fonts = PageFonts $objs $page
    $m = [regex]::Match($page, '/Contents\s*(\[[^\]]*\]|\d+\s+\d+\s+R)')
    if (-not $m.Success) { return '' }
    $content = New-Object Text.StringBuilder
    foreach ($r in [regex]::Matches($m.Groups[1].Value, '(\d+)\s+\d+\s+R')) {
        $o = $objs[[int]$r.Groups[1].Value]; if ($o -ne $null) { [void]$content.Append((StreamData $o)); [void]$content.Append("`n") }
    }
    $items = New-Object Collections.ArrayList
    $font = $null; $fs = 10.0; $lead = 0.0
    $ident = @(1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
    $ctm = $ident; $gs = New-Object Collections.ArrayList
    $tm = $ident; $tlm = $ident
    $script:sp = $false
    $stack = New-Object Collections.ArrayList
    # показать строку: положение начала и конца (ширина — оценка 0,5 размера шрифта на знак), сдвиг текстовой матрицы
    $show = {
        param([string]$raw)
        $txt = DecodeStr $raw $font
        if ([string]::IsNullOrEmpty($txt)) { return }
        $p0 = MatMul $tm $ctm
        $w = $txt.Length * 0.55 * $fs
        $script:tmNext = MatMul @(1.0, 0.0, 0.0, 1.0, $w, 0.0) $tm
        $p1 = MatMul $script:tmNext $ctm
        $size = [Math]::Max(1.0, $fs * [Math]::Sqrt($p0[2] * $p0[2] + $p0[3] * $p0[3]))
        [void]$items.Add([pscustomobject]@{ X = [Math]::Min($p0[4], $p1[4]); X2 = [Math]::Max($p0[4], $p1[4]); Y = - $p0[5]; S = $size; T = $txt; Sp = $script:sp })
        $script:sp = $false
    }
    foreach ($tk in $TOK.Matches($content.ToString())) {
        $t = $tk.Value
        $c0 = $t[0]
        if ($c0 -eq '(') { [void]$stack.Add(@('s', (Unescape $t.Substring(1, $t.Length - 2)))) }
        elseif ($c0 -eq '<') {
            $h = $t.Substring(1, $t.Length - 2) -replace '\s', ''
            if ($h.Length % 2 -eq 1) { $h += '0' }
            $sb2 = New-Object Text.StringBuilder
            for ($i = 0; $i -lt $h.Length; $i += 2) { [void]$sb2.Append([char][Convert]::ToInt32($h.Substring($i, 2), 16)) }
            [void]$stack.Add(@('s', $sb2.ToString()))
        }
        elseif ($t -eq '[') { [void]$stack.Add(@('[', $null)) }
        elseif ($t -eq ']') {
            $arr = New-Object Collections.ArrayList
            while ($stack.Count -gt 0 -and $stack[$stack.Count - 1][0] -ne '[') { $arr.Insert(0, $stack[$stack.Count - 1]); $stack.RemoveAt($stack.Count - 1) }
            if ($stack.Count -gt 0) { $stack.RemoveAt($stack.Count - 1) }
            [void]$stack.Add(@('a', $arr))
        }
        elseif ($c0 -eq '/') { [void]$stack.Add(@('n', $t.Substring(1))) }
        elseif ($t -match '^-?\d*\.?\d+$') { [void]$stack.Add(@('d', [double]::Parse($t, [Globalization.CultureInfo]::InvariantCulture))) }
        else {
            $nums = @(); foreach ($x in $stack) { if ($x[0] -eq 'd') { $nums += $x[1] } }
            $last = $null; foreach ($x in $stack) { if ($x[0] -eq 's') { $last = $x[1] } }
            switch -CaseSensitive ($t) {
                'q' { [void]$gs.Add($ctm) }
                'Q' { if ($gs.Count -gt 0) { $ctm = $gs[$gs.Count - 1]; $gs.RemoveAt($gs.Count - 1) } }
                'cm' { if ($nums.Count -ge 6) { $ctm = MatMul @($nums[-6], $nums[-5], $nums[-4], $nums[-3], $nums[-2], $nums[-1]) $ctm } }
                'BT' { $tm = $ident; $tlm = $ident; $script:sp = $true }
                'Tf' { foreach ($x in $stack) { if ($x[0] -eq 'n') { $font = $fonts[$x[1]] } }; if ($nums.Count -ge 1) { $fs = [Math]::Abs($nums[-1]) } }
                'TL' { if ($nums.Count -ge 1) { $lead = $nums[-1] } }
                'Tm' { if ($nums.Count -ge 6) { $tm = @($nums[-6], $nums[-5], $nums[-4], $nums[-3], $nums[-2], $nums[-1]); $tlm = $tm; $script:sp = $true } }
                { $_ -eq 'Td' -or $_ -eq 'TD' } {
                    if ($nums.Count -ge 2) {
                        $tlm = MatMul @(1.0, 0.0, 0.0, 1.0, $nums[-2], $nums[-1]) $tlm; $tm = $tlm
                        if ($t -ceq 'TD') { $lead = - $nums[-1] }
                    }
                    $script:sp = $true
                }
                'T*' { $tlm = MatMul @(1.0, 0.0, 0.0, 1.0, 0.0, (- $lead)) $tlm; $tm = $tlm; $script:sp = $true }
                'Tj' { if ($last -ne $null) { & $show $last; if ($script:tmNext) { $tm = $script:tmNext; $script:tmNext = $null } } }
                { $_ -eq "'" -or $_ -eq '"' } {
                    $tlm = MatMul @(1.0, 0.0, 0.0, 1.0, 0.0, (- $lead)) $tlm; $tm = $tlm; $script:sp = $true
                    if ($last -ne $null) { & $show $last; if ($script:tmNext) { $tm = $script:tmNext; $script:tmNext = $null } }
                }
                'TJ' {
                    $arr = $null; foreach ($x in $stack) { if ($x[0] -eq 'a') { $arr = $x[1] } }
                    if ($arr -ne $null) {
                        foreach ($x in $arr) {
                            if ($x[0] -eq 's') { & $show $x[1]; if ($script:tmNext) { $tm = $script:tmNext; $script:tmNext = $null } }
                            elseif ($x[0] -eq 'd') {
                                $tm = MatMul @(1.0, 0.0, 0.0, 1.0, (- $x[1] / 1000.0 * $fs), 0.0) $tm
                                if ($x[1] -lt -180) { $script:sp = $true }
                            }
                        }
                    }
                }
            }
            $stack.Clear()
        }
    }
    return Layout $items 1.5
}
function PdfText([string]$path) {
    $raw = $L1.GetString([IO.File]::ReadAllBytes($path))
    $objs = @{}
    foreach ($m in [regex]::Matches($raw, '(\d+)\s+\d+\s+obj\b(.*?)\bendobj', $RX_S)) { $objs[[int]$m.Groups[1].Value] = $m.Groups[2].Value }
    # объекты внутри потоков объектов (PDF из Word 2010+)
    foreach ($k in @($objs.Keys)) {
        $body = $objs[$k]
        if ($body -notmatch '/Type\s*/ObjStm') { continue }
        $data = StreamData $body
        $n = [regex]::Match($body, '/N\s+(\d+)'); $f = [regex]::Match($body, '/First\s+(\d+)')
        if (-not $n.Success -or -not $f.Success -or $data.Length -eq 0) { continue }
        $first = [int]$f.Groups[1].Value
        $nums = @($data.Substring(0, [Math]::Min($first, $data.Length)).Trim() -split '\s+' | Where-Object { $_ -ne '' } | ForEach-Object { [int]$_ })
        $cnt = [int]$n.Groups[1].Value
        for ($i = 0; $i -lt $cnt -and 2 * $i + 1 -lt $nums.Count; $i++) {
            $on = $nums[2 * $i]; $off = $nums[2 * $i + 1]
            $end = $data.Length - $first
            if (2 * $i + 3 -lt $nums.Count) { $end = $nums[2 * $i + 3] }
            if ($first + $off -lt $data.Length -and -not $objs.ContainsKey($on)) { $objs[$on] = $data.Substring($first + $off, [Math]::Max(0, [Math]::Min($end, $data.Length - $first) - $off)) }
        }
    }
    $sb = New-Object Text.StringBuilder
    foreach ($k in ($objs.Keys | Sort-Object)) {
        $body = $objs[$k]
        if ($body -match '/Type\s*/Page\b(?!s)') { [void]$sb.AppendLine((PageText $objs $body)) }
    }
    return $sb.ToString()
}
function Cyrillic([string]$t) { return ([regex]::Matches($t, '[А-Яа-яЁё]')).Count }

# ---------- исправление типовых ошибок распознавания в числах: «1О0» -> «100», «З» -> «3» ----------
function FixOcrDigits([string]$t) {
    return [regex]::Replace($t, '(?<![А-Яа-яA-Za-z])[\dОоOoЗз|lI]*\d[\dОоOoЗз|lI]*(?![А-Яа-яA-Za-z])', {
            param($m)
            $v = $m.Value
            $v = $v -creplace '[ОоOo]', '0' -creplace '[Зз]', '3' -creplace '[|lI]', '1'
            return $v
        }) -replace '(?m)(?<=\d[  ])[ОO]{3}(?=\s*(?:руб|р\.|\(|,\d|\.\d|$))', '000' -creplace '(?<![А-Яа-яЁёA-Za-z\d])З(?=[  ]\d{3}(?!\d))', '3'
}

# ---------- раскладка кусков текста по строкам и ячейкам ----------
# элемент: X — левый край, X2 — правый, Y — сверху вниз, S — размер шрифта (высота), T — текст, Sp — перед ним был пробел/перевод строки.
# Строка — элементы с близким Y; внутри строки — слева направо; промежуток больше cellGap × размер — граница ячейки « | ».
function Layout($items, [double]$cellGap) {
    if ($items.Count -eq 0) { return '' }
    $rows = New-Object Collections.ArrayList
    $cur = $null
    foreach ($it in @($items | Sort-Object Y, X)) {
        if ($cur -ne $null -and [Math]::Abs($it.Y - $cur.Y) -le [Math]::Max(1.5, 0.45 * [Math]::Max($it.S, $cur.S))) { [void]$cur.Items.Add($it) }
        else {
            $cur = [pscustomobject]@{ Y = $it.Y; S = $it.S; Items = (New-Object Collections.ArrayList) }
            [void]$cur.Items.Add($it); [void]$rows.Add($cur)
        }
    }
    $sb = New-Object Text.StringBuilder
    foreach ($row in $rows) {
        $prev = $null
        foreach ($it in @($row.Items | Sort-Object X)) {
            if ($prev -ne $null) {
                $gap = $it.X - $prev.X2
                $size = [Math]::Max($it.S, $prev.S)
                if ($gap -gt $cellGap * $size) { [void]$sb.Append(' | ') }
                elseif (($it.Sp -or $gap -gt 0.3 * $size) -and -not $prev.T.EndsWith(' ') -and -not $it.T.StartsWith(' ')) { [void]$sb.Append(' ') }
            }
            [void]$sb.Append($it.T)
            $prev = $it
        }
        [void]$sb.AppendLine()
    }
    return $sb.ToString()
}

# ---------- документ Word (.docx): абзацы и таблицы (ячейки через « | ») ----------
function DocxPara($p, $ns) {
    $t = New-Object Text.StringBuilder
    foreach ($n in $p.SelectNodes('.//w:t|.//w:tab|.//w:br', $ns)) { if ($n.LocalName -eq 't') { [void]$t.Append($n.InnerText) } else { [void]$t.Append(' ') } }
    return $t.ToString()
}
function DocxBlock($node, $ns, $sb) {
    foreach ($ch in $node.ChildNodes) {
        if ($ch.LocalName -eq 'p') { [void]$sb.AppendLine((DocxPara $ch $ns)) }
        elseif ($ch.LocalName -eq 'tbl') {
            foreach ($tr in $ch.SelectNodes('w:tr', $ns)) {
                $cells = @()
                foreach ($tc in $tr.SelectNodes('w:tc', $ns)) {
                    $parts = @(); foreach ($p in $tc.SelectNodes('.//w:p', $ns)) { $x = (DocxPara $p $ns).Trim(); if ($x) { $parts += $x } }
                    $cells += (($parts -join ' ') -replace '\|', '/')
                }
                [void]$sb.AppendLine(($cells -join ' | '))
            }
        }
        elseif ($ch.LocalName -eq 'sdt') { $c = $ch.SelectSingleNode('w:sdtContent', $ns); if ($c -ne $null) { DocxBlock $c $ns $sb } }
    }
}
function DocxText([string]$path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $e = $zip.GetEntry('word/document.xml')
        if ($e -eq $null) { return '' }
        $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
        $xml = $sr.ReadToEnd(); $sr.Close()
    } finally { $zip.Dispose() }
    $doc = New-Object Xml.XmlDocument
    $doc.LoadXml($xml)
    $ns = New-Object Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
    $sb = New-Object Text.StringBuilder
    DocxBlock ($doc.SelectSingleNode('//w:body', $ns)) $ns $sb
    return $sb.ToString()
}

# ---------- подготовка изображения (production/1c/ocr_prep.cs): фон, контраст, перекос, резкость, чёрно-белый вариант ----------
# @@OCR_PREP_CS@@
$script:prep = $false
try {
    Add-Type -AssemblyName System.Drawing
    Add-Type -TypeDefinition $OcrPrepSource -ReferencedAssemblies System.Drawing -Language CSharp
    $script:prep = $true
} catch { Log ('Улучшение изображения недоступно, распознаю как есть: ' + $_.Exception.Message) }
$script:variants = @{ 'улучшенный' = 0; 'чёрно-белый' = 0; 'исходный' = 0 }
$script:prepInfo = ''

# качество текста: нормальные русские слова против мусора (смесь букв и цифр, латиница внутри слова, странные знаки)
function TextGood([string]$t) { return ([regex]::Matches($t, '(?<![\wА-Яа-яЁё])[А-Яа-яЁё]*[аеёиоуыэюяАЕЁИОУЫЭЮЯ][А-Яа-яЁё]+(?![\wА-Яа-яЁё])')).Count }
function TextBad([string]$t) {
    $mixed = ([regex]::Matches($t, '(?=[\wА-Яа-яЁё]*[А-Яа-яЁё])(?=[\wА-Яа-яЁё]*[A-Za-z])[\wА-Яа-яЁё]{2,}')).Count
    $junk = ([regex]::Matches($t, '[^\w\sА-Яа-яЁё.,;:!?()«»„“”\u2018\u2019"''№%/\\\-–—+=*<>\[\]§@&#$°²³×·…|]')).Count
    return $mixed + $junk
}
function TextScore([string]$t) { return (TextGood $t) + 0.5 * ([regex]::Matches($t, '\d+')).Count - 2 * (TextBad $t) }
function TextQuality([string]$t) { $g = TextGood $t; $b = TextBad $t; return $g / [Math]::Max(1, $g + $b) }

function OcrSoftware($ras) {
    $dec = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($ras)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bmp = Await ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $ocr = Await ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
    # слова с положением: строки и ячейки таблиц собираются по координатам, а не в порядке, в каком их выдало распознавание
    $items = New-Object Collections.ArrayList
    # строку берём такой, как её собрало распознавание (при перекосе слова соседних строк не смешиваются):
    # у всех слов строки одна высота Y — середина строки; ячейки делятся по промежуткам между словами
    foreach ($line in $ocr.Lines) {
        $ys = @(); $hs = @()
        foreach ($w in $line.Words) { $ys += ($w.BoundingRect.Y + $w.BoundingRect.Height / 2); $hs += $w.BoundingRect.Height }
        if ($ys.Count -eq 0) { continue }
        $ys = @($ys | Sort-Object); $hs = @($hs | Sort-Object)
        $lineY = $ys[[int][Math]::Floor($ys.Count / 2)]
        $lineH = [Math]::Max(4.0, $hs[[int][Math]::Floor($hs.Count / 2)])
        foreach ($w in $line.Words) {
            $b = $w.BoundingRect
            [void]$items.Add([pscustomobject]@{ X = $b.X; X2 = $b.X + $b.Width; Y = $lineY; S = $lineH; T = $w.Text; Sp = $true })
        }
    }
    return Layout $items 1.5
}
function OcrBytes([byte[]]$png) {
    $ms = New-Object IO.MemoryStream(, $png)
    $ras = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($ms)
    try { return OcrSoftware $ras } finally { $ms.Dispose() }
}
function StreamBytes($stream) {
    $in = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($stream.GetInputStreamAt([uint64]0))
    $ms = New-Object IO.MemoryStream
    $in.CopyTo($ms)
    return , $ms.ToArray()
}

# ---------- распознавание страниц: половинками страницы — крупнее шрифт, точнее цифры ----------
$maxDim = 2600
try { $maxDim = [int][Windows.Media.Ocr.OcrEngine]::MaxImageDimension } catch { }
# лучший текст по изображению: улучшенное; если текст «грязный» — ещё чёрно-белое и исходное
function OcrBest([byte[]]$png) {
    if ($script:prep) {
        try {
            $vars = [OcrPrep]::Prepare($png)
            $script:prepInfo = [OcrPrep]::LastInfo
            $best = OcrBytes $vars[0]; $bestScore = TextScore $best; $name = 'улучшенный'
            if ((TextQuality $best) -lt 0.97) {
                $t = OcrBytes $vars[1]; $sc = TextScore $t
                if ($sc -gt $bestScore) { $best = $t; $bestScore = $sc; $name = 'чёрно-белый' }
                if ((TextQuality $best) -lt 0.85) {
                    $t = OcrBytes $png; $sc = TextScore $t
                    if ($sc -gt $bestScore) { $best = $t; $bestScore = $sc; $name = 'исходный' }
                }
            }
            $script:variants[$name]++
            return $best
        } catch {
            Log ('Улучшение изображения не сработало, дальше распознаю как есть: ' + $_.Exception.Message)
            $script:prep = $false
        }
    }
    $script:variants['исходный']++
    return OcrBytes $png
}
# две половины страницы перекрываются на 6 %: строки, попавшие в обе, оставляем один раз
function JoinHalves([string]$top, [string]$bottom) {
    $a = @($top -split "\r?\n" | Where-Object { $_.Trim() -ne '' })
    $b = @($bottom -split "\r?\n" | Where-Object { $_.Trim() -ne '' })
    $skip = 0
    for ($k = [Math]::Min(8, [Math]::Min($a.Count, $b.Count)); $k -ge 1 -and $skip -eq 0; $k--) {
        $same = $true
        for ($i = 0; $i -lt $k; $i++) { if ($a[$a.Count - $k + $i].Trim() -ne $b[$i].Trim()) { $same = $false; break } }
        if ($same) { $skip = $k }
    }
    # строка на самом срезе бывает распознана по-разному — первую строку низа, совпадающую с одной из последних строк верха, тоже убираем
    if ($skip -eq 0 -and $b.Count -gt 0) {
        for ($i = [Math]::Max(0, $a.Count - 4); $i -lt $a.Count; $i++) { if ($a[$i].Trim() -eq $b[0].Trim()) { $skip = 1 } }
    }
    $rest = @(); if ($b.Count -gt $skip) { $rest = $b[$skip..($b.Count - 1)] }
    return (($a + $rest) -join "`r`n") + "`r`n"
}
function OcrRegion($page, [double]$y, [double]$h, [bool]$useRect) {
    $W = [Math]::Min(2400.0, $maxDim)
    $scale = [Math]::Min($W / [Math]::Max(1.0, $page.Size.Width), $maxDim / [Math]::Max(1.0, $h))
    $opt = New-Object Windows.Data.Pdf.PdfPageRenderOptions
    if ($useRect) { $opt.SourceRect = New-Object Windows.Foundation.Rect(0, $y, $page.Size.Width, $h) }
    $opt.DestinationWidth = [uint32][Math]::Floor($page.Size.Width * $scale)
    $opt.DestinationHeight = [uint32][Math]::Floor($h * $scale)
    $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
    try {
        AwaitAction ($page.RenderToStreamAsync($stream, $opt))
        return OcrBest (StreamBytes $stream)
    } finally { $stream.Dispose() }
}
# картинка (jpg, png, tif — и многостраничный tif): каждая страница половинками, ширина ~2400 точек
function ScaledPng($bmp, $src) {
    $w = [Math]::Min(2400.0, $maxDim); $scale = $w / $src.Width; $h = $src.Height * $scale
    if ($h -gt $maxDim) { $scale = $maxDim / $src.Height; $w = $src.Width * $scale; $h = $maxDim }
    $out = New-Object Drawing.Bitmap([int]$w, [int]$h)
    $g = [Drawing.Graphics]::FromImage($out)
    $g.InterpolationMode = [Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.Clear([Drawing.Color]::White)
    $g.DrawImage($bmp, (New-Object Drawing.Rectangle(0, 0, [int]$w, [int]$h)), $src, [Drawing.GraphicsUnit]::Pixel)
    $g.Dispose()
    $ms = New-Object IO.MemoryStream
    $out.Save($ms, [Drawing.Imaging.ImageFormat]::Png)
    $out.Dispose()
    return , $ms.ToArray()
}
function ImageText([string]$path) {
    Add-Type -AssemblyName System.Drawing
    $img = [Drawing.Image]::FromFile($path)
    try {
        $pages = 1
        try { $pages = $img.GetFrameCount([Drawing.Imaging.FrameDimension]::Page) } catch { $pages = 1 }
        $total = $pages
        $pages = [Math]::Min($pages, $MaxPages)
        $sb = New-Object Text.StringBuilder
        $watch = [Diagnostics.Stopwatch]::StartNew()
        for ($i = 0; $i -lt $pages; $i++) {
            if ($watch.Elapsed.TotalSeconds -gt $MaxSeconds) { $script:cutNote = 'распознано ' + $i + ' стр. за отведённое время'; break }
            if ($total -gt 1) { [void]$img.SelectActiveFrame([Drawing.Imaging.FrameDimension]::Page, $i) }
            $bmp = New-Object Drawing.Bitmap($img)
            try {
                # фото с телефона: поворот из EXIF (0x0112)
                if ($total -eq 1) {
                    try {
                        if ($img.PropertyIdList -contains 0x0112) {
                            $o = [int]$img.GetPropertyItem(0x0112).Value[0]
                            if ($o -eq 3) { $bmp.RotateFlip([Drawing.RotateFlipType]::Rotate180FlipNone) }
                            elseif ($o -eq 6) { $bmp.RotateFlip([Drawing.RotateFlipType]::Rotate90FlipNone) }
                            elseif ($o -eq 8) { $bmp.RotateFlip([Drawing.RotateFlipType]::Rotate270FlipNone) }
                        }
                    } catch { }
                }
                $W = $bmp.Width; $H = $bmp.Height
                if ($H -gt 1.2 * $W) {
                    $top = OcrBest (ScaledPng $bmp (New-Object Drawing.Rectangle(0, 0, $W, [int]($H * 0.53))))
                    $bottom = OcrBest (ScaledPng $bmp (New-Object Drawing.Rectangle(0, [int]($H * 0.47), $W, ($H - [int]($H * 0.47)))))
                    [void]$sb.Append((JoinHalves $top $bottom))
                } else {
                    [void]$sb.Append((OcrBest (ScaledPng $bmp (New-Object Drawing.Rectangle(0, 0, $W, $H)))))
                }
            } finally { $bmp.Dispose() }
            [void]$sb.AppendLine('')
        }
        return @{ Text = $sb.ToString(); Pages = $total }
    } finally { $img.Dispose() }
}
$script:halves = $true

# ---------- шифрование текста для проверки распознавания (выгрузка «тексты для проверки») ----------
# Скрываются ФИО, названия организаций, адреса, телефоны, e-mail, паспорта, СНИЛС, кадастровые номера и длинные номера (ИНН, счета).
# Суммы, площади, даты, сроки и формулировки остаются — по ним проверяется распознавание. Исходный текст в 1С не сохраняется.
$TERMS = 'арендатор|арендодатель|субарендатор|сторона|стороны|договор|помещение|помещения|объект|товар|поставщик|покупатель|продавец|заказчик|исполнитель|подрядчик|имущество|акт|спецификация|приложение|здание|участок|ссудодатель|ссудополучатель|лизингодатель|лизингополучатель|агент|принципал|залогодатель|залогодержатель|банк|гарант|поручитель|недвижимость|площадк\w*|арендуем\w*\s+площад\w*|обеспечительн\w*\s+(?:взнос|плат[её]ж)\w*|продукци\w*|основн\w*\s+издели\w*|эдо|чоп|госзаказ|гоз|контракт|государственн\w*\s+контракт'
# названия законов и документов в кавычках («О пожарной безопасности», «Об охране окружающей среды») — не организации
$LAWS = '^\s*(?:О|Об|Обо)\s+[а-яё]|(?:закон|кодекс|правил|положени|порядок|устав|регламент|инструкци)\w*\s|безопасност|благоустройств|благополучи|обороне|заказе|расторжени|требовани'
function AnCode($dict, [string]$pref, [string]$key) {
    $k = ($key.Trim().ToLower() -replace '\s+', ' ')
    if (-not $dict.ContainsKey($k)) { $dict[$k] = $pref + '-' + ($dict.Count + 1) }
    return $dict[$k]
}
function Anonymize([string]$t) {
    $script:anOrg = @{}; $script:anFio = @{}
    $t = [regex]::Replace($t, '(?<=\d)\(\)', '0')   # «5():33» — ноль, распознанный как скобки
    $t = [regex]::Replace($t, '[\w.+\-]+@[\w\-]+\.[\w.\-]+', '[e-mail]')
    $t = [regex]::Replace($t, '(?<!\d)(?:\+7|8)[\s\-]*\(?\d{3,5}\)?[\s\-]*\d{1,3}[\s\-]*\d{2}[\s\-]*\d{2}(?!\d)', '[телефон]')
    $t = [regex]::Replace($t, '(?i)(паспорт\w*)[^.;]{0,120}?\d{2}\s?\d{2}\s*(?:№|N)?\s*\d{6}', '$1 [скрыто]')
    $t = [regex]::Replace($t, '(?i)(выдан\w*)\s[^;]{0,160}?(?=\d{1,2}\.\d{1,2}\.\d{4}|код\s+подразд|;|$)', '$1 [скрыто] ')
    $t = [regex]::Replace($t, '(?i)код\s+подразделения\s*:?\s*\d{3}\s*-\s*\d{3}', 'код подразделения [скрыто]')
    $t = [regex]::Replace($t, '(?<!\d)\d{3}-\d{3}-\d{3}\s?\d{2}(?!\d)', '[СНИЛС]')
    $t = [regex]::Replace($t, '(?<!\d)\d{2}:\d{2}:\d{5,7}:\d{1,6}(?!\d)', '[кадастровый номер]')
    # адрес — до ИНН / телефона / площади / кадастра / «именуемый» и т. п. (площадь остаётся)
    $stop = '(?:\b(?:ИНН|ОГРН|КПП|ОКПО|БИК|тел|факс|e-mail|р/с|р/сч|к/с)\b|расч\w*\s+сч|корр?\w*\s+сч|банк|общ\w*\s+площад|площад|кадастр|этаж|именуем|далее|\()'
    $t = [regex]::Replace($t, '(?i)((?:юридическ\w*\s+|почтов\w*\s+|фактическ\w*\s+)?адрес\w*(?:\s+местонахождения|\s+регистрации)?\s*:?\s*)(?!\[)((?:(?!;|' + $stop + ')[^\n]){5,200}?)(?=;|,?\s*' + $stop + '|\n|$)', '$1[адрес] ')
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])(?:ул[.,]|улица|пр-т|проспект|пер\.|переулок|ш\.|шоссе|наб\.|набережная|бульвар|б-р|проезд|пл\.|площадь|мкр\.?)\s*[А-ЯЁ0-9][^,;|\n]{1,40}', '[улица]')
    # улица без «ул.»: «Садовая, владение 5/1», «Ленина, д. 7»
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])[А-ЯЁ][а-яё]{3,}(?=,?\s*(?:владение|влад\.?|вл\.?|д\.|дом)\s*\d)', '[улица]')
    # город и район без «г.»: «г.о. Энск», «г; Энск», «Энского района», «Энск, [улица]»
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])((?:г\.\s?о\.|г[;,]|город(?:ской\s+округ)?|м\.\s?о\.|пос\.|р\.\s?п\.)\s*)[А-ЯЁ][а-яё\-]{2,}', '$1[адрес]')
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])[А-ЯЁ][а-яё]+(?:ого|ий|ой|ий)\s+(?=(?:района|р-на|р-н|муниципальн\w*\s+район\w*|городск\w*\s+округ\w*))', '[адрес] ')
    # «Лихачевский проспект», «Садовый проезд»; город перед улицей: «Энск [улица]»
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])[А-ЯЁ][а-яё]+(?:ий|ый|ой|ая|ое)\s+(?=(?:проспект|пр-кт|проезд|переулок|бульвар|шоссе|тупик)(?![а-яё]))', '[улица] ')
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])[А-ЯЁ][а-яё]{3,}(?=,?\s*\[улица\])', '[адрес]')
    # «ул.», распознанное как «л.»: «л. Садовая»
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])л\.\s?[А-ЯЁ][а-яё]{2,}(?:\s+[а-яё]{2,})?', '[улица]')
    # город с испорченной точкой: «г•. Энск», «г ; Энск»; обрывок названия после [адрес] («[адрес] пино»)
    $t = [regex]::Replace($t, '(?<!\d\s?)(?<![А-Яа-яЁё])г\s?[•·.,;]{1,2}\s*(?!\[)[А-ЯЁ][а-яё\-]{2,}', 'г. [адрес]')
    $t = [regex]::Replace($t, '\[адрес\]\s+[а-яё]{2,5}(?=[,\s]|$)', '[адрес]')
    # город отдельной строкой в шапке договора («Энск»)
    $t = [regex]::Replace($t, '(?m)^\s*[А-ЯЁ][а-яё]{2,}ск\s*$', '[адрес]')
    # село, деревня: «Энское, с. …»
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])[А-ЯЁ][а-яё]{3,}(?=,\s*(?:с\.|д\.\s?[А-ЯЁ]|пос\.|п\.|РП|р\.\s?п\.)\s)', '[адрес]')
    # регион: «Энской области», «Энского края», «Энской Республики»; округ, район, микрорайон: «округ Энский», «р-н Энский», «м/р Энский»
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])[А-ЯЁ][а-яё]+(?:ской|ская|ский|скую|ском|ского|ое|ой|ая|ий)\s+(?=(?:област|обл\.|кра[йяюе]|[Рр]еспублик|автономн))', '[регион] ')
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])((?:[Рр]еспублик\w*|округ\w*|р-н|район\w*|м/р|мкр\.?|мф|микрорайон\w*)\s+)[А-ЯЁ][а-яё]+', '$1[адрес]')
    # почтовый индекс перед городом / областью
    $t = [regex]::Replace($t, '(?<![\d*])[1-6]\d{5}(?=\s?,?\s*(?:\[|Банк-|г\.|г\s|[А-ЯЁ][а-яё]+\s|обл))', '******')
    # банк по названию: «Энскбанк», «ЭНСКБАНК» (банк — не тайна, но по нему видно, где счёт)
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё\-])[А-ЯЁа-яё]{3,}(?i:банк)[А-Яа-яЁё]*', '[банк]')
    # телефоны без «+7»: «496 123-4567», «(3522), 47-19-13», «тел.: 12-34-56»
    $t = [regex]::Replace($t, '(?<![\d,.])\d{3}\s\d{3}-\d{4}(?!\d)', '[телефон]')
    $t = [regex]::Replace($t, '\(\d{3,5}\)[,\s]*\d{1,3}-\d{2}-\d{2}(?!\d)', '[телефон]')
    $t = [regex]::Replace($t, '(?i)((?:тел\w*|факс)\.?\s*[:.]?\s*)(?!\[)\d[\d\s()\-+]{5,}\d', '$1[телефон]')
    # сокращение организации в номере договора: «№ 6АБВ», «Договор АБВГ-1160/25», «У2АБВ• 1160» — буквы звёздочками
    $t = [regex]::Replace($t, '(?i)(?<=(?:№|(?<![А-Яа-яЁё])N[29Q]?|(?<![А-Яа-яЁё])У2|Л\}|Jf2|договор\w*)\s?)(?!(?:аренды|поставки|купли|перевозки|подряда|займа|оказания|субаренды|о\s|об\s|на\s)\b)(?<![А-Яа-яЁёA-Za-z])[^\s«"]{3,25}', {
            param($m) [regex]::Replace($m.Value, '[А-ЯЁЉЈA-Z]{3,}', '***')
        })
    # организации: название в кавычках после формы (ООО «…», Общество с ограниченной ответственностью «…»)
    # OCR: «000» и «OOO» вместо «ООО», кавычки «”…”», «<<…>>», «“…“», форма и название в разных ячейках таблицы (« | ») или строках
    $forms = '(?:ООО|АО|ПАО|ЗАО|ОАО|НАО|АНО|ФГУП|ФГБУ|МУП|ГУП|ТОО|НКО|000|OOO|ОOO|OОО|обществ\w*\s+с\s+ограниченной\s+ответственностью|(?:публичн\w*\s+|непубличн\w*\s+)?акционерн\w*\s+обществ\w*)'
    $t = [regex]::Replace($t, '(?i)(' + $forms + ')\s*(?:\|\s*)?(?:<<|[«"„“”])([^»"“”<>]{2,80}?)(?:>>|[»"“”])', { param($m) $m.Groups[1].Value + ' «' + (AnCode $script:anOrg 'Организация' ($m.Groups[2].Value -replace '\s+', ' ')) + '»' })
    # прочие названия в кавычках, кроме дат («01»), терминов договора («Арендатор», «Товар») и названий законов
    $t = [regex]::Replace($t, '(?:<<|[«"„“”])([^»"“”<>\n]{2,80})(?:>>|[»"“”])', {
            param($m)
            $inner = $m.Groups[1].Value
            if ($inner -match '^[\d\s.]+$' -or $inner.Trim() -match ('^(?:' + $TERMS + ')\w{0,3}$') -or $inner -match '^(?:Организация|ФИО)-\d') { return $m.Value }
            # «31» с «З» вместо «3» («З1») — дата, а не название
            if ($inner.Trim().Length -le 3 -and $inner -match '\d') { return $m.Value }
            # строчными только сокращение из 2–5 букв («абв») — название; прочие строчные — обычные слова
            if ($inner -cnotmatch '[А-ЯЁA-Z]' -and $inner.Trim() -notmatch '^[а-яё]{2,5}$') { return $m.Value }
            if ($inner -match $LAWS) { return $m.Value }
            # термин договора: «(далее - «Помещение»)», «(далее — «Обеспечительный взнос»)»
            $before = $t.Substring([Math]::Max(0, $m.Index - 25), [Math]::Min(25, $m.Index))
            if ($before -match '(?i)далее\W{0,6}$|именуем\w*\W{0,12}$') { return $m.Value }
            return '«' + (AnCode $script:anOrg 'Организация' $inner) + '»'
        })
    # обрывок названия: слова прямо перед закрывающей кавычкой без открывающей («… Фиксинг Текнолоджис»», «ПРОМЖЕЛДОРТРАНС“») —
    # начало названия съело распознавание или оно в соседней ячейке
    $t = [regex]::Replace($t, '(?<![\w«"„“”<\-])((?:[A-Za-zА-Яа-яЁё][\w\-]{2,}\s?){1,3})(?:>>|[»”“])', {
            param($m)
            $b = $t.Substring([Math]::Max(0, $m.Index - 60), [Math]::Min(60, $m.Index))
            $nl = $b.LastIndexOf("`n"); if ($nl -ge 0) { $b = $b.Substring($nl + 1) }
            if ($b -match '[«"„“”]|<<') { return $m.Value }
            $w = $m.Groups[1].Value.Trim()
            if ($w -match '^(?:Организация|ФИО)-\d' -or $w.Trim() -match ('^(?:' + $TERMS + ')\w{0,3}$')) { return $m.Value }
            return '«' + (AnCode $script:anOrg 'Организация' $w) + '»'
        })
    # кавычка открыта, а закрывающей нет до конца строки: «“Энск-Логистик» распознано как «“Энск-»
    $t = [regex]::Replace($t, '(?m)(?:<<|[«"„“])\s*([А-ЯЁA-Z][^»"“”<>\r\n]{1,40}?)\s*$', { param($m) if ($m.Groups[1].Value -match '^(?:Организация|ФИО)-\d') { return $m.Value }; '«' + (AnCode $script:anOrg 'Организация' $m.Groups[1].Value) + '»' })
    # ФИО: ИП …, «Фамилия Имя Отчество», «И.И. Фамилия», «Фамилия И.И.»
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])(?:ИП|индивидуальн\w*\s+предпринимател\w*)\s+([А-ЯЁ][а-яё]+(?:\s+[А-ЯЁ][а-яё]+){0,2}|[А-ЯЁ][а-яё]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.)', { param($m) $m.Value.Replace($m.Groups[1].Value, (AnCode $script:anFio 'ФИО' $m.Groups[1].Value)) })
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])[А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)?\s+[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+(?:вич|вна|чна|ична|оглы|кызы)[а-яё]{0,3}(?![А-Яа-яЁё])', { param($m) AnCode $script:anFio 'ФИО' $m.Value })
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё.])[А-ЯЁ]\.\s?[А-ЯЁ]\.?\s?[А-ЯЁ][а-яё]{2,}(?:-[А-ЯЁ][а-яё]+)?', { param($m) AnCode $script:anFio 'ФИО' $m.Value })
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])[А-ЯЁ][а-яё]{2,}(?:-[А-ЯЁ][а-яё]+)?\s[А-ЯЁ]\.\s?[А-ЯЁ]\.(?![А-Яа-яЁё])', { param($m) AnCode $script:anFio 'ФИО' $m.Value })
    # отчество отдельно и обрывки ФИО распознавания: «Валерьевича», «ИВАНОВИЧ», «рьевич»; «енков А.В.», «Мище | И.С.»
    $t = [regex]::Replace($t, '(?i)(?<![а-яё])[а-яё]{2,}(?:евич|ович|евна|овна|ична|инична|евнич|овнич|веич|аеич|ьич)(?:а|у|ем|ом|е|ой|ы)?(?![а-яё])', '[отчество]')
    # имя и фамилия перед отчеством: «Иванова Ивана [отчество]» (и с ошибками распознавания)
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё\-])(?:[А-ЯЁ][А-Яа-яЁё•]{1,}\s+){1,2}(?=\[отчество\])', { param($m) if ($m.Value -match '^(?:ФИО|Организация|Генеральн|Директор)') { return $m.Value }; (AnCode $script:anFio 'ФИО' $m.Value) + ' ' })
    $t = [regex]::Replace($t, '(?<![А-Яа-яЁё])[А-Яа-яЁё]{3,}\s*\|?\s*\.?[А-ЯЁ]\.\s?(?:[А-ЯЁ]\.?)?(?=[\s/|,]|$)(?<![Пп]\.)', { param($m) if ($m.Value -match '^(?:ФИО|Организация)') { return $m.Value }; AnCode $script:anFio 'ФИО' $m.Value })
    # фамилия в подписи после «/» или «|»: «/ Сидоров /», «| .Петрова»
    $t = [regex]::Replace($t, '(?<=[/.|]\s?)[А-ЯЁ][а-яё]{2,}(?:ов|ев|ёв|ин|ын|ский|цкий|енко|ук|юк|ова|ева|ина|ская|цкая)(?![а-яё])', { param($m) AnCode $script:anFio 'ФИО' $m.Value })
    # фамилия одна в строке подписи, с мусором распознавания: «Сидоров/», «ПетроваЈ»
    $t = [regex]::Replace($t, '(?m)^\s*[А-ЯЁ][а-яё]{2,}(?:ов|ев|ёв|ин|ын|ова|ева|ина|ский|цкий|енко)[^А-Яа-яЁё\r\n]{0,4}\s*$', { param($m) AnCode $script:anFio 'ФИО' $m.Value.Trim() })
    # почта, испорченная распознаванием: «E-mail: info Iastika abc1990.ги», «mr.ivanovQlist,ru», «… 1990.ru»
    $t = [regex]::Replace($t, '(?im)((?<![\w])(?:e-?\s?mail|e-?nzil|ernail|e-?mai1|эл\.?\s*почт\w*)\s*[:.]?\s*)(?!\[e-mail\]\s*(?:\||$))[^|\n;]{3,60}?(?=\s*\||\s*$|;|\s+тел)', '$1[e-mail]')
    $t = [regex]::Replace($t, '(?i)[\w.\-\[\]]*\d{3,}\s?\.\s?(?:ru|ги|рф|com)\b', '[сайт]')
    $t = [regex]::Replace($t, '(?i)(?<![\w.])[a-z][\w.\-]*[Q@][a-z\w\-]+[.,](?:ru|ги|com|net|рф)\b', '[e-mail]')
    # счета с пробелами и дефисами («407 068 104 000 003 186 18»), БИК с буквой «О» («БИКО44525555»)
    $t = [regex]::Replace($t, '(?<![\d.,*])\d(?:[ \-]?\d){14,24}(?![\d,.]*\d)', { param($m) '*' * ($m.Value -replace '\D', '').Length })
    $t = [regex]::Replace($t, '(?i)(БИК)\s*[:.]?\s*[ОO]?\d{8,9}(?!\d)', '$1 *********')
    # кадастровые номера с пробелами («50:33 :0040121 :29», «50:33: 10:00379:069»), записи ЕГРН и номера свидетельств о праве
    $t = [regex]::Replace($t, '(?<!\d)\d{2}\s?:\s?\d{2}\s?:\s?(?:\d{1,2}\s?:\s?)?\d{5,7}\s?:\s?\d{1,6}(?!\d)', '[кадастровый номер]')
    $t = [regex]::Replace($t, '(?<!\d)\d{2}\s?-\s?\d{2}\s?/\s?\d{2}\s?-\s?\d{2}\s?/\s?\d{4}\s?-\s?\d{1,4}(?:\.\d)?', '[номер записи]')
    $t = [regex]::Replace($t, '(?<![\w])\d{2}\s?-\s?[A-ZА-ЯЁ]{2,3}\s*(?:N|№)?\s*\d{6,7}(?!\d)', '[номер свидетельства]')
    # длинные номера: ИНН, ОГРН, счета, БИК
    $t = [regex]::Replace($t, '\d{9,}', { param($m) '*' * $m.Value.Length })
    return $t
}

# ---------- файлы: PDF, сканы-картинки, документы Word ----------
$EXTS = @('.pdf', '.jpg', '.jpeg', '.png', '.tif', '.tiff', '.bmp', '.docx')
foreach ($file in @(Get-ChildItem -LiteralPath $Dir -File | Where-Object { $EXTS -contains $_.Extension.ToLower() })) {
    $res = [ordered]@{}
    try {
        $ext = $file.Extension.ToLower()
        foreach ($k in @($script:variants.Keys)) { $script:variants[$k] = 0 }
        $script:cutNote = ''
        $pagesCount = 1
        $text = ''
        $source = ''
        $ocrUsed = $false
        if ($ext -eq '.docx') {
            $text = DocxText $file.FullName
            $source = 'документ Word'
        }
        elseif ($ext -eq '.pdf') {
            $sf = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($file.FullName)) ([Windows.Storage.StorageFile])
            $doc = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($sf)) ([Windows.Data.Pdf.PdfDocument])
            $pagesCount = [int]$doc.PageCount
            # 1) текстовый слой: если в PDF есть настоящий текст — он точнее любого распознавания
            try { $text = PdfText $file.FullName } catch { $text = '' }
            $layer = $text
            # текстовый слой берём, только если он нормальный (бывает «мусорный» слой от сканера с плохим распознаванием)
            if ((Cyrillic $text) -ge 300 -and (TextQuality $text) -ge 0.8) { $source = 'текст PDF' }
            else {
                # 2) скан — распознавание
                if ($engine -eq $null) { throw $noOcr }
                $sb = New-Object System.Text.StringBuilder
                $pages = [Math]::Min($pagesCount, $MaxPages)
                $watch = [Diagnostics.Stopwatch]::StartNew()
                for ($i = 0; $i -lt $pages; $i++) {
                    if ($watch.Elapsed.TotalSeconds -gt $MaxSeconds) { $script:cutNote = 'распознано ' + $i + ' стр. за отведённое время'; break }
                    $page = $doc.GetPage([uint32]$i)
                    $H = $page.Size.Height
                    $done = $false
                    if ($script:halves) {
                        try {
                            $top = OcrRegion $page 0 ($H * 0.53) $true
                            $bottom = OcrRegion $page ($H * 0.47) ($H * 0.53) $true
                            [void]$sb.Append((JoinHalves $top $bottom))
                            $done = $true
                        } catch { $script:halves = $false }
                    }
                    if (-not $done) { [void]$sb.Append((OcrRegion $page 0 $H $false)) }
                    [void]$sb.AppendLine('')
                    $page.Dispose()
                }
                $text = FixOcrDigits $sb.ToString()
                $source = 'распознавание скана'
                $ocrUsed = $true
                if ((Cyrillic $layer) -ge 300 -and (TextScore $layer) -gt (TextScore $text)) { $text = $layer; $source = 'текст PDF (лучше распознавания)'; $ocrUsed = $false }
            }
        }
        else {
            if ($engine -eq $null) { throw $noOcr }
            $img = ImageText $file.FullName
            $text = FixOcrDigits $img.Text
            $pagesCount = $img.Pages
            $source = 'распознавание картинки'
            $ocrUsed = $true
        }
        [IO.File]::WriteAllText($file.FullName + '.txt', $text, [Text.Encoding]::UTF8)
        # зашифрованная копия текста — для выгрузки «тексты для проверки» (исходный текст в 1С не попадает)
        try {
            $forCheck = $text; if ($forCheck.Length -gt 80000) { $forCheck = $forCheck.Substring(0, 80000) }
            [IO.File]::WriteAllText($file.FullName + '.anon.txt', (Anonymize $forCheck), [Text.Encoding]::UTF8)
        } catch { Log ('Шифрование текста для проверки не удалось: ' + $_.Exception.Message) }
        $res = Find $text
        if ($script:cutNote) { $res['Обрезано'] = $script:cutNote }
        if ($ocrUsed -and ($script:variants['улучшенный'] + $script:variants['чёрно-белый'] -gt 0)) {
            $parts = @(); foreach ($k in 'улучшенный', 'чёрно-белый', 'исходный') { if ($script:variants[$k] -gt 0) { $parts += ($k + ' ' + $script:variants[$k]) } }
            $res['Предобработка'] = $script:prepInfo + '; лучший вариант по частям страниц: ' + ($parts -join ', ')
        }
        $res['Качество'] = [Math]::Round((TextQuality $text) * 100)
        $res['Источник'] = $source
        $res['Страниц'] = $pagesCount
        $res['Символов'] = $text.Length
    } catch {
        $res['Ошибка'] = $_.Exception.Message
    }
    [IO.File]::WriteAllText($file.FullName + '.json', ($res | ConvertTo-Json -Depth 3), (New-Object Text.UTF8Encoding($false)))
}
Log 'ГОТОВО'
exit 0
