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
if ($engine -eq $null) {
    Log 'ОШИБКА: в Windows не установлено распознавание текста для русского языка. Параметры - Время и язык - Язык - Русский - Параметры - Распознавание текста (или администратор: Add-WindowsCapability -Online -Name Language.OCR~~~ru-RU~0.0.1.0).'
    exit 3
}

# ---------- поиск показателей в тексте ----------
# число: «1 500 000,00», «1500 000» (распознавание часто теряет пробел), «150000.00»
$NUM = '(\d{1,4}(?:[  ]\d{3})+(?:[.,]\d{1,2})?|\d+(?:[.,]\d{1,2})?)'
$M2 = '(?:кв\.?\s*м\b\.?|кв\.?\s*м\.|м\s?2\b|м²|квадратн\w*\s+метр\w*)'
$RUB = '(?:руб\w*\.?|₽|р\.)'
$MONTH = '(\d{1,2}|январ[ья]|феврал[ья]|марта?|апрел[ья]|мая|май|июн[ья]|июл[ья]|августа?|сентябр[ья]|октябр[ья]|ноябр[ья]|декабр[ья])'
$DATE = '«?(\d{1,2})»?\s*(?:\.|\s)\s*' + $MONTH + '\s*(?:\.|\s)\s*(\d{4})'

function ToNum([string]$s) {
    $t = ($s -replace '[\s ]', '') -replace ',', '.'
    $v = 0.0
    if ([double]::TryParse($t, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { return $v }
    return $null
}
function ToDate([string]$d, [string]$m, [string]$y) {
    $names = @('январ', 'феврал', 'март', 'апрел', 'ма', 'июн', 'июл', 'август', 'сентябр', 'октябр', 'ноябр', 'декабр')
    $mm = 0
    if ($m -match '^\d+$') { $mm = [int]$m } else {
        $low = $m.ToLower()
        for ($i = 0; $i -lt 12; $i++) { if ($low.StartsWith($names[$i])) { $mm = $i + 1; break } }
        if ($low.StartsWith('июн')) { $mm = 6 } elseif ($low.StartsWith('июл')) { $mm = 7 }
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
# цифры, сверенные с суммой прописью в скобках сразу после них: при расхождении верим прописи
# (в цифрах распознавание ошибается чаще: пропущенный пробел, «3» вместо «8»)
function Checked([string]$flat, $m, [int]$grp) {
    $g = $m.Groups[$grp]
    $digits = ToNum $g.Value
    $after = $flat.Substring($g.Index + $g.Length, [Math]::Min(260, $flat.Length - $g.Index - $g.Length))
    $w = [regex]::Match($after, '^\s*(?:руб\w*\.?\s*)?\(([^)]{3,250})\)')
    if ($w.Success) {
        $words = WordsToNum $w.Groups[1].Value
        if ($words -gt 0 -and ($digits -eq $null -or [Math]::Abs($words - [Math]::Floor($digits)) -gt 0.5)) { return @($words, 'по сумме прописью') }
    }
    return @($digits, '')
}
function Quote([string]$flat, $m) {
    $a = [Math]::Max(0, $m.Index - 60)
    $b = [Math]::Min($flat.Length, $m.Index + $m.Length + 40)
    return ('…' + $flat.Substring($a, $b - $a).Trim() + '…')
}
function Find([string]$text) {
    $r = [ordered]@{}
    $flat = ($text -replace '\s+', ' ')
    $opt = [Text.RegularExpressions.RegexOptions]::IgnoreCase

    # номер и дата договора
    $m = [regex]::Match($flat, 'договор\w*(?:\s+аренды)?[^№]{0,60}№\s*([\w\-/.]+)', $opt)
    if ($m.Success) { $r['Номер'] = $m.Groups[1].Value.TrimEnd('.') }
    $head = $flat.Substring(0, [Math]::Min(800, $flat.Length))
    $m = [regex]::Match($head, $DATE, $opt)
    if ($m.Success) { $r['ДатаДоговора'] = ToDate $m.Groups[1].Value $m.Groups[2].Value $m.Groups[3].Value }

    # площадь: сначала та, что рядом со словами «аренд», «передава», «помещени»
    $best = $null
    foreach ($m in [regex]::Matches($flat, 'площад\w*[^\d]{0,80}?' + $NUM + '\s*' + $M2, $opt)) {
        $before = $flat.Substring([Math]::Max(0, $m.Index - 120), [Math]::Min(120, $m.Index)).ToLower()
        if ($best -eq $null) { $best = $m }
        if ($before -match 'аренд|передава|помещени') { $best = $m; break }
    }
    if ($best -ne $null) { $r['Площадь'] = (Checked $flat $best 1)[0]; $r['ЦитатаПлощадь'] = Quote $flat $best }

    # ---- цены: все суммы в рублях с окружением, лучшая ставка за м² и лучшая плата за помещение ----
    # сумма: цифры, затем (необязательно) пропись в скобках, «руб.», копейки и снова пропись
    $MONEY = $NUM + '\s*(?:\(([^)]{2,250})\)\s*)?' + $RUB + '(?:\s*\d{1,2}\s*коп\w*\.?)?(?:\s*\(([^)]{2,200})\))?'
    $BAD = 'обеспечител|залог|гарантийн|депозит|штраф|пени|неустойк|коммунал|возмещ|переменн|электроэнерг|водоснабж|теплоснабж|страхов|госпошлин|задат|эксплуатацион|парков'
    $bestRate = $null; $bestTotal = $null
    foreach ($m in [regex]::Matches($flat, $MONEY, $opt)) {
        $val = ToNum $m.Groups[1].Value
        if ($val -eq $null -or $val -le 0) { continue }
        $words = 0
        foreach ($gi in 2, 3) { if ($words -eq 0 -and $m.Groups[$gi].Success) { $words = WordsToNum $m.Groups[$gi].Value } }
        $viaWords = $false
        if ($words -gt 0 -and [Math]::Abs($words - [Math]::Floor($val)) -gt 0.5) { $val = $words; $viaWords = $true }
        $bStart = [Math]::Max(0, $m.Index - 220)
        $before = $flat.Substring($bStart, $m.Index - $bStart).ToLower()
        $near = $before.Substring([Math]::Max(0, $before.Length - 90))
        $after = $flat.Substring($m.Index + $m.Length, [Math]::Min(160, $flat.Length - $m.Index - $m.Length)).ToLower()
        $after60 = $after.Substring(0, [Math]::Min(60, $after.Length))
        # сумма НДС («в т.ч. НДС 20% — 37 500 руб.») — не цена
        if ($near -match 'ндс[^а-яё]{0,15}(?:в\s+размере|составляет|сумм\w*)?[^а-яё]{0,15}$') { continue }
        $perM2 = ($after -match ('^\s*(?:\S+\s+){0,3}?(?:за|/|в)\s*(?:1\s*|один\s+|одн\w+\s+)?(?:\([^)]{0,20}\)\s*)?' + $M2)) -or
            ($near -match ('(?:за|/)\s*(?:1|один|одн\w+)?\s*(?:\([^)]{0,20}\)\s*)?' + $M2 + '[^\d]{0,60}$'))
        $perYear = ($after60 -match 'в\s+год|за\s+год|год[ау]?\b|ежегодн|годов') -and ($after60 -notmatch 'месяц')
        $perMonth = ($after60 + ' ' + $near) -match 'месяц|ежемесячн'
        $score = 0
        if ($before -match 'арендн\w*\s+плат|плат\w*\s+за\s+(?:аренд|пользован|помещени)|ставк|стоимост\w*\s+аренд|размер\w*\s+(?:арендн|плат)') { $score += 3 }
        if ($perMonth) { $score += 2 }
        if ($perYear) { $score += 1 }
        if ($near -match $BAD) { $score -= 10 }
        $vat = ''
        $tail = ($after + ' ' + $near)
        if ($tail -match 'в\s*т(?:ом)?\.?\s*ч(?:исле)?\.?\s*ндс|включая\s+ндс|с\s+учет\w*\s+ндс|с\s+учёт\w*\s+ндс|с\s+ндс') { $vat = 'с НДС' }
        elseif ($tail -match 'кроме\s+того\s+ндс|плюс\s+ндс|сверх\s+(?:того\s+)?ндс|ндс\s+начисляется\s+(?:дополнительно|сверх)|без\s+(?:учет\w*\s+|учёт\w*\s+)?ндс') { $vat = 'без НДС' }
        elseif ($tail -match 'ндс\s+не\s+облага|не\s+облага\w*\s+ндс|без\s+ндс\s+в\s+связи|упрощенн') { $vat = 'не облагается' }
        $c = [pscustomobject]@{ M = $m; Val = $val; Score = $score; Year = $perYear; Vat = $vat; Words = $viaWords }
        if ($perM2) { if ($bestRate -eq $null -or $c.Score -gt $bestRate.Score) { $bestRate = $c } }
        else { if ($bestTotal -eq $null -or $c.Score -gt $bestTotal.Score) { $bestTotal = $c } }
    }
    if ($bestRate -ne $null -and $bestRate.Score -gt -5) {
        $r['Ставка'] = $bestRate.Val
        if ($bestRate.Year) { $r['Ставка'] = [Math]::Round($bestRate.Val / 12, 2); $r['Проверить'] = 'ставка в договоре за год — пересчитана в месяц' }
        $r['ЦитатаСтавка'] = Quote $flat $bestRate.M
        if ($bestRate.Vat -ne '') { $r['НДСставки'] = $bestRate.Vat }
    }
    if ($bestTotal -ne $null -and $bestTotal.Score -ge 2) {
        $r['ВМесяц'] = $bestTotal.Val
        if ($bestTotal.Year) { $r['ВМесяц'] = [Math]::Round($bestTotal.Val / 12, 2); $r['Проверить'] = 'плата в договоре за год — пересчитана в месяц' }
        $r['ЦитатаВМесяц'] = Quote $flat $bestTotal.M
        if ($bestTotal.Vat -ne '') { $r['НДС'] = $bestTotal.Vat }
        if ($bestTotal.Words) { $r['Проверить'] = 'плата взята по сумме прописью (цифры распознаны иначе)' }
    }
    if (-not $r.Contains('НДС') -and $r.Contains('НДСставки')) { $r['НДС'] = $r['НДСставки'] }
    if (-not $r.Contains('НДС')) {
        if ($flat -match '(?i)ндс\s+не\s+облага|не\s+облага\w*\s+ндс|упрощенн\w*\s+систем') { $r['НДС'] = 'не облагается' }
        elseif ($flat -match '(?i)в\s*т(?:ом)?\.?\s*ч(?:исле)?\.?\s*ндс|включая\s+ндс') { $r['НДС'] = 'с НДС' }
    }
    $m = [regex]::Match($flat, 'ндс\D{0,25}?(\d{1,2})\s*%', $opt)
    if ($m.Success) { $r['СтавкаНДС'] = [int]$m.Groups[1].Value }

    # срок аренды — по приоритету: «срок аренды/действия … по <дата>», «действует до <дата>», «с <дата> по <дата>»,
    # «сроком на N месяцев» (от даты начала или договора); общий «срок … по <дата>» — последним (там бывают сроки оплаты)
    $srok = $null
    foreach ($pat in @(
            '(срок\w*\s+(?:аренды|действия|договора)[^;]{0,200}?)(?<![а-яё])(?:по|до)\s+' + $DATE,
            '(действ\w*[^;.]{0,60}?)(?<![а-яё])(?:по|до)\s+' + $DATE,
            '((?<![а-яё])с\s+' + $DATE + '\s*(?:г\.?|года)?\s*)(?:по|до)\s+' + $DATE)) {
        $m = [regex]::Match($flat, $pat, $opt)
        if ($m.Success) { $srok = $m; break }
    }
    if ($srok -ne $null) {
        $g = $srok.Groups
        if ($g.Count -ge 8) {
            $r['ДатаНачала'] = ToDate $g[2].Value $g[3].Value $g[4].Value
            $r['СрокДо'] = ToDate $g[5].Value $g[6].Value $g[7].Value
        } else { $r['СрокДо'] = ToDate $g[2].Value $g[3].Value $g[4].Value }
        $r['ЦитатаСрок'] = Quote $flat $srok
    }
    if (-not $r['СрокДо']) {
        $m = [regex]::Match($flat, 'сроком\s+на\s+(\d{1,3})\s*(?:\([^)]{0,40}\)\s*)?(?:календарн\w*\s+)?(месяц|год|лет)', $opt)
        if ($m.Success) {
            $n = [int]$m.Groups[1].Value
            if ($m.Groups[2].Value.ToLower() -ne 'месяц') { $n = $n * 12 }
            $r['СрокМесяцев'] = $n
            $from = $r['ДатаНачала']; if (-not $from) { $from = $r['ДатаДоговора'] }
            if ($from) { $r['СрокДо'] = ([datetime]::ParseExact($from, 'yyyy-MM-dd', $null)).AddMonths($n).AddDays(-1).ToString('yyyy-MM-dd') }
            $r['ЦитатаСрок'] = Quote $flat $m
        }
    }
    if (-not $r['СрокДо']) {
        $m = [regex]::Match($flat, 'срок\w*.{0,200}?(?<![а-яё])(?:по|до)\s+' + $DATE, $opt)
        if ($m.Success) { $r['СрокДо'] = ToDate $m.Groups[1].Value $m.Groups[2].Value $m.Groups[3].Value; $r['ЦитатаСрок'] = Quote $flat $m }
    }
    if ($flat -match '(?i)неопредел\w*\s+срок') { $r['Бессрочный'] = 1 }
    if ($flat -match '(?i)пролонгир|автоматически\s+продл|считается\s+продл\w*|продлевается\s+на\s+(?:тот\s+же|такой\s+же|каждый|следующ|аналогичн|один|1)') { $r['Пролонгация'] = 1 }

    # индексация, %
    $m = [regex]::Match($flat, 'индексац\w*[^%]{0,150}?(\d{1,2}(?:[.,]\d{1,2})?)\s*%', $opt)
    if ($m.Success) { $r['Индексация'] = ToNum $m.Groups[1].Value; $r['ЦитатаИндексация'] = Quote $flat $m }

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

    # адрес помещения
    $m = [regex]::Match($flat, 'по\s+адресу\s*:?\s*(.{10,160}?)(?:;|,\s*(?:общ|кадастр|именуем|для\s|этаж\w*\s+\d|пом\.?\s*\d)|\s\(далее|\.\s+\d+\.\d)', $opt)
    if ($m.Success) { $r['Адрес'] = $m.Groups[1].Value.Trim() }
    return $r
}

# ---------- файлы ----------
foreach ($pdf in Get-ChildItem -LiteralPath $Dir -Filter '*.pdf') {
    $res = [ordered]@{}
    try {
        $sf = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($pdf.FullName)) ([Windows.Storage.StorageFile])
        $doc = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($sf)) ([Windows.Data.Pdf.PdfDocument])
        $sb = New-Object System.Text.StringBuilder
        $pages = [Math]::Min([int]$doc.PageCount, $MaxPages)
        $watch = [Diagnostics.Stopwatch]::StartNew()
        for ($i = 0; $i -lt $pages; $i++) {
            if ($watch.Elapsed.TotalSeconds -gt $MaxSeconds) { $res['Обрезано'] = 'распознано ' + $i + ' стр. за отведённое время'; break }
            $page = $doc.GetPage([uint32]$i)
            $scale = [Math]::Min(2400.0 / [Math]::Max(1.0, $page.Size.Width), 3400.0 / [Math]::Max(1.0, $page.Size.Height))
            $opt = New-Object Windows.Data.Pdf.PdfPageRenderOptions
            $opt.DestinationWidth = [uint32][Math]::Floor($page.Size.Width * $scale)
            $opt.DestinationHeight = [uint32][Math]::Floor($page.Size.Height * $scale)
            $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
            AwaitAction ($page.RenderToStreamAsync($stream, $opt))
            $stream.Seek([uint64]0)
            $dec = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
            $bmp = Await ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
            $ocr = Await ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
            foreach ($line in $ocr.Lines) { [void]$sb.AppendLine($line.Text) }
            [void]$sb.AppendLine('')
            $page.Dispose()
            $stream.Dispose()
        }
        $text = $sb.ToString()
        [IO.File]::WriteAllText($pdf.FullName + '.txt', $text, [Text.Encoding]::UTF8)
        $cut = $res['Обрезано']
        $res = Find $text
        if ($cut) { $res['Обрезано'] = $cut }
        $res['Страниц'] = [int]$doc.PageCount
        $res['Символов'] = $text.Length
    } catch {
        $res['Ошибка'] = $_.Exception.Message
    }
    [IO.File]::WriteAllText($pdf.FullName + '.json', ($res | ConvertTo-Json -Depth 3), (New-Object Text.UTF8Encoding($false)))
}
Log 'ГОТОВО'
exit 0
