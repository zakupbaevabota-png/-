# Генерирует тестовый файл data\Выписка_27.11.2026.xlsx (PRD, раздел 8).
# Книга собирается напрямую в формате OOXML — Excel для запуска не нужен.
# Формулы сохраняются вместе с рассчитанными значениями, Excel пересчитает их при открытии.
# Все наименования, номера договоров и БИН/ИИН условные.
# Запуск: powershell -ExecutionPolicy Bypass -File tools\make_test_xlsx.ps1

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$inv = [Globalization.CultureInfo]::InvariantCulture

$root = Split-Path -Parent $PSScriptRoot
$outDir = Join-Path $root 'data'
New-Item -ItemType Directory -Force $outDir | Out-Null
$outFile = Join-Path $outDir 'Выписка_27.11.2026.xlsx'

$payDate = [DateTime]::new(2026, 11, 27)

# --- База договоров: Id, №, вид, страхователь, БИН/ИИН, начало, порядок оплаты, взнос, кол-во взносов в год
$contracts = @(
  @('C01','ОГ-2026-01184','ОГПО ВТС','ТОО «Алтын Жол Логистик»','101140012345','2026-11-20','Единовременно',24750,1),
  @('C02','КС-2026-00418','КАСКО','ТОО «Сарыарка Моторс»','090540004512','2026-11-25','Ежеквартально',185000,4),
  @('C03','ИМ-2026-00231','Имущество','АО «Шымкент Агро Трейд»','050340007781','2026-10-01','Ежеквартально',156400,4),
  @('C04','ДМС-2026-00077','ДМС','ТОО «Медисервис Юг»','120840019922','2026-09-01','Ежемесячно',120000,12),
  @('C05','ГПР-2026-00152','ГПО работодателя','ТОО «Кызылорда Строй Монтаж»','150240021118','2026-07-01','Ежеквартально',98500,4),
  @('C06','КС-2026-00433','КАСКО','ИП Жумабеков Е.С.','870315300456','2026-11-15','Ежемесячно',76300,12),
  @('C07','НС-2026-00512','НС','ТОО «Туркестан Энерго Сервис»','130640008834','2026-11-01','Единовременно',18200,1),
  @('C08','ИМ-2026-00245','Имущество','ТОО «Арай Маркет»','160940013367','2026-11-10','Ежеквартально',52000,4),
  @('C09','ОГ-2026-01207','ОГПО ВТС','Сейткали Айгерим Маратовна','920814450218','2026-11-26','Единовременно',15600,1),
  @('C10','ДМС-2026-00081','ДМС','ТОО «Озат Фарм»','140440025571','2026-10-15','Ежемесячно',30000,12),
  @('C11','НС-2026-00519','НС','ИП Абдрахманова Г.К.','780602400317','2026-11-20','Единовременно',9400,1),
  @('C12','ОГ-2026-01213','ОГПО ВТС','Нурланов Данияр Ерланович','950227350144','2026-11-27','Единовременно',12000,1),
  @('C13','ОГ-2026-01192','ОГПО ВТС','ТОО «Достык Транс»','110340016620','2026-11-22','Единовременно',21450,1),
  @('C14','НС-2026-00507','НС','ТОО «Береке Курылыс»','170540011209','2026-11-01','Ежеквартально',18700,4),
  @('C15','ОГ-2026-01199','ОГПО ВТС','Касымова Динара Болатовна','880913450721','2026-11-24','Единовременно',17500,1),
  @('C16','ИМ-2026-00238','Имущество','ТОО «Сырдария Агро Холдинг»','080740009953','2026-10-01','Ежеквартально',64000,4),
  @('C17','ДМС-2026-00079','ДМС','ТОО «Жетысу Логистик Центр»','140840030015','2026-10-01','Ежемесячно',31400,12),
  @('C18','ОГ-2026-01201','ОГПО ВТС','ТОО «Мерей Сервис»','190240005478','2026-11-25','Единовременно',17500,1),
  @('C19','НС-2026-00515','НС','ИП Оспанов Т.Б.','830418300652','2026-11-15','Единовременно',12800,1),
  @('C20','ГПР-2026-00149','ГПО работодателя','ТОО «Бирлик Металл»','101040022296','2026-08-01','Ежемесячно',18500,12),
  @('C21','КС-2026-00441','КАСКО','ТОО «Нур Авто Групп»','180340007712','2026-11-28','Единовременно',210000,1),
  @('C22','ДМС-2026-00083','ДМС','АО «Онтүстік Жарық»','060240004491','2026-12-01','Ежемесячно',85000,12),
  @('C23','ОГ-2026-01218','ОГПО ВТС','Тлеубаев Арман Серикович','990705350289','2026-11-30','Единовременно',14200,1),
  @('C24','ИМ-2026-00252','Имущество','ТОО «Кайнар Строй»','200140018806','2026-12-01','Единовременно',47300,1)
)
$byId = @{}; foreach ($c in $contracts) { $byId[$c[0]] = $c }

# --- Платежи выписки в порядке поступления: договор, № док, назначение, способ, сотрудник, время привязки
# Назначение с номером договора распознаётся автоматически; без номера — привязано вручную.
$payments = @(
  @('C02','1184','Оплата страховой премии (1-й взнос) по договору КАСКО № КС-2026-00418 от 25.11.2026, без НДС','Автоматически','','09:05'),
  @('C13','1185','Оплата за страхование автомобилей, без НДС','Вручную','Иванов','10:14'),
  @('C03','1186','Страховой взнос за IV кв. 2026 по дог. ИМ-2026-00231, без НДС','Автоматически','','09:05'),
  @('C04','1187','Взнос за ноябрь 2026 по договору ДМС-2026-00077 от 01.09.2026','Автоматически','','09:05'),
  @('C16','1188','Оплата по счёту № 318 от 20.11.2026','Вручную','Петров','10:22'),
  @('C05','1189','Оплата по договору ГПР-2026-00152 за IV квартал','Автоматически','','09:05'),
  @('C14','1190','Страховой взнос за IV квартал','Вручную','Иванов','10:31'),
  @('C01','1191','Оплата страховой премии по полису ОГ-2026-01184, без НДС','Автоматически','','09:05'),
  @('C06','1192','Ежемесячный взнос по КС-2026-00433','Автоматически','','09:05'),
  @('C15','1193','Страховка машина','Вручную','Иванов','11:05'),
  @('C07','1194','Страхование от несчастных случаев, дог. НС-2026-00512','Автоматически','','09:05'),
  @('C17','1195','Взнос по медстрахованию сотрудников за ноябрь','Вручную','Петров','11:40'),
  @('C08','1196','Оплата по договору страхования имущества ИМ-2026-00245','Автоматически','','09:05'),
  @('C19','1197','Страхование от НС','Вручную','Сидоров','12:03'),
  @('C09','1198','ОГПО ВТС ОГ-2026-01207 Сейткали А.М.','Автоматически','','09:05'),
  @('C10','1199','Взнос за ноябрь по ДМС-2026-00081','Автоматически','','09:05'),
  @('C18','1200','Оплата страховой премии, без НДС','Вручную','Петров','14:15'),
  @('C11','1201','Оплата по договору НС-2026-00519','Автоматически','','09:05'),
  @('C20','1202','Ежемесячный платёж по договору страхования','Вручную','Сидоров','15:47'),
  @('C12','1203','Полис ОГ-2026-01213 Нурланов Д.Е.','Автоматически','','09:05')
)

# ================= Мини-модель листа =================
# Стили (индексы cellXfs в styles.xml):
$S = @{ def=0; head=1; date=2; money=3; pct=4; bold=5; boldMoney=6; text=7; indent=8; title=9 }

function New-Sheet($name) { @{ name=$name; cells=@{}; maxR=0; maxC=0; widths=@(); freeze=0 } }
function Set-Cell($sh, $r, $c, $v, $style = 0, $formula = $null) {
  $sh.cells["$r,$c"] = @{ v=$v; s=$style; f=$formula }
  if ($r -gt $sh.maxR) { $sh.maxR = $r }; if ($c -gt $sh.maxC) { $sh.maxC = $c }
}
function Set-Row($sh, $r, $values, $styles) {
  for ($i = 0; $i -lt $values.Count; $i++) {
    $st = if ($styles -is [array]) { $styles[$i] } else { [int]$styles }
    Set-Cell $sh $r ($i + 1) $values[$i] $st
  }
}
function ColName([int]$c) { $s = ''; while ($c -gt 0) { $m = ($c - 1) % 26; $s = [char](65 + $m) + $s; $c = [int][Math]::Floor(($c - 1) / 26) }; $s }
function Esc([string]$s) { [Security.SecurityElement]::Escape($s) }

function Sheet-Xml($sh) {
  $sb = New-Object Text.StringBuilder
  [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
  if ($sh.freeze -gt 0) {
    $tl = "A$($sh.freeze + 1)"
    [void]$sb.Append("<sheetViews><sheetView workbookViewId=""0""><pane ySplit=""$($sh.freeze)"" topLeftCell=""$tl"" activePane=""bottomLeft"" state=""frozen""/></sheetView></sheetViews>")
  }
  if ($sh.widths.Count) {
    [void]$sb.Append('<cols>')
    for ($i = 0; $i -lt $sh.widths.Count; $i++) { [void]$sb.Append("<col min=""$($i+1)"" max=""$($i+1)"" width=""$($sh.widths[$i])"" customWidth=""1""/>") }
    [void]$sb.Append('</cols>')
  }
  [void]$sb.Append('<sheetData>')
  for ($r = 1; $r -le $sh.maxR; $r++) {
    $row = New-Object Text.StringBuilder
    for ($c = 1; $c -le $sh.maxC; $c++) {
      $cell = $sh.cells["$r,$c"]; if (-not $cell) { continue }
      $ref = (ColName $c) + $r
      $f = if ($cell.f) { '<f>' + (Esc $cell.f.TrimStart('=')) + '</f>' } else { '' }
      $v = $cell.v
      if ($null -eq $v -or ($v -is [string] -and $v -eq '' -and -not $cell.f)) {
        if ($cell.s) { [void]$row.Append("<c r=""$ref"" s=""$($cell.s)""/>") }
      } elseif ($v -is [string]) {
        if ($cell.f) { [void]$row.Append("<c r=""$ref"" s=""$($cell.s)"" t=""str"">$f<v>$(Esc $v)</v></c>") }
        else { [void]$row.Append("<c r=""$ref"" s=""$($cell.s)"" t=""inlineStr""><is><t xml:space=""preserve"">$(Esc $v)</t></is></c>") }
      } else {
        [void]$row.Append("<c r=""$ref"" s=""$($cell.s)"">$f<v>$(([double]$v).ToString('R', $inv))</v></c>")
      }
    }
    if ($row.Length) { [void]$sb.Append("<row r=""$r"">").Append($row.ToString()).Append('</row>') }
  }
  [void]$sb.Append('</sheetData></worksheet>')
  $sb.ToString()
}

# ================= Выписка =================
$d = $payDate.ToOADate()
$n = $payments.Count
$wsS = New-Sheet 'Выписка'
Set-Cell $wsS 1 1 'Выписка по счёту KZ12 9650 0000 1234 5678 (условный)' $S.title
Set-Cell $wsS 2 1 'Владелец счёта: АО «СК «Сырдария» (условное), БИН 990140000011'
Set-Cell $wsS 3 1 'Период: 27.11.2026 — 27.11.2026, валюта: KZT (₸)'
Set-Row $wsS 5 @('№ п/п','Дата','Номер документа','Плательщик','БИН/ИИН плательщика','Назначение платежа','Кредит, ₸') $S.head
$r = 6; $i = 0; $total = 0
foreach ($p in $payments) {
  $i++; $c = $byId[$p[0]]; $total += $c[7]
  Set-Row $wsS $r @($i, $d, $p[1], $c[3], $c[4], $p[2], $c[7]) @(0, $S.date, $S.text, 0, $S.text, 0, $S.money)
  $r++
}
$lastS = 5 + $n; $totRow = $lastS + 1
Set-Cell $wsS $totRow 6 'Итого обороты по кредиту' $S.bold
Set-Cell $wsS $totRow 7 $total $S.boldMoney "SUM(G6:G$lastS)"
$wsS.widths = @(7, 11, 11, 32, 15, 62, 15)

# ================= Результат привязки (этот лист загружается на сайт) =================
$wsR = New-Sheet 'Результат привязки'
Set-Row $wsR 1 @('Дата платежа','Номер документа','Плательщик','БИН/ИИН плательщика','Сумма','Назначение платежа','Статус привязки','№ договора','Вид страхования','Способ привязки','Сотрудник','Время привязки','Основание') $S.head
$r = 2
$paidBy = @{}
foreach ($p in $payments) {
  $c = $byId[$p[0]]
  $paidBy[$c[1]] = [double]$paidBy[$c[1]] + $c[7]
  if ($p[3] -eq 'Автоматически') { $why = "Номер договора $($c[1]) найден в назначении платежа" }
  else { $why = "Подобран по БИН/ИИН $($c[4]) и сумме взноса " + $c[7].ToString('#,##0', $inv).Replace(',', ' ') }
  Set-Row $wsR $r @($d, $p[1], $c[3], $c[4], $c[7], $p[2], 'Привязан', $c[1], $c[2], $p[3], $p[4], $p[5], $why) @($S.date, $S.text, 0, $S.text, $S.money, 0, 0, 0, 0, 0, 0, $S.text, 0)
  $r++
}
$lr = 1 + $n
$wsR.widths = @(11, 10, 30, 15, 13, 55, 11, 16, 16, 14, 11, 9, 52)
$wsR.freeze = 1

# ================= Договоры страхования =================
$wsC = New-Sheet 'Договоры страхования'
Set-Row $wsC 1 @('№ договора','Вид страхования','Страхователь','БИН/ИИН','Начало','Окончание','Страховая премия, ₸','Порядок оплаты','Взнос, ₸','Оплачено, ₸','Статус оплаты') $S.head
$r = 2; $paidCount = 0
foreach ($c in $contracts) {
  $st = [DateTime]::ParseExact($c[5], 'yyyy-MM-dd', $inv)
  $paid = [double]$paidBy[$c[1]]
  $status = if ($paid -ge $c[7]) { 'Оплачен взнос' } elseif ($paid -gt 0) { 'Частично' } else { 'Не оплачен' }
  if ($status -eq 'Оплачен взнос') { $paidCount++ }
  Set-Row $wsC $r @($c[1], $c[2], $c[3], $c[4], $st.ToOADate(), $st.AddYears(1).AddDays(-1).ToOADate(), ($c[7] * $c[8]), $c[6], $c[7]) @(0, 0, 0, $S.text, $S.date, $S.date, $S.money, 0, $S.money)
  Set-Cell $wsC $r 10 $paid $S.money "SUMIFS('Результат привязки'!`$E:`$E,'Результат привязки'!`$H:`$H,A$r)"
  Set-Cell $wsC $r 11 $status 0 "IF(J$r>=I$r,""Оплачен взнос"",IF(J$r>0,""Частично"",""Не оплачен""))"
  $r++
}
$wsC.widths = @(16, 18, 32, 15, 11, 11, 16, 15, 13, 13, 15)
$wsC.freeze = 1

# ================= Сводка (формулы) =================
$wsT = New-Sheet 'Сводка'
$R = "'Результат привязки'"
Set-Cell $wsT 1 1 'Сводка по распознаванию платежей за 27.11.2026' $S.title
Set-Row $wsT 3 @('Показатель','Платежей','Сумма, ₸','Доля, шт.') $S.head
$auto = @($payments | Where-Object { $_[3] -eq 'Автоматически' })
$man = @($payments | Where-Object { $_[3] -eq 'Вручную' })
function SumOf($list) { $s = 0; foreach ($p in $list) { $s += $byId[$p[0]][7] }; $s }
$lines = @(
  @('Всего', $n, $total, "COUNT($R!E2:E$lr)", "SUM($R!E2:E$lr)", $S.bold, $S.boldMoney),
  @('Распознано автоматически', $auto.Count, (SumOf $auto), "COUNTIFS($R!J2:J$lr,""Автоматически"")", "SUMIFS($R!E2:E$lr,$R!J2:J$lr,""Автоматически"")", 0, $S.money),
  @('Не распознано, привязано вручную', $man.Count, (SumOf $man), "COUNTIFS($R!J2:J$lr,""Вручную"")", "SUMIFS($R!E2:E$lr,$R!J2:J$lr,""Вручную"")", 0, $S.money)
)
$r = 4
foreach ($ln in $lines) {
  Set-Cell $wsT $r 1 $ln[0] $ln[5]
  Set-Cell $wsT $r 2 $ln[1] $ln[5] $ln[3]
  Set-Cell $wsT $r 3 $ln[2] $ln[6] $ln[4]
  Set-Cell $wsT $r 4 ($ln[1] / $n) $S.pct "B$r/`$B`$4"
  $r++
}
foreach ($emp in 'Иванов', 'Петров', 'Сидоров') {
  $lst = @($man | Where-Object { $_[4] -eq $emp })
  Set-Cell $wsT $r 1 $emp $S.indent
  Set-Cell $wsT $r 2 $lst.Count 0 "COUNTIFS($R!K2:K$lr,A$r)"
  Set-Cell $wsT $r 3 (SumOf $lst) $S.money "SUMIFS($R!E2:E$lr,$R!K2:K$lr,A$r)"
  Set-Cell $wsT $r 4 ($lst.Count / $n) $S.pct "B$r/`$B`$4"
  $r++
}
Set-Cell $wsT $r 1 'Сверка с выпиской (обороты − сумма привязанных)'
Set-Cell $wsT $r 3 0 $S.money "'Выписка'!G$totRow-C4"
$r += 2
Set-Cell $wsT $r 1 "Договоров с оплаченным взносом"
Set-Cell $wsT $r 2 $paidCount 0 "COUNTIF('Договоры страхования'!K2:K$(1 + $contracts.Count),""Оплачен взнос"")"
$r++
Set-Cell $wsT $r 1 "Договоров без оплаты"
Set-Cell $wsT $r 2 ($contracts.Count - $paidCount) 0 "COUNTIF('Договоры страхования'!K2:K$(1 + $contracts.Count),""Не оплачен"")"
$wsT.widths = @(46, 11, 16, 10)

# ================= Сборка пакета =================
$sheets = @($wsS, $wsC, $wsR, $wsT)

$styles = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2"><numFmt numFmtId="164" formatCode="dd.mm.yyyy"/><numFmt numFmtId="165" formatCode="#,##0.00"/></numFmts>
<fonts count="3"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="13"/><name val="Calibri"/><family val="2"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9E6EF"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="10">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="165" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/>
<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment indent="2"/></xf>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>
'@

$ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
$wbSheets = ''; $wbRels = ''
for ($k = 1; $k -le $sheets.Count; $k++) {
  $ct += "<Override PartName=""/xl/worksheets/sheet$k.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>"
  $wbSheets += "<sheet name=""$(Esc $sheets[$k-1].name)"" sheetId=""$k"" r:id=""rId$k""/>"
  $wbRels += "<Relationship Id=""rId$k"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet$k.xml""/>"
}
$ct += '</Types>'
$wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $wbRels + "<Relationship Id=""rId$($sheets.Count + 1)"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/></Relationships>"
$workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets>' + $wbSheets + '</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>'
$rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'

$parts = [ordered]@{
  '[Content_Types].xml' = $ct
  '_rels/.rels' = $rootRels
  'xl/workbook.xml' = $workbook
  'xl/_rels/workbook.xml.rels' = $wbRels
  'xl/styles.xml' = $styles
}
for ($k = 1; $k -le $sheets.Count; $k++) { $parts["xl/worksheets/sheet$k.xml"] = Sheet-Xml $sheets[$k-1] }

if (Test-Path $outFile) { Remove-Item $outFile -Force }
$utf8 = New-Object Text.UTF8Encoding $false
$zip = [IO.Compression.ZipFile]::Open($outFile, 'Create')
try {
  foreach ($name in $parts.Keys) {
    $e = $zip.CreateEntry($name, 'Optimal')
    $w = New-Object IO.StreamWriter($e.Open(), $utf8)
    $w.Write($parts[$name]); $w.Close()
  }
} finally { $zip.Dispose() }

# Контрольные цифры (PRD, раздел 8)
"Всего: $n платежей / $total ₸"
"Автоматически: $($auto.Count) / $(SumOf $auto) ₸"
"Вручную: $($man.Count) / $(SumOf $man) ₸"
foreach ($emp in 'Иванов', 'Петров', 'Сидоров') { $lst = @($man | Where-Object { $_[4] -eq $emp }); "  ${emp}: $($lst.Count) / $(SumOf $lst) ₸" }
"Договоров: $($contracts.Count), оплачено выпиской: $paidCount"
"Сохранено: $outFile"
