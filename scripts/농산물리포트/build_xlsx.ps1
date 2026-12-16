param([string]$JsonPath, [string]$OutPath)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
$data = Get-Content -Raw -Encoding utf8 $JsonPath | ConvertFrom-Json
function X([string]$s) { [Security.SecurityElement]::Escape($s) }
$entries = [ordered]@{}

# ── 셀 도우미 ──
function CStr($ref, $text, $style) { "<c r=`"$ref`" t=`"inlineStr`" s=`"$style`"><is><t xml:space=`"preserve`">$(X $text)</t></is></c>" }
function CNum($ref, $num, $style) { "<c r=`"$ref`" s=`"$style`"><v>$num</v></c>" }
function CFml($ref, $f, $val, $style, [switch]$str) {
  if ($str) { "<c r=`"$ref`" t=`"str`" s=`"$style`"><f>$(X $f)</f><v>$(X $val)</v></c>" }
  else { "<c r=`"$ref`" s=`"$style`"><f>$(X $f)</f><v>$val</v></c>" }
}
function Row($r, $cells, $ht) { if ($ht) { "<row r=`"$r`" ht=`"$ht`" customHeight=`"1`">$($cells -join '')</row>" } else { "<row r=`"$r`">$($cells -join '')</row>" } }
function Inv($v) { ([double]$v).ToString([Globalization.CultureInfo]::InvariantCulture) }

# 스타일 번호
$S = @{ def=0; h1=1; h2=2; muted=3; head=4; label=5; input=6; pct=7; totLabel=8; totNum=9; totPct=10; warn=11; link=12; kpi=13; section=14; totInput=15; text=16; num=17; headC=18 }

$NS_C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
$FONT = '맑은 고딕'
function Fill($hex) { "<a:solidFill><a:srgbClr val=`"$hex`"/></a:solidFill>" }
function TxPr($sz, $hex, $bold) { $b = if ($bold) { ' b="1"' } else { '' }; "<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=`"$sz`"$b>$(Fill $hex)<a:latin typeface=`"$FONT`"/><a:ea typeface=`"$FONT`"/></a:defRPr></a:pPr><a:endParaRPr lang=`"ko-KR`"/></a:p></c:txPr>" }
function StrCache($items) { $s = "<c:strCache><c:ptCount val=`"$($items.Count)`"/>"; for ($i=0; $i -lt $items.Count; $i++) { $s += "<c:pt idx=`"$i`"><c:v>$(X $items[$i])</c:v></c:pt>" }; $s + '</c:strCache>' }
function NumCache($items) { $s = "<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=`"$($items.Count)`"/>"; for ($i=0; $i -lt $items.Count; $i++) { $s += "<c:pt idx=`"$i`"><c:v>$($items[$i])</c:v></c:pt>" }; $s + '</c:numCache>' }
$PALETTE = @('E8772E','2F7F6F','F2B45A','6A9FB5','B85C6E','8A7FB8','9AA59C','C9A27E')

function ChartXml($q, $sheet, $first, $last) {
  $labels = @($q.items | % { [string]$_[0] }); $counts = @($q.items | % { [int]$_[1] })
  $ref = "'$sheet'"
  $title = ($q.title -replace '\s*\(.*$', '')
  $tx = "<c:tx><c:strRef><c:f>$(X "$ref!`$B`$5")</c:f>$(StrCache @('응답 수'))</c:strRef></c:tx>"
  $cat = "<c:cat><c:strRef><c:f>$(X "$ref!`$A`$${first}:`$A`$${last}")</c:f>$(StrCache $labels)</c:strRef></c:cat>"
  $val = "<c:val><c:numRef><c:f>$(X "$ref!`$B`$${first}:`$B`$${last}")</c:f>$(NumCache $counts)</c:numRef></c:val>"
  $titleXml = "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=`"1300`" b=`"1`"/></a:pPr><a:r><a:rPr lang=`"ko-KR`" sz=`"1300`" b=`"1`">$(Fill '1F2A2E')<a:latin typeface=`"$FONT`"/><a:ea typeface=`"$FONT`"/></a:rPr><a:t>$(X $title)</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=`"0`"/></c:title><c:autoTitleDeleted val=`"0`"/>"
  $noLine = '<a:ln><a:noFill/></a:ln>'
  if ($q.chart -eq 'doughnut') {
    $dpts = ''; for ($i=0; $i -lt $labels.Count; $i++) { $dpts += "<c:dPt><c:idx val=`"$i`"/><c:bubble3D val=`"0`"/><c:spPr>$(Fill $PALETTE[$i % 8])<a:ln w=`"19050`">$(Fill 'FFFFFF')</a:ln></c:spPr></c:dPt>" }
    $dl = "<c:dLbls><c:numFmt formatCode=`"0%`" sourceLinked=`"0`"/><c:spPr><a:noFill/>$noLine</c:spPr>$(TxPr 1000 'FFFFFF' $true)<c:showLegendKey val=`"0`"/><c:showVal val=`"0`"/><c:showCatName val=`"0`"/><c:showSerName val=`"0`"/><c:showPercent val=`"1`"/><c:showBubbleSize val=`"0`"/><c:showLeaderLines val=`"0`"/></c:dLbls>"
    $plot = "<c:doughnutChart><c:varyColors val=`"1`"/><c:ser><c:idx val=`"0`"/><c:order val=`"0`"/>$tx$dpts$dl$cat$val</c:ser><c:firstSliceAng val=`"0`"/><c:holeSize val=`"55`"/></c:doughnutChart>"
    $legend = "<c:legend><c:legendPos val=`"r`"/><c:overlay val=`"0`"/>$(TxPr 1000 '1F2A2E' $false)</c:legend>"
  } else {
    $dir = if ($q.chart -eq 'bar') { 'bar' } else { 'col' }
    $orient = if ($q.chart -eq 'bar') { 'maxMin' } else { 'minMax' }
    $catPos = if ($q.chart -eq 'bar') { 'l' } else { 'b' }; $valPos = if ($q.chart -eq 'bar') { 't' } else { 'l' }
    $dpt = "<c:dPt><c:idx val=`"0`"/><c:invertIfNegative val=`"0`"/><c:bubble3D val=`"0`"/><c:spPr>$(Fill 'E8772E')</c:spPr></c:dPt>"
    $dl = "<c:dLbls><c:spPr><a:noFill/>$noLine</c:spPr>$(TxPr 1000 '1F2A2E' $true)<c:dLblPos val=`"outEnd`"/><c:showLegendKey val=`"0`"/><c:showVal val=`"1`"/><c:showCatName val=`"0`"/><c:showSerName val=`"0`"/><c:showPercent val=`"0`"/><c:showBubbleSize val=`"0`"/></c:dLbls>"
    $plot = "<c:barChart><c:barDir val=`"$dir`"/><c:grouping val=`"clustered`"/><c:varyColors val=`"0`"/><c:ser><c:idx val=`"0`"/><c:order val=`"0`"/>$tx<c:spPr>$(Fill '2F7F6F')</c:spPr><c:invertIfNegative val=`"0`"/>$dpt$dl$cat$val</c:ser><c:gapWidth val=`"60`"/><c:axId val=`"50010`"/><c:axId val=`"50020`"/></c:barChart>" +
      "<c:catAx><c:axId val=`"50010`"/><c:scaling><c:orientation val=`"$orient`"/></c:scaling><c:delete val=`"0`"/><c:axPos val=`"$catPos`"/><c:numFmt formatCode=`"General`" sourceLinked=`"1`"/><c:majorTickMark val=`"none`"/><c:minorTickMark val=`"none`"/><c:tickLblPos val=`"nextTo`"/><c:spPr><a:ln w=`"9525`">$(Fill 'D9D4CB')</a:ln></c:spPr>$(TxPr 1000 '1F2A2E' $false)<c:crossAx val=`"50020`"/><c:crosses val=`"autoZero`"/><c:auto val=`"1`"/><c:lblAlgn val=`"ctr`"/><c:lblOffset val=`"100`"/><c:noMultiLvlLbl val=`"0`"/></c:catAx>" +
      "<c:valAx><c:axId val=`"50020`"/><c:scaling><c:orientation val=`"minMax`"/><c:min val=`"0`"/></c:scaling><c:delete val=`"1`"/><c:axPos val=`"$valPos`"/><c:numFmt formatCode=`"General`" sourceLinked=`"1`"/><c:majorTickMark val=`"none`"/><c:minorTickMark val=`"none`"/><c:tickLblPos val=`"nextTo`"/><c:crossAx val=`"50010`"/><c:crosses val=`"autoZero`"/><c:crossBetween val=`"between`"/></c:valAx>"
    $legend = ''
  }
  "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><c:chartSpace $NS_C><c:roundedCorners val=`"0`"/><c:chart>$titleXml<c:plotArea><c:layout/>$plot</c:plotArea>$legend<c:plotVisOnly val=`"1`"/><c:dispBlanksAs val=`"gap`"/></c:chart><c:spPr>$(Fill 'FFFFFF')<a:ln w=`"9525`">$(Fill 'E6E2DA')</a:ln></c:spPr>$(TxPr 1000 '1F2A2E' $false)</c:chartSpace>"
}

function DrawingXml($toRow) {
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
  "<xdr:twoCellAnchor editAs=`"oneCell`"><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>$toRow</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>" +
  '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="차트 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>'
}

$WS_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
$sheetNames = @('요약'); $info = @()

# ── 문항 시트 ──
$idx = 1
foreach ($q in $data.qs) {
  $idx++; $sheet = [string]$q.sheet; $sheetNames += $sheet
  $resp = if ($q.respondents) { [int]$q.respondents } else { [int]$data.n }
  $rows = @()
  $rows += Row 1 @(CStr 'A1' $q.title $S.h2) 24
  $note = if ($q.multi) { '여러 개 고르는 문항이에요. 비율 = 응답 수 ÷ 응답자 수라서 합이 100%를 넘을 수 있어요.' } else { '하나만 고르는 문항이에요. 비율 = 응답 수 ÷ 합계' }
  $rows += Row 2 @(CStr 'A2' $note $S.muted)
  $rows += Row 3 @(CStr 'A3' '노란 칸의 숫자를 고치면 비율과 오른쪽 차트가 함께 바뀌어요. (연습용 가상 응답 50개 기준)' $S.muted)
  $rows += Row 5 @((CStr 'A5' '보기' $S.head), (CStr 'B5' '응답 수' $S.headC), (CStr 'C5' '비율' $S.headC)) 20
  $first = 6; $last = 5 + $q.items.Count; $tot = $last + 1
  $sumCounts = ($q.items | % { [int]$_[1] } | Measure-Object -Sum).Sum
  $den = if ($q.multi) { $resp } else { $sumCounts }
  $r = $first
  foreach ($it in $q.items) {
    $c = [int]$it[1]
    $rows += Row $r @((CStr "A$r" ([string]$it[0]) $S.label), (CNum "B$r" $c $S.input), (CFml "C$r" "IF(`$B`$$tot=0,0,B$r/`$B`$$tot)" (Inv ($c / $den)) $S.pct)) 19
    $r++
  }
  if ($q.multi) {
    $rows += Row $tot @((CStr "A$tot" '응답자 수' $S.totLabel), (CNum "B$tot" $resp $S.totInput), (CStr "C$tot" '' $S.totPct)) 20
  } else {
    $rows += Row $tot @((CStr "A$tot" '합계' $S.totLabel), (CFml "B$tot" "SUM(B${first}:B${last})" $sumCounts $S.totNum), (CFml "C$tot" "SUM(C${first}:C${last})" 1 $S.totPct)) 20
  }
  $toRow = switch ($q.chart) { 'bar' { [Math]::Max(16, 4 + 2 * $q.items.Count + 6) } 'doughnut' { 21 } default { 20 } }
  $cols = '<cols><col min="1" max="1" width="52" customWidth="1"/><col min="2" max="3" width="10" customWidth="1"/><col min="4" max="4" width="3" customWidth="1"/></cols>'
  $xml = $WS_HEAD + '<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="16.5"/>' + $cols + '<sheetData>' + ($rows -join '') + '</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape"/><drawing r:id="rId1"/></worksheet>'
  $entries["xl/worksheets/sheet$idx.xml"] = $xml
  $entries["xl/worksheets/_rels/sheet$idx.xml.rels"] = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing`" Target=`"../drawings/drawing$($idx-1).xml`"/></Relationships>"
  $entries["xl/drawings/drawing$($idx-1).xml"] = DrawingXml $toRow
  $entries["xl/drawings/_rels/drawing$($idx-1).xml.rels"] = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart`" Target=`"../charts/chart$($idx-1).xml`"/></Relationships>"
  $entries["xl/charts/chart$($idx-1).xml"] = ChartXml $q $sheet $first $last
  $top = $q.items | Sort-Object { -[int]$_[1] } | Select-Object -First 1
  $info += [pscustomobject]@{ sheet=$sheet; title=[string]$q.title; first=$first; last=$last; tot=$tot; den=$den; topLabel=[string]$top[0]; topCount=[int]$top[1]; items=$q.items }
}

# ── 요약 시트 ──
$q9 = $info | ? { $_.sheet -eq '9 다시 주문' }; $q7 = $info | ? { $_.sheet -eq '7 투어 참여' }
$k9 = ([int]$q9.items[0][1] + [int]$q9.items[1][1]) / $q9.den
$k7 = ([int]$q7.items[0][1] + [int]$q7.items[1][1]) / $q7.den
$rows = @()
$rows += Row 1 @(CStr 'A1' '제주 농산물·먹거리 여행 설문 · 문항별 집계' $S.h1) 28
$rows += Row 2 @(CStr 'A2' '⚠ Apps Script로 만든 연습용 가상 응답 50개예요. 실제 여행자의 의견이 아니니 실제 조사 결과처럼 인용하지 마세요.' $S.warn)
$rows += Row 3 @(CStr 'A3' '원자료: 구글 폼 "제주 농산물·먹거리 여행 설문지" 응답 · 각 문항 시트의 노란 칸을 고치면 이 요약과 차트가 함께 바뀌어요.' $S.muted)
$rows += Row 5 @(CStr 'A5' '핵심 수치' $S.section) 20
$rows += Row 6 @((CStr 'A6' '집에서 다시 주문할 의향 ("꼭 주문" + "아마 주문할 것 같다")' $S.def), (CFml 'B6' "('9 다시 주문'!B6+'9 다시 주문'!B7)/'9 다시 주문'!B$($q9.tot)" (Inv $k9) $S.kpi)) 20
$rows += Row 7 @((CStr 'A7' '스탬프 투어 참여 의향 ("꼭 참여" + "아마 참여할 것 같다")' $S.def), (CFml 'B7' "('7 투어 참여'!B6+'7 투어 참여'!B7)/'7 투어 참여'!B$($q7.tot)" (Inv $k7) $S.kpi)) 20
$rows += Row 9 @((CStr 'A9' '문항 (누르면 그 시트로 이동해요)' $S.head), (CStr 'B9' '가장 많이 나온 답' $S.head), (CStr 'C9' '응답 수' $S.headC), (CStr 'D9' '비율' $S.headC)) 20
$links = @(); $r = 9
foreach ($q in $info) {
  $r++
  $ref = "'$($q.sheet)'"
  $rA = "$ref!`$A`$$($q.first):`$A`$$($q.last)"; $rB = "$ref!`$B`$$($q.first):`$B`$$($q.last)"
  $rows += Row $r @((CStr "A$r" $q.title $S.link), (CFml "B$r" "INDEX($rA,MATCH(MAX($rB),$rB,0))" $q.topLabel $S.text -str), (CFml "C$r" "MAX($rB)" $q.topCount $S.num), (CFml "D$r" "MAX($rB)/$ref!`$B`$$($q.tot)" (Inv ($q.topCount / $q.den)) $S.pct)) 19
  $links += "<hyperlink ref=`"A$r`" location=`"$(X "$ref!A1")`" display=`"$(X $q.title)`"/>"
}
$cols = '<cols><col min="1" max="1" width="78" customWidth="1"/><col min="2" max="2" width="46" customWidth="1"/><col min="3" max="4" width="10" customWidth="1"/></cols>'
$entries['xl/worksheets/sheet1.xml'] = $WS_HEAD + '<sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="16.5"/>' + $cols + '<sheetData>' + ($rows -join '') + '</sheetData><hyperlinks>' + ($links -join '') + '</hyperlinks><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape"/></worksheet>'

# ── 통합 문서 · 스타일 · 관계 ──
$wbSheets = ''; $wbRels = ''
for ($i = 1; $i -le $sheetNames.Count; $i++) {
  $wbSheets += "<sheet name=`"$(X $sheetNames[$i-1])`" sheetId=`"$i`" r:id=`"rId$i`"/>"
  $wbRels += "<Relationship Id=`"rId$i`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`" Target=`"worksheets/sheet$i.xml`"/>"
}
$wbRels += "<Relationship Id=`"rId$($sheetNames.Count+1)`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`" Target=`"styles.xml`"/>"
$entries['xl/workbook.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets>' + $wbSheets + '</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>'
$entries['xl/_rels/workbook.xml.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $wbRels + '</Relationships>'

$fonts = @(
  "<font><sz val=`"11`"/><color rgb=`"FF1F2A2E`"/><name val=`"$FONT`"/><family val=`"3`"/></font>",                       #0
  "<font><b/><sz val=`"16`"/><color rgb=`"FF1F2A2E`"/><name val=`"$FONT`"/><family val=`"3`"/></font>",                   #1
  "<font><b/><sz val=`"14`"/><color rgb=`"FF1F2A2E`"/><name val=`"$FONT`"/><family val=`"3`"/></font>",                   #2
  "<font><sz val=`"10`"/><color rgb=`"FF5D6B70`"/><name val=`"$FONT`"/><family val=`"3`"/></font>",                       #3
  "<font><b/><sz val=`"11`"/><color rgb=`"FF1F2A2E`"/><name val=`"$FONT`"/><family val=`"3`"/></font>",                   #4
  "<font><sz val=`"10`"/><color rgb=`"FFB4561A`"/><name val=`"$FONT`"/><family val=`"3`"/></font>",                       #5
  "<font><u/><sz val=`"11`"/><color rgb=`"FF0563C1`"/><name val=`"$FONT`"/><family val=`"3`"/></font>",                   #6
  "<font><b/><sz val=`"13`"/><color rgb=`"FFE8772E`"/><name val=`"$FONT`"/><family val=`"3`"/></font>",                   #7
  "<font><b/><sz val=`"12`"/><color rgb=`"FF1F2A2E`"/><name val=`"$FONT`"/><family val=`"3`"/></font>"                    #8
)
$fills = '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEEF4F2"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF6D6"/><bgColor indexed="64"/></patternFill></fill>'
$borders = '<border><left/><right/><top/><bottom/><diagonal/></border>' +
  '<border><left/><right/><top/><bottom style="thin"><color rgb="FFE6E2DA"/></bottom><diagonal/></border>' +
  '<border><left/><right/><top style="thin"><color rgb="FF5D6B70"/></top><bottom/><diagonal/></border>'
# fontId, fillId, borderId, numFmtId, align
$xfDefs = @(
  @(0,0,0,0,''), @(1,0,0,0,''), @(2,0,0,0,''), @(3,0,0,0,''),
  @(4,2,1,0,'<alignment vertical="center"/>'),                       #4 head
  @(0,0,1,0,'<alignment vertical="center"/>'),                       #5 label
  @(0,3,1,0,'<alignment horizontal="center" vertical="center"/>'),   #6 input
  @(0,0,1,9,'<alignment horizontal="center" vertical="center"/>'),   #7 pct
  @(4,0,2,0,'<alignment vertical="center"/>'),                       #8 totLabel
  @(4,0,2,0,'<alignment horizontal="center" vertical="center"/>'),   #9 totNum
  @(4,0,2,9,'<alignment horizontal="center" vertical="center"/>'),   #10 totPct
  @(5,0,0,0,''),                                                     #11 warn
  @(6,0,1,0,'<alignment vertical="center"/>'),                       #12 link
  @(7,0,0,9,'<alignment horizontal="center" vertical="center"/>'),   #13 kpi
  @(8,0,0,0,''),                                                     #14 section
  @(4,3,2,0,'<alignment horizontal="center" vertical="center"/>'),   #15 totInput
  @(0,0,1,0,'<alignment vertical="center"/>'),                       #16 text
  @(0,0,1,0,'<alignment horizontal="center" vertical="center"/>'),   #17 num
  @(4,2,1,0,'<alignment horizontal="center" vertical="center"/>')    #18 headC
)
$xfs = ($xfDefs | % {
  $a = $_
  $attrs = "numFmtId=`"$($a[3])`" fontId=`"$($a[0])`" fillId=`"$($a[1])`" borderId=`"$($a[2])`" xfId=`"0`""
  if ($a[0]) { $attrs += ' applyFont="1"' }; if ($a[1]) { $attrs += ' applyFill="1"' }; if ($a[2]) { $attrs += ' applyBorder="1"' }; if ($a[3]) { $attrs += ' applyNumberFormat="1"' }
  if ($a[4]) { "<xf $attrs applyAlignment=`"1`">$($a[4])</xf>" } else { "<xf $attrs/>" }
}) -join ''
$entries['xl/styles.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  "<fonts count=`"$($fonts.Count)`">$($fonts -join '')</fonts><fills count=`"4`">$fills</fills><borders count=`"3`">$borders</borders>" +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  "<cellXfs count=`"$($xfDefs.Count)`">$xfs</cellXfs>" +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'

$ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
for ($i = 1; $i -le $sheetNames.Count; $i++) { $ct += "<Override PartName=`"/xl/worksheets/sheet$i.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml`"/>" }
for ($i = 1; $i -lt $sheetNames.Count; $i++) {
  $ct += "<Override PartName=`"/xl/drawings/drawing$i.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.drawing+xml`"/><Override PartName=`"/xl/charts/chart$i.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.drawingml.chart+xml`"/>"
}
$entries['[Content_Types].xml'] = $ct + '</Types>'
$entries['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'

# XML이 올바른지 먼저 확인
foreach ($k in $entries.Keys) { try { [xml]$entries[$k] | Out-Null } catch { throw "XML 오류: $k : $($_.Exception.Message)" } }

# ── zip으로 묶기 (경로는 / 사용) ──
if (Test-Path $OutPath) { Remove-Item $OutPath }
$fs = [IO.File]::Open($OutPath, 'CreateNew')
$zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
$enc = New-Object Text.UTF8Encoding $false
foreach ($k in $entries.Keys) {
  $e = $zip.CreateEntry($k, [IO.Compression.CompressionLevel]::Optimal)
  $w = New-Object IO.StreamWriter($e.Open(), $enc); $w.Write($entries[$k]); $w.Dispose()
}
$zip.Dispose(); $fs.Dispose()
"saved: $OutPath ($((Get-Item $OutPath).Length) bytes, $($sheetNames.Count) sheets, $($sheetNames.Count - 1) charts)"
