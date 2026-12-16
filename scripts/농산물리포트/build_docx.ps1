param([string]$ContentPath, [string]$TalliesPath, [string]$OutPath)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
$doc = Get-Content -Raw -Encoding utf8 $ContentPath | ConvertFrom-Json
$tal = Get-Content -Raw -Encoding utf8 $TalliesPath | ConvertFrom-Json
function X([string]$s) { [Security.SecurityElement]::Escape($s) }
$W = 9638   # A4 본문 폭 (여백 2cm)
$FONT = '맑은 고딕'

# **굵게** 를 지원하는 글자 조각
function Runs([string]$text, [string]$extra = '') {
  $out = ''
  $parts = [regex]::Split($text, '(\*\*[^*]+\*\*)')
  foreach ($p in $parts) {
    if ($p -eq '') { continue }
    if ($p -match '^\*\*(.+)\*\*$') { $out += "<w:r><w:rPr><w:b/><w:bCs/>$extra</w:rPr><w:t xml:space=`"preserve`">$(X $matches[1])</w:t></w:r>" }
    else { $rpr = if ($extra) { "<w:rPr>$extra</w:rPr>" } else { '' }; $out += "<w:r>$rpr<w:t xml:space=`"preserve`">$(X $p)</w:t></w:r>" }
  }
  $out
}
function P([string]$text, [string]$style = '', [string]$ppr = '', [string]$rpr = '') {
  $st = if ($style) { "<w:pStyle w:val=`"$style`"/>" } else { '' }
  "<w:p><w:pPr>$st$ppr</w:pPr>$(Runs $text $rpr)</w:p>"
}
function PageBreak { '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' }

function Table($widths, $rows, $header, $align, [bool]$kv, [bool]$small, [bool]$keepLast = $false) {
  $sum = ($widths | Measure-Object -Sum).Sum
  if ($sum -ne $W) { throw "표 너비 합 $sum ≠ $W" }
  $style = if ($small) { 'TableSmall' } else { 'TableText' }
  $x = "<w:tbl><w:tblPr><w:tblW w:w=`"$W`" w:type=`"dxa`"/><w:tblBorders>" +
    '<w:top w:val="single" w:sz="6" w:space="0" w:color="5D6B70"/><w:left w:val="nil"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="5D6B70"/><w:right w:val="nil"/>' +
    '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E0DBD2"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="E0DBD2"/></w:tblBorders>' +
    '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="70" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="70" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>'
  foreach ($w in $widths) { $x += "<w:gridCol w:w=`"$w`"/>" }
  $x += '</w:tblGrid>'
  $all = @()
  if ($header) { $all += ,@{ cells = $header; head = $true } }
  foreach ($r in $rows) { $all += ,@{ cells = $r; head = $false } }
  $ri = 0
  foreach ($row in $all) {
    $ri++; $keep = if ($keepLast -or $ri -lt $all.Count) { '<w:keepNext/>' } else { '' }
    $trPr = if ($row.head) { '<w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>' } else { '<w:trPr><w:cantSplit/></w:trPr>' }
    $x += "<w:tr>$trPr"
    for ($i = 0; $i -lt $widths.Count; $i++) {
      $txt = [string]$row.cells[$i]
      $fill = ''
      if ($row.head) { $fill = '<w:shd w:val="clear" w:color="auto" w:fill="E3EFEB"/>' }
      elseif ($kv -and $i -eq 0) { $fill = '<w:shd w:val="clear" w:color="auto" w:fill="F4F1EB"/>' }
      $jc = 'left'
      if ($row.head -and -not ($kv -and $i -eq 0)) { $jc = if ($align) { [string]$align[$i] } else { 'left' } }
      elseif ($align) { $jc = [string]$align[$i] }
      $rpr = if ($row.head -or ($kv -and $i -eq 0)) { '<w:b/><w:bCs/>' } else { '' }
      $x += "<w:tc><w:tcPr><w:tcW w:w=`"$($widths[$i])`" w:type=`"dxa`"/>$fill<w:vAlign w:val=`"center`"/></w:tcPr><w:p><w:pPr><w:pStyle w:val=`"$style`"/>$keep<w:jc w:val=`"$jc`"/></w:pPr>$(Runs $txt $rpr)</w:p></w:tc>"
    }
    $x += '</w:tr>'
  }
  $sp = if ($keepLast) { '<w:keepNext/>' } else { '' }
  $x + '</w:tbl>' + "<w:p><w:pPr><w:pStyle w:val=`"Spacer`"/>$sp</w:pPr></w:p>"
}

function Pct($a, $b) { if ($b -eq 0) { '0%' } else { ([Math]::Round(100.0 * $a / $b, [MidpointRounding]::AwayFromZero)).ToString() + '%' } }

$body = ''
foreach ($b in $doc.blocks) {
  switch ($b.t) {
    'title'    { $body += P $b.text 'Title' }
    'subtitle' { $body += P $b.text 'Subtitle' }
    'h1'       { if ($b.pagebreak) { $body += P $b.text 'Heading1' '<w:pageBreakBefore/>' } else { $body += P $b.text 'Heading1' } }
    'h2'       { $body += P $b.text 'Heading2' }
    'p'        { if ($b.muted) { $body += P $b.text 'Muted' } elseif ($b.keep) { $body += P $b.text '' '<w:keepNext/>' } else { $body += P $b.text } }
    'note'     { $body += P $b.text 'Notice' }
    'analysis' { $body += "<w:p><w:pPr><w:pStyle w:val=`"Analysis`"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val=`"2F7F6F`"/></w:rPr><w:t xml:space=`"preserve`">분석  </w:t></w:r>$(Runs $b.text)</w:p>" }
    'table'    { $body += Table $b.widths $b.rows $b.header $b.align ([bool]$b.kv) ([bool]$b.small) ([bool]$b.keep) }
    'q' {
      $q = $tal.qs | ? { $_.q -eq $b.q }
      $resp = [int]$tal.n
      $sumC = ($q.items | % { [int]$_[1] } | Measure-Object -Sum).Sum
      $den = if ($q.multi) { $resp } else { $sumC }
      $kind = if ($q.multi) { '여러 개 선택' } else { '하나만 선택' }
      $body += P $q.title 'Heading2'
      $rows = @(); foreach ($it in $q.items) { $rows += ,@([string]$it[0], "$([int]$it[1])명", (Pct ([int]$it[1]) $den)) }
      if ($q.multi) { $rows += ,@('**응답자 수**', "**${resp}명**", '') } else { $rows += ,@('**합계**', "**${sumC}명**", '**100%**') }
      $body += P "$kind · 응답 ${resp}명" 'Muted'
      $body += Table @(6238,1700,1700) $rows @('보기','응답 수','비율') @('left','center','center') $false $false $true
      $body += "<w:p><w:pPr><w:pStyle w:val=`"Analysis`"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val=`"2F7F6F`"/></w:rPr><w:t xml:space=`"preserve`">분석  </w:t></w:r>$(Runs $b.analysis)</w:p>"
    }
    'insight' {
      $body += P "인사이트 $($b.n). $($b.title)" 'Heading2'
      $body += Table @(1500,8138) @(,@('근거', $b.why)) $null $null $true $false $true
      $body = $body -replace '<w:p><w:pPr><w:pStyle w:val="Spacer"/>(<w:keepNext/>)?</w:pPr></w:p>$', ''
      $body += Table @(1500,8138) @(,@('앱 반영', $b.do)) $null $null $true $false
    }
    'persona' {
      $body += P "페르소나 $($b.n). $($b.name) — $($b.group)" 'Heading2'
      $body += P ([string][char]0x201C + $b.quote + [string][char]0x201D) 'PersonaQuote'
      $body += Table @(2000,7638) $b.rows $null $null $true $false
    }
  }
}

$NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
$document = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><w:document $NS><w:body>$body" +
  '<w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>'

function Sty($id, $name, $ppr, $rpr, [switch]$para) {
  "<w:style w:type=`"paragraph`" w:customStyle=`"1`" w:styleId=`"$id`"><w:name w:val=`"$name`"/><w:basedOn w:val=`"Normal`"/><w:qFormat/><w:pPr>$ppr</w:pPr><w:rPr>$rpr</w:rPr></w:style>"
}
$fonts = "<w:rFonts w:ascii=`"$FONT`" w:hAnsi=`"$FONT`" w:eastAsia=`"$FONT`" w:cs=`"$FONT`"/>"
$styles = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><w:styles $NS>" +
  "<w:docDefaults><w:rPrDefault><w:rPr>$fonts<w:color w:val=`"1F2A2E`"/><w:sz w:val=`"21`"/><w:szCs w:val=`"21`"/><w:lang w:val=`"ko-KR`" w:eastAsia=`"ko-KR`"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after=`"120`" w:line=`"312`" w:lineRule=`"auto`"/></w:pPr></w:pPrDefault></w:docDefaults>" +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="0" w:after="80"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="44"/><w:szCs w:val="44"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="0" w:after="240"/></w:pPr><w:rPr><w:color w:val="5D6B70"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:pBdr><w:bottom w:val="single" w:sz="8" w:space="4" w:color="2F7F6F"/></w:pBdr><w:spacing w:before="360" w:after="160"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="2F7F6F"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="280" w:after="100"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="25"/><w:szCs w:val="25"/></w:rPr></w:style>' +
  (Sty 'TableText' 'Table Text' '<w:spacing w:before="0" w:after="0" w:line="264" w:lineRule="auto"/>' '<w:sz w:val="19"/><w:szCs w:val="19"/>') +
  (Sty 'TableSmall' 'Table Small' '<w:spacing w:before="0" w:after="0" w:line="252" w:lineRule="auto"/>' '<w:sz w:val="17"/><w:szCs w:val="17"/>') +
  (Sty 'Spacer' 'Spacer' '<w:spacing w:before="0" w:after="0" w:line="200" w:lineRule="exact"/>' '<w:sz w:val="12"/><w:szCs w:val="12"/>') +
  (Sty 'Muted' 'Muted' '<w:keepNext/><w:spacing w:before="0" w:after="80"/>' '<w:color w:val="5D6B70"/><w:sz w:val="18"/><w:szCs w:val="18"/>') +
  (Sty 'Analysis' 'Analysis' '<w:shd w:val="clear" w:color="auto" w:fill="F1F6F4"/><w:spacing w:before="0" w:after="200"/><w:ind w:left="113" w:right="113"/>' '') +
  (Sty 'Notice' 'Notice' '<w:pBdr><w:top w:val="single" w:sz="4" w:space="4" w:color="F3D2B0"/><w:left w:val="single" w:sz="4" w:space="4" w:color="F3D2B0"/><w:bottom w:val="single" w:sz="4" w:space="4" w:color="F3D2B0"/><w:right w:val="single" w:sz="4" w:space="4" w:color="F3D2B0"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="FFF4E8"/><w:spacing w:before="0" w:after="240"/><w:ind w:left="113" w:right="113"/>' '<w:color w:val="7A4A1E"/><w:sz w:val="20"/><w:szCs w:val="20"/>') +
  (Sty 'PersonaQuote' 'Persona Quote' '<w:keepNext/><w:spacing w:before="0" w:after="120"/><w:ind w:left="227"/>' '<w:i/><w:iCs/><w:color w:val="B4561A"/><w:sz w:val="22"/><w:szCs w:val="22"/>') +
  '</w:styles>'

$footer = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><w:ftr $NS><w:p><w:pPr><w:jc w:val=`"center`"/><w:spacing w:after=`"0`"/></w:pPr>" +
  '<w:r><w:rPr><w:color w:val="5D6B70"/><w:sz w:val="16"/></w:rPr><w:t xml:space="preserve">제주 농산물·먹거리 여행 설문 리포트 · 연습용 가상 응답 · </w:t></w:r>' +
  '<w:r><w:rPr><w:color w:val="5D6B70"/><w:sz w:val="16"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:rPr><w:color w:val="5D6B70"/><w:sz w:val="16"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:rPr><w:color w:val="5D6B70"/><w:sz w:val="16"/></w:rPr><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:color w:val="5D6B70"/><w:sz w:val="16"/></w:rPr><w:t>1</w:t></w:r><w:r><w:rPr><w:color w:val="5D6B70"/><w:sz w:val="16"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>'

$entries = [ordered]@{}
$entries['[Content_Types].xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>'
$entries['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'
$entries['docProps/core.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>제주 농산물·먹거리 여행 설문 리포트</dc:title><dc:language>ko-KR</dc:language></cp:coreProperties>'
$entries['word/document.xml'] = $document
$entries['word/styles.xml'] = $styles
$entries['word/footer1.xml'] = $footer
$entries['word/_rels/document.xml.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>'

foreach ($k in $entries.Keys) { try { [xml]$entries[$k] | Out-Null } catch { throw "XML 오류: $k : $($_.Exception.Message)" } }
if (Test-Path $OutPath) { Remove-Item $OutPath }
$fs = [IO.File]::Open($OutPath, 'CreateNew')
$zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
$enc = New-Object Text.UTF8Encoding $false
foreach ($k in $entries.Keys) { $e = $zip.CreateEntry($k, [IO.Compression.CompressionLevel]::Optimal); $w = New-Object IO.StreamWriter($e.Open(), $enc); $w.Write($entries[$k]); $w.Dispose() }
$zip.Dispose(); $fs.Dispose()
"saved: $OutPath ($((Get-Item $OutPath).Length) bytes)"
