param([string]$TemplatePath, [string]$OutForm, [string]$OutResponses)
# 1) 설문지(문항·보기)를 '설문지-양식.xlsx' 모양 그대로 채워서 저장
# 2) 구글 시트 '설문지 응답 시트1'과 같은 응답 엑셀 저장 (연습용 가상 응답 50건)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
function X([string]$s) { [Security.SecurityElement]::Escape($s) }
function Col([int]$n) { $s = ''; while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [int][Math]::Floor(($n - 1) / 26) }; $s }
function C($ref, $text, $style) { if ($text -eq $null -or $text -eq '') { return '' }; "<c r=`"$ref`" s=`"$style`" t=`"inlineStr`"><is><t xml:space=`"preserve`">$(X $text)</t></is></c>" }
function WriteZip($path, $entries) {
  if (Test-Path $path) { Remove-Item $path }
  $fs = [IO.File]::Open($path, 'CreateNew'); $zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
  $enc = New-Object Text.UTF8Encoding $false
  foreach ($k in $entries.Keys) { try { [xml]$entries[$k] | Out-Null } catch { throw "XML 오류: $k" }; $e = $zip.CreateEntry($k); $w = New-Object IO.StreamWriter($e.Open(), $enc); $w.Write($entries[$k]); $w.Dispose() }
  $zip.Dispose(); $fs.Dispose()
}

$TITLE = '제주 농산물·먹거리 여행 설문지'
$DESC = "안녕하세요! 제주 여행에서 지역 농산물을 맛보고 체험하는 여행을 만들기 위해 설문을 하고 있어요.`n제주에서 먹고 느낀 것을 편하게 알려 주세요. 약 3분이면 끝나요.`n`n· 모든 응답은 여행 기획에만 쓰이고, 이름이나 연락처는 묻지 않아요.`n· 정답은 없어요. 느낀 그대로 골라 주세요."
# 구분, 질문, 유형, 필수, 기타 칸, 최대 선택, 설명, 선택지들
$Q = @(
 @('1부. 기본 정보', '1. 나이대가 어떻게 되시나요?', '하나 고르기', '예', '아니오', '', '', @('10대','20대','30대','40대','50대','60대 이상')),
 @('', '2. 이번 제주 여행은 누구와 함께 오셨나요?', '하나 고르기', '예', '아니오', '', '', @('혼자','친구','연인·배우자','아이와 함께한 가족','부모님과 함께한 가족','단체(회사, 모임 등)')),
 @('2부. 제주 농산물, 얼마나 알고 계세요?', "3. '제주 농산물' 하면 가장 먼저 떠오르는 것은 무엇인가요?", '하나 고르기', '예', '예', '', '', @('감귤·한라봉·천혜향','당근','땅콩','마늘','백년초(손바닥선인장 열매)','표고버섯')),
 @('', '4. 아래 지역 농산물 중 들어 본 적 있는 것을 모두 골라 주세요. (모두 고르기)', '여러 개 고르기', '예', '아니오', '', '', @('구좌 당근','우도 땅콩','효돈 감귤','대정 마늘','한림 백년초','한라산 표고버섯','하나도 들어 본 적 없다')),
 @('', '5. 이번 여행에서 맛본 제주 먹거리를 모두 골라 주세요. (모두 고르기)', '여러 개 고르기', '예', '아니오', '', '', @('귤·귤 주스','당근 주스·당근 케이크','땅콩 아이스크림·땅콩 과자','마늘 요리·마늘빵','백년초 주스·젤리','표고버섯 요리','맛본 것이 없다')),
 @('3부. 맛보고 체험하는 여행', '6. 농산물 체험을 한다면 무엇을 해 보고 싶으세요? (최대 2개)', '여러 개 고르기', '예', '아니오', '2', '', @('귤 따기 같은 수확 체험','밭이나 농장 풍경 속 산책·사진 찍기','시장·직판장에서 맛보기','농산물로 간단한 요리·간식 만들기','농장 카페에서 쉬기','체험은 관심 없다')),
 @('', '7. 여러 지역을 돌며 농산물 맛보기·체험 미션을 하고 스탬프를 모으는 투어가 있다면 참여하시겠어요?', '하나 고르기', '예', '아니오', '', '', @('꼭 참여하겠다','아마 참여할 것 같다','잘 모르겠다','아마 안 할 것 같다','참여하지 않겠다')),
 @('', '8. 스탬프를 다 모으면 어떤 기념품을 받고 싶으세요? (최대 2개)', '여러 개 고르기', '예', '예', '2', '', @('지역 농산물 간식 꾸러미','농산물 그림 스티커·엽서 같은 굿즈','집으로 보내 주는 제철 농산물','농가·시장 할인 쿠폰','완주 인증서·기념 사진')),
 @('', '9. 여행에서 맛본 제주 농산물을 집에 돌아가서 다시 주문할 생각이 있나요?', '하나 고르기', '예', '아니오', '', '', @('꼭 주문하겠다','아마 주문할 것 같다','잘 모르겠다','아마 안 할 것 같다','주문하지 않겠다')),
 @('4부. 자유롭게 들려주세요', '10. 제주에서 기억에 남는 먹거리나, "이런 농산물 체험이 있으면 좋겠다" 싶은 것이 있다면 자유롭게 적어 주세요.', '주관식(장문)', '아니오', '', '', '', @())
)

# ── 1) 설문지 파일: 양식의 모든 부분을 그대로 쓰고 '문항'·'폼 정보' 시트만 채워요 ──
$z = [IO.Compression.ZipFile]::OpenRead($TemplatePath)
$entries = [ordered]@{}
foreach ($e in $z.Entries) { $r = New-Object IO.StreamReader($e.Open()); $entries[$e.FullName] = $r.ReadToEnd(); $r.Close() }
$z.Dispose()
$rows = ''; $r = 1
foreach ($row in $Q) {
  $r++
  $cells = (C "A$r" $row[0] 2) + (C "B$r" $row[1] 2) + (C "C$r" $row[2] 0) + (C "D$r" $row[3] 0) + (C "E$r" $row[4] 0)
  if ($row[5]) { $cells += "<c r=`"F$r`" s=`"0`"><v>$($row[5])</v></c>" }
  $cells += (C "G$r" $row[6] 2)
  $i = 8; foreach ($o in $row[7]) { $cells += C "$(Col $i)$r" $o 2; $i++ }
  $rows += "<row r=`"$r`">$cells</row>"
}
$entries['xl/worksheets/sheet1.xml'] = $entries['xl/worksheets/sheet1.xml'].Replace('</row></sheetData>', '</row>' + $rows + '</sheetData>')
$s2 = $entries['xl/worksheets/sheet2.xml']
$s2 = $s2.Replace('<row r="2"><c r="A2" s="2" t="inlineStr"><is><t xml:space="preserve">폼 제목</t></is></c></row>', '<row r="2"><c r="A2" s="2" t="inlineStr"><is><t xml:space="preserve">폼 제목</t></is></c>' + (C 'B2' $TITLE 2) + '</row>')
$s2 = $s2.Replace('<row r="3"><c r="A3" s="2" t="inlineStr"><is><t xml:space="preserve">폼 설명</t></is></c></row>', '<row r="3" ht="110" customHeight="1"><c r="A3" s="2" t="inlineStr"><is><t xml:space="preserve">폼 설명</t></is></c>' + (C 'B3' $DESC 2) + '</row>')
$entries['xl/worksheets/sheet2.xml'] = $s2
WriteZip $OutForm $entries
"saved: $OutForm ($($Q.Count)문항)"

# ── 2) 응답 파일 (구글 시트와 같은 열) ──
if ($OutResponses) {
  $resp = Get-Content -Raw -Encoding utf8 "$PSScriptRoot\responses.json" | ConvertFrom-Json
  $times = Get-Content -Encoding utf8 "$PSScriptRoot\timestamps.txt" | ? { $_ }
  if ($times.Count -ne $resp.Count) { throw "제출 시각 $($times.Count)개 ≠ 응답 $($resp.Count)개" }
  $head = @('타임스탬프') + @($Q | % { $_[1] })
  $sd = '<row r="1" ht="45" customHeight="1">'; for ($c = 1; $c -le $head.Count; $c++) { $sd += C "$(Col $c)1" $head[$c-1] 1 }; $sd += '</row>'
  for ($i = 0; $i -lt $resp.Count; $i++) {
    $r = $i + 2; $vals = @($times[$i]) + @($resp[$i].a)
    $sd += "<row r=`"$r`">"; for ($c = 1; $c -le $vals.Count; $c++) { $sd += C "$(Col $c)$r" ([string]$vals[$c-1]) 2 }; $sd += '</row>'
  }
  $cols = '<cols><col min="1" max="1" width="24" customWidth="1"/><col min="2" max="3" width="18" customWidth="1"/><col min="4" max="10" width="30" customWidth="1"/><col min="11" max="11" width="60" customWidth="1"/></cols>'
  $ws = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' + $cols + "<sheetData>$sd</sheetData><autoFilter ref=`"A1:K$($resp.Count + 1)`"/></worksheet>"
  $note = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="1" width="100" customWidth="1"/></cols><sheetData>' +
    '<row r="1"><c r="A1" s="1" t="inlineStr"><is><t>안내</t></is></c></row>' +
    '<row r="2"><c r="A2" s="2" t="inlineStr"><is><t xml:space="preserve">이 응답 50건은 Apps Script로 만든 연습용 가상 응답이에요. 실제 여행자의 의견이 아니니 실제 조사 결과처럼 인용하지 마세요.</t></is></c></row>' +
    '<row r="3"><c r="A3" s="2" t="inlineStr"><is><t xml:space="preserve">원본: 구글 폼 "제주 농산물·먹거리 여행 설문지"에 연결된 구글 시트 "제주 농산물·먹거리 여행 설문지 (응답)"의 "설문지 응답 시트1"</t></is></c></row></sheetData></worksheet>'
  $e2 = [ordered]@{}
  $e2['[Content_Types].xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
  $e2['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
  $e2['xl/workbook.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="설문지 응답 시트1" sheetId="1" r:id="rId1"/><sheet name="안내" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">' + "'설문지 응답 시트1'!`$A`$1:`$K`$$($resp.Count + 1)" + '</definedName></definedNames></workbook>'
  $e2['xl/_rels/workbook.xml.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
  $e2['xl/styles.xml'] = $entries['xl/styles.xml']
  $e2['xl/worksheets/sheet1.xml'] = $ws
  $e2['xl/worksheets/sheet2.xml'] = $note
  WriteZip $OutResponses $e2
  "saved: $OutResponses (응답 $($resp.Count)건)"
}
