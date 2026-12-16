$rows = Get-Content -Raw -Encoding utf8 "$PSScriptRoot\responses.json" | ConvertFrom-Json
$Q = @(
 @{q=1;sheet='1 나이대';title='1. 나이대가 어떻게 되시나요?';chart='column';opts=@('10대','20대','30대','40대','50대','60대 이상')},
 @{q=2;sheet='2 동행';title='2. 이번 제주 여행은 누구와 함께 오셨나요?';chart='doughnut';opts=@('혼자','친구','연인·배우자','아이와 함께한 가족','부모님과 함께한 가족','단체(회사, 모임 등)')},
 @{q=3;sheet='3 떠오르는 농산물';title="3. '제주 농산물' 하면 가장 먼저 떠오르는 것은 무엇인가요?";chart='doughnut';opts=@('감귤·한라봉·천혜향','당근','땅콩','마늘','백년초(손바닥선인장 열매)','표고버섯')},
 @{q=4;sheet='4 들어 본 농산물';title='4. 아래 지역 농산물 중 들어 본 적 있는 것을 모두 골라 주세요. (모두 고르기)';chart='bar';multi=$true;opts=@('구좌 당근','우도 땅콩','효돈 감귤','대정 마늘','한림 백년초','한라산 표고버섯','하나도 들어 본 적 없다')},
 @{q=5;sheet='5 맛본 먹거리';title='5. 이번 여행에서 맛본 제주 먹거리를 모두 골라 주세요. (모두 고르기)';chart='bar';multi=$true;opts=@('귤·귤 주스','당근 주스·당근 케이크','땅콩 아이스크림·땅콩 과자','마늘 요리·마늘빵','백년초 주스·젤리','표고버섯 요리','맛본 것이 없다')},
 @{q=6;sheet='6 하고 싶은 체험';title='6. 농산물 체험을 한다면 무엇을 해 보고 싶으세요? (최대 2개)';chart='bar';multi=$true;opts=@('귤 따기 같은 수확 체험','밭이나 농장 풍경 속 산책·사진 찍기','시장·직판장에서 맛보기','농산물로 간단한 요리·간식 만들기','농장 카페에서 쉬기','체험은 관심 없다')},
 @{q=7;sheet='7 투어 참여';title='7. 농산물 스탬프 투어가 있다면 참여하시겠어요?';chart='column';opts=@('꼭 참여하겠다','아마 참여할 것 같다','잘 모르겠다','아마 안 할 것 같다','참여하지 않겠다')},
 @{q=8;sheet='8 기념품';title='8. 스탬프를 다 모으면 어떤 기념품을 받고 싶으세요? (최대 2개)';chart='bar';multi=$true;opts=@('지역 농산물 간식 꾸러미','농산물 그림 스티커·엽서 같은 굿즈','집으로 보내 주는 제철 농산물','농가·시장 할인 쿠폰','완주 인증서·기념 사진')},
 @{q=9;sheet='9 다시 주문';title='9. 맛본 제주 농산물을 집에 돌아가서 다시 주문할 생각이 있나요?';chart='column';opts=@('꼭 주문하겠다','아마 주문할 것 같다','잘 모르겠다','아마 안 할 것 같다','주문하지 않겠다')}
)
$qs = @()
foreach ($d in $Q) {
  $c = [ordered]@{}; $d.opts | % { $c[$_] = 0 }
  foreach ($r in $rows) { $vals = if ($d.multi) { $r.a[$d.q-1] -split ', ' } else { @($r.a[$d.q-1]) }; foreach ($v in $vals) { if ($c.Contains($v)) { $c[$v]++ } elseif ($v) { throw "unknown $v" } } }
  $items = @($c.GetEnumerator() | % { ,@($_.Key, $_.Value) })
  if ($d.multi) { $keys = @($c.Keys | Sort-Object { -$c[$_] }, { [array]::IndexOf($d.opts, $_) }); $items = New-Object System.Collections.ArrayList; foreach ($k in $keys) { [void]$items.Add([object[]]@($k, $c[$k])) } }
  $qs += [ordered]@{ q=$d.q; sheet=$d.sheet; title=$d.title; multi=[bool]$d.multi; chart=$d.chart; items=$items }
}
$qs += [ordered]@{ q=10; sheet='10 주관식'; title='10. 기억에 남는 먹거리나 바라는 농산물 체험 (주관식, 비슷한 내용끼리 묶음)'; multi=$true; respondents=34; chart='bar'; items=@(
@('어디서 사고, 집으로 보낼 수 있는지 알고 싶어요',8), @('수확·만들기 같은 체험이 좋았거나 있었으면 해요',6), @('스탬프 투어를 함께 해 보고 싶어요',5), @('시장에서 조금씩 여러 가지 맛보기',4), @('기억에 남는 먹거리 (땅콩·백년초·표고버섯)',4), @('농장·카페·체험 정보를 한곳에서 보고 싶어요',4), @('감귤 말고 다른 농산물을 새로 알게 됐어요',3)) }
$out = [ordered]@{ n = $rows.Count; qs = $qs }
[IO.File]::WriteAllText("$PSScriptRoot\tallies.json", (ConvertTo-Json $out -Depth 6), (New-Object Text.UTF8Encoding $false))
"ok"; $qs | % { "$($_.q): " + (($_.items | % { "$($_[0])=$($_[1])" }) -join ', ') }
