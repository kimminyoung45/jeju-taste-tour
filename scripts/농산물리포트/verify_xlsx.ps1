param([string]$Path)
$wb = [Runtime.InteropServices.Marshal]::BindToMoniker($Path)
try {
  $xl = $wb.Application
  "sheets: " + (($wb.Worksheets | % { $_.Name }) -join ', ')
  foreach ($ws in $wb.Worksheets) {
    $co = $ws.ChartObjects()
    if ($co.Count -gt 0) { $c = $co.Item(1).Chart; "  " + $ws.Name + " | type " + $c.ChartType + " | " + $c.SeriesCollection(1).Formula }
  }
  $s = $wb.Worksheets.Item('요약')
  "KPI 다시 주문 = " + $s.Range('B6').Text + " / 투어 참여 = " + $s.Range('B7').Text
  10..19 | % { "요약 행$_ = " + $s.Range("B$_").Text + " | " + $s.Range("C$_").Text + " | " + $s.Range("D$_").Text }
  $q7 = $wb.Worksheets.Item('7 투어 참여')
  $q7.Range('B6').Value2 = 30
  $xl.Calculate()
  $pts = $q7.ChartObjects(1).Chart.SeriesCollection(1).Values
  "꼭 참여를 30으로 바꾼 뒤: C6 = " + $q7.Range('C6').Text + ", 합계 = " + $q7.Range('B11').Text + ", 차트 값 = " + ($pts -join ',') + ", 요약 투어 = " + $s.Range('B7').Text
} finally { $wb.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
