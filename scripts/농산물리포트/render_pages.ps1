param([string]$Path, [string]$OutDir)
Add-Type -AssemblyName System.Drawing
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
try {
  $d = $w.Documents.Open($Path, $false, $true)
  $d.Repaginate()
  $win = $d.ActiveWindow; $win.View.Type = 3   # 인쇄 모양
  $pages = $win.Panes(1).Pages
  "pages: " + $pages.Count
  for ($i = 1; $i -le $pages.Count; $i++) {
    $bits = [byte[]]$pages.Item($i).EnhMetaFileBits
    $ms = New-Object IO.MemoryStream(,$bits)
    $mf = New-Object Drawing.Imaging.Metafile($ms)
    $wpx = 700; $hpx = [int](700 * 16838 / 11906)
    $bmp = New-Object Drawing.Bitmap($wpx, $hpx)
    $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White)
    $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
    $g.DrawImage($mf, 0, 0, $wpx, $hpx); $g.Dispose()
    $bmp.Save((Join-Path $OutDir ("page-{0:D2}.png" -f $i)), [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose(); $mf.Dispose()
  }
  $d.Close(0)
} catch { "ERR: " + $_.Exception.Message } finally { try { $w.Quit() } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($w) }
