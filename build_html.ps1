$ErrorActionPreference = "Stop"
$dir = "c:\Users\Administrator\.gemini\antigravity\scratch\hospital-ddi-checker"
$tpl = [System.IO.File]::ReadAllText((Join-Path $dir "app_template.html"), [System.Text.Encoding]::UTF8)
$json = [System.IO.File]::ReadAllText((Join-Path $dir "data\embedded_bundle.json"), [System.Text.Encoding]::UTF8)
# Escape any accidental </script> sequence inside JSON for HTML script safety
$safeJson = $json -replace '</script>', '<\/script>'
$out = $tpl.Replace('/*__EMBEDDED_BUNDLE__*/', $safeJson)
$outPath = Join-Path $dir "index.html"
[System.IO.File]::WriteAllText($outPath, $out, [System.Text.UTF8Encoding]::new($false))
Write-Output ("Generated index.html (" + [math]::Round((Get-Item $outPath).Length / 1024, 1) + " KB)")
