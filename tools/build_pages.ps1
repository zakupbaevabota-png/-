# Собирает docs/index.html для GitHub Pages из site/index.html.
# site/index.html написан без <html>/<head>/<body> (их добавляет claude.ai при публикации),
# поэтому здесь он оборачивается в полный HTML-документ.
# Запуск: powershell -ExecutionPolicy Bypass -File tools\build_pages.ps1

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$src = Join-Path $root 'site\index.html'
$outDir = Join-Path $root 'docs'
New-Item -ItemType Directory -Force $outDir | Out-Null

$utf8 = New-Object Text.UTF8Encoding $false
$body = [IO.File]::ReadAllText($src, $utf8)
$head = '<!doctype html><html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">' +
  '<style>:root{padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}body{margin:0}img{max-width:100%}[hidden]{display:none!important}</style>' +
  '</head><body>'
$page = $head + "`n" + $body + "`n</body></html>`n"
# Страница кладётся и в docs/, и в корень репозитория — Pages работает при любом выборе папки.
foreach ($dir in @($outDir, $root)) {
  [IO.File]::WriteAllText((Join-Path $dir 'index.html'), $page, $utf8)
  # Отключаем обработку Jekyll на GitHub Pages (иначе вместо сайта показывается README)
  [IO.File]::WriteAllText((Join-Path $dir '.nojekyll'), '', $utf8)
}
"Собрано: docs\index.html и index.html"
