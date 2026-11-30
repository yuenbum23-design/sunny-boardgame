# sunny-boardgame.html (edit source) + tools/head.html -> index.html (GitHub Pages)
$root = Split-Path -Parent $PSScriptRoot
$src = [IO.File]::ReadAllText((Join-Path $root 'sunny-boardgame.html'), [Text.Encoding]::UTF8)
$head = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'head.html'), [Text.Encoding]::UTF8)
$i = $src.IndexOf('</style>') + 8
$out = $head + $src.Substring(0, $i) + "`n</head>`n<body>`n" + $src.Substring($i) + "`n</body>`n</html>`n"
[IO.File]::WriteAllText((Join-Path $root 'index.html'), $out, (New-Object Text.UTF8Encoding $false))
Write-Host "index.html written ($($out.Length) chars)"
