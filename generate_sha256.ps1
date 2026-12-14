param([string]$Exe = (Join-Path $PSScriptRoot 'MyWord.exe'))
$ErrorActionPreference = 'Stop'
$path = (Resolve-Path -LiteralPath $Exe).Path
$hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
Set-Content -LiteralPath (Join-Path (Split-Path -Parent $path) 'SHA256.txt') -Value ("{0}  {1}" -f $hash,(Split-Path -Leaf $path)) -Encoding ascii
