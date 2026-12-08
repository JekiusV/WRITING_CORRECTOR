$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
py -3 -m venv .venv
if ($LASTEXITCODE -ne 0) { throw 'Install Windows Python 3.11+ with the py launcher, then retry.' }
$python = Join-Path $root '.venv\Scripts\python.exe'
& $python -m pip install --upgrade pip
if ($LASTEXITCODE -ne 0) { throw 'pip upgrade failed' }
& $python -m pip install -e '.[test]'
if ($LASTEXITCODE -ne 0) { throw 'Package installation failed' }
$command = $python.Replace('\', '/')
$config = @"
[mcp_servers.word_live]
command = "$command"
args = ["-m", "word_live_mcp.server"]
startup_timeout_sec = 30
tool_timeout_sec = 180
"@
$config | Set-Content -Encoding utf8 (Join-Path $root 'codex-config.generated.toml')
Write-Host 'Installed. Add the following block to your Codex config (do not duplicate an existing section):'
Write-Host $config
Write-Host 'Then restart Codex. The server must run locally on Windows, outside WSL.'
