$ErrorActionPreference = 'Stop'
$script = Join-Path $PSScriptRoot 'codex/install.py'
if (Get-Command uv -ErrorAction SilentlyContinue) {
    & uv run --no-project --python 3.12 python $script @args
} elseif (Get-Command py -ErrorAction SilentlyContinue) {
    & py -3 $script @args
} else {
    & python $script @args
}
exit $LASTEXITCODE
