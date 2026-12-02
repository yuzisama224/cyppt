# cyppt one-shot setup for Windows.
#   git clone https://github.com/yuzisama224/cyppt; cd cyppt; .\setup.ps1
# Installs cyppt + companion skills (guizang-ppt-skill, diagram-design, impeccable, pptx) for the
# agents found on this machine, installs the Python packages, then runs doctor.
# Extra arguments go to setup.py, e.g.  .\setup.ps1 --agents kimi-code-cli
$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
$py = $null
foreach ($c in @("py -3", "python", "python3")) {
  $exe, $arg = $c.Split(" ", 2)
  if (Get-Command $exe -ErrorAction SilentlyContinue) {
    $v = & $exe $arg -c "import sys; print(sys.version_info >= (3, 9))" 2>$null
    if ($v -eq "True") { $py = $c; break }
  }
}
if (-not $py) { Write-Error "Python 3.9+ not found. Install it from https://www.python.org/downloads/ and re-run."; exit 1 }
if (-not (Get-Command npx -ErrorAction SilentlyContinue)) { Write-Error "Node.js (npx) not found. Install Node 18+ from https://nodejs.org and re-run."; exit 1 }
$exe, $arg = $py.Split(" ", 2)
& $exe $arg "$root\skills\cyppt\scripts\setup.py" --self "$root" @args
exit $LASTEXITCODE
