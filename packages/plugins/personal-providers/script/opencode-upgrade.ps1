# Runs the upgrade-v2 source build with the personal providers plugin loaded.
# Usage: .\opencode-upgrade.ps1 [opencode args...]
$ErrorActionPreference = "Stop"
$package = Split-Path -Parent $PSScriptRoot
$repo = Resolve-Path (Join-Path $package "..\..\..")
$env:OPENCODE_CONFIG = Join-Path $package "opencode.jsonc"
bunx bun@1.4.4 run --cwd (Join-Path $repo "packages\cli") src/index.ts @args
