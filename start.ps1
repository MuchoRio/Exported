$ErrorActionPreference = "Stop"
Set-Location -Path $PSScriptRoot
if (-not (Test-Path "node_modules")) {
  npm install
}
npm run dev -- --port 5195
