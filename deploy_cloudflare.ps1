# deploy_cloudflare.ps1 — upload public\ to Cloudflare Pages with wrangler (owner 2026-12-01)
# Usage (PowerShell, in this folder):  powershell -ExecutionPolicy Bypass -File .\deploy_cloudflare.ps1
#        log in to Cloudflare again:   powershell -ExecutionPolicy Bypass -File .\deploy_cloudflare.ps1 -Relogin
# Needs Node.js (winget install --id OpenJS.NodeJS.LTS -e). The browser opens for the Cloudflare login the first time.
param([switch]$Relogin, [string]$Project = "slc-margin-studio")
$ErrorActionPreference = "Continue"
Set-Location $PSScriptRoot
if (-not (Get-Command npx -ErrorAction SilentlyContinue)) { Write-Host "ไม่พบ Node.js — ติดตั้งก่อน: winget install --id OpenJS.NodeJS.LTS -e แล้วเปิด PowerShell ใหม่"; exit 1 }
if (-not (Test-Path "public\index.html")) { Write-Host "ไม่พบ public\index.html — รันใน โฟลเดอร์ BOM_COGS"; exit 1 }
if (-not (Test-Path "public\pins.js")) { Write-Host "WARNING: ไม่มี public\pins.js — หน้า login จะเข้าไม่ได้" }
$big = Get-ChildItem public -Recurse -File | Where-Object { $_.Length -gt 25MB }
if ($big) { Write-Host "Cloudflare Pages รับไฟล์ละไม่เกิน 25 MB:"; $big | ForEach-Object { Write-Host "  $($_.Name)  $([math]::Round($_.Length/1MB,1)) MB" }; exit 1 }
if ($Relogin) { npx --yes wrangler@latest logout }
npx --yes wrangler@latest whoami 2>$null | Out-String | Tee-Object -Variable who | Out-Null
if ($who -notmatch "associated with the email") { Write-Host "เข้าสู่ระบบ Cloudflare (เบราว์เซอร์จะเปิด) ..."; npx --yes wrangler@latest login }
npx --yes wrangler@latest pages deploy public --project-name $Project --branch main --commit-dirty=true
if ($LASTEXITCODE -eq 0) { Write-Host "`nDeploy เสร็จ — เปิดลิงก์ https://....pages.dev ที่ขึ้นด้านบน" } else { Write-Host "`nDeploy ไม่สำเร็จ — ดูข้อความด้านบน (ชื่อโปรเจกต์: npx wrangler pages project list)" }
