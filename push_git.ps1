# push_git.ps1 — push BOM_COGS (SLC Margin Studio) to its own GitHub repo
# Usage (PowerShell, in this folder):   powershell -ExecutionPolicy Bypass -File .\push_git.ps1
#        log in to GitHub again:        powershell -ExecutionPolicy Bypass -File .\push_git.ps1 -Relogin
#        (2026-11-24 owner: "git ก็ Re login ใหม่ไปเลย" — clears the saved github.com login; the push then opens the GitHub sign-in window)
# BOM_COGS becomes its own repository (separate from vee_Backup, whose push is blocked by a 315 MB file in Sale_Partner).
param([switch]$Relogin)
$ErrorActionPreference = "Continue"
Set-Location $PSScriptRoot
$remote = "https://github.com/veerachai17449/Margin_Check.git"

if (-not (Test-Path ".git")) { git init -b main | Out-Null; Write-Host "git init (main)" }
git remote remove origin 2>$null
git remote add origin $remote

if ($Relogin) {
  Write-Host "Clearing the saved GitHub login - sign in again in the window that opens during push ..."
  "protocol=https`nhost=github.com`n`n" | git credential reject
  cmdkey /delete:git:https://github.com 2>$null | Out-Null
  cmdkey /delete:LegacyGeneric:target=git:https://github.com 2>$null | Out-Null
}

# GitHub refuses files > 100 MB — list anything that big before trying
$big = Get-ChildItem -Recurse -File | Where-Object { $_.Length -gt 95MB -and $_.FullName -notmatch "\\.git\\" }
if ($big) { Write-Host "WARNING: files over 95 MB (GitHub limit 100 MB):"; $big | ForEach-Object { Write-Host "  $($_.FullName)  $([math]::Round($_.Length/1MB)) MB" } }

git add -A
git commit -m ("SLC Margin Studio update " + (Get-Date -Format "yyyy-MM-dd HH:mm")) 2>$null
# if the new GitHub repo was created with a README, merge it once
git pull origin main --allow-unrelated-histories --no-edit 2>$null
git push -u origin main
if ($LASTEXITCODE -eq 0) { Write-Host "`nPushed to $remote" } else { Write-Host "`nPush failed - see the message above" }
