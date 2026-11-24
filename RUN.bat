@echo off
REM ============================================================
REM  SLC Margin Studio - regenerate margin data + rebuild app
REM  Usage (PowerShell):  .\RUN.bat            (rebuild from files in this folder)
REM                       .\RUN.bat odoo       (pull Odoo product/service master first, then rebuild)
REM                       .\RUN.bat discover   (list Odoo models about package/service/bom -> data\odoo\_discovery.txt)
REM  Also: data\revones\master_package_raw.json -> public\master_package.json (Revones Master Package, active only; see tools\revones_master_package_export.js)
REM  Also: cost_override.csv -> public\cost_override.json (owner-decided unit cost, e.g. Oligio X PO2511-0122)
REM  Also: Revones parquet + JO Inventory -> public\jo_latest.json (latest JO per service + INV cost of the newest JO in the inventory file)
REM  Also (odoo only): po_audit.py -> output\PO_Audit_<date>.xlsx (review of every product's Odoo PO price: machine-bundle POs, abnormal latest PO, PO vs JO, group-company POs, FOC to check)
REM  Also: Revones + data\odoo\jo_inventory.csv -> public\jo_cost.bin (tab JO Inventory Cost: every JO since 2026-01 with selling price + all materials, gzip)
REM  Also: lumie_catalog.csv + lumie_packages.csv -> public\lumie.json (build_lumie.py)
REM  Reads the 3 files in this folder + the Revones parquet in
REM  ..\Rental\data\Jo_Master_data.parquet (falls back to the
REM  .csvparts sidecar automatically - no pyarrow needed).
REM ============================================================
setlocal
cd /d "%~dp0"

where py >nul 2>nul && (set PY=py) || (set PY=python)

if /i "%~1"=="odoo" (
  echo [0/2] Pulling Product / Service master from Odoo - Chrome will open, login if asked ...
  %PY% odoo_master.py
  if errorlevel 1 (echo ERROR: odoo pull failed - continuing with existing data\odoo\*.csv if any)
  echo [0b] Pulling confirmed purchase-order lines from Odoo - price per base unit ...
  %PY% odoo_purchase.py
  if errorlevel 1 (echo WARNING: purchase pull failed - using Cost per unit.xlsx if present)
  echo [0c] Pulling JO material withdrawals + cost from Odoo - replaces the stale JO_Inventory xlsx for jo_latest ...
  %PY% odoo_jo_inventory.py
  if errorlevel 1 (echo WARNING: JO inventory pull failed - jo_latest falls back to the JO_Inventory xlsx)
)
if /i "%~1"=="discover" (
  %PY% odoo_master.py --discover
  goto :eof
)

echo [1/2] Building margin_data.json ...
%PY% build_margin_data.py "%~dp0." "" "%~dp0public"
if errorlevel 1 (echo ERROR: pipeline failed & exit /b 1)

echo [2/2] Bundling standalone + artifact ...
if not exist "%~dp0dist" mkdir "%~dp0dist"
%PY% build_market.py
%PY% build_lumie.py
%PY% build_jo_stats.py
%PY% build_jo_latest.py
%PY% build_jo_cost.py
%PY% build_purchase.py
%PY% build_surgery.py
%PY% build_cost_override.py
%PY% build_master_package.py
%PY% build_pkg_jo.py
%PY% build_standalone.py
if errorlevel 1 (echo ERROR: bundle failed & exit /b 1)
%PY% cost_recheck.py
if /i "%~1"=="odoo" (
  echo [audit] Reviewing every product's Odoo purchase price - output\PO_Audit_YYYYMMDD.xlsx ...
  %PY% po_audit.py
)

echo.
echo Done.
echo   - Web app, serve: public\index.html + public\margin_data.json
echo   - Double-click:    dist\SLC_Margin_Studio.html
echo.
echo To preview locally:  cd public ^&^& %PY% -m http.server 8080  then open http://localhost:8080
echo To deploy Cloudflare Pages:  wrangler pages deploy public --project-name slc-margin-studio
endlocal
