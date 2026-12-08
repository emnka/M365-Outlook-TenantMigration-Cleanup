@echo off
REM ============================================
REM Outlook Tenant-to-Tenant Migration Cleanup
REM ============================================

PowerShell.exe -ExecutionPolicy Bypass -File "%~dp0OutlookTenantCleanup_v3.ps1"
pause
