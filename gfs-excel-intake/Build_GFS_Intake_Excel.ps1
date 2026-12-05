$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$basPath   = Join-Path $scriptDir "GFS_Intake_Macro.bas"
$outPath   = Join-Path $scriptDir "GFS_Base_Intake.xlsm"

if (-not (Test-Path $basPath)) {
    Write-Error "Missing GFS_Intake_Macro.bas in $scriptDir"
    exit 1
}

if (Test-Path $outPath) {
    Remove-Item $outPath -Force
}

$excel = $null
$wb = $null

try {
    Write-Host "Starting Microsoft Excel..." -ForegroundColor Cyan
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $wb = $excel.Workbooks.Add()

    try {
        $null = $wb.VBProject.VBComponents.Import($basPath)
    } catch {
        Write-Host ""
        Write-Host "[ERROR] Excel blocked programmatic VBA import." -ForegroundColor Red
        Write-Host "Please enable this checkbox once in Windows Excel:" -ForegroundColor Yellow
        Write-Host "  File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings" -ForegroundColor Yellow
        Write-Host "  [x] Trust access to the VBA project object model" -ForegroundColor Yellow
        Write-Host ""
        throw
    }

    Write-Host "Setting up Intake Kiosk sheet..." -ForegroundColor Cyan
    $excel.Run("SetupIntakeSheet")

    # 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
    $wb.SaveAs($outPath, 52)
    $wb.Close($false)

    Write-Host ""
    Write-Host "[OK] Created: $outPath" -ForegroundColor Green
    Write-Host "You can double-click GFS_Base_Intake.xlsm and click Enable Content." -ForegroundColor Green
}
finally {
    if ($wb -ne $null) {
        try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($wb) | Out-Null } catch {}
    }
    if ($excel -ne $null) {
        try { $excel.Quit() } catch {}
        try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
