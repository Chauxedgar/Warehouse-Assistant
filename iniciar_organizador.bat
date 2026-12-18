@echo off
title Gestor de Archivos IA
cd /d "C:\Users\Udenar\organizador_ia"

echo ==========================================
echo   Iniciando Gestor de Archivos IA...
echo   Al cerrar esta ventana se detendra el servidor.
echo ==========================================

if exist "venv\Scripts\activate.bat" (
    call "venv\Scripts\activate.bat"
)

if "%GEMINI_API_KEY%"=="" (
    echo.
    echo [ERROR] No se encontro GEMINI_API_KEY en el equipo.
    pause
    exit /b 1
)

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$streamlitExe = Join-Path 'C:\Users\Udenar\organizador_ia' 'venv\Scripts\streamlit.exe';" ^
  "if (-not (Test-Path $streamlitExe)) { $streamlitExe = 'streamlit' };" ^
  "$psi = New-Object System.Diagnostics.ProcessStartInfo;" ^
  "$psi.FileName = $streamlitExe;" ^
  "$psi.Arguments = 'run app.py --server.headless true --logger.level=info';" ^
  "$psi.WorkingDirectory = 'C:\Users\Udenar\organizador_ia';" ^
  "$psi.UseShellExecute = $false;" ^
  "$psi.RedirectStandardOutput = $true;" ^
  "$psi.RedirectStandardError = $true;" ^
  "$proc = $null;" ^
  "try {" ^
  "  $proc = [System.Diagnostics.Process]::Start($psi);" ^
  "  $abrio = $false;" ^
  "  for ($i = 0; $i -lt 30; $i++) {" ^
  "    if ($proc.HasExited) { break }" ^
  "    try {" ^
  "      $r = Invoke-WebRequest -Uri 'http://localhost:8501' -UseBasicParsing -TimeoutSec 1;" ^
  "      if ($r.StatusCode -eq 200 -and -not $abrio) { Start-Process 'http://localhost:8501'; $abrio = $true }" ^
  "    } catch {}" ^
  "    Start-Sleep -Seconds 1" ^
  "  };" ^
  "  while (-not $proc.HasExited) {" ^
  "    while (-not $proc.StandardOutput.EndOfStream) { Write-Host $proc.StandardOutput.ReadLine() }" ^
  "    while (-not $proc.StandardError.EndOfStream) { Write-Host $proc.StandardError.ReadLine() -ForegroundColor Yellow }" ^
  "    Start-Sleep -Milliseconds 300" ^
  "  }" ^
  "} finally {" ^
  "  if ($proc -and -not $proc.HasExited) {" ^
  "    Start-Process -FilePath 'taskkill.exe' -ArgumentList '/F','/T','/PID',$proc.Id -NoNewWindow -Wait | Out-Null" ^
  "  }" ^
  "}"

echo.
echo Servidor detenido.
timeout /t 2 >nul