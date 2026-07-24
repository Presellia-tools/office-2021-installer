$isccPath = "C:\Users\THINKPAD L15\AppData\Local\Programs\Inno Setup 6\ISCC.exe"

if (-not (Test-Path $isccPath)) {
    Write-Error "Inno Setup compiler (ISCC.exe) not found at: $isccPath"
    exit 1
}

if (-not (Test-Path ".\setup.exe")) {
    Write-Error "Microsoft ODT setup.exe not found in current directory."
    exit 1
}

if (-not (Test-Path ".\Office")) {
    Write-Error "Office source files folder not found. Please run the download command first."
    exit 1
}

Write-Host "Compiling Inno Setup installer..."
& $isccPath .\installer.iss

if ($LASTEXITCODE -eq 0) {
    Write-Host "Installer compiled successfully! You can find the output in the 'Output' directory." -ForegroundColor Green
} else {
    Write-Error "Compilation failed with exit code $LASTEXITCODE."
}
