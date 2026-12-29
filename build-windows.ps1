$ErrorActionPreference = "Stop"

Write-Host "==> Running Core unit tests..." -ForegroundColor Cyan
dotnet test tests/UniversalExcelEditor.Tests/UniversalExcelEditor.Tests.csproj -c Release

Write-Host "==> Publishing self-contained Windows x64 single-file executable..." -ForegroundColor Cyan
dotnet publish src/UniversalExcelEditor.App/UniversalExcelEditor.App.csproj `
  -c Release `
  -r win-x64 `
  --self-contained true `
  -p:PublishSingleFile=true `
  -p:IncludeNativeLibrariesForSelfExtract=true `
  -p:EnableCompressionInSingleFile=true `
  -p:DebugType=none `
  -p:DebugSymbols=false `
  -o dist/win-x64

Write-Host "==> Build complete: dist\win-x64\UniversalExcelEditor.exe" -ForegroundColor Green
