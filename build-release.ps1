param(
    [string]$Configuration = "Release",
    [string]$Runtime = "win-x64",
    [switch]$SkipTests
)

$ErrorActionPreference = "Stop"
$RootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $RootDir

[xml]$PropsXml = Get-Content (Join-Path $RootDir "app-metadata.props") -Encoding UTF8
$Pg = $PropsXml.Project.PropertyGroup

$AppName      = $Pg.AppName
$AppShortCode = $Pg.AppShortCode
$AppVersion   = $Pg.AppVersion
$AppCompany   = $Pg.AppCompany
$AppAuthor    = $Pg.AppAuthorLabel
$GitHubOwner  = $Pg.GitHubOwner
$GitHubRepo   = $Pg.GitHubRepo
$RepoUrl      = "https://github.com/$GitHubOwner/$GitHubRepo"

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host " Đóng gói $AppName ($AppShortCode) v$AppVersion [$Runtime]" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

if (-not $SkipTests) {
    Write-Host "[1/4] Chạy kiểm thử tự động (xUnit)..." -ForegroundColor Yellow
    dotnet test "$RootDir\SCTCCD.sln" -c $Configuration --nologo
    if ($LASTEXITCODE -ne 0) { throw "Kiểm thử xUnit thất bại!" }
}

$DistDir = Join-Path $RootDir "dist"
$PublishDir = Join-Path $DistDir "publish-single"
$ReleaseAssetsDir = Join-Path $DistDir "release-assets"

if (Test-Path $DistDir) { Remove-Item $DistDir -Recurse -Force }
New-Item -ItemType Directory -Path $PublishDir -Force | Out-Null
New-Item -ItemType Directory -Path $ReleaseAssetsDir -Force | Out-Null

Write-Host "[2/4] Xuất bản Single-File Portable EXE (Tự chứa .NET 8 Runtime)..." -ForegroundColor Yellow
dotnet publish "$RootDir\src\SCTCCD\SCTCCD.csproj" `
    -c $Configuration `
    -r $Runtime `
    --self-contained true `
    -p:PublishSingleFile=true `
    -p:IncludeNativeLibrariesForSelfExtract=true `
    -p:EnableCompressionInSingleFile=true `
    -p:DebugType=None `
    -p:DebugSymbols=false `
    -o $PublishDir

if ($LASTEXITCODE -ne 0) { throw "dotnet publish thất bại!" }

$BuiltExe = Join-Path $PublishDir "$AppShortCode.exe"
if (-not (Test-Path $BuiltExe)) { throw "Không tìm thấy file $BuiltExe sau khi publish!" }

# 1. File EXE Portable trực tiếp (tải về chạy ngay trên mọi máy Windows 10/11 không cần cài .NET)
$PortableExeName = "$AppShortCode-v$AppVersion-$Runtime-Portable.exe"
$PortableExeDest = Join-Path $ReleaseAssetsDir $PortableExeName
Copy-Item $BuiltExe -Destination $PortableExeDest -Force

# 2. Gói ZIP Portable (kèm natie.gif bên ngoài nếu người dùng muốn đổi ảnh Intro nóng)
Write-Host "[3/4] Đóng gói bản Portable ZIP..." -ForegroundColor Yellow
$ZipStaging = Join-Path $DistDir "zip-staging"
New-Item -ItemType Directory -Path $ZipStaging -Force | Out-Null
Copy-Item $BuiltExe -Destination (Join-Path $ZipStaging "$AppShortCode.exe") -Force
if (Test-Path (Join-Path $RootDir "natie.gif")) {
    Copy-Item (Join-Path $RootDir "natie.gif") -Destination (Join-Path $ZipStaging "natie.gif") -Force
}
$PortableZipDest = Join-Path $ReleaseAssetsDir "$AppShortCode-v$AppVersion-$Runtime-Portable.zip"
Compress-Archive -Path "$ZipStaging\*" -DestinationPath $PortableZipDest -Force

# 3. Bộ cài đặt Inno Setup (Setup.exe) nếu có ISCC.exe trên máy / GitHub Runner
Write-Host "[4/4] Kiểm tra Inno Setup (ISCC.exe) để tạo bộ cài Setup.exe..." -ForegroundColor Yellow
$IsccCandidates = @(
    "ISCC.exe",
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
    "${env:ProgramFiles}\Inno Setup 6\ISCC.exe"
)

$IsccPath = $null
foreach ($candidate in $IsccCandidates) {
    $cmd = Get-Command $candidate -ErrorAction SilentlyContinue
    if ($cmd) { $IsccPath = $cmd.Source; break }
    if (Test-Path $candidate) { $IsccPath = $candidate; break }
}

$IssScript = Join-Path $RootDir "installer\AppSetup.iss"
if ($IsccPath -and (Test-Path $IssScript)) {
    Write-Host "Đang biên dịch bộ cài đặt với Inno Setup: $IsccPath" -ForegroundColor Green
    $IssContent = [System.IO.File]::ReadAllText($IssScript, [System.Text.Encoding]::UTF8)
    [System.IO.File]::WriteAllText($IssScript, $IssContent, [System.Text.UTF8Encoding]::new($true))
    & $IsccPath `
        "/DMyAppName=$AppName" `
        "/DMyAppShortCode=$AppShortCode" `
        "/DMyAppVersion=$AppVersion" `
        "/DMyAppPublisher=$AppCompany" `
        "/DMyAppURL=$RepoUrl" `
        "/DPublishDir=$PublishDir" `
        "/DOutputDir=$ReleaseAssetsDir" `
        $IssScript
    if ($LASTEXITCODE -ne 0) { throw "Inno Setup ISCC thất bại!" }
} else {
    Write-Host "Không tìm thấy ISCC.exe, bỏ qua bước đóng gói Setup.exe (đã có Portable .exe & .zip)." -ForegroundColor DarkYellow
}

Write-Host ""
Write-Host "Hoàn tất đóng gói! Các tệp phát hành tại: $ReleaseAssetsDir" -ForegroundColor Green
Get-ChildItem $ReleaseAssetsDir | Format-Table Name, @{Label="Size (MB)"; Expression={[math]::Round($_.Length / 1MB, 2)}} -AutoSize
