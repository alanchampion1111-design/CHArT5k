<#
.SYNOPSIS
    D. Deliver Moon App (Flutter) wrapper environment for configuring mobile App (ready to publish on Google Playstore)
.DESCRIPTION
    Modelled on A. Activate Star scraper (Puppeteer) on persistent (Ngrok) tunnel 
      1. Installs JDK, Android (CLI) & Flutter (with Git & Gradle)
      2. Establishes workspace folder, C:\CHArT5k-Flutter
      3. Configures Flutter wrapper (from files in GitHub)...
          a. AndroidManifest.xml (=> .\android\app\src\main\)
          b. build.gradle.kts (=> .\android\app\)
          c. gradle.properties (=> .\android\)
          d. chart5k.png (=> .\assets\)
          e. main.dart (=> .\lib\)
          f. flutter_launcher_icons.yaml (=> .\)
      4. Pulls android.keystore & keystore.properties (from GDrive)
#>

param(
    [string]$ProjectDir     = "C:\CHArT5k-Flutter",
    [string]$OrgName        = "com.chart5k",
    [string]$ProjectName    = "chart5k"
)
$ErrorActionPreference = "Stop"
Write-Host "=== D. Deliver Moon App wrapper (Flutter) environment (ready to publish on Google Playstore) ===" -ForegroundColor Cyan

# 1. Install JDK 21, Android CLI tools, and Flutter SDK (with Git & Gradle) silently via built-in winget
Write-Host "`n[1/4] Installing JDK, Android-CLI, and Flutter SDK (with Gradle) toolset dependencies..." -ForegroundColor Yellow
if (Get-Command "java" -ErrorAction SilentlyContinue) {
  Write-Host "`nJDK already installed - skipping install" -ForegroundColor Green
} else {
  winget install -e --id Microsoft.OpenJDK.21 --accept-package-agreements --accept-source-agreements
}
$androidHome = "C:\Android-CLI"
if (Test-Path "$androidHome\cmdline-tools\latest\bin\sdkmanager.bat") {
  Write-Host "`nAndroid CLI already installed at $androidHome - skipping install" -ForegroundColor Green
} else {
  winget install -e --id Google.AndroidSDK.CommandLineTools --location $androidHome --accept-package-agreements --accept-source-agreements
  [System.Environment]::SetEnvironmentVariable("ANDROID_HOME", $androidHome, "User")
}
$env:ANDROID_HOME = $androidHome
$env:Path = [System.Environment]::GetEnvironmentVariable("Path","Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path","User")
$env:Path += ";$androidHome\cmdline-tools\latest\bin;$androidHome\platform-tools"
if (Get-Command "git" -ErrorAction SilentlyContinue) {        # Git is required by Flutter
  Write-Host "`nGit already installed - skipping install" -ForegroundColor Green
} else {
  winget install -e --id Git.Git --source winget --accept-package-agreements --accept-source-agreements
}
# Refresh PATH and verify git.exe is actually available before Flutter runs
if (-not (Get-Command "git" -ErrorAction SilentlyContinue)) {
  $gitFallback = @("$env:ProgramFiles\Git\cmd", "${env:ProgramFiles(x86)}\Git\cmd", "$env:LOCALAPPDATA\Programs\Git\cmd") |
      Where-Object { Test-Path "$_\git.exe" } |
      Select-Object -First 1
  if ($gitFallback) {
    $env:Path += ";$gitFallback"
  } else {
    throw "Git installation failed or requires a terminal restart before Flutter can run."
  }
}
if (Get-Command "flutter" -ErrorAction SilentlyContinue) {
  Write-Host "`nFlutter already installed - checking for updates..." -ForegroundColor Green
  flutter upgrade
} else {
  winget install -e --id Google.Flutter --accept-package-agreements --accept-source-agreements
  if (Test-Path "C:\flutter\bin") {
    $env:Path += ";C:\flutter\bin"
  }
}
# Ensure required Android SDK 36 packages & licenses are accepted for Flutter 3.50+ / Gradle
if (-not (Test-Path "$androidHome\platforms\android-36")) {
  1..20 | ForEach-Object { "y" } | & "$androidHome\cmdline-tools\latest\bin\sdkmanager.bat" --licenses | Out-Null
  & "$androidHome\cmdline-tools\latest\bin\sdkmanager.bat" "platform-tools" "platforms;android-36" "build-tools;36.0.0"
}

# 2. Create Clean Local Workspace & Sparse-Pull GitHub Flutter/ Folder ---
Write-Host "`n[2/4] Preparing workspace at $ProjectDir..." -ForegroundColor Yellow
Set-Location $env:USERPROFILE
if (Test-Path $ProjectDir) {
    Remove-Item -Recurse -Force $ProjectDir
}
New-Item -ItemType Directory -Force -Path $ProjectDir | Out-Null
Set-Location $ProjectDir
flutter create --org com.chart5k --project-name app .
flutter pub add flutter_inappwebview
$pluginGradle = "$env:LOCALAPPDATA\Pub\Cache\hosted\pub.dev\flutter_inappwebview_android-1.1.3\android\build.gradle"
if (Test-Path $pluginGradle) {
    (Get-Content $pluginGradle -Raw) -replace "proguard-android\.txt", "proguard-android-optimize.txt" |
        Set-Content $pluginGradle -NoNewline
}
# Patch flutter_inappwebview_android for AGP 9.0+ compatibility (replaces deprecated proguard-android.txt)
$pluginGradle = "$env:LOCALAPPDATA\Pub\Cache\hosted\pub.dev\flutter_inappwebview_android-*\android\build.gradle"
Get-ChildItem -Path $pluginGradle -ErrorAction SilentlyContinue | ForEach-Object {
    (Get-Content $_.FullName -Raw) -replace "proguard-android\.txt", "proguard-android-optimize.txt" |
        Set-Content $_.FullName -NoNewline
}
flutter pub add --dev flutter_launcher_icons

# 3. Download all customized files from Flutter folder of CHArT5k GitHub repo
Write-Host "`n[3/4] Configure within prepared workspace at $ProjectDir..." -ForegroundColor Yellow
$ghUser   = "alanchampion1111-design"
$ghRepo   = "CHArT5k"
$ghBranch = "main"
$ghFolder = "Flutter"
$baseUrl  = (@("https:/", ("raw","githubusercontent","com" -join "."), $ghUser, $ghRepo, $ghBranch, $ghFolder) -join "/")
$fileMap = @{
    "main.dart"                   = "lib\main.dart"
    "AndroidManifest.xml"         = "android\app\src\main\AndroidManifest.xml"
    "build.gradle.kts"            = "android\app\build.gradle.kts"
    "gradle.properties"           = "android\gradle.properties"
    "flutter_launcher_icons.yaml" = "flutter_launcher_icons.yaml"
    "chart5k.png"                 = "assets\chart5k.png"
}
New-Item -ItemType Directory -Force -Path "$ProjectDir\assets" | Out-Null
foreach ($ghFile in $fileMap.Keys) {
    $destPath = Join-Path $ProjectDir $fileMap[$ghFile]
    Invoke-WebRequest -Uri "$baseUrl/$ghFile" -OutFile $destPath -UseBasicParsing
    Write-Host "Downloaded $ghFile -> $($fileMap[$ghFile])" -ForegroundColor Green
}
(Get-Content "$ProjectDir\pubspec.yaml") -replace "# assets:", "assets:`r`n    - assets/chart5k.png" | Set-Content "$ProjectDir\pubspec.yaml"
flutter pub get
dart run flutter_launcher_icons  # Generate Android launcher icons from assets\chart5k.png

# 4. Download signing keys from shared GDrive folder (https://drive.google.com/file/d/12UtYW98lTPnY0VTBeynCUjL1PKqQjYuG)
Write-Host "[4/4] Configuring Android in C:\CHArT5k-AndroidCLI..." -ForegroundColor Yellow
$driveKeys = @{  # from arch drawing, https://docs.google.com/drawings/d/1MV19udsA0A5_XVSsQrMsOUp-YhM_sITbhVIX29tUk0Y
    "android.keystore"    = "15DfsuHM3ZuUwm1wk2Gx2RiiXmBbbLkEF" 
    "keystore.properties" = "1QFW91AH_28ULSb1DzOLY7jhPnYVAQ8eR"
}
foreach ($file in $driveKeys.Keys) {
    $dest      = "$ProjectDir\android\$file"
    $fileId    = $driveKeys[$file]
    $driveHost = @("drive", "google", "com") -join "."
    $uri       = "https://$driveHost/uc?export=download&id=$fileId"
    try {
        $resp = Invoke-WebRequest -Uri $uri -OutFile $dest -UseBasicParsing -PassThru
        if ($resp.Headers["Content-Type"] -match "text/html") {
            throw "Access denied (HTML sign-in returned)"
        }
        Write-Host "Downloaded $file -> android\$file" -ForegroundColor Green
    } catch {
        Remove-Item $dest -Force -ErrorAction SilentlyContinue
        Write-Warning "Access denied for $file - check sharing on GDrive (https://google.com)"
    }
}

Write-Host "`n=== Install-Moon.ps1 Complete! ===" -ForegroundColor Cyan
Write-Host "Next: Run 'flutter build apk --release' and 'flutter build appbundle --release'." -ForegroundColor White
