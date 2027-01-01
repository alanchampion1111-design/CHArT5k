<#
.SYNOPSIS
    A. Activate Star tunnel scraper service (Puppeteer & Ngrok) for staging (ready for capturing from 'parkrun')
.DESCRIPTION
    Modelled like on D. Deliver Moon App wrapper (Android & Flutter) 
      1. Installs Node.js, Puppeteer & Ngrok (with Chrome browser)
      2. Establishes (or updates) project workspace folder, C:\CHArT5k-Puppet
      3. Configures a persistent (pm2) Puppeteer Node (from GitHub) with...
          a. package.json
          b. ecosystem.config.js
          c. index-ngrok.js
      4. Prompts for <tunnel> name (used in 5.) - 
          -  ngrok-<tunnel>.yml samples (from GDrive)
      5. Launches Tunnel to Node on Desktop 2 start-up, using:
          a. Launch.bat (via Win+R)
          b. Start_Node.bat (on LHS 60%)
          c. Start_Tunnel.bat (on RHS 40%)
#>

# 0. Prompt for the tunnel identifier (matching ngrok-<tunnel>.yml in C:\CHArT5k-Puppet)
$tunnelName = Read-Host "Enter your ngrok tunnel name (e.g., 'doormat' for ngrok-doormat.yml)"
$ymlFile = "ngrok-$tunnelName.yml"

# 1. Install Node.js LTS, ngrok, and Google Chrome silently via built-in winget
winget install -e --id OpenJS.NodeJS.LTS --accept-package-agreements --accept-source-agreements
winget install -e --id Ngrok.Ngrok --accept-package-agreements --accept-source-agreements
if (Test-Path "$env:ProgramFiles\Google\Chrome\Application\chrome.exe") {
  Write-Host "`nChrome already installed - skipping install" -ForegroundColor Green
} elseif (Test-Path "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe") {
  Write-Host "`nChrome (32-bit) already installed - skipping install" -ForegroundColor Green
} else {
  winget install -e --id Google.Chrome --accept-package-agreements --accept-source-agreements
}
# Refresh PATH in current PowerShell session
$env:Path = [System.Environment]::GetEnvironmentVariable("Path","Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path","User")
# Install (PowerShell) VirtualDesktop module (allows pushing Node & Tunnel to destop 2 from .bat files)
Set-PSRepository -Name "PSGallery" -InstallationPolicy Trusted
Install-Module -Name VirtualDesktop -Force -AllowClobber

# 2. Establish C:\CHArT5k-Puppet and download all files from CHArT5k/Puppet (on GitHub repo)
$ProjectDir = "C:\CHArT5k-Puppet"
New-Item -ItemType Directory -Force -Path $ProjectDir | Out-Null
Set-Location $ProjectDir
$ghUser   = "alanchampion1111-design"
$ghRepo   = "CHArT5k"
$ghBranch = "main"
$ghFolder = "Puppet"
$baseUrl  = (@("https:/", ("raw","githubusercontent","com" -join "."), $ghUser, $ghRepo, $ghBranch, $ghFolder) -join "/")
$files = @(
  "package.json",
  "ecosystem.config.js",
  "index-ngrok.js",
  "Launch.bat",
  "Start_Tunnel.bat",
  "Start_Node.bat"
)
foreach ($file in $files) {
  Invoke-WebRequest -Uri "$baseUrl/$file" -OutFile (Join-Path $ProjectDir $file) -UseBasicParsing
}

# 3. Installs persistent pm2 to configure Puppeteer and its dependencies from package.json
npm install -g pm2
npm install

# 4. Replace ONLY the first occurrence of ngrok-<tunnel>.yml in Start_Tunnel.bat (from 0. Prompt)
$startTunnelPath = Join-Path $ProjectDir "Start_Tunnel.bat"
$rawContent = Get-Content -Path $startTunnelPath -Raw
$updatedContent = ([regex]"ngrok-[a-zA-Z0-9-]+\.yml").Replace($rawContent, $ymlFile, 1)
Set-Content -Path $startTunnelPath -Value $updatedContent -NoNewline
# Check if ngrok-<tunnel>.yml already exists in C:\CHArT5k-Puppet; if missing, open Drive + target folder
$ymlPath = Join-Path $ProjectDir $ymlFile
if (-not (Test-Path $ymlPath)) {
  $gDriveFolderId = "14EqMR0N9h20cuMHIzUPzNVS_9lG-iDMF"
  $gDriveUrl = (@("https:/", ("drive","google","com" -join "."), "drive","folders", $gDriveFolderId) -join "/")
  Write-Host "`nOpening CHArT5k-Puppet Google Drive folder to download '$ymlFile' into $ProjectDir..." -ForegroundColor Cyan
  Start-Process $gDriveUrl
  Start-Process explorer.exe $ProjectDir
} else {
  Write-Host "`nExpected '$ymlFile' is already in $ProjectDir" -ForegroundColor Green
}

# 5. Copy Launch.bat into Windows Startup folder (shell:startup)
$startupDir = [Environment]::GetFolderPath("Startup")
Copy-Item -Path (Join-Path $ProjectDir "Launch.bat") -Destination (Join-Path $startupDir "Launch.bat") -Force
Write-Host "`nNext: run Launch.bat (or reboot) to start your Star" -ForegroundColor Cyan
