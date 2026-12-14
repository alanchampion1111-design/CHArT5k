# Prompt for the tunnel identifier (matching ngrok-<tunnel>.yml in C:\CHArT5k-Puppet)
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

# 2. Install PowerShell VirtualDesktop module (allows pushing Node & Tunnel to destop 2 from .bat files)
Set-PSRepository -Name "PSGallery" -InstallationPolicy Trusted
Install-Module -Name VirtualDesktop -Force -AllowClobber

# 3. Create C:\CHArT5k-Puppet and download all 6 files from Puppet folder of CHArT5k GitHub repo
$targetDir = "C:\CHArT5k-Puppet"
New-Item -ItemType Directory -Force -Path $targetDir | Out-Null
Set-Location $targetDir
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
  Invoke-WebRequest -Uri "$baseUrl/$file" -OutFile (Join-Path $targetDir $file) -UseBasicParsing
}

# 4. Replace ONLY the first occurrence of ngrok-*.yml in Start_Tunnel.bat
$startTunnelPath = Join-Path $targetDir "Start_Tunnel.bat"
$rawContent = Get-Content -Path $startTunnelPath -Raw
$updatedContent = ([regex]"ngrok-[a-zA-Z0-9-]+\.yml").Replace($rawContent, $ymlFile, 1)
Set-Content -Path $startTunnelPath -Value $updatedContent -NoNewline

# 5. Copy Launch.bat into Windows Startup folder (shell:startup)
$startupDir = [Environment]::GetFolderPath("Startup")
Copy-Item -Path (Join-Path $targetDir "Launch.bat") -Destination (Join-Path $startupDir "Launch.bat") -Force

# 6. Install global pm2 and local Puppeteer dependencies from package.json
npm install -g pm2
npm install

# 7. Check if ngrok-<tunnel>.yml already exists in C:\CHArT5k-Puppet; if missing, open Drive + target folder
$ymlPath = Join-Path $targetDir $ymlFile
if (-not (Test-Path $ymlPath)) {
  $gDriveFolderId = "14EqMR0N9h20cuMHIzUPzNVS_9lG-iDMF"
  $gDriveUrl = (@("https:/", ("drive","google","com" -join "."), "drive","folders", $gDriveFolderId) -join "/")
  Write-Host "`nOpening CHArT5k-Puppet Google Drive folder to download '$ymlFile' into $targetDir..." -ForegroundColor Cyan
  Start-Process $gDriveUrl
  Start-Process explorer.exe $targetDir
} else {
  Write-Host "`nSetup complete! Expected '$ymlFile' is already in $targetDir - run Launch.bat (or reboot) to start your Star." -ForegroundColor Green
}
