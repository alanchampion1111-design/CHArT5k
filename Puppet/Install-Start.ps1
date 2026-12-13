# Prompt for the tunnel identifier (matching ngrok-<tunnel>.yml in C:\CHArT5k-Puppet)
$tunnelName = Read-Host "Enter your ngrok tunnel name (e.g., 'doormat' for ngrok-doormat.yml)"
$ymlFile = "ngrok-$tunnelName.yml"

# 1. Install Node.js LTS, ngrok, and Google Chrome silently via built-in winget
winget install -e --id OpenJS.NodeJS.LTS --accept-package-agreements --accept-source-agreements
winget install -e --id Ngrok.Ngrok --accept-package-agreements --accept-source-agreements
winget install -e --id Google.Chrome --accept-package-agreements --accept-source-agreements

# Refresh PATH in current PowerShell session
$env:Path = [System.Environment]::GetEnvironmentVariable("Path","Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path","User")

# 2. Install PowerShell VirtualDesktop module
Set-PSRepository -Name "PSGallery" -InstallationPolicy Trusted
Install-Module -Name VirtualDesktop -Force -AllowClobber

# 3. Create C:\CHArT5k-Puppet and download all 6 files from public GitHub Puppet folder
$targetDir = "C:\CHArT5k-Puppet"
New-Item -ItemType Directory -Force -Path $targetDir | Out-Null
Set-Location $targetDir

$baseUrl = "https://githubusercontent.com"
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

# Replace ALL occurrences of ngrok-*.yml or ngrok_*.yml in Start_Tunnel.bat
$startTunnelPath = Join-Path $targetDir "Start_Tunnel.bat"
(Get-Content $startTunnelPath) -replace "ngrok[-_][a-zA-Z0-9_-]+\.yml", $ymlFile | Set-Content $startTunnelPath

# Copy Launch.bat into Windows Startup folder (shell:startup)
$startupDir = [Environment]::GetFolderPath("Startup")
Copy-Item -Path (Join-Path $targetDir "Launch.bat") -Destination (Join-Path $startupDir "Launch.bat") -Force

# 4. Install global pm2 and local Puppeteer dependencies from package.json
npm install -g pm2
npm install

Write-Host "`nOpening your CHArT5k-Puppet Google Drive folder to download '$ymlFile' into $targetDir..." -ForegroundColor Cyan
Start-Process "https://google.com"
Write-Host "Setup complete! Place '$ymlFile' in $targetDir and run Launch.bat (or reboot)." -ForegroundColor Green
