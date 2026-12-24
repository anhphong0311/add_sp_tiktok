$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
$python = '.\.venv\Scripts\python.exe'
$tag = & $python -c "import updater; assert updater.REPOSITORY, 'Missing GitHub repository'; updater.version_tuple(updater.VERSION); print('v'+updater.VERSION)"
if ($LASTEXITCODE -ne 0) { throw 'Kiểm tra cấu hình updater.py' }
$folder = "dist\$tag"
if (Test-Path $folder) { throw 'Phiên bản đã tồn tại. Hãy tăng VERSION trong updater.py.' }
& $python -m PyInstaller --distpath $folder --noconfirm TikTokLIVE.spec
if ($LASTEXITCODE -ne 0) { throw 'Đóng gói thất bại' }
Compress-Archive -LiteralPath "$folder\TikTokLIVE.exe", 'products-template.xlsx', 'Huong-dan.txt' -DestinationPath "$folder\TikTokLIVE.zip"
Get-FileHash -LiteralPath "$folder\TikTokLIVE.exe" -Algorithm SHA256
Write-Host "GitHub Releases: $tag - $folder\TikTokLIVE.exe"
