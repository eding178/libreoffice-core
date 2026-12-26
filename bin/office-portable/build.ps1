# SPDX-License-Identifier: MPL-2.0
# Windows 2025 GitHub-hosted image, Visual Studio 2022 and the Windows SDK.
$ErrorActionPreference = 'Stop'
Set-Location C:\lo

function Get-VerifiedTool([string] $Url, [string] $Path, [string] $Sha256) {
    curl.exe --fail --location --retry 4 --retry-all-errors --silent --show-error -o $Path $Url
    if ($LASTEXITCODE -ne 0 -or (Get-FileHash $Path).Hash -ne $Sha256) { throw "Cannot verify $Url" }
}

$installer = 'C:\setup-x86_64.exe'
Get-VerifiedTool 'https://cygwin.com/setup-x86_64.exe' $installer '9d31ffc08b14eaaf5ddf15799a934f6bc1be3d87ed986736cb1980c508ed9502'
$packages = @(
    'autoconf,automake,bison,bsdtar,cabextract,ca-certificates,curl,diffutils,dos2unix,flex'
    'gettext,gettext-devel,git,gnupg,gperf,libxml2,libxml2-devel,libxslt,make,nasm,openssl,patch'
    'perl,perl-Archive-Zip,perl-Font-TTF,perl-IO-String,python3,pkg-config,rsync,unzip,wget,which,zip,zstd'
) -join ','
foreach ($site in 'https://mirrors.kernel.org/sourceware/cygwin/', 'https://mirrors.rit.edu/cygwin/') {
    $process = Start-Process -FilePath $installer -Wait -PassThru -ArgumentList "-q -B -n -N -d -R C:\cygwin64 -l C:\cygcache -s $site -P $packages"
    if ($process.ExitCode -eq 0) { break }
    Get-Content C:\cygwin64\var\log\setup.log -Tail 30 -ErrorAction SilentlyContinue
}
if ($process.ExitCode -ne 0) { throw "Cygwin setup failed: $($process.ExitCode)" }

$tools = 'C:\cygwin64\opt\lo\bin'
New-Item -ItemType Directory -Force $tools | Out-Null
Get-VerifiedTool 'https://dev-www.libreoffice.org/extern/make-4.4.1-msvc.exe' "$tools\make.exe" '3cbf585a213001fbdedc5269621a3617d5067aba8f9dc8947054b76f30035e3d'
Get-VerifiedTool 'https://dev-www.libreoffice.org/extern/pkgconf-2.4.3.exe' "$tools\pkgconf-2.4.3.exe" '791cd6dbc56f7268fbf9c4652d6634b0f5c59687ab4e504565e58245952edd41'
Get-VerifiedTool 'https://www.nasm.us/pub/nasm/releasebuilds/2.15.05/win32/nasm-2.15.05-win32.zip' C:\nasm.zip '258c7d1076e435511cf2fdf94e2281eadbdb9e3003fd57f356f446e2bce3119e'
Expand-Archive C:\nasm.zip C:\assembler
Copy-Item C:\assembler\nasm-2.15.05\nasm.exe $tools
Get-PSDrive C
if ((Get-PSDrive C).Free -lt 38GB) {
    New-Item -ItemType Directory -Force C:\lo\workdir | Out-Null
    compact.exe /c /i C:\lo\workdir
}
