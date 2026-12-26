# SPDX-License-Identifier: MPL-2.0
#requires -Version 7.2
[CmdletBinding()]
param(
    [string] $Source = 'instdir',
    [Parameter(Mandatory)] [string] $OutDir,
    [Parameter(Mandatory)] [ValidatePattern('^[0-9a-f]{40}$')] [string] $Commit,
    [string] $RuntimeDir
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

function Assert-X64([string] $File) {
    $pe = [IO.BinaryReader]::new([IO.File]::OpenRead($File))
    try {
        if ($pe.ReadUInt16() -ne 0x5A4D) { throw "Missing MZ signature in $File" }
        $pe.BaseStream.Position = 0x3c
        $pe.BaseStream.Position = $pe.ReadUInt32()
        if ($pe.ReadUInt32() -ne 0x4550 -or $pe.ReadUInt16() -ne 0x8664) {
            throw "Not an x64 PE binary: $File"
        }
    } finally { $pe.Dispose() }
}

# Use only the release CRT from Visual Studio's x64 redistributable directory.
# LibreOffice's normal MSI handles this with a merge module, which the ZIP lacks.
if (!$RuntimeDir) {
    $vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
    $vs = & $vswhere -latest -products '*' -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
    if (!$vs) { throw 'Visual Studio with x64 C++ tooling is required' }
    $crt = Get-ChildItem -Path "$vs\VC\Redist\MSVC\*\x64\Microsoft.VC*.CRT" -Directory |
        Where-Object { $_.Parent.Parent.Name -match '^\d+\.\d+\.\d+(\.\d+)?$' } |
        Sort-Object { [version]$_.Parent.Parent.Name } -Descending | Select-Object -First 1
    if (!$crt) { throw 'Visual C++ x64 redistributable directory not found' }
    $RuntimeDir = $crt.FullName
}

$Source = (Get-Item -LiteralPath $Source).FullName
$OutDir = (New-Item -ItemType Directory -Force -Path $OutDir).FullName
$archive = Join-Path $OutDir 'OfficePortable-Win-x64.zip'
if ((Test-Path -LiteralPath $archive) -or (Test-Path -LiteralPath "$archive.sha256")) {
    throw 'Select an output directory without a previous package'
}
$stage = Join-Path $OutDir ([guid]::NewGuid().ToString('N'))
$root = Join-Path $stage 'OfficePortable'
$program = Join-Path $root 'program'
try {
    New-Item -ItemType Directory -Path "$root/Data/profile" -Force | Out-Null
    # Deliberately omit the developer profile, logs and other build state.
    foreach ($item in 'program', 'share', 'license.txt', 'LICENSE.html', 'NOTICE', 'CREDITS.fodt') {
        Copy-Item -LiteralPath "$Source/$item" -Destination $root -Recurse -Force
    }
    foreach ($item in 'presets', 'readmes', 'help') {
        if (Test-Path -LiteralPath "$Source/$item") {
            Copy-Item -LiteralPath "$Source/$item" -Destination $root -Recurse -Force
        }
    }
    foreach ($name in 'soffice.exe', 'soffice.bin', 'soffice.com', 'swriter.exe', 'scalc.exe') {
        Assert-X64 "$program/$name"
    }
    foreach ($dll in Get-ChildItem -LiteralPath $RuntimeDir -Filter '*.dll' -File) {
        Assert-X64 $dll.FullName
        Copy-Item -LiteralPath $dll.FullName -Destination $program -Force
    }
    foreach ($dll in 'msvcp140.dll', 'vcruntime140.dll', 'vcruntime140_1.dll') {
        Assert-X64 "$program/$dll"
    }

    # The bootstrap loader expands $ORIGIN against the current program directory.
    # Even direct launches of swriter.exe / scalc.exe must use the portable profile.
    $ini = Join-Path $program 'bootstrap.ini'
    $lines = [IO.File]::ReadAllLines($ini)
    if (@($lines -match '^UserInstallation=').Count -ne 1) {
        throw 'Expected exactly one UserInstallation entry in bootstrap.ini'
    }
    $lines = foreach ($line in $lines) {
        if ($line -match '^UserInstallation=') { 'UserInstallation=$ORIGIN/../Data/profile' }
        else { $line }
    }
    [IO.File]::WriteAllLines($ini, [string[]]$lines, [Text.UTF8Encoding]::new($false))

    foreach ($app in 'Writer', 'Calc') {
        $exe = 's' + $app.ToLowerInvariant() + '.exe'
        $cmd = @('@echo off', 'setlocal DisableDelayedExpansion',
                 ('start "" /D "%~dp0program" "%~dp0program\' + $exe + '" --nologo'), '')
        [IO.File]::WriteAllText("$root/$app.cmd", ($cmd -join "`r`n"), [Text.Encoding]::ASCII)
    }
    $readme = @"
Office Portable para Windows x64
Compilación experimental e independiente basada en LibreOffice.

1. Extrae todo el ZIP en una carpeta nueva con permiso de escritura.
   Elige una ruta corta. Por ejemplo, C:\Apps\OfficePortable.
2. Abre Writer.cmd para documentos o Calc.cmd para hojas de cálculo.
   También puedes abrir program\swriter.exe o program\scalc.exe.
3. En Archivo > Abrir, selecciona tu documento. Prueba primero con una copia.
   Para conservar el formato de Microsoft Office, guarda como DOCX o XLSX.

El perfil se guarda en Data\profile. Cierra todas las ventanas antes de
mover la carpeta o quitar una unidad USB. El perfil puede contener datos
personales, como la lista de documentos recientes. Evita compartirlo.

Es una distribución no oficial. Consulta license.txt, LICENSE.html y NOTICE.
Los componentes redistribuibles de Microsoft Visual C++ se incluyen sin cambios.
Código fuente y modificaciones de esta compilación
https://github.com/eding178/libreoffice-core/tree/$Commit
"@
    Set-Content -LiteralPath "$root/LEEME.txt" -Value $readme -Encoding utf8BOM

    [IO.Compression.ZipFile]::CreateFromDirectory(
        $root, $archive, [IO.Compression.CompressionLevel]::Optimal, $true)
    $hash = (Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash.ToLowerInvariant()
    "$hash  $([IO.Path]::GetFileName($archive))" | Set-Content -LiteralPath "$archive.sha256" -Encoding ascii
    Write-Host "Created $archive (SHA256 $hash)"
} finally {
    if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force }
}
