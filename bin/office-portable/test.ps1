# SPDX-License-Identifier: MPL-2.0
#requires -Version 7.2
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string] $Archive,
    [Parameter(Mandatory)] [ValidatePattern('^[0-9a-f]{40}$')] [string] $Commit
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$hash = (Get-FileHash -LiteralPath $Archive -Algorithm SHA256).Hash
if ($hash -ne ((Get-Content -LiteralPath "$Archive.sha256" -Raw) -split ' ')[0]) {
    throw 'ZIP checksum mismatch'
}
# Exercise the published bytes from a writable path with spaces. Do not pass an
# explicit UserInstallation on the first run; the package must set it itself.
$testFolder = 'C:\Office test'
[IO.Compression.ZipFile]::ExtractToDirectory($Archive, $testFolder)
$root = "$testFolder\OfficePortable"
$program = "$root\program"
if (!(Select-String -Quiet -LiteralPath "$program\version.ini" -Pattern "^buildid=$Commit$")) {
    throw 'Unexpected build ID'
}
if (!(Test-Path -LiteralPath "$root\share\registry\res\fcfg_langpack_es.xcd") -and
    !(Get-ChildItem "$root\share\registry\res" -Filter '*_es.xcd')) {
    throw 'No Spanish language resources'
}
$normalProfiles = @('LibreOffice','LibreOfficeDev') | ForEach-Object { "$env:APPDATA\$_" }
foreach ($path in $normalProfiles) {
    if (Test-Path -LiteralPath $path) { throw "Expected a clean test machine: $path" }
}
$doc = (Resolve-Path 'bin\office-compat\tdf174340.docx').Path
& "$program\soffice.com" --headless --convert-to pdf --outdir $testFolder $doc
if ($LASTEXITCODE -ne 0 -or !(Test-Path "$testFolder\tdf174340.pdf")) {
    throw 'Writer conversion failed'
}
$profile = "$root\Data\profile\user\registrymodifications.xcu"
if (!(Test-Path -LiteralPath $profile)) { throw 'Profile was not created inside Data' }

# Move the initialized application before exercising the real launchers.
$newRoot = 'C:\Office moved'
Move-Item -LiteralPath $root -Destination $newRoot
$program = "$newRoot\program"
foreach ($app in 'Writer','Calc') {
    Write-Host "Launching $app from $newRoot"
    Push-Location $newRoot
    try {
        & cmd.exe /d /c "$app.cmd"
        if ($LASTEXITCODE -ne 0) { throw "Cannot run $app.cmd" }
        $deadline = (Get-Date).AddSeconds(90)
        do {
            Start-Sleep -Seconds 1
            $process = Get-Process -Name soffice.bin -ErrorAction SilentlyContinue |
                Where-Object { $_.Path -eq "$program\soffice.bin" -and $_.MainWindowTitle -match $app } |
                Select-Object -First 1
        } until ($process -or (Get-Date) -ge $deadline)
        if (!$process) {
            Get-Process -Name 'soffice*' -ErrorAction SilentlyContinue | Format-List Path,MainWindowTitle
            throw "Could not verify the $app window"
        }
        Write-Host $process.MainWindowTitle
        # The welcome dialog can own the window. Close this disposable test
        # instance before opening the other app. No user documents are open.
        [void]$process.CloseMainWindow()
        if (!$process.WaitForExit(10000)) {
            $process.Kill()
            $process.WaitForExit()
        }
    } finally { Pop-Location }
}
foreach ($path in $normalProfiles) {
    if (Test-Path -LiteralPath $path) { throw "Wrote to a non-portable profile: $path" }
}
