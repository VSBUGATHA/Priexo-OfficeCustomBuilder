param(
    [Parameter(Mandatory=$true)]
    [string]$OdtSetupExe,
    [string]$OutputExe = "Priexo OfficeCustomBuilder.exe"
)

$ErrorActionPreference = "Stop"
$proj = Split-Path -Parent $MyInvocation.MyCommand.Path
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (!(Test-Path $csc)) {
    throw "Could not find .NET Framework csc.exe at $csc"
}
if (!(Test-Path $OdtSetupExe)) {
    throw "Microsoft ODT setup.exe not found at $OdtSetupExe"
}

$resDir = Join-Path $proj "Resources"
New-Item -ItemType Directory -Force -Path $resDir | Out-Null

Write-Host "1. Compiling classic Setup.exe wizard..."
& $csc /nologo /target:winexe /platform:anycpu /optimize+ `
    /win32manifest:"$proj\app.manifest" `
    /out:"$proj\OfficeIsoSetup\Setup.exe" `
    /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll `
    "$proj\OfficeIsoSetup\SetupWizard.cs"
if ($LASTEXITCODE -ne 0) { throw "SetupWizard compilation failed." }

function Compress-Gzip([string]$Source, [string]$Dest) {
    $in = [IO.File]::OpenRead($Source)
    try {
        $out = [IO.File]::Create($Dest)
        try {
            $gz = New-Object IO.Compression.GZipStream($out, [IO.Compression.CompressionLevel]::Optimal)
            try { $in.CopyTo($gz) } finally { $gz.Dispose() }
        } finally { $out.Dispose() }
    } finally { $in.Dispose() }
}

Write-Host "2. Compressing embedded resources..."
Compress-Gzip $OdtSetupExe (Join-Path $resDir "odt_setup.exe.gz")
Compress-Gzip "$proj\OfficeIsoSetup\Setup.exe" (Join-Path $resDir "iso_wizard.exe.gz")

Write-Host "3. Compiling $OutputExe..."
$outPath = Join-Path $proj $OutputExe
& $csc /nologo /target:winexe /platform:anycpu /optimize+ `
    /win32manifest:"$proj\app.manifest" `
    /resource:"$resDir\odt_setup.exe.gz",odt_setup.exe.gz `
    /resource:"$resDir\iso_wizard.exe.gz",iso_wizard.exe.gz `
    /out:"$outPath" `
    /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Xml.dll /r:Microsoft.CSharp.dll `
    "$proj\AssemblyInfo.cs" "$proj\OfficeCore.cs" "$proj\MainForm.cs" "$proj\Program.cs"
if ($LASTEXITCODE -ne 0) { throw "Main application compilation failed." }

$info = Get-Item $outPath
Write-Host ("SUCCESS: Built " + $info.FullName + " (" + [math]::Round($info.Length/1MB, 2) + " MB)")
