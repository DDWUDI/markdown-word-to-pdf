param(
    [string]$OutName = "Markdown转PDF工具.exe"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"

if (-not (Test-Path $csc)) {
    throw "未找到 .NET Framework 4.0 编译器: $csc"
}

$icon = Join-Path $root "app.ico"
$outPath = Join-Path $root $OutName
$sources = @(
    (Join-Path $root "MdToPdfApp.cs"),
    (Join-Path $root "MarkdownModule.cs"),
    (Join-Path $root "WordModule.cs"),
    (Join-Path $root "HelpModule.cs")
)

& $csc /nologo /target:winexe /optimize+ /utf8output `
    /win32icon:"$icon" `
    /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.dll /r:System.Core.dll `
    /r:System.Xml.dll /r:System.Xml.Linq.dll /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll `
    /out:"$outPath" `
    $sources

if ($LASTEXITCODE -ne 0) {
    throw "编译失败，退出码: $LASTEXITCODE"
}

Write-Host "编译成功: $outPath" -ForegroundColor Green
Get-Item $outPath | Select-Object Name, Length, LastWriteTime
