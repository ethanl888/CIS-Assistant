$ErrorActionPreference = 'Stop'
Push-Location $PSScriptRoot
try {
    $framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
    $w = Join-Path $framework 'WPF'
    & "$framework\csc.exe" /nologo /codepage:65001 /target:winexe /platform:x64 /win32icon:flag.ico /resource:Help.txt,help /resource:languages.txt,languages /r:$w\UIAutomationClient.dll /r:$w\UIAutomationTypes.dll /r:$w\WindowsBase.dll /r:System.Security.dll /r:System.Net.Http.dll /r:System.Web.Extensions.dll /out:CIS-Assistant.exe Q.cs Locale.cs
    if ($LASTEXITCODE -ne 0) { throw "Build failed" }
} finally { Pop-Location }
