# Rebuilds standalone offline WebPoint.html, portable WebPoint.exe, and installer WebPoint-Setup.exe
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

node build.mjs

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$wvBin = "C:\Program Files\Microsoft Office\Root\Office16\ADDINS\Microsoft Power Query for Excel Integrated\bin"

& $csc /nologo /target:winexe /platform:x64 /optimize+ `
  "/win32icon:$PSScriptRoot\desktop\WebPoint.ico" `
  "/win32manifest:$PSScriptRoot\desktop\app.manifest" `
  "/out:$PSScriptRoot\WebPoint.exe" `
  "/r:System.Windows.Forms.dll" `
  "/r:System.Drawing.dll" `
  "/r:$wvBin\Microsoft.Web.WebView2.Core.dll" `
  "/r:$wvBin\Microsoft.Web.WebView2.WinForms.dll" `
  "/resource:$PSScriptRoot\WebPoint.html,WebPoint.html" `
  "/resource:$wvBin\Microsoft.Web.WebView2.Core.dll,Microsoft.Web.WebView2.Core.dll" `
  "/resource:$wvBin\Microsoft.Web.WebView2.WinForms.dll,Microsoft.Web.WebView2.WinForms.dll" `
  "/resource:$wvBin\WebView2Loader.dll,WebView2Loader.dll" `
  "$PSScriptRoot\desktop\WebPointHost.cs"

& $csc /nologo /target:winexe /platform:x64 /optimize+ `
  "/win32icon:$PSScriptRoot\desktop\WebPoint.ico" `
  "/win32manifest:$PSScriptRoot\desktop\app.manifest" `
  "/out:$PSScriptRoot\WebPoint-Setup.exe" `
  "/r:System.Windows.Forms.dll" `
  "/r:System.Drawing.dll" `
  "/r:Microsoft.CSharp.dll" `
  "/resource:$PSScriptRoot\WebPoint.exe,WebPoint.exe" `
  "/resource:$PSScriptRoot\desktop\WebPoint.ico,WebPoint.ico" `
  "$PSScriptRoot\desktop\WebPointSetup.cs"

Write-Host "Build complete: WebPoint.html, WebPoint.exe, WebPoint-Setup.exe"
