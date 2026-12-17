@echo off
chcp 65001 >nul
set "CSC=C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" set "CSC=C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe"

set "ICON_ARG="
if exist "%~dp0assets\app.ico" set "ICON_ARG=/win32icon:"%~dp0assets\app.ico""

echo 正在使用系统自带 .NET 编译器构建工具...
"%CSC%" /nologo /target:winexe /optimize+ /codepage:65001 %ICON_ARG% /out:"%~dp0浏览器缓存诊断清理工具.exe" /r:System.dll /r:System.Core.dll /r:System.Management.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll "%~dp0src\Program.cs"

if errorlevel 1 (
    echo 编译失败，请检查错误信息。
    pause
    exit /b 1
)

ie4uinit.exe -show >nul 2>&1
echo 编译成功：%~dp0浏览器缓存诊断清理工具.exe
pause
