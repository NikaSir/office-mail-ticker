@echo off
setlocal
if /i "%~1"=="--compile" goto configure_compiler
set "powershell=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if /i "%~1"=="--ci" goto ci
"%powershell%" -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%~dp0build\Build-Verified.ps1"
set "result=%errorlevel%"
pause
exit /b %result%

:ci
"%powershell%" -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "%~dp0build\Build-Verified.ps1" -CompilerHost "%~2" -CompilerAssembly "%~3"
exit /b %errorlevel%

:configure_compiler
set "packageKey=%~2"
if not exist "%packageKey%" goto no_public_key
set "compiler=%SystemRoot%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
set "compilerArguments="
set "framework="
set "runtimeReference="
set "src=%~dp0src"
set "addin=%~dp0addin"
set "app=%~dp0OfficeMailTicker.exe"

if "%~3"=="" goto compile
set "compiler=%~3"
if not exist "%~4" goto no_compiler
set compilerArguments="%~4" /noconfig /nostdlib+ /langversion:5 /deterministic+ /pathmap:"%src%=/_/src,%addin%=/_/addin"
set "framework=%ProgramFiles(x86)%\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8\"
if not exist "%framework%mscorlib.dll" goto no_framework
set runtimeReference=/reference:"%framework%mscorlib.dll"

:compile
if not exist "%compiler%" goto no_compiler
"%compiler%" %compilerArguments% /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 /out:"%app%" ^
 /win32icon:"%src%\Ticker.ico" /win32manifest:"%src%\Ticker.manifest" ^
 /resource:"%src%\Ticker.ico",OutlookMailTicker.Ticker.ico ^
 /resource:"%src%\TrayEnvelope.ico",OutlookMailTicker.TrayEnvelope.ico ^
 /resource:"%packageKey%",OutlookMailTicker.PackagePublicKey ^
 %runtimeReference% /reference:"%framework%System.dll" /reference:"%framework%System.Core.dll" ^
 /reference:"%framework%System.Drawing.dll" /reference:"%framework%System.Windows.Forms.dll" ^
 /reference:"%framework%Microsoft.CSharp.dll" /reference:"%framework%System.IO.Compression.dll" /reference:"%framework%System.Xml.dll" ^
 "%src%\ExperimentalConversation.cs" "%src%\Ticker.cs" "%src%\LauncherLease.cs" "%src%\TickerWindow.cs" "%src%\TickerLayout.cs" "%src%\DialogPlacement.cs" ^
 "%src%\LayeredSurface.cs" "%src%\MailMarquee.cs" "%src%\OutlookReader.cs" ^
 "%src%\SettingsFile.cs" "%src%\ConversationFields.cs" "%src%\ConversationMeeting.cs" "%src%\TickerOptions.cs" "%src%\MailNotificationSound.cs" "%src%\TickerSettingsDialog.cs" "%src%\NikaSWindow.cs" ^
 "%src%\NikaSSettingsControls.cs" "%src%\NikaSSettingsTabs.cs" "%src%\UnreadWindow.cs" "%src%\ConversationWindow.cs" ^
 "%src%\OutlookConversation.cs" "%src%\OutlookReadReceipts.cs" "%src%\OutlookConversationCommand.cs" ^
 "%src%\OutlookAddinInstaller.cs" "%src%\OneCOfficeSetup.cs" ^
 "%src%\OutlookLifecycle.cs" "%src%\OutlookLaunchPolicy.cs" "%src%\TrayMailAnimation.cs" ^
 "%src%\OutlookPaneProtocol.cs" "%src%\OutlookPaneWorker.cs" "%src%\OutlookPackageTrust.cs" "%src%\ExportWire.cs" "%src%\ConversationExport.cs" "%src%\ConversationArchive.cs"
if errorlevel 1 goto failed
"%compiler%" %compilerArguments% /nologo /target:library /platform:anycpu /optimize+ /codepage:65001 ^
 /out:"%~dp0OfficeMailTicker.Addin.dll" %runtimeReference% ^
 /resource:"%packageKey%",OutlookMailTicker.PackagePublicKey ^
 /reference:"%framework%System.dll" /reference:"%framework%System.Core.dll" ^
 /reference:"%framework%System.Drawing.dll" /reference:"%framework%System.Windows.Forms.dll" ^
 /reference:"%framework%Microsoft.CSharp.dll" "%addin%\OutlookConversationAddin.cs" ^
 "%addin%\OutlookPaneController.cs" "%addin%\OutlookConversationPane.cs" ^
 "%addin%\OutlookPaneWorkerClient.cs" "%src%\OutlookPaneProtocol.cs" ^
 "%src%\SettingsFile.cs" "%src%\ConversationFields.cs" "%src%\ConversationMeeting.cs" ^
 "%src%\OutlookPackageTrust.cs" "%src%\ExperimentalConversation.cs"
if errorlevel 1 goto failed
echo Built OfficeMailTicker.exe and the Outlook ribbon add-in
exit /b 0

:no_public_key
echo The package public key resource was not generated.
exit /b 1

:no_compiler
echo The 64-bit C# compiler was not found.
exit /b 1

:no_framework
echo The .NET Framework 4.8 reference assemblies were not found.
exit /b 1

:failed
echo Could not build OfficeMailTicker.exe. Exit the ticker before rebuilding.
exit /b 1
