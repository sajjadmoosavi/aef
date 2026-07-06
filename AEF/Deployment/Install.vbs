' ============================================================
' Install.vbs  -  نصب‌کننده AEF Frontend
'
' نحوه استفاده:
'   - اجرای تعاملی:  wscript Install.vbs        (نمایش پیام موفقیت)
'   - اجرای خاموش:   cscript Install.vbs /silent (بدون پیام - مناسب Group Policy)
'
' این اسکریپت:
'   1) پوشه %LOCALAPPDATA%\AEF را می‌سازد
'   2) فایل‌های Frontend، Config و Version را در آن کپی می‌کند
'   3) شورتکات روی دسکتاپ می‌سازد
'   4) Config.ini فقط در اولین نصب کپی می‌شود (در آپدیت‌ها حفظ می‌شود)
' ============================================================

Option Explicit

Dim fso, shell
Dim scriptFolder, localAppData, appFolder
Dim frontendName, srcFolder, destFile
Dim configSrc, configDest
Dim versionSrc, versionDest
Dim shortcutPath, shortcut
Dim silentMode, msgResult

' تشخیص حالت خاموش (اگر آرگومان دادند)
If WScript.Arguments.Count > 0 Then
    silentMode = True
Else
    silentMode = False
End If

Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

On Error Resume Next

' مسیرها
scriptFolder = fso.GetParentFolderName(WScript.ScriptFullName)
localAppData = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%")
appFolder = localAppData & "\AEF"
frontendName = "AEF_Frontend.accde"

' نام فایل Frontend را اگر در همان پوشه یافت، استفاده کن؛ در غیر این صورت پیش‌فرض
If Not fso.FileExists(scriptFolder & "\" & frontendName) Then
    ' جستجوی فایل accde دیگری
    Dim folder, file, foundName
    foundName = ""
    Set folder = fso.GetFolder(scriptFolder)
    For Each file In folder.Files
        If LCase(fso.GetExtensionName(file.Name)) = "accde" Then
            foundName = file.Name
            Exit For
        End If
    Next
    If Len(foundName) > 0 Then frontendName = foundName
End If

' مرحله ۱: ساخت پوشه مقصد
If Not fso.FolderExists(appFolder) Then
    fso.CreateFolder appFolder
    If Err.Number <> 0 Then
        If Not silentMode Then MsgBox "خطا در ساخت پوشه: " & Err.Description, vbCritical, "نصب AEF"
        WScript.Quit 1
    End If
End If

' مرحله ۲: کپی Frontend (همیشه بازنویسی)
srcFolder = scriptFolder & "\" & frontendName
destFile = appFolder & "\" & frontendName

If fso.FileExists(srcFolder) Then
    fso.CopyFile srcFolder, destFile, True
Else
    If Not silentMode Then MsgBox "فایل Frontend یافت نشد: " & frontendName, vbCritical, "نصب AEF"
    WScript.Quit 1
End If

' مرحله ۳: کپی Version.txt (همیشه بازنویسی)
versionSrc = scriptFolder & "\Version.txt"
versionDest = appFolder & "\Version.txt"
If fso.FileExists(versionSrc) Then
    fso.CopyFile versionSrc, versionDest, True
End If

' مرحله ۴: کپی Config.ini (فقط اگر قبلاً وجود نداشت — حفظ تنظیمات کاربر در آپدیت)
configSrc = scriptFolder & "\Config.ini"
configDest = appFolder & "\Config.ini"
If fso.FileExists(configSrc) Then
    If Not fso.FileExists(configDest) Then
        fso.CopyFile configSrc, configDest, False
    End If
End If

' مرحله ۵: ساخت شورتکات روی دسکتاپ
shortcutPath = shell.SpecialFolders("Desktop") & "\AEF - سامانه سازمانی.lnk"
Set shortcut = shell.CreateShortcut(shortcutPath)
shortcut.TargetPath = destFile
shortcut.WorkingDirectory = appFolder
shortcut.IconLocation = destFile & ",0"
shortcut.Description = "سامانه سازمانی AEF"
shortcut.Save

' مرحله ۶: پیام موفقیت
If Not silentMode Then
    MsgBox "نصب AEF با موفقیت کامل شد." & vbCrLf & vbCrLf & _
           "فایل‌ها در: " & appFolder & vbCrLf & _
           "شورتکات روی دسکتاپ ایجاد شد.", vbInformation, "نصب AEF"
End If

Set fso = Nothing
Set shell = Nothing
Set shortcut = Nothing

WScript.Quit 0
