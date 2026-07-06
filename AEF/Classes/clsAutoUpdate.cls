VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingMode = 0  'vbNone
  DataSourceBehavior = 0  'vbNone
  MTSTransactionMode = 0  'NoTransaction
END
Attribute VB_Name = "clsAutoUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

'================================================================================
' کلاس: clsAutoUpdate
' هدف: بررسی و انجام بروزرسانی خودکار فایل فرانت‌اند اکسس
'================================================================================

'--- فیلدهای خصوصی ---
Private mUpdateSourceFolder As String   ' مسیر پوشه منبع بروزرسانی در سرور
Private mLocalVersion As String          ' نسخه فعلی برنامه (محلی)
Private mServerVersion As String         ' نسخه جدید برنامه (سرور)
Private mLastError As String            ' آخرین خطای رخ داده

'--------------------------------------------------------------------------------
' UpdateSourceFolder (Property Let)
' تنظیم مسیر پوشه منبع بروزرسانی
'--------------------------------------------------------------------------------
Public Property Let UpdateSourceFolder(ByVal value As String)
    mUpdateSourceFolder = value
End Property

'--------------------------------------------------------------------------------
' LastError (Property Get)
' دریافت آخرین خطای رخ داده
'--------------------------------------------------------------------------------
Public Property Get LastError() As String
    LastError = mLastError
End Property

'--------------------------------------------------------------------------------
' LocalVersion (Property Get)
' دریافت نسخه فعلی برنامه
'--------------------------------------------------------------------------------
Public Property Get LocalVersion() As String
    LocalVersion = mLocalVersion
End Property

'--------------------------------------------------------------------------------
' ServerVersion (Property Get)
' دریافت نسخه موجود در سرور
'--------------------------------------------------------------------------------
Public Property Get ServerVersion() As String
    ServerVersion = mServerVersion
End Property

'--------------------------------------------------------------------------------
' CheckForUpdate
' بررسی وجود نسخه جدید در سرور
' خروجی: True در صورت وجود نسخه جدیدتر
'--------------------------------------------------------------------------------
Public Function CheckForUpdate() As Boolean
    Dim localVer As String
    Dim serverVer As String
    Dim compareResult As Integer
    
    On Error GoTo ErrorHandler
    
    mLastError = ""
    
    ' بررسی تنظیم شدن مسیر سرور
    If Len(Trim(mUpdateSourceFolder)) = 0 Then
        mLastError = "مسیر پوشه بروزرسانی تنظیم نشده است."
        CheckForUpdate = False
        Exit Function
    End If
    
    ' خواندن نسخه محلی
    localVer = ReadVersionFile(CurrentProject.Path & "\Version.txt")
    mLocalVersion = localVer
    
    ' خواندن نسخه سرور
    serverVer = ReadVersionFile(mUpdateSourceFolder & "\Version.txt")
    mServerVersion = serverVer
    
    ' مقایسه نسخه‌ها
    compareResult = CompareVersions(localVer, serverVer)
    
    ' اگر نسخه سرور جدیدتر باشد
    If compareResult < 0 Then
        CheckForUpdate = True
    Else
        CheckForUpdate = False
    End If
    
    Exit Function
    
ErrorHandler:
    mLastError = "خطا در بررسی بروزرسانی: " & Err.Description
    CheckForUpdate = False
End Function

'--------------------------------------------------------------------------------
' ReadVersionFile
' خواندن شماره نسخه از فایل Version.txt
' پارامتر: Path - مسیر کامل فایل
' خروجی: شماره نسخه (خط اول فایل) - پیش‌فرض: "0.0.0"
'--------------------------------------------------------------------------------
Public Function ReadVersionFile(ByVal Path As String) As String
    Dim fnum As Integer
    Dim versionLine As String
    
    On Error GoTo ErrorHandler
    
    ' بررسی وجود فایل
    If Len(Dir(Path)) = 0 Then
        ReadVersionFile = "0.0.0"
        Exit Function
    End If
    
    fnum = FreeFile()
    Open Path For Input As #fnum
    
    ' خواندن فقط خط اول
    If Not EOF(fnum) Then
        Line Input #fnum, versionLine
    Else
        versionLine = "0.0.0"
    End If
    
    Close #fnum
    
    ' حذف فاصله‌های اضافی
    ReadVersionFile = Trim(versionLine)
    Exit Function
    
ErrorHandler:
    On Error Resume Next
    Close #fnum
    ReadVersionFile = "0.0.0"
End Function

'--------------------------------------------------------------------------------
' CompareVersions
' مقایسه دو شماره نسخه با فرمت Major.Minor.Patch
' پارامترها:
'   v1 - نسخه اول
'   v2 - نسخه دوم
' خروجی:
'   1  = v1 جدیدتر از v2
'  -1  = v2 جدیدتر از v1
'   0  = هر دو برابر
'--------------------------------------------------------------------------------
Public Function CompareVersions(ByVal v1 As String, ByVal v2 As String) As Integer
    Dim parts1() As String
    Dim parts2() As String
    Dim i As Long
    Dim num1 As Long
    Dim num2 As Long
    Dim maxParts As Long
    
    On Error GoTo ErrorHandler
    
    ' جدا کردن اجزای نسخه
    parts1 = Split(v1, ".")
    parts2 = Split(v2, ".")
    
    ' تعیین حداکثر تعداد اجزاء
    maxParts = IIf(UBound(parts1) > UBound(parts2), UBound(parts1), UBound(parts2))
    
    ' مقایسه هر جزء
    For i = 0 To maxParts
        ' اگر جزء در یکی از نسخه‌ها وجود نداشته باشد، صفر در نظر می‌گیریم
        If i <= UBound(parts1) Then
            num1 = CLng(Val(Trim(parts1(i))))
        Else
            num1 = 0
        End If
        
        If i <= UBound(parts2) Then
            num2 = CLng(Val(Trim(parts2(i))))
        Else
            num2 = 0
        End If
        
        ' مقایسه اجزاء
        If num1 > num2 Then
            CompareVersions = 1
            Exit Function
        ElseIf num1 < num2 Then
            CompareVersions = -1
            Exit Function
        End If
    Next i
    
    ' همه اجزاء برابر هستند
    CompareVersions = 0
    Exit Function
    
ErrorHandler:
    ' در صورت خطا در تجزیه، فرض می‌کنیم نسخه‌ها برابر نیستند
    CompareVersions = 0
End Function

'--------------------------------------------------------------------------------
' PerformUpdate
' انجام عملیات بروزرسانی:
'   ۱. بررسی وجود فایل جدید در سرور
'   ۲. نوشتن اسکریپت VBScript در پوشه TEMP
'   ۳. اجرای اسکریپت برای جایگزینی فایل‌ها پس از بسته شدن اکسس
'--------------------------------------------------------------------------------
Public Sub PerformUpdate()
    Dim localPath As String
    Dim serverFEPath As String
    Dim scriptPath As String
    Dim scriptContent As String
    Dim localFEName As String
    
    On Error GoTo ErrorHandler
    
    mLastError = ""
    
    ' دریافت مسیر و نام فایل فعلی فرانت‌اند
    localPath = CurrentProject.Path
    localFEName = Dir(CurrentProject.FullName)
    
    ' بررسی وجود فایل جدید در سرور
    serverFEPath = mUpdateSourceFolder & "\" & localFEName
    If Len(Dir(serverFEPath)) = 0 Then
        mLastError = "فایل بروزرسانی در سرور یافت نشد: " & serverFEPath
        MsgBox mLastError, vbCritical + vbOKOnly, "خطای بروزرسانی"
        Exit Sub
    End If
    
    ' ساخت مسیر فایل اسکریپت در پوشه TEMP
    scriptPath = Environ("TEMP") & "\AEF_AutoUpdate_" & Format(Now(), "yyyymmddhhnnss") & ".vbs"
    
    ' تولید محتوای اسکریپت بروزرسانی
    scriptContent = WriteUpdateScript( _
        localPath, _
        serverFEPath, _
        localFEName, _
        CurrentProject.FullName, _
        mUpdateSourceFolder & "\Version.txt" _
    )
    
    ' نوشتن اسکریپت در فایل
    Dim fnum As Integer
    fnum = FreeFile()
    Open scriptPath For Output As #fnum
    Print #fnum, scriptContent
    Close #fnum
    
    ' نمایش پیام به کاربر و شروع فرآیند بروزرسانی
    MsgBox "نسخه جدید برنامه (" & mServerVersion & ") آماده نصب است." & vbCrLf & vbCrLf & _
           "برنامه به زودی بسته شده و بروزرسانی انجام می‌شود." & vbCrLf & _
           "لطفاً صبر کنید...", vbInformation + vbOKOnly, "بروزرسانی خودکار"
    
    ' اجرای اسکریپت VBScript به صورت مخفی
    Shell "wscript.exe """ & scriptPath & """", vbHide
    
    ' بستن اکسس
    Application.Quit acQuitSaveAll
    Exit Sub
    
ErrorHandler:
    mLastError = "خطا در بروزرسانی: " & Err.Description
    MsgBox mLastError, vbCritical + vbOKOnly, "خطای بروزرسانی"
End Sub

'--------------------------------------------------------------------------------
' WriteUpdateScript
' تولید محتوای اسکریپت VBScript برای بروزرسانی
' اسکریپت منتظر بسته شدن اکسس می‌ماند (حداکثر ۳۰ ثانیه)
' سپس فایل‌ها را جایگزین کرده و اکسس را مجدداً اجرا می‌کند
'--------------------------------------------------------------------------------
Private Function WriteUpdateScript(ByVal localPath As String, _
                                   ByVal serverFEPath As String, _
                                   ByVal localFEName As String, _
                                   ByVal localFEFullPath As String, _
                                   ByVal serverVersionFile As String) As String
    Dim vbs As String
    
    ' شروع اسکریپت VBScript
    vbs = "" & vbCrLf
    vbs = vbs & "' اسکریپت بروزرسانی خودکار AEF" & vbCrLf
    vbs = vbs & "' تولید شده توسط clsAutoUpdate" & vbCrLf
    vbs = vbs & "" & vbCrLf
    
    ' متغیرها
    vbs = vbs & "Dim localPath, serverFEPath, localFEName, localFEFullPath" & vbCrLf
    vbs = vbs & "Dim serverVersionFile, localVersionFile, maxWait, waited" & vbCrLf
    vbs = vbs & "Dim fso" & vbCrLf
    vbs = vbs & "" & vbCrLf
    
    ' مقداردهی متغیرها - استفاده از کوتیشن دوتایی در VBScript
    vbs = vbs & "localPath = """ & localPath & """" & vbCrLf
    vbs = vbs & "serverFEPath = """ & serverFEPath & """" & vbCrLf
    vbs = vbs & "localFEName = """ & localFEName & """" & vbCrLf
    vbs = vbs & "localFEFullPath = """ & localFEFullPath & """" & vbCrLf
    vbs = vbs & "serverVersionFile = """ & serverVersionFile & """" & vbCrLf
    vbs = vbs & "localVersionFile = localPath & ""\Version.txt""" & vbCrLf
    vbs = vbs & "" & vbCrLf
    
    ' حلقه انتظار برای بسته شدن اکسس (حداکثر ۳۰ ثانیه)
    vbs = vbs & "' انتظار برای بسته شدن فایل اکسس (حداکثر ۳۰ ثانیه)" & vbCrLf
    vbs = vbs & "Set fso = CreateObject(""Scripting.FileSystemObject"")" & vbCrLf
    vbs = vbs & "maxWait = 30" & vbCrLf
    vbs = vbs & "waited = 0" & vbCrLf
    vbs = vbs & "" & vbCrLf
    vbs = vbs & "Do While waited < maxWait" & vbCrLf
    vbs = vbs & "    On Error Resume Next" & vbCrLf
    vbs = vbs & "    ' تلاش برای باز کردن فایل به صورت انحصاری" & vbCrLf
    vbs = vbs & "    Dim testFile" & vbCrLf
    vbs = vbs & "    Set testFile = fso.OpenTextFile(localFEFullPath, 8, False)" & vbCrLf
    vbs = vbs & "    If Err.Number <> 70 Then" & vbCrLf
    vbs = vbs & "        ' فایل آزاد است - خروج از حلقه" & vbCrLf
    vbs = vbs & "        testFile.Close" & vbCrLf
    vbs = vbs & "        Exit Do" & vbCrLf
    vbs = vbs & "    End If" & vbCrLf
    vbs = vbs & "    On Error GoTo 0" & vbCrLf
    vbs = vbs & "    WScript.Sleep 1000" & vbCrLf
    vbs = vbs & "    waited = waited + 1" & vbCrLf
    vbs = vbs & "Loop" & vbCrLf
    vbs = vbs & "" & vbCrLf
    
    ' کپی فایل جدید روی فایل قدیمی
    vbs = vbs & "' کپی فایل جدید فرانت‌اند" & vbCrLf
    vbs = vbs & "On Error Resume Next" & vbCrLf
    vbs = vbs & "fso.CopyFile serverFEPath, localFEFullPath, True" & vbCrLf
    vbs = vbs & "" & vbCrLf
    
    ' کپی فایل نسخه
    vbs = vbs & "' کپی فایل نسخه" & vbCrLf
    vbs = vbs & "fso.CopyFile serverVersionFile, localVersionFile, True" & vbCrLf
    vbs = vbs & "" & vbCrLf
    
    ' حذف خود اسکریپت
    vbs = vbs & "' حذف فایل اسکریپت پس از اجرا" & vbCrLf
    vbs = vbs & "SelfDelete" & vbCrLf
    vbs = vbs & "" & vbCrLf
    
    ' اجرای مجدد اکسس
    vbs = vbs & "' اجرای مجدد برنامه" & vbCrLf
    vbs = vbs & "Dim objShell" & vbCrLf
    vbs = vbs & "Set objShell = CreateObject(""WScript.Shell"")" & vbCrLf
    vbs = vbs & "objShell.Run """""" & localFEFullPath & """""", 1, False" & vbCrLf
    vbs = vbs & "Set objShell = Nothing" & vbCrLf
    vbs = vbs & "" & vbCrLf
    
    ' رویه حذف خود اسکریپت با CommandPrompt
    vbs = vbs & "Sub SelfDelete()" & vbCrLf
    vbs = vbs & "    Dim objShell" & vbCrLf
    vbs = vbs & "    Set objShell = CreateObject(""WScript.Shell"")" & vbCrLf
    vbs = vbs & "    ' استفاده از cmd برای حذف فایل اسکریپت پس از پایان اجرا" & vbCrLf
    vbs = vbs & "    objShell.Run ""cmd /c ping 127.0.0.1 -n 2 > nul & del """""" & WScript.ScriptFullName & """"" "" "", 0, False" & vbCrLf
    vbs = vbs & "    Set objShell = Nothing" & vbCrLf
    vbs = vbs & "End Sub" & vbCrLf
    
    WriteUpdateScript = vbs
End Function
