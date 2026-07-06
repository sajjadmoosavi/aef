VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsBackup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

' ============================================================
' clsBackup  -  بکاپ فقط توسط ادمین اصلی
'
' تغییرات نسخه ۲.۰:
'   - بکاپ خودکار در هر بار باز شدن Frontend حذف شد (دیگر ۱۰ کاربر
'     همزمان بکاپ تکراری نمی‌گیرند)
'   - فقط ادمین اصلی (IsPrimaryAdmin=True) هنگام ورود بررسی می‌کند
'     که آیا بکاپ امروز گرفته شده یا خیر
'   - اگر بکاپ قدیمی بود (همان روز نبود یا > ۱۰ ساعت پیش)، هشدار می‌دهد
'   - ادمین می‌تواند بکاپ بگیرد: ابتدا حالت تعمیر فعال می‌شود
'     (همه کاربران قطع می‌شوند)، سپس بکاپ هر دو بک‌اند گرفته می‌شود،
'     سپس حالت تعمیر غیرفعال می‌شود
'
' پوشه بکاپ:
'   BackupFolder\System\AEF_Backend_System_1405-04-13_0930.accdb
'   BackupFolder\Data\AEF_Backend_Data_1405-04-13_0930.accdb
'
' نام‌گذاری فایل‌ها شمسی، زمان‌بندی با GregorianNow
' ============================================================

Private mSystemBackendPath As String
Private mDataBackendPath As String
Private mBackupFolder As String
Private mDailyRetention As Integer
Private mWeeklyRetention As Integer
Private mMonthlyRetention As Integer
Private mLastError As String
Private mLastSystemBackupPath As String
Private mLastDataBackupPath As String

Public Property Let SystemBackendPath(ByVal Value As String)
    mSystemBackendPath = Value
End Property

Public Property Let DataBackendPath(ByVal Value As String)
    mDataBackendPath = Value
End Property

Public Property Let BackupFolder(ByVal Value As String)
    mBackupFolder = Value
End Property

Public Property Let DailyRetention(ByVal Value As Integer)
    mDailyRetention = Value
End Property

Public Property Let WeeklyRetention(ByVal Value As Integer)
    mWeeklyRetention = Value
End Property

Public Property Let MonthlyRetention(ByVal Value As Integer)
    mMonthlyRetention = Value
End Property

Public Property Get LastError() As String
    LastError = mLastError
End Property

Public Property Get LastSystemBackupPath() As String
    LastSystemBackupPath = mLastSystemBackupPath
End Property

Public Property Get LastDataBackupPath() As String
    LastDataBackupPath = mLastDataBackupPath
End Property

' ---------- بررسی وضعیت بکاپ (صدا زده شود هنگام ورود ادمین اصلی) ----------
' خروجی: تعداد ساعت از آخرین بکاپ. اگر ۰ = بکاپ امروز گرفته شده
Public Function HoursSinceLastBackup() As Double
    On Error Resume Next
    Dim vInfo As Variant
    vInfo = modMaintenanceMode.GetLastBackupInfo()
    If IsEmpty(vInfo) Or IsNull(vInfo) Then
        HoursSinceLastBackup = 9999  ' هرگز بکاپ گرفته نشده
        Exit Function
    End If
    Dim dtLast As Date
    dtLast = CDate(vInfo(0))
    HoursSinceLastBackup = DateDiff("n", dtLast, modPersianDate.GregorianNow()) / 60
End Function

' ---------- آیا بکاپ امروز انجام شده؟ ----------
Public Function BackupDoneToday() As Boolean
    HoursSinceLastBackup  ' فقط برای پاپولیت کردن
    On Error Resume Next
    Dim dtLast As Date
    Dim vInfo As Variant
    vInfo = modMaintenanceMode.GetLastBackupInfo()
    If IsEmpty(vInfo) Or IsNull(vInfo) Then
        BackupDoneToday = False
        Exit Function
    End If
    dtLast = CDate(vInfo(0))
    ' اگر تاریخ بکاپ = امروز (میلادی)
    BackupDoneToday = (DateDiff("d", dtLast, modPersianDate.GregorianNow()) = 0)
End Function

' ---------- بکاپ کامل هر دو بک‌اند ----------
' قبل از صدا زدن این تابع، فراخوانی باید حالت تعمیر را فعال کرده باشد
Public Function BackupNow() As Boolean
    On Error GoTo ErrHandler

    Dim gNow As Date
    gNow = modPersianDate.GregorianNow()

    ' ----- بکاپ بک‌اند سیستم -----
    If Len(mSystemBackendPath) > 0 Then
        If Not BackupSingleFile(mSystemBackendPath, "System", gNow) Then GoTo ErrHandler
    End If

    ' ----- بکاپ بک‌اند داده -----
    If Len(mDataBackendPath) > 0 Then
        If Not BackupSingleFile(mDataBackendPath, "Data", gNow) Then GoTo ErrHandler
    End If

    ' ----- ثبت زمان بکاپ در tblSystemState -----
    modMaintenanceMode.UpdateLastBackupTime

    ' ----- لاگ -----
    If Not gLogger Is Nothing Then
        gLogger.Log "بکاپ کامل (سیستم+داده)", , , _
            "سیستم: " & mLastSystemBackupPath & vbCrLf & _
            "داده: " & mLastDataBackupPath
    End If

    BackupNow = True
    Exit Function

ErrHandler:
    mLastError = Err.Description
    modErrorHandler.LogError "clsBackup", "BackupNow", , False
    BackupNow = False
End Function

' ---------- بکاپ یک فایل واحد ----------
Private Function BackupSingleFile(ByVal SourcePath As String, ByVal Kind As String, ByVal gNow As Date) As Boolean
    On Error GoTo ErrHandler

    If Len(Dir(SourcePath)) = 0 Then
        mLastError = "فایل یافت نشد: " & SourcePath
        BackupSingleFile = False
        Exit Function
    End If

    Dim sSubFolder As String
    sSubFolder = mBackupFolder & "\" & Kind
    EnsureFolderExists mBackupFolder
    EnsureFolderExists sSubFolder

    Dim sFileName As String
    sFileName = "AEF_Backend_" & Kind & "_" & modPersianDate.TodayShamsi("-") & _
                "_" & Format(gNow, "hhnn") & ".accdb"
    Dim sDestPath As String
    sDestPath = sSubFolder & "\" & sFileName

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    fso.CopyFile SourcePath, sDestPath, True

    ' حذف فایل‌های قدیمی
    ApplyRetention sSubFolder, GetRetentionCount(Kind)

    ' ذخیره مسیر آخرین بکاپ
    If Kind = "System" Then mLastSystemBackupPath = sDestPath
    If Kind = "Data" Then mLastDataBackupPath = sDestPath

    BackupSingleFile = True
    Exit Function

ErrHandler:
    mLastError = "خطا در بکاپ " & Kind & ": " & Err.Description
    BackupSingleFile = False
End Function

Private Function GetRetentionCount(ByVal Kind As String) As Integer
    ' انتخاب تعداد نگهداری بر اساس نوع بکاپ و سطوح پیکربندی
    ' از سه سطح Retention پشتیبانی می‌کند:
    '   - DailyRetention: تعداد بکاپ‌های روزانه اخیر (پیش‌فرض: هر دو بک‌اند)
    '   - WeeklyRetention: تعداد بکاپ‌های هفتگی (یک بکاپ در هفته برای بک‌اند سیستم)
    '   - MonthlyRetention: تعداد بکاپ‌های ماهانه (یک بکاپ در ماه برای بک‌اند سیستم)
    Select Case Kind
        Case "System":  GetRetentionCount = mDailyRetention + mWeeklyRetention + mMonthlyRetention
        Case "Data":    GetRetentionCount = mDailyRetention + mWeeklyRetention
        Case Else:      GetRetentionCount = 7
    End Select
End Function

' ---------- حذف قدیمی‌ترین فایل‌ها ----------
Private Sub ApplyRetention(ByVal Folder As String, ByVal KeepCount As Integer)
    On Error Resume Next
    Dim fso As Object, fldr As Object, f As Object
    Dim files As Collection
    Set files = New Collection

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(Folder) Then Exit Sub
    Set fldr = fso.GetFolder(Folder)

    For Each f In fldr.Files
        If LCase$(fso.GetExtensionName(f.Name)) = "accdb" Then
            files.Add f
        End If
    Next f

    If files.Count = 0 Then Exit Sub
    If files.Count <= KeepCount Then Exit Sub

    ' مرتب‌سازی بر اساس DateCreated (قدیمی به جدید)
    Dim i As Integer, j As Integer
    Dim arr() As Object
    ReDim arr(1 To files.Count)
    For i = 1 To files.Count
        Set arr(i) = files(i)
    Next i

    For i = 1 To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(i).DateCreated > arr(j).DateCreated Then
                Dim tmp As Object
                Set tmp = arr(i)
                Set arr(i) = arr(j)
                Set arr(j) = tmp
            End If
        Next j
    Next i

    ' حذف مازاد
    Dim excess As Integer
    excess = files.Count - KeepCount
    For i = 1 To excess
        arr(i).Delete
    Next i
End Sub

Private Sub EnsureFolderExists(ByVal Path As String)
    On Error Resume Next
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(Path) Then fso.CreateFolder Path
End Sub

' ---------- بازگردانی بکاپ ----------
' فقط ادمین اصلی، فقط در حالت تعمیر
Public Function RestoreFromBackup(ByVal BackupFilePath As String, ByVal Kind As String) As Boolean
    On Error GoTo ErrHandler

    If Len(Dir(BackupFilePath)) = 0 Then
        mLastError = "فایل بکاپ یافت نشد: " & BackupFilePath
        RestoreFromBackup = False
        Exit Function
    End If

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    Dim sTargetPath As String
    If Kind = "System" Then sTargetPath = mSystemBackendPath
    If Kind = "Data" Then sTargetPath = mDataBackendPath

    ' نسخه احتیاطی قبل از بازگردانی
    Dim sSafetyFolder As String
    sSafetyFolder = mBackupFolder & "\PreRestoreSafety"
    EnsureFolderExists sSafetyFolder
    Dim sSafetyName As String
    sSafetyName = "AEF_PreRestore_" & Kind & "_" & modPersianDate.TodayShamsi("-") & _
                  "_" & Format(modPersianDate.GregorianNow(), "hhnn") & ".accdb"
    fso.CopyFile sTargetPath, sSafetyFolder & "\" & sSafetyName, True

    ' جایگزینی
    fso.CopyFile BackupFilePath, sTargetPath, True

    If Not gLogger Is Nothing Then
        gLogger.Log "بازگردانی بکاپ", Kind, , "فایل: " & BackupFilePath
    End If

    RestoreFromBackup = True
    Exit Function

ErrHandler:
    mLastError = Err.Description
    modErrorHandler.LogError "clsBackup", "RestoreFromBackup", "File=" & BackupFilePath, False
    RestoreFromBackup = False
End Function

' ---------- لیست فایل‌های بکاپ موجود ----------
Public Function ListBackups(ByVal Kind As String) As Collection
    Dim result As New Collection
    On Error GoTo ErrHandler
    Dim fso As Object, fldr As Object, f As Object
    Dim sFolder As String
    sFolder = mBackupFolder & "\" & Kind

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(sFolder) Then
        Set ListBackups = result
        Exit Function
    End If

    Set fldr = fso.GetFolder(sFolder)
    For Each f In fldr.Files
        If LCase$(fso.GetExtensionName(f.Name)) = "accdb" Then
            result.Add f.Path
        End If
    Next f

    Set ListBackups = result
    Exit Function
ErrHandler:
    Set ListBackups = result
End Function
