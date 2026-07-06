Attribute VB_Name = "modGlobals"
Option Compare Database
Option Explicit

' ============================================
' ماژول متغیرهای سراسری و راه‌اندازی برنامه
' ============================================

' --- نمونه‌های سراسری کلاس‌ها ---
Public gConfig As clsConfig
Public gDatabase As clsDatabase         ' Backend سیستم (users, sessions, logs)
Public gDatabaseData As clsDatabase     ' Backend داده (subscribers, imports)
Public gLogger As clsLogger
Public gUser As clsUser
Public gPermission As clsPermission
Public gSession As clsSession
Public gBackup As clsBackup
Public gAutoUpdate As clsAutoUpdate
Public gDatabaseHealth As clsDatabaseHealth
Public gPluginManager As clsPluginManager

' --- متغیرهای سراسری ---
Public gMaintenanceReason As String     ' دلیل حالت نگهداری فعلی

' ============================================
' Application_Startup — راه‌اندازی اصلی برنامه
' ============================================
Public Function Application_Startup() As Boolean
    On Error GoTo ErrHandler

    Application_Startup = False

    ' مرحله ۱: ایجاد نمونه‌های اولیه
    Set gConfig = New clsConfig
    Set gLogger = New clsLogger
    Set gPermission = New clsPermission

    ' مرحله ۲: بارگذاری تنظیمات از Config.ini
    gConfig.Load

    ' مرحله ۳: اتصال به Backend سیستم
    Set gDatabase = New clsDatabase
    With gDatabase
        .BackendPath = gConfig.GetValue("Database_System", "BackendPath", "")
        .FallbackPath = gConfig.GetValue("Database_System", "BackendPathFallback", "")
        .BackendPassword = modBackendSecurity.GetSystemBackendPassword()
        .SetManagedTables Array( _
            "tblUsers", _
            "tblRoles", _
            "tblSessions", _
            "tblActivityLog", _
            "tblErrorLog", _
            "tblFormPermissions", _
            "tblSystemState", _
            "tblPlugins" _
        )
        .ForceRelink
    End With

    ' مرحله ۴: اتصال به Backend داده (اختیاری — ممکن است هنوز ایجاد نشده باشد)
    Set gDatabaseData = New clsDatabase
    Dim dataPath As String
    dataPath = gConfig.GetValue("Database_Data", "BackendPath", "")
    If Len(Trim(dataPath)) > 0 Then
        If Dir(dataPath) <> "" Then
            With gDatabaseData
                .BackendPath = dataPath
                .FallbackPath = gConfig.GetValue("Database_Data", "BackendPathFallback", "")
                .BackendPassword = modBackendSecurity.GetDataBackendPassword()
                .SetManagedTables Array( _
                    "tblSubscribers", _
                    "tblImportBatches", _
                    "tblImportFieldMapping" _
                )
                .ForceRelink
            End With
        End If
        ' اگر فایل وجود نداشت، نادیده می‌گیریم (هنوز ایجاد نشده است)
    End If

    ' مرحله ۵: بررسی سلامت تقویم شمسی
    modPersianDate.CheckCalendarHealth

    ' مرحله ۶: بررسی بروزرسانی خودکار (قبل از ورود کاربر)
    Set gAutoUpdate = New clsAutoUpdate
    gAutoUpdate.UpdateSourceFolder = gConfig.GetValue("Update", "UpdateSourceFolder", "")
    gAutoUpdate.CheckForUpdate

    ' مرحله ۷: نمایش فرم ورود
    DoCmd.OpenForm "frmLogin", , , , , acDialog

    ' مرحله ۸: بررسی ورود موفق کاربر
    If gUser Is Nothing Then
        GoTo ExitProc
    End If
    If Not gUser.IsLoggedIn Then
        GoTo ExitProc
    End If

    ' مرحله ۹: شروع نشست و ثبت ورود
    Set gSession = New clsSession
    gSession.StartSession gUser.UserID, gConfig.GetValueLong("Session", "SessionTimeoutMinutes", 30)
    gLogger.Log "LOGIN", "tblUsers", gUser.UserID, "ورود به سیستم"

    ' مرحله ۱۰: راه‌اندازی پشتیبان‌گیری
    Set gBackup = New clsBackup
    With gBackup
        .SystemBackendPath = gConfig.GetValue("Database_System", "BackendPath", "")
        .DataBackendPath = gConfig.GetValue("Database_Data", "BackendPath", "")
        .BackupFolder = gConfig.GetValue("Backup", "BackupFolder", "")
        .DailyRetention = gConfig.GetValueLong("Backup", "DailyRetention", 7)
        .WeeklyRetention = gConfig.GetValueLong("Backup", "WeeklyRetention", 4)
        .MonthlyRetention = gConfig.GetValueLong("Backup", "MonthlyRetention", 12)
    End With

    ' مرحله ۱۱: راه‌اندازی بررسی سلامت دیتابیس
    Set gDatabaseHealth = New clsDatabaseHealth
    gDatabaseHealth.Initialize gConfig.GetValueLong("Health", "CheckIntervalSeconds", 30), _
                                gConfig.GetValueLong("Health", "MaxFailuresBeforeDisconnect", 2)

    ' مرحله ۱۲: راه‌اندازی مدیریت افزونه‌ها
    Set gPluginManager = New clsPluginManager
    ' بارگذاری اولیه — لیست پلاگین‌ها در صورت نیاز از tblPlugins خوانده می‌شود

    ' مرحله ۱۳: بررسی وضعیت پشتیبان‌گیری برای ادمین اصلی
    If gUser.IsPrimaryAdmin Then
        CheckAdminBackupStatus
    End If

    ' مرحله ۱۴: بررسی حالت نگهداری هنگام ورود
    CheckMaintenanceOnStartup

    Application_Startup = True

ExitProc:
    Exit Function

ErrHandler:
    Application_Startup = False
    modErrorHandler.LogError "modGlobals", "Application_Startup"
    MsgBox "خطا در راه‌اندازی برنامه: " & Err.Description, vbCritical, "خطا"
End Function

' ============================================
' Application_Shutdown — خاموش‌سازی برنامه
' ============================================
Public Sub Application_Shutdown()
    On Error Resume Next

    ' پایان نشست کاربر و ثبت خروج
    If Not gUser Is Nothing Then
        If gUser.IsLoggedIn Then
            If Not gSession Is Nothing Then
                gSession.EndSession
            End If
            gLogger.Log "LOGOUT", "tblUsers", gUser.UserID, "خروج از سیستم"
        End If
    End If
    
    ' توقف نظارت سلامت دیتابیس
    If Not gDatabaseHealth Is Nothing Then
        gDatabaseHealth.StopMonitoring
    End If
    
    ' آزادسازی حافظه
    Set gPluginManager = Nothing
    Set gDatabaseHealth = Nothing
    Set gBackup = Nothing
    Set gSession = Nothing
    Set gPermission = Nothing
    Set gUser = Nothing
    Set gLogger = Nothing
    Set gDatabaseData = Nothing
    Set gDatabase = Nothing
    Set gConfig = Nothing
    Set gAutoUpdate = Nothing
End Sub

' ============================================
' TryOpenForm — بررسی سطح دسترسی و باز کردن فرم
' ============================================
Public Sub TryOpenForm(ByVal FormName As String, ByVal MinLevel As Long)
    On Error GoTo ErrHandler
    
    ' بررسی سطح دسترسی کاربر
    If Not gPermission.HasMinimumLevel(MinLevel) Then
        MsgBox "شما دسترسی لازم برای باز کردن این فرم را ندارید.", vbExclamation, "عدم دسترسی"
        Exit Sub
    End If
    
    ' باز کردن فرم
    DoCmd.OpenForm FormName
    
ExitProc:
    Exit Sub
    
ErrHandler:
    MsgBox "خطا در باز کردن فرم " & FormName & ": " & Err.Description, vbCritical, "خطا"
End Sub

' ============================================
' CheckAdminBackupStatus — بررسی وضعیت پشتیبان‌گیری برای ادمین اصلی
' ============================================
Private Sub CheckAdminBackupStatus()
    On Error GoTo ErrHandler
    
    Dim hoursSince As Long
    Dim result As VbMsgBoxResult
    
    ' دریافت ساعت‌های گذشته از آخرین پشتیبان‌گیری
    hoursSince = gBackup.HoursSinceLastBackup
    
    ' اگر بیشتر از ۱۰ ساعت یا هرگز پشتیبان‌گیری نشده باشد، هشدار نمایش دهیم
    If hoursSince > 10 Or hoursSince = -1 Then
        result = MsgBox( _
            "آخرین پشتیبان‌گیری بیش از ۱۰ ساعت پیش انجام شده است (یا هرگز انجام نشده)." & vbCrLf & _
            "آیا مایلید همین الان پشتیبان‌گیری انجام شود؟", _
            vbExclamation + vbYesNo, _
            "هشدار پشتیبان‌گیری" _
        )
        
        If result = vbYes Then
            ' ورود به حالت نگهداری
            modMaintenanceMode.EnterMaintenanceMode

            ' انجام پشتیبان‌گیری
            gBackup.BackupNow

            ' خروج از حالت نگهداری
            modMaintenanceMode.ExitMaintenanceMode
            
            MsgBox "پشتیبان‌گیری با موفقیت انجام شد.", vbInformation, "پشتیبان‌گیری"
        End If
    End If
    
ExitProc:
    Exit Sub
    
ErrHandler:
    ' در صورت خطا، مطمئن شویم از حالت نگهداری خارج شده‌ایم
    On Error Resume Next
    modMaintenanceMode.ExitMaintenanceMode
    MsgBox "خطا در بررسی/انجام پشتیبان‌گیری: " & Err.Description, vbCritical, "خطا"
End Sub

' ============================================
' CheckMaintenanceOnStartup — بررسی حالت نگهداری هنگام ورود
' ============================================
Public Sub CheckMaintenanceOnStartup()
    On Error GoTo ErrHandler
    
    ' بررسی فعال بودن حالت نگهداری
    If modMaintenanceMode.IsMaintenanceModeActive Then
        MsgBox( _
            "سیستم در حالت نگهداری قرار دارد." & vbCrLf & _
            "برخی عملیات ممکن است محدود باشند." & vbCrLf & _
            "لطفاً با مدیر سیستم تماس بگیرید.", _
            vbExclamation, _
            "حالت نگهداری" _
        )
    End If
    
ExitProc:
    Exit Sub
    
ErrHandler:
    ' خطای غیربحرانی — فقط لاگ کن
    On Error Resume Next
    modErrorHandler.LogError "modGlobals", "CheckMaintenanceOnStartup"
End Sub
