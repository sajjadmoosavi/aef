Attribute VB_Name = "modGlobals"
' ============================================
' متغیرهای سراسری (Global Variables)
' AEF Framework
' ============================================
' این ماژول متغیرهای سراسری سیستم را تعریف می‌کند
' ============================================

Option Explicit

' ============================================
' 1. متغیرهای کاربر فعلی
' ============================================

Public g_CurrentUserID As Long
Public g_CurrentUsername As String
Public g_CurrentFullName As String
Public g_CurrentUserRole As String
Public g_CurrentSessionID As Long
Public g_CurrentComputerName As String
Public g_CurrentIPAddress As String

' ============================================
' 2. متغیرهای مسیرها
' ============================================

Public g_ApplicationPath As String
Public g_BackendPath As String
Public g_LogPath As String
Public g_BackupPath As String
Public g_TempPath As String
Public g_ConfigPath As String

' ============================================
' 3. متغیرهای پایگاه داده
' ============================================

Public g_DatabaseConnection As Object ' ADODB.Connection
Public g_DatabaseBackendPath As String
Public g_DatabaseBackendPassword As String

' ============================================
' 4. متغیرهای تنظیمات
' ============================================

Public g_AppVersion As String
Public g_AppName As String
Public g_DebugMode As Boolean
Public g_SessionTimeout As Long
Public g_MaxLoginAttempts As Integer
Public g_Language As String

' ============================================
' 5. متغیرهای وضعیت
' ============================================

Public g_IsLoggedIn As Boolean
Public g_IsOnline As Boolean
Public g_IsInitialized As Boolean
Public g_LastActivityTime As Date
Public g_LastLoginTime As Date

' ============================================
' 6. متغیرهای کلاس‌های سراسری
' ============================================

Public g_ConfigManager As Object ' clsConfig
Public g_DatabaseManager As Object ' clsDatabase
Public g_LoggerManager As Object ' clsLogger
Public g_UserManager As Object ' clsUser
Public g_PermissionManager As Object ' clsPermission
Public g_EncryptionManager As Object ' clsEncryption

' ============================================
' 7. متغیرهای خطا
' ============================================

Public g_LastErrorCode As Long
Public g_LastErrorMessage As String
Public g_LastErrorProcedure As String
Public g_LastErrorTime As Date

' ============================================
' 8. متغیرهای کاش (Cache)
' ============================================

Public g_CachedUsers As Object ' Dictionary or Collection
Public g_CachedRoles As Object ' Dictionary or Collection
Public g_CachedPermissions As Object ' Dictionary or Collection

' ============================================
' 9. متغیرهای کنترل
' ============================================

Public g_EnableLogging As Boolean
Public g_EnableAudit As Boolean
Public g_EnableEncryption As Boolean
Public g_EnableAutoRelink As Boolean
Public g_EnableAutoBackup As Boolean

' ============================================
' 10. متغیرهای فرم‌ها
' ============================================

Public g_MainForm As Object ' frmMain
Public g_DashboardForm As Object ' frmDashboard
Public g_LoginForm As Object ' frmLogin

' ============================================
' متدهای شروع‌کننده
' ============================================

' شروع متغیرهای سراسری
Public Sub InitializeGlobals()
    
    ' شروع متغیرهای کاربر
    g_CurrentUserID = 0
    g_CurrentUsername = ""
    g_CurrentFullName = ""
    g_CurrentUserRole = ""
    g_CurrentSessionID = 0
    g_CurrentComputerName = GetComputerName()
    g_CurrentIPAddress = "127.0.0.1"
    
    ' شروع متغیرهای مسیرها
    g_ApplicationPath = Application.CurrentProject.Path
    g_LogPath = g_ApplicationPath & CONST_LOG_FOLDER
    g_BackupPath = g_ApplicationPath & CONST_BACKUP_FOLDER
    g_TempPath = g_ApplicationPath & CONST_TEMP_FOLDER
    g_ConfigPath = g_ApplicationPath & "\"
    
    ' شروع متغیرهای تنظیمات
    g_AppVersion = CONST_APP_VERSION
    g_AppName = CONST_APP_NAME
    g_DebugMode = CONST_DEBUG_MODE
    g_SessionTimeout = CONST_SESSION_TIMEOUT
    g_MaxLoginAttempts = CONST_MAX_LOGIN_ATTEMPTS
    g_Language = CONST_DEFAULT_LANGUAGE
    
    ' شروع متغیرهای وضعیت
    g_IsLoggedIn = False
    g_IsOnline = True
    g_IsInitialized = True
    g_LastActivityTime = Now()
    g_LastLoginTime = CDate("1900-01-01")
    
    ' شروع متغیرهای کنترل
    g_EnableLogging = True
    g_EnableAudit = True
    g_EnableEncryption = True
    g_EnableAutoRelink = True
    g_EnableAutoBackup = True
    
    ' شروع متغیرهای خطا
    g_LastErrorCode = 0
    g_LastErrorMessage = ""
    g_LastErrorProcedure = ""
    g_LastErrorTime = CDate("1900-01-01")
    
End Sub

' پاک کردن متغیرهای سراسری
Public Sub ClearGlobals()
    
    ' پاک کردن اطلاعات کاربر
    g_CurrentUserID = 0
    g_CurrentUsername = ""
    g_CurrentFullName = ""
    g_CurrentUserRole = ""
    g_CurrentSessionID = 0
    
    ' پاک کردن متغیرهای وضعیت
    g_IsLoggedIn = False
    g_LastActivityTime = CDate("1900-01-01")
    g_LastLoginTime = CDate("1900-01-01")
    
End Sub

' بدست آوردن نام رایانه
Public Function GetComputerName() As String
    On Error Resume Next
    GetComputerName = Environ("COMPUTERNAME")
    If GetComputerName = "" Then
        GetComputerName = "UNKNOWN"
    End If
End Function

' بدست آوردن نام کاربر Windows
Public Function GetWindowsUsername() As String
    On Error Resume Next
    GetWindowsUsername = Environ("USERNAME")
    If GetWindowsUsername = "" Then
        GetWindowsUsername = "UNKNOWN"
    End If
End Function

' بدست آوردن Domain
Public Function GetDomain() As String
    On Error Resume Next
    GetDomain = Environ("USERDOMAIN")
    If GetDomain = "" Then
        GetDomain = "UNKNOWN"
    End If
End Function

' تحدیث زمان آخرین فعالیت
Public Sub UpdateLastActivity()
    g_LastActivityTime = Now()
End Sub

' بررسی Timeout جلسه
Public Function IsSessionExpired() As Boolean
    If g_IsLoggedIn Then
        Dim minutesElapsed As Long
        minutesElapsed = DateDiff("n", g_LastActivityTime, Now())
        If minutesElapsed > g_SessionTimeout Then
            IsSessionExpired = True
        End If
    End If
End Function
