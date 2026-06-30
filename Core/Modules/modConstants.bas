Attribute VB_Name = "modConstants"
' ============================================
' ثابت‌های سیستم (Constants)
' AEF Framework - Access Enterprise Framework
' ============================================
' این ماژول تمام ثابت‌های سیستم را تعریف می‌کند
' ============================================

Option Explicit

' ============================================
' 1. ثابت‌های نسخه و برنامه
' ============================================

Public Const CONST_APP_NAME As String = "AEF"
Public Const CONST_APP_VERSION As String = "1.0.0"
Public Const CONST_APP_TITLE As String = "Access Enterprise Framework"
Public Const CONST_APP_AUTHOR As String = "Sajjad Moosavi"
Public Const CONST_BUILD_DATE As String = "1405/04/30"
Public Const CONST_DEBUG_MODE As Boolean = True

' ============================================
' 2. ثابت‌های پایگاه داده
' ============================================

Public Const CONST_DATABASE_BACKEND As String = "Backend.accdb"
Public Const CONST_DATABASE_FRONTEND As String = "Frontend.accdb"
Public Const CONST_DATABASE_BACKUP_PREFIX As String = "Backup_"
Public Const CONST_DATABASE_TIMEOUT As Long = 30 ' ثانیه
Public Const CONST_CONNECTION_STRING_FORMAT As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source={0};Persist Security Info=False;Jet OLEDB:Database Password={1};"

' ============================================
' 3. ثابت‌های فایل‌ها و مسیرها
' ============================================

Public Const CONST_CONFIG_FILE As String = "Config.ini"
Public Const CONST_CONFIG_SECTION_DATABASE As String = "Database"
Public Const CONST_CONFIG_SECTION_SERVER As String = "Server"
Public Const CONST_CONFIG_SECTION_SECURITY As String = "Security"
Public Const CONST_CONFIG_SECTION_EMAIL As String = "Email"
Public Const CONST_CONFIG_SECTION_BACKUP As String = "Backup"
Public Const CONST_CONFIG_SECTION_LOGGING As String = "Logging"
Public Const CONST_CONFIG_SECTION_SYSTEM As String = "System"

Public Const CONST_LOG_FOLDER As String = "\Logs\"
Public Const CONST_BACKUP_FOLDER As String = "\Backups\"
Public Const CONST_BACKUP_DAILY_FOLDER As String = "\Backups\Daily\"
Public Const CONST_BACKUP_WEEKLY_FOLDER As String = "\Backups\Weekly\"
Public Const CONST_BACKUP_MONTHLY_FOLDER As String = "\Backups\Monthly\"
Public Const CONST_TEMP_FOLDER As String = "\Temp\"

' ============================================
' 4. ثابت‌های امنیتی
' ============================================

Public Const CONST_MIN_PASSWORD_LENGTH As Integer = 8
Public Const CONST_MAX_LOGIN_ATTEMPTS As Integer = 3
Public Const CONST_SESSION_TIMEOUT As Long = 30 ' دقیقه
Public Const CONST_ENCRYPTION_KEY_LENGTH As Integer = 32
Public Const CONST_PASSWORD_HASH_ALGORITHM As String = "SHA256"

' سطوح دسترسی
Public Const CONST_ROLE_ADMIN As String = "Admin"
Public Const CONST_ROLE_MANAGER As String = "Manager"
Public Const CONST_ROLE_OPERATOR As String = "Operator"
Public Const CONST_ROLE_VIEWER As String = "Viewer"

' ============================================
' 5. ثابت‌های جداول
' ============================================

Public Const CONST_TABLE_USERS As String = "tblUsers"
Public Const CONST_TABLE_ROLES As String = "tblRoles"
Public Const CONST_TABLE_PERMISSIONS As String = "tblPermissions"
Public Const CONST_TABLE_ROLE_PERMISSIONS As String = "tblRolePermissions"
Public Const CONST_TABLE_SESSIONS As String = "tblSessions"
Public Const CONST_TABLE_ACTIVITY_LOG As String = "tblActivityLog"
Public Const CONST_TABLE_ERROR_LOG As String = "tblErrorLog"
Public Const CONST_TABLE_SYSTEM_SETTINGS As String = "tblSystemSettings"
Public Const CONST_TABLE_BACKUP_HISTORY As String = "tblBackupHistory"
Public Const CONST_TABLE_ONLINE_USERS As String = "tblOnlineUsers"

' ============================================
' 6. ثابت‌های فعالیت‌های لاگ
' ============================================

Public Const CONST_LOG_ACTION_LOGIN As String = "ورود"
Public Const CONST_LOG_ACTION_LOGOUT As String = "خروج"
Public Const CONST_LOG_ACTION_CREATE As String = "ایجاد"
Public Const CONST_LOG_ACTION_UPDATE As String = "بروزرسانی"
Public Const CONST_LOG_ACTION_DELETE As String = "حذف"
Public Const CONST_LOG_ACTION_VIEW As String = "مشاهده"
Public Const CONST_LOG_ACTION_EXPORT As String = "صادر کردن"
Public Const CONST_LOG_ACTION_IMPORT As String = "وارد کردن"
Public Const CONST_LOG_ACTION_BACKUP As String = "بکاپ"
Public Const CONST_LOG_ACTION_RESTORE As String = "بازیابی"
Public Const CONST_LOG_ACTION_PERMISSION_CHANGE As String = "تغییر دسترسی"
Public Const CONST_LOG_ACTION_USER_CHANGE As String = "تغییر کاربر"
Public Const CONST_LOG_ACTION_SETTINGS_CHANGE As String = "تغییر تنظیمات"

' ============================================
' 7. ثابت‌های وضعیت
' ============================================

Public Const CONST_STATUS_ACTIVE As Integer = 1
Public Const CONST_STATUS_INACTIVE As Integer = 0
Public Const CONST_STATUS_LOCKED As Integer = 2
Public Const CONST_STATUS_PENDING As Integer = 3

Public Const CONST_STATUS_TEXT_ACTIVE As String = "فعال"
Public Const CONST_STATUS_TEXT_INACTIVE As String = "غیرفعال"
Public Const CONST_STATUS_TEXT_LOCKED As String = "قفل شده"
Public Const CONST_STATUS_TEXT_PENDING As String = "در انتظار تأیید"

' ============================================
' 8. ثابت‌های تاریخ
' ============================================

Public Const CONST_DATE_FORMAT_FA As String = "yyyy/mm/dd"
Public Const CONST_DATE_FORMAT_EN As String = "dd/mm/yyyy"
Public Const CONST_DATETIME_FORMAT_FA As String = "yyyy/mm/dd hh:mm:ss"
Public Const CONST_TIME_FORMAT As String = "hh:mm:ss"

' تبدیل میلادی به شمسی: 621355 روز
Public Const CONST_JALALI_EPOCH_DIFF As Long = 621355

' ============================================
' 9. ثابت‌های بکاپ
' ============================================

Public Const CONST_BACKUP_TYPE_DAILY As String = "روزانه"
Public Const CONST_BACKUP_TYPE_WEEKLY As String = "هفتگی"
Public Const CONST_BACKUP_TYPE_MONTHLY As String = "ماهانه"
Public Const CONST_BACKUP_TYPE_MANUAL As String = "دستی"

Public Const CONST_BACKUP_RETENTION_DAILY As Integer = 7 ' روز
Public Const CONST_BACKUP_RETENTION_WEEKLY As Integer = 4 ' هفته
Public Const CONST_BACKUP_RETENTION_MONTHLY As Integer = 12 ' ماه

' ============================================
' 10. ثابت‌های لاگ
' ============================================

Public Const CONST_LOG_LEVEL_DEBUG As Integer = 1
Public Const CONST_LOG_LEVEL_INFO As Integer = 2
Public Const CONST_LOG_LEVEL_WARNING As Integer = 3
Public Const CONST_LOG_LEVEL_ERROR As Integer = 4
Public Const CONST_LOG_LEVEL_CRITICAL As Integer = 5

Public Const CONST_LOG_MAX_SIZE_MB As Integer = 10
Public Const CONST_LOG_RETENTION_DAYS As Integer = 90

' ============================================
' 11. ثابت‌های ایمیل
' ============================================

Public Const CONST_EMAIL_SMTP_PORT As Integer = 587
Public Const CONST_EMAIL_SMTP_PORT_SSL As Integer = 465
Public Const CONST_EMAIL_TIMEOUT As Integer = 30 ' ثانیه

' ============================================
' 12. ثابت‌های خطا
' ============================================

Public Const CONST_ERROR_DATABASE_CONNECTION As Long = 1001
Public Const CONST_ERROR_DATABASE_QUERY As Long = 1002
Public Const CONST_ERROR_DATABASE_UPDATE As Long = 1003

Public Const CONST_ERROR_AUTHENTICATION_FAILED As Long = 2001
Public Const CONST_ERROR_AUTHORIZATION_FAILED As Long = 2002
Public Const CONST_ERROR_SESSION_EXPIRED As Long = 2003
Public Const CONST_ERROR_INVALID_PASSWORD As Long = 2004
Public Const CONST_ERROR_USER_LOCKED As Long = 2005

Public Const CONST_ERROR_FILE_NOT_FOUND As Long = 3001
Public Const CONST_ERROR_FILE_ACCESS_DENIED As Long = 3002
Public Const CONST_ERROR_FILE_CREATE_FAILED As Long = 3003

Public Const CONST_ERROR_CONFIG_NOT_FOUND As Long = 4001
Public Const CONST_ERROR_CONFIG_INVALID As Long = 4002
Public Const CONST_ERROR_CONFIG_READ As Long = 4003

Public Const CONST_ERROR_BACKUP_FAILED As Long = 5001
Public Const CONST_ERROR_RESTORE_FAILED As Long = 5002

Public Const CONST_ERROR_ENCRYPTION_FAILED As Long = 6001
Public Const CONST_ERROR_DECRYPTION_FAILED As Long = 6002

Public Const CONST_ERROR_GENERAL As Long = 9999

' ============================================
' 13. ثابت‌های UI
' ============================================

Public Const CONST_FORM_MAIN As String = "frmMain"
Public Const CONST_FORM_LOGIN As String = "frmLogin"
Public Const CONST_FORM_SPLASH As String = "frmSplash"
Public Const CONST_FORM_DASHBOARD As String = "frmDashboard"
Public Const CONST_FORM_USER_MANAGER As String = "frmUserManager"

' ============================================
' 14. ثابت‌های Plugin System
' ============================================

Public Const CONST_PLUGIN_FOLDER As String = "\Plugins\"
Public Const CONST_PLUGIN_CONFIG_EXTENSION As String = ".ini"
Public Const CONST_PLUGIN_VERSION_MIN As String = "1.0.0"

' ============================================
' 15. ثابت‌های محدودیت
' ============================================

Public Const CONST_MAX_USERNAME_LENGTH As Integer = 50
Public Const CONST_MAX_EMAIL_LENGTH As Integer = 100
Public Const CONST_MAX_FULLNAME_LENGTH As Integer = 100
Public Const CONST_MAX_FILE_UPLOAD_SIZE_MB As Integer = 100
Public Const CONST_MAX_RECORD_EXPORT As Long = 100000

' ============================================
' 16. ثابت‌های رنگ
' ============================================

Public Const CONST_COLOR_ERROR As Long = RGB(255, 0, 0) ' قرمز
Public Const CONST_COLOR_SUCCESS As Long = RGB(0, 176, 80) ' سبز
Public Const CONST_COLOR_WARNING As Long = RGB(255, 192, 0) ' زرد
Public Const CONST_COLOR_INFO As Long = RGB(0, 112, 192) ' آبی
Public Const CONST_COLOR_GRAY As Long = RGB(127, 127, 127) ' خاکستر��

' ============================================
' 17. ثابت‌های موسیقی و صدا
' ============================================

Public Const CONST_SOUND_BEEP As String = "Beep"
Public Const CONST_SOUND_ERROR As String = "Critical"
Public Const CONST_SOUND_SUCCESS As String = "Ding"

' ============================================
' 18. ثابت‌های فرمت
' ============================================

Public Const CONST_CURRENCY_FORMAT As String = "###,##0.00"
Public Const CONST_NUMBER_FORMAT As String = "###,##0"
Public Const CONST_DECIMAL_FORMAT As String = "###,##0.00"
Public Const CONST_PERCENT_FORMAT As String = "0.00%"

' ============================================
' 19. ثابت‌های سیستم عامل
' ============================================

Public Const CONST_REGISTRY_BASE As String = "HKEY_CURRENT_USER\Software\AEF\"
Public Const CONST_REGISTRY_KEY_LAST_LOGIN As String = "LastLogin"
Public Const CONST_REGISTRY_KEY_LAST_USER As String = "LastUser"
Public Const CONST_REGISTRY_KEY_SETTINGS As String = "Settings"

' ============================================
' 20. ثابت‌های مختلف
' ============================================

Public Const CONST_DEFAULT_LANGUAGE As String = "FA" ' فارسی
Public Const CONST_DEFAULT_CULTURE As String = "fa-IR"
Public Const CONST_DEFAULT_TIMEZONE As String = "Iran Standard Time"

Public Const CONST_LINE_SEPARATOR As String = "="
Public Const CONST_LINE_SEPARATOR_DOUBLE As String = "═"
Public Const CONST_LINE_SEPARATOR_DASH As String = "-"

' ============================================
' متدهای کمکی
' ============================================

Public Function GetApplicationTitle() As String
    GetApplicationTitle = CONST_APP_TITLE & " v" & CONST_APP_VERSION
End Function

Public Function GetStatusText(status As Integer) As String
    Select Case status
        Case CONST_STATUS_ACTIVE
            GetStatusText = CONST_STATUS_TEXT_ACTIVE
        Case CONST_STATUS_INACTIVE
            GetStatusText = CONST_STATUS_TEXT_INACTIVE
        Case CONST_STATUS_LOCKED
            GetStatusText = CONST_STATUS_TEXT_LOCKED
        Case CONST_STATUS_PENDING
            GetStatusText = CONST_STATUS_TEXT_PENDING
        Case Else
            GetStatusText = "نامشخص"
    End Select
End Function

Public Function GetLogLevelText(level As Integer) As String
    Select Case level
        Case CONST_LOG_LEVEL_DEBUG
            GetLogLevelText = "Debug"
        Case CONST_LOG_LEVEL_INFO
            GetLogLevelText = "اطلاع"
        Case CONST_LOG_LEVEL_WARNING
            GetLogLevelText = "هشدار"
        Case CONST_LOG_LEVEL_ERROR
            GetLogLevelText = "خطا"
        Case CONST_LOG_LEVEL_CRITICAL
            GetLogLevelText = "بحرانی"
        Case Else
            GetLogLevelText = "نامشخص"
    End Select
End Function

Public Function GetBackupTypeText(backupType As String) As String
    Select Case backupType
        Case CONST_BACKUP_TYPE_DAILY
            GetBackupTypeText = "روزانه"
        Case CONST_BACKUP_TYPE_WEEKLY
            GetBackupTypeText = "هفتگی"
        Case CONST_BACKUP_TYPE_MONTHLY
            GetBackupTypeText = "ماهانه"
        Case CONST_BACKUP_TYPE_MANUAL
            GetBackupTypeText = "دستی"
        Case Else
            GetBackupTypeText = "نامشخص"
    End Select
End Function
