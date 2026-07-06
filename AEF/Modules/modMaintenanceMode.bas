Attribute VB_Name = "modMaintenanceMode"
Option Compare Database
Option Explicit

'===============================================================================
' ماژول هماهنگ‌سازی حالت نگهداری و پشتیبان‌گیری در تمام فرانت‌اندها
' وظیفه: فعال/غیرفعال‌سازی حالت نگهداری، بررسی وضعیت، ثبت آخرین پشتیبان
' جدول مورد نظر: tblSystemState در بک‌اند System
'===============================================================================

'-------------------------------------------------------------------------------
' فعال‌سازی حالت نگهداری
' پارامتر Reason: دلیل نگهداری (پیش‌فرض: بکاپ‌گیری برنامه‌ریزی‌شده)
'-------------------------------------------------------------------------------
Public Function EnterMaintenanceMode(Optional ByVal Reason As String = "بکاپ‌گیری برنامه‌ریزی‌شده") As Boolean

    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim strSQL As String
    Dim gNow As Date
    Dim strISODate As String

    ' دریافت زمان فعلی از ماژول تاریخ فارسی
    gNow = modPersianDate.GregorianNow()
    ' فرمت ISO برای جلوگیری از مشکلات تاریخ در SQL
    strISODate = Format(gNow, "yyyy-mm-dd hh:nn:ss")

    strSQL = "UPDATE tblSystemState SET " & _
             "IsMaintenanceMode = True, " & _
             "MaintenanceReason = '" & EscapeSQL(Reason) & "', " & _
             "MaintenanceStartedBy = '" & EscapeSQL(gUser.UserName) & "', " & _
             "MaintenanceStartTime = #" & strISODate & "#"

    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError

    EnterMaintenanceMode = True
    Exit Function

ErrHandler:
    modErrorHandler.LogError "modMaintenanceMode", "EnterMaintenanceMode", _
                             "Reason: " & Reason
    EnterMaintenanceMode = False
End Function

'-------------------------------------------------------------------------------
' غیرفعال‌سازی حالت نگهداری
' تمام فیلدهای مربوط به نگهداری پاک‌سازی می‌شوند
'-------------------------------------------------------------------------------
Public Function ExitMaintenanceMode() As Boolean

    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim strSQL As String

    strSQL = "UPDATE tblSystemState SET " & _
             "IsMaintenanceMode = False, " & _
             "MaintenanceReason = NULL, " & _
             "MaintenanceStartedBy = NULL, " & _
             "MaintenanceStartTime = NULL"

    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError

    ExitMaintenanceMode = True
    Exit Function

ErrHandler:
    modErrorHandler.LogError "modMaintenanceMode", "ExitMaintenanceMode"
    ExitMaintenanceMode = False
End Function

'-------------------------------------------------------------------------------
' بررسی اینکه آیا حالت نگهداری فعال است یا خیر
' اگر فعال باشد، متغیر سراسری gMaintenanceReason را نیز مقداردهی می‌کند
'-------------------------------------------------------------------------------
Public Function IsMaintenanceModeActive() As Boolean

    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim strSQL As String

    strSQL = "SELECT IsMaintenanceMode, MaintenanceReason " & _
             "FROM tblSystemState"

    Set db = CurrentDb()
    Set rs = db.OpenRecordset(strSQL, dbOpenSnapshot)

    If Not rs.EOF Then
        IsMaintenanceModeActive = Nz(rs!IsMaintenanceMode, False)

        ' اگر حالت نگهداری فعال است، متغیر سراسری دلیل را مقداردهی کن
        If IsMaintenanceModeActive Then
            gMaintenanceReason = Nz(rs!MaintenanceReason, "")
        Else
            gMaintenanceReason = ""
        End If
    Else
        IsMaintenanceModeActive = False
        gMaintenanceReason = ""
    End If

    rs.Close
    Set rs = Nothing

    Exit Function

ErrHandler:
    modErrorHandler.LogError "modMaintenanceMode", "IsMaintenanceModeActive"
    IsMaintenanceModeActive = False
    gMaintenanceReason = ""
End Function

'-------------------------------------------------------------------------------
' دریافت اطلاعات حالت نگهداری به صورت متنی فرمت‌شده
' خروجی: رشته حاوی نام شروع‌کننده، زمان و دلیل
' مورد استفاده در فرم frmMaintenanceNotice
'-------------------------------------------------------------------------------
Public Function GetMaintenanceInfo() As String

    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim strSQL As String
    Dim strInfo As String
    Dim varStartTime As Variant
    Dim varStartedBy As Variant
    Dim varReason As Variant

    strSQL = "SELECT MaintenanceStartedBy, MaintenanceStartTime, MaintenanceReason " & _
             "FROM tblSystemState WHERE IsMaintenanceMode = True"

    Set db = CurrentDb()
    Set rs = db.OpenRecordset(strSQL, dbOpenSnapshot)

    If Not rs.EOF Then
        varStartedBy = Nz(rs!MaintenanceStartedBy, "")
        varStartTime = Nz(rs!MaintenanceStartTime, "")
        varReason = Nz(rs!MaintenanceReason, "")

        strInfo = "وضعیت فعلی: حالت نگهداری فعال است" & vbCrLf & vbCrLf

        If Len(varStartedBy) > 0 Then
            strInfo = strInfo & "شروع‌کننده: " & varStartedBy & vbCrLf
        End If

        If Not IsNull(varStartTime) Then
            strInfo = strInfo & "زمان شروع: " & Format(varStartTime, "yyyy/mm/dd hh:nn:ss") & vbCrLf
        End If

        If Len(varReason) > 0 Then
            strInfo = strInfo & "دلیل: " & varReason & vbCrLf
        End If
    Else
        strInfo = ""
    End If

    rs.Close
    Set rs = Nothing

    GetMaintenanceInfo = strInfo
    Exit Function

ErrHandler:
    modErrorHandler.LogError "modMaintenanceMode", "GetMaintenanceInfo"
    GetMaintenanceInfo = ""
End Function

'-------------------------------------------------------------------------------
' بروزرسانی زمان آخرین پشتیبان‌گیری
'-------------------------------------------------------------------------------
Public Function UpdateLastBackupTime() As Boolean

    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim strSQL As String
    Dim gNow As Date
    Dim strISODate As String

    ' دریافت زمان فعلی از ماژول تاریخ فارسی
    gNow = modPersianDate.GregorianNow()
    strISODate = Format(gNow, "yyyy-mm-dd hh:nn:ss")

    strSQL = "UPDATE tblSystemState SET " & _
             "LastBackupDateTime = #" & strISODate & "#, " & _
             "LastBackupBy = '" & EscapeSQL(gUser.UserName) & "'"

    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError

    UpdateLastBackupTime = True
    Exit Function

ErrHandler:
    modErrorHandler.LogError "modMaintenanceMode", "UpdateLastBackupTime"
    UpdateLastBackupTime = False
End Function

'-------------------------------------------------------------------------------
' دریافت اطلاعات آخرین پشتیبان‌گیری
' خروجی: آرایهVariant حاوی [زمان پشتیبان‌گیری, نام کاربر پشتیبان‌گیر]
' مورد استفاده در بررسی ورود مدیر برای تشخیص قدیمی بودن پشتیبان
'-------------------------------------------------------------------------------
Public Function GetLastBackupInfo() As Variant

    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim strSQL As String
    Dim varResult(0 To 1) As Variant

    strSQL = "SELECT LastBackupDateTime, LastBackupBy " & _
             "FROM tblSystemState"

    Set db = CurrentDb()
    Set rs = db.OpenRecordset(strSQL, dbOpenSnapshot)

    If Not rs.EOF Then
        varResult(0) = Nz(rs!LastBackupDateTime, Null)
        varResult(1) = Nz(rs!LastBackupBy, "")
    Else
        varResult(0) = Null
        varResult(1) = ""
    End If

    rs.Close
    Set rs = Nothing

    GetLastBackupInfo = varResult
    Exit Function

ErrHandler:
    modErrorHandler.LogError "modMaintenanceMode", "GetLastBackupInfo"
    Dim varEmpty(0 To 1) As Variant
    varEmpty(0) = Null
    varEmpty(1) = ""
    GetLastBackupInfo = varEmpty
End Function

'-------------------------------------------------------------------------------
' فرار کاراکترهای خاص برای جلوگیری از تزریق SQL در کوئری‌های رشته‌ای
'-------------------------------------------------------------------------------
Private Function EscapeSQL(ByVal strInput As String) As String
    Dim strResult As String
    strResult = Replace(strInput, "'", "''")
    EscapeSQL = strResult
End Function
