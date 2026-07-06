VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingMode = 0  'vbNone
  DataSourceBehavior = 0  'vbNone
  MTSTransactionMode = 0  'NoTransaction
END
Attribute VB_Name = "clsLogger"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

'================================================================================
' کلاس: clsLogger
' هدف: ثبت فعالیت‌های کاربران در سیستم و قابلیت بازیابی آخرین فعالیت‌ها
'================================================================================

'--------------------------------------------------------------------------------
' Log
' ثبت یک فعالیت جدید در جدول فعالیت‌ها
' پارامترها:
'   ActionType - نوع عملیات (مانند: INSERT, UPDATE, DELETE, LOGIN)
'   TableName - نام جدول مربوطه
'   RecordID - شناسه رکورد
'   Details - توضیحات تکمیلی
'--------------------------------------------------------------------------------
Public Function Log(ByVal ActionType As String, Optional ByVal TableName As String = "", _
                     Optional ByVal RecordID As Variant = Null, Optional ByVal Details As String = "") As Boolean
    Dim db As DAO.Database
    Dim strSQL As String
    Dim logDateTime As String
    Dim computerName As String
    
    On Error GoTo ErrorHandler
    
    ' دریافت تاریخ و زمان فعلی از ماژول تاریخ شمسی
    logDateTime = modPersianDate.GregorianNow()
    
    ' دریافت نام کامپیوتر
    computerName = Environ("ComputerName")
    
    ' ساخت دستور INSERT با escape کردن تک‌کوتیشن‌ها
    strSQL = "INSERT INTO tblActivityLog " & _
             "(LogDateTime, UserID, UserName, ActionType, TableName, RecordID, Details, ComputerName) " & _
             "VALUES (" & _
             "#" & logDateTime & "#, " & _
             "'" & SafeSQL(Nz(gUser.UserID, 0)) & "', " & _
             "'" & SafeSQL(Nz(gUser.UserName, "")) & "', " & _
             "'" & SafeSQL(ActionType) & "', " & _
             "'" & SafeSQL(TableName) & "', " & _
             "'" & SafeSQL(Nz(RecordID, "")) & "', " & _
             "'" & SafeSQL(Details) & "', " & _
             "'" & SafeSQL(computerName) & "')"
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailSilent
    
    Set db = Nothing
    Log = True
    Exit Function
    
ErrorHandler:
    ' ثبت خطا در فایل محلی - هرگز برنامه به دلیل خطای لاگینگ نباید متوقف شود
    On Error Resume Next
    Set db = Nothing
    
    WriteToErrorLog "خطا در ثبت فعالیت: " & Err.Description & " | SQL: " & strSQL
    Log = False
End Function

'--------------------------------------------------------------------------------
' GetRecentActivity
' دریافت آخرین فعالیت‌های ثبت شده
' پارامترها:
'   TopN - تعداد رکوردهای مورد نیاز
'   UserName - نام کاربر برای فیلتر کردن (اختیاری - در صورت خالی بودن همه نمایش داده می‌شوند)
'--------------------------------------------------------------------------------
Public Function GetRecentActivity(ByVal TopN As Long, Optional ByVal UserName As String = "") As DAO.Recordset
    Dim db As DAO.Database
    Dim strSQL As String
    Dim rs As DAO.Recordset
    
    On Error GoTo ErrorHandler
    
    ' ساخت کوئری پایه با تبدیل تاریخ به شمسی
    ' توجه: استفاده از ToShamsi در SQL روی جدول محلی مشکلی ندارد
    ' زیرا tblActivityLog تعداد رکوردهای کمی دارد
    strSQL = "SELECT TOP " & TopN & " *, ToShamsi(LogDateTime, True) AS LogDateTimeShamsi " & _
             "FROM tblActivityLog "
    
    ' اضافه کردن فیلتر نام کاربر در صورت ارسال
    If Len(Trim(UserName)) > 0 Then
        strSQL = strSQL & "WHERE UserName = '" & SafeSQL(UserName) & "' "
    End If
    
    ' مرتب‌سازی نزولی بر اساس تاریخ
    strSQL = strSQL & "ORDER BY LogDateTime DESC"
    
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(strSQL, dbOpenSnapshot)
    
    Set GetRecentActivity = rs
    Set db = Nothing
    Exit Function
    
ErrorHandler:
    ' در صورت خطا، بازگرداندن Nothing
    On Error Resume Next
    If Not rs Is Nothing Then
        rs.Close
        Set rs = Nothing
    End If
    Set db = Nothing
    Set GetRecentActivity = Nothing
End Function

'--------------------------------------------------------------------------------
' SafeSQL
' تابع کمکی برای جلوگیری از SQL Injection - escape کردن کاراکترهای خطرناک
'--------------------------------------------------------------------------------
Private Function SafeSQL(ByVal value As Variant) As String
    Dim result As String
    result = Nz(value, "")
    ' escape کردن تک‌کوتیشن
    result = Replace(result, "'", "''")
    SafeSQL = result
End Function

'--------------------------------------------------------------------------------
' WriteToErrorLog
' نوشتن خطاهای بحرانی در فایل محلی
' هرگز برنامه به دلیل خطای لاگینگ نباید متوقف شود
'--------------------------------------------------------------------------------
Private Sub WriteToErrorLog(ByVal errorText As String)
    Dim fnum As Integer
    Dim logFilePath As String
    
    On Error Resume Next ' هرگز خطا ندهیم
    
    ' مسیر فایل لاگ در کنار فایل جاری دیتابیس
    logFilePath = CurrentProject.Path & "\AEF_CriticalError.log"
    
    fnum = FreeFile()
    Open logFilePath For Append As #fnum
    Print #fnum, "[" & modPersianDate.GregorianNow() & "] " & errorText
    Close #fnum
End Sub
