VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior = 0  'vbNone
  MTSTransactionMode = 0  'NoTransactions
END
Attribute VB_Name = "clsSession"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'========================================================
' کلاس: clsSession
' توضیحات: مدیریت نشست‌های کاربری (Session Management)
'========================================================

' --- فیلدهای خصوصی ---
Private mSessionID As Long
Private mTimeoutMinutes As Integer

'--------------------------------------------------------
' تابع StartSession
' شروع نشست جدید برای کاربر و ثبت اطلاعات کامپیوتر
'--------------------------------------------------------
Public Function StartSession(ByVal UserID As Long, ByVal SessionTimeoutMinutes As Integer) As Boolean
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim strSQL As String
    Dim gNow As Date
    
    StartSession = False
    mSessionID = 0
    mTimeoutMinutes = SessionTimeoutMinutes
    
    gNow = modPersianDate.GregorianNow()
    
    ' --- منقضی کردن نشست‌های قدیمی ---
    Call ExpireStaleSessions
    
    ' --- ایجاد رکورد نشست جدید ---
    strSQL = "INSERT INTO tblSessions (UserID, ComputerName, WindowsUser, LoginTime, LastHeartbeat, IsActive) " & _
             "VALUES (" & UserID & ", '" & Replace(Environ$("ComputerName"), "'", "''") & "', '" & _
             Replace(Environ$("UserName"), "'", "''") & "', #" & _
             Format(gNow, "yyyy-mm-dd hh:nn:ss") & "#, #" & _
             Format(gNow, "yyyy-mm-dd hh:nn:ss") & "#, True)"
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    ' --- دریافت شناسه نشست از فیلد خودکار ---
    strSQL = "SELECT TOP 1 SessionID FROM tblSessions ORDER BY SessionID DESC"
    Dim rs As DAO.Recordset
    Set rs = db.OpenRecordset(strSQL, dbOpenSnapshot)
    If Not rs.EOF Then
        mSessionID = rs!SessionID
    End If
    rs.Close
    Set rs = Nothing
    
    StartSession = (mSessionID > 0)
    Set db = Nothing
    Exit Function

ErrHandler:
    StartSession = False
    mSessionID = 0
    Set rs = Nothing
    Set db = Nothing
End Function

'--------------------------------------------------------
' تابع Heartbeat
' بروزرسانی آخرین زمان فعالیت نشست (ضربان قلب)
'--------------------------------------------------------
Public Sub Heartbeat()
    On Error Resume Next
    
    Dim db As DAO.Database
    Dim strSQL As String
    
    If mSessionID <= 0 Then Exit Sub
    
    strSQL = "UPDATE tblSessions SET LastHeartbeat = #" & _
             Format(modPersianDate.GregorianNow(), "yyyy-mm-dd hh:nn:ss") & _
             "# WHERE SessionID = " & mSessionID
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    Set db = Nothing
End Sub

'--------------------------------------------------------
' تابع EndSession
' پایان دادن به نشست فعلی
'--------------------------------------------------------
Public Sub EndSession()
    On Error Resume Next
    
    Dim db As DAO.Database
    Dim strSQL As String
    
    If mSessionID <= 0 Then Exit Sub
    
    strSQL = "UPDATE tblSessions SET LogoutTime = #" & _
             Format(modPersianDate.GregorianNow(), "yyyy-mm-dd hh:nn:ss") & _
             "#, IsActive = False WHERE SessionID = " & mSessionID
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    Set db = Nothing
End Sub

'--------------------------------------------------------
' تابع ExpireStaleSessions
' منقضی کردن نشست‌هایی که ضربان قلب نداشته‌اند
'--------------------------------------------------------
Public Sub ExpireStaleSessions()
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim strSQL As String
    Dim gNow As Date
    Dim cutoff As Date
    
    gNow = modPersianDate.GregorianNow()
    cutoff = DateAdd("n", -mTimeoutMinutes, gNow)
    
    strSQL = "UPDATE tblSessions SET IsActive = False, LogoutTime = #" & _
             Format(gNow, "yyyy-mm-dd hh:nn:ss") & _
             "# WHERE IsActive = True AND LastHeartbeat < #" & _
             Format(cutoff, "yyyy-mm-dd hh:nn:ss") & "#"
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    Set db = Nothing
    Exit Sub

ErrHandler:
    Set db = Nothing
End Sub

'--------------------------------------------------------
' تابع GetOnlineUsers
' دریافت لیست کاربران آنلاین
'--------------------------------------------------------
Public Function GetOnlineUsers() As DAO.Recordset
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim strSQL As String
    
    ' --- ابتدا نشست‌های منقضی را حذف می‌کنیم ---
    Call ExpireStaleSessions
    
    ' --- NOTE: تبدیل تاریخ به شمسی (ToShamsi) باید در لایه UI انجام شود
    ' --- از فراخوانی ToShamsi() در SQL روی جداول لینک‌شده خودداری کنید
    ' --- این کار مشکل عملکردی ایجاد می‌کند
    strSQL = "SELECT s.SessionID, u.UserName, u.FullName, s.ComputerName, " & _
             "s.LoginTime, s.LastHeartbeat " & _
             "FROM tblSessions s INNER JOIN tblUsers u ON s.UserID = u.UserID " & _
             "WHERE s.IsActive = True ORDER BY s.LoginTime"
    
    Set db = CurrentDb()
    Set GetOnlineUsers = db.OpenRecordset(strSQL, dbOpenSnapshot)
    
    Set db = Nothing
    Exit Function

ErrHandler:
    Set db = Nothing
End Function

'--------------------------------------------------------
' خصوصیت SessionID
' بازگرداندن شناسه نشست فعلی
'--------------------------------------------------------
Public Property Get SessionID() As Long
    SessionID = mSessionID
End Property
