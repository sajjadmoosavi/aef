VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior = 0  'vbNone
  MTSTransactionMode = 0  'NoTransactions
END
Attribute VB_Name = "clsUser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'========================================================
' کلاس: clsUser
' توضیحات: مدیریت کاربران و احراز هویت
'========================================================

' --- فیلدهای عمومی ---
Public UserID As Long
Public UserName As String
Public FullName As String
Public RoleID As Long
Public RoleName As String
Public RoleLevel As Long
Public IsPrimaryAdmin As Boolean

'--------------------------------------------------------
' تابع Authenticate
' احراز هویت کاربر با بررسی قفل، غیرفعال بودن و رمز عبور
'--------------------------------------------------------
Public Function Authenticate(ByVal InputUserName As String, ByVal InputPassword As String, _
                              ByVal MaxFailedLogin As Long, ByVal LockoutMinutes As Long) As Boolean
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim strSQL As String
    Dim SafeName As String
    
    ' --- مقداردهی اولیه ---
    Call ClearFields
    Authenticate = False
    
    ' --- جلوگیری از تزریق SQL ---
    SafeName = Replace(InputUserName, "'", "''")
    
    strSQL = "SELECT u.*, r.RoleName, r.RoleLevel, r.IsPrimaryAdmin " & _
             "FROM tblUsers u INNER JOIN tblRoles r ON u.RoleID = r.RoleID " & _
             "WHERE u.UserName = '" & SafeName & "'"
    
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(strSQL, dbOpenSnapshot)
    
    If rs.EOF Then
        ' --- نام کاربری یافت نشد ---
        GoTo CleanExit
    End If
    
    ' --- بررسی قفل بودن حساب ---
    If Not IsNull(rs!LockedUntil) Then
        If rs!LockedUntil > modPersianDate.GregorianNow() Then
            ' --- حساب کاربری قفل است ---
            GoTo CleanExit
        Else
            ' --- مدت قفل تمام شده، بازگشایی خودکار ---
            Call ResetFailedLogin(rs!UserID)
        End If
    End If
    
    ' --- بررسی فعال بودن حساب ---
    If Not rs!IsActive Then
        GoTo CleanExit
    End If
    
    ' --- بررسی رمز عبور (هش شده با SHA-256 + Salt) ---
    If Not modSecurity.VerifyPassword(InputPassword, Nz(rs!PasswordSalt, ""), Nz(rs!PasswordHash, "")) Then
        ' --- رمز عبور اشتباه ---
        Call IncrementFailedLogin(rs!UserID, rs!FailedLoginCount + 1, MaxFailedLogin, LockoutMinutes)
        GoTo CleanExit
    End If
    
    ' --- احراز هویت موفق ---
    Authenticate = True
    
    ' --- پر کردن فیلدهای عمومی ---
    UserID = rs!UserID
    UserName = rs!UserName
    FullName = rs!FullName
    RoleID = rs!RoleID
    RoleName = rs!RoleName
    RoleLevel = rs!RoleLevel
    IsPrimaryAdmin = rs!IsPrimaryAdmin
    
    ' --- ریست شمارنده تلاش ناموفق ---
    Call ResetFailedLogin(UserID)
    
    ' --- بروزرسانی آخرین ورود ---
    Call UpdateLastLogin(UserID)

CleanExit:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function

ErrHandler:
    Authenticate = False
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
End Function

'--------------------------------------------------------
' تابع ResetFailedLogin
' ریست تعداد تلاش ناموفق و حذف قفل حساب
'--------------------------------------------------------
Public Sub ResetFailedLogin(ByVal uid As Long)
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim strSQL As String
    
    strSQL = "UPDATE tblUsers SET FailedLoginCount = 0, LockedUntil = NULL WHERE UserID = " & uid
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    Set db = Nothing
    Exit Sub

ErrHandler:
    Set db = Nothing
End Sub

'--------------------------------------------------------
' تابع UpdateLastLogin
' بروزرسانی تاریخ آخرین ورود کاربر
'--------------------------------------------------------
Public Sub UpdateLastLogin(ByVal uid As Long)
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim strSQL As String
    
    strSQL = "UPDATE tblUsers SET LastLoginDate = #" & Format(modPersianDate.GregorianNow(), "yyyy-mm-dd hh:nn:ss") & _
             "# WHERE UserID = " & uid
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    Set db = Nothing
    Exit Sub

ErrHandler:
    Set db = Nothing
End Sub

'--------------------------------------------------------
' تابع IncrementFailedLogin
' افزایش شمارنده تلاش ناموفق و قفل حساب در صورت نیاز
'--------------------------------------------------------
Public Sub IncrementFailedLogin(ByVal uid As Long, ByVal CurrentCount As Long, _
                                 ByVal MaxFailedLogin As Long, ByVal LockoutMinutes As Long)
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim strSQL As String
    
    strSQL = "UPDATE tblUsers SET FailedLoginCount = " & CurrentCount
    
    ' --- بررسی نیاز به قفل شدن حساب ---
    If CurrentCount >= MaxFailedLogin Then
        strSQL = strSQL & ", LockedUntil = #" & _
                 Format(DateAdd("n", LockoutMinutes, modPersianDate.GregorianNow()), "yyyy-mm-dd hh:nn:ss") & "#"
    End If
    
    strSQL = strSQL & " WHERE UserID = " & uid
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    Set db = Nothing
    Exit Sub

ErrHandler:
    Set db = Nothing
End Sub

'--------------------------------------------------------
' تابع CreateUser
' ایجاد کاربر جدید
'--------------------------------------------------------
Public Function CreateUser(ByVal NewUserName As String, ByVal NewFullName As String, _
                            ByVal PlainPassword As String, ByVal NewRoleID As Long) As Boolean
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim strSQL As String
    Dim SafeName As String
    
    CreateUser = False
    
    SafeName = Replace(NewUserName, "'", "''")

    ' تولید Salt و هش رمز عبور
    Dim newSalt As String
    Dim hashedPwd As String
    newSalt = modSecurity.GenerateSalt()
    hashedPwd = modSecurity.HashPassword(PlainPassword, newSalt)

    strSQL = "INSERT INTO tblUsers (UserName, FullName, PasswordHash, PasswordSalt, RoleID, IsActive, FailedLoginCount, CreatedDate) " & _
             "VALUES ('" & SafeName & "', '" & Replace(NewFullName, "'", "''") & "', '" & _
             hashedPwd & "', '" & newSalt & "', " & NewRoleID & ", True, 0, #" & _
             Format(modPersianDate.GregorianNow(), "yyyy-mm-dd hh:nn:ss") & "#)"
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    CreateUser = True
    Set db = Nothing
    Exit Function

ErrHandler:
    CreateUser = False
    Set db = Nothing
End Function

'--------------------------------------------------------
' تابع ChangePassword
' تغییر رمز عبور کاربر
'--------------------------------------------------------
Public Function ChangePassword(ByVal TargetUserID As Long, ByVal NewPlainPassword As String) As Boolean
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim strSQL As String
    
    ChangePassword = False

    ' تولید Salt جدید و هش رمز عبور جدید
    Dim newSalt2 As String
    Dim hashedPwd2 As String
    newSalt2 = modSecurity.GenerateSalt()
    hashedPwd2 = modSecurity.HashPassword(NewPlainPassword, newSalt2)

    strSQL = "UPDATE tblUsers SET PasswordHash = '" & hashedPwd2 & _
             "', PasswordSalt = '" & newSalt2 & _
             "' WHERE UserID = " & TargetUserID
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    ChangePassword = True
    Set db = Nothing
    Exit Function

ErrHandler:
    ChangePassword = False
    Set db = Nothing
End Function

'--------------------------------------------------------
' تابع UpdateUser
' بروزرسانی اطلاعات کاربر
'--------------------------------------------------------
Public Function UpdateUser(ByVal TargetUserID As Long, ByVal NewFullName As String, _
                           ByVal NewRoleID As Long) As Boolean
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim strSQL As String
    
    UpdateUser = False
    
    strSQL = "UPDATE tblUsers SET FullName = '" & Replace(NewFullName, "'", "''") & _
             "', RoleID = " & NewRoleID & " WHERE UserID = " & TargetUserID
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    UpdateUser = True
    Set db = Nothing
    Exit Function

ErrHandler:
    UpdateUser = False
    Set db = Nothing
End Function

'--------------------------------------------------------
' تابع SetActive
' فعال یا غیرفعال کردن حساب کاربر
'--------------------------------------------------------
Public Function SetActive(ByVal TargetUserID As Long, ByVal Active As Boolean) As Boolean
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim strSQL As String
    
    SetActive = False
    
    strSQL = "UPDATE tblUsers SET IsActive = " & Abs(Active) & " WHERE UserID = " & TargetUserID
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    SetActive = True
    Set db = Nothing
    Exit Function

ErrHandler:
    SetActive = False
    Set db = Nothing
End Function

'--------------------------------------------------------
' تابع UnlockAccount
' بازگشایی حساب قفل‌شده کاربر
'--------------------------------------------------------
Public Function UnlockAccount(ByVal TargetUserID As Long) As Boolean
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim strSQL As String
    
    UnlockAccount = False
    
    strSQL = "UPDATE tblUsers SET FailedLoginCount = 0, LockedUntil = NULL WHERE UserID = " & TargetUserID
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    UnlockAccount = True
    Set db = Nothing
    Exit Function

ErrHandler:
    UnlockAccount = False
    Set db = Nothing
End Function

'--------------------------------------------------------
' تابع SetPrimaryAdmin
' تنظیم یا حذف وضعیت مدیر اصلی کاربر
'--------------------------------------------------------
Public Function SetPrimaryAdmin(ByVal TargetUserID As Long, ByVal IsPrimary As Boolean) As Boolean
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim strSQL As String
    
    SetPrimaryAdmin = False
    
    strSQL = "UPDATE tblRoles SET IsPrimaryAdmin = " & Abs(IsPrimary) & _
             " WHERE RoleID = (SELECT RoleID FROM tblUsers WHERE UserID = " & TargetUserID & ")"
    
    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError
    
    SetPrimaryAdmin = True
    Set db = Nothing
    Exit Function

ErrHandler:
    SetPrimaryAdmin = False
    Set db = Nothing
End Function

'--------------------------------------------------------
' خصوصیت IsLoggedIn
' بررسی اینکه آیا کاربر فعلاً وارد شده است یا خیر
'--------------------------------------------------------
Public Property Get IsLoggedIn() As Boolean
    IsLoggedIn = (UserID > 0)
End Property

'========================================================
' توابع کمکی خصوصی
'========================================================

'--------------------------------------------------------
' روال ClearFields
' پاک‌سازی تمام فیلدهای عمومی
'--------------------------------------------------------
Private Sub ClearFields()
    UserID = 0
    UserName = ""
    FullName = ""
    RoleID = 0
    RoleName = ""
    RoleLevel = 0
    IsPrimaryAdmin = False
End Sub
