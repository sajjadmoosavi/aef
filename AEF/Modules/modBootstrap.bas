Attribute VB_Name = "modBootstrap"
Option Compare Database
Option Explicit

'==============================================================================
' Module    : modBootstrap
' Purpose   : ایجاد کاربر مدیر اولیه سیستم
'
' *** هشدار امنیتی ***
' این ماژول فقط برای اولین راه‌اندازی سیستم استفاده می‌شود.
' محافظ امنیتی جلوی اجرای مجدد را می‌گیرد.
'
' پس از ایجاد کاربر مدیر اولیه، این ماژول را حذف یا غیرفعال کنید!
' می‌توانید با تغییر نام ماژول آن را غیرفعال کنید.
'
' نحوه استفاده (پنجره Immediate):
'   ? modBootstrap.CreateFirstAdmin("admin", "مدیر سیستم", "پسورد123")
'==============================================================================

'==============================================================================
' CreateFirstAdmin
' Purpose  : ایجاد اولین کاربر مدیر با بررسی محافظ امنیتی
' Returns  : رشته پیام موفقیت یا خطا
'==============================================================================
Public Function CreateFirstAdmin( _
    ByVal UserName As String, _
    ByVal FullName As String, _
    ByVal PlainPassword As String) As String

    '--- محافظ امنیتی: اگر حداقل یک کاربر وجود دارد، اجازه اجرا نیست ---------
    If DCount("*", "tblUsers") > 0 Then
        CreateFirstAdmin = "خطا: حداقل یک کاربر از قبل وجود دارد. این تابع فقط برای اولین نصب قابل استفاده است."
        Exit Function
    End If

    '--- اعتبارسنجی ورودی‌ها ---------------------------------------------------
    If Trim$(UserName) = "" Then
        CreateFirstAdmin = "خطا: نام کاربری نمی‌تواند خالی باشد."
        Exit Function
    End If

    If Trim$(PlainPassword) = "" Then
        CreateFirstAdmin = "خطا: رمز عبور نمی‌تواند خالی باشد."
        Exit Function
    End If

    On Error GoTo Err_Handler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim salt As String
    Dim hashedPwd As String
    Dim createdDate As String

    '--- تولید نمک و هش رمز عبور -----------------------------------------------
    salt = modSecurity.GenerateSalt()
    hashedPwd = modSecurity.HashPassword(PlainPassword, salt)

    '--- تاریخ جاری میلادی از ماژول modPersianDate -----------------------------
    createdDate = modPersianDate.GregorianNow()

    '--- درج رکورد کاربر مدیر اولیه --------------------------------------------
    Set db = CurrentDb()
    Set rs = db.OpenRecordset("tblUsers", dbOpenDynaset, dbAppendOnly)

    With rs
        .AddNew
        !UserName = UserName
        !FullName = FullName
        !PasswordHash = hashedPwd
        !Salt = salt
        !IsActive = True
        !RoleID = 1   ' شناسه نقش مدیر (بسته به طراحی جدول تنظیم شود)
        !CreatedDate = createdDate
        .Update
    End With

    rs.Close
    Set rs = Nothing
    Set db = Nothing

    CreateFirstAdmin = "عملیات موفق: کاربر مدیر """ & UserName & """ با موفقیت ایجاد شد."

Exit_Handler:
    Exit Function

Err_Handler:
    CreateFirstAdmin = "خطا در ایجاد کاربر مدیر: " & Err.Description
    If Not rs Is Nothing Then
        rs.Close
        Set rs = Nothing
    End If
    Set db = Nothing
End Function
