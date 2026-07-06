Attribute VB_Name = "modErrorHandler"
Option Compare Database
Option Explicit

'===============================================================================
' ماژول مدیریت متمرکز خطاها
' وظیفه: ثبت خطاها در جدول، نمایش پیام فارسی کاربرپسند، ذخیره فایل در صورت خرابی دیتابیس
'===============================================================================

'-------------------------------------------------------------------------------
' ثبت خطا در جدول tblErrorLog و نمایش پیام فارسی به کاربر
' پارامترها:
'   ModuleName     - نام ماژول فراخوان‌کننده
'   ProcedureName  - نام روال فراخوان‌کننده
'   AdditionalInfo - اطلاعات تکمیلی دلخواه (اختیاری)
'   ShowMessage    - آیا پیام به کاربر نمایش داده شود؟ (پیش‌فرض: True)
'-------------------------------------------------------------------------------
Public Sub LogError(ByVal ModuleName As String, ByVal ProcedureName As String, _
                    Optional ByVal AdditionalInfo As String = "", _
                    Optional ByVal ShowMessage As Boolean = True)

    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim strSQL As String
    Dim gNow As Date
    Dim strErrorRef As String
    Dim strFriendlyMsg As String

    ' دریافت زمان فعلی از ماژول تاریخ فارسی
    gNow = modPersianDate.GregorianNow()

    ' ساخت شماره مرجع خطا: ERR-YYMMDD-HHNN
    strErrorRef = "ERR-" & Format(gNow, "yymmdd") & "-" & Format(gNow, "hhnn")

    '-------------------- ثبت در جدول tblErrorLog --------------------
    strSQL = "INSERT INTO tblErrorLog (ErrNumber, ErrDescription, ModuleName, " & _
             "ProcedureName, UserName, ComputerName, ErrorRef, AdditionalInfo) " & _
             "VALUES (" & Err.Number & ", '" & EscapeSQL(Err.Description) & "', " & _
             "'" & EscapeSQL(ModuleName) & "', " & _
             "'" & EscapeSQL(ProcedureName) & "', " & _
             "'" & EscapeSQL(CurrentUser()) & "', " & _
             "'" & EscapeSQL(Environ("COMPUTERNAME")) & "', " & _
             "'" & strErrorRef & "', " & _
             "'" & EscapeSQL(AdditionalInfo) & "')"

    Set db = CurrentDb()
    db.Execute strSQL, dbFailOnError

    '-------------------- نمایش پیام فارسی به کاربر --------------------
    If ShowMessage Then
        strFriendlyMsg = FriendlyMessage(Err.Number, strErrorRef)
        MsgBox strFriendlyMsg, vbExclamation + vbOKOnly, "خطای سیستمی"
    End If

    Exit Sub

ErrHandler:
    ' اگر ثبت در دیتابیس هم با خطا مواجه شد، در فایل محلی ذخیره کن
    WriteToCriticalLocalLog Err.Number, Err.Description, _
                            ModuleName, ProcedureName, AdditionalInfo
End Sub

'-------------------------------------------------------------------------------
' برگرداندن پیام فارسی کاربرپسند بر اساس شماره خطای Access
'-------------------------------------------------------------------------------
Public Function FriendlyMessage(ByVal lngErrNumber As Long, _
                                ByVal strErrorRef As String) As String

    Dim strMsg As String
    Dim strBase As String

    ' متن پایه برای تمام خطاها: کد رهگیری
    strBase = "کد رهگیری خطا: " & strErrorRef & vbCrLf & vbCrLf

    Select Case lngErrNumber
        Case 3022
            ' مقدار تکراری در فیلد یکتا یا کلید اصلی
            strMsg = "رکورد مورد نظر شما با یک رکورد موجود تداخل دارد." & vbCrLf & _
                     "لطفاً اطلاعات ورودی را بررسی کنید و از تکرار جلوگیری نمایید."

        Case 3200
            ' رکورد در استفاده است و نمی‌توان آن را حذف کرد
            strMsg = "امکان حذف این رکورد وجود ندارد زیرا در بخش دیگری از سیستم استفاده شده است." & vbCrLf & _
                     "لطفاً ابتدا وابستگی‌های این رکورد را برطرف کنید."

        Case 3201
            ' رکورد مرتبط یافت نشد
            strMsg = "رکورد مرتبط مورد نظر یافت نشد." & vbCrLf & _
                     "لطفاً وجود رکورد اصلی را بررسی و سپس مجدداً تلاش کنید."

        Case 94
            ' فیلد اجباری خالی است
            strMsg = "فیلد اجباری‌ای مقداردهی نشده است." & vbCrLf & _
                     "لطفاً تمام فیلدهای ضروری را تکمیل کنید."

        Case 3061, 3078
            ' خطای پرس‌وجوی SQL
            strMsg = "در اجرای پرس‌وجوی پایگاه داده خطایی رخ داده است." & vbCrLf & _
                     "لطفاً با مدیر سیستم تماس بگیرید."

        Case 3024
            ' فایل یا مسیر یافت نشد
            strMsg = "فایل یا مسیر مورد نظر یافت نشد." & vbCrLf & _
                     "لطفاً مسیر فایل را بررسی و مطمئن شوید فایل وجود دارد."

        Case 3045, 3049, 3055
            ' خطای اتصال به دیتابیس
            strMsg = "سیستم قادر به اتصال به پایگاه داده نیست." & vbCrLf & _
                     "لطفاً اتصال شبکه خود را بررسی و مجدداً تلاش کنید." & vbCrLf & _
                     "در صورت تداوم مشکل، با مدیر سیستم تماس بگیرید."

        Case 70
            ' دسترسی ممنوع
            strMsg = "شما دسترسی لازم برای انجام این عملیات را ندارید." & vbCrLf & _
                     "لطفاً با مدیر سیستم تماس بگیرید."

        Case Else
            ' سایر خطاها
            strMsg = "خطای پیش‌بینی‌نشده‌ای در سیستم رخ داده است." & vbCrLf & _
                     "لطفاً کد رهگیری بالا را به مدیر سیستم ارائه دهید."
    End Select

    FriendlyMessage = strBase & strMsg
End Function

'-------------------------------------------------------------------------------
' دریافت آخرین خطاهای ثبت‌شده برای فرم مدیریت خطای مدیر
' پارامتر: TopN - تعداد رکوردهای اخیر
'-------------------------------------------------------------------------------
Public Function GetRecentErrors(Optional ByVal TopN As Long = 50) As DAO.Recordset

    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim strSQL As String

    Set db = CurrentDb()

    strSQL = "SELECT TOP " & TopN & " * FROM tblErrorLog " & _
             "ORDER BY ErrorDateTime DESC"

    Set GetRecentErrors = db.OpenRecordset(strSQL, dbOpenSnapshot)

    Exit Function

ErrHandler:
    modErrorHandler.LogError "modErrorHandler", "GetRecentErrors"
    Set GetRecentErrors = Nothing
End Function

'-------------------------------------------------------------------------------
' ذخیره خطای بحرانی در فایل محلی
' فقط زمانی فراخوانی می‌شود که نوشتن در دیتابیس هم با شکست مواجه شود
'-------------------------------------------------------------------------------
Private Sub WriteToCriticalLocalLog(ByVal lngErrNumber As Long, _
                                    ByVal strErrDescription As String, _
                                    ByVal strModuleName As String, _
                                    ByVal strProcedureName As String, _
                                    ByVal strAdditionalInfo As String)

    On Error Resume Next

    Dim iFileNum As Integer
    Dim gNow As Date
    Dim strLogLine As String

    gNow = modPersianDate.GregorianNow()

    iFileNum = FreeFile()

    ' مسیر فایل: همان پوشه برنامه فعلی
    Open CurrentProject.Path & "\AEF_CriticalError.log" For Append As #iFileNum

    strLogLine = "[" & Format(gNow, "yyyy-mm-dd hh:nn:ss") & "] " & _
                 "Error#" & lngErrNumber & " - " & strErrDescription & " | " & _
                 "Module: " & strModuleName & " | Procedure: " & strProcedureName

    If Len(strAdditionalInfo) > 0 Then
        strLogLine = strLogLine & " | Info: " & strAdditionalInfo
    End If

    Print #iFileNum, strLogLine
    Close #iFileNum

    ' نمایش هشدار بحرانی به کاربر
    MsgBox "خطای بحرانی: سیستم قادر به ثبت خطا در پایگاه داده نیست." & vbCrLf & _
           "لطفاً فایل AEF_CriticalError.log را به مدیر سیستم ارسال کنید." & vbCrLf & vbCrLf & _
           "شماره خطا: " & lngErrNumber, _
           vbCritical + vbOKOnly, "خطای بحرانی"

    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
' فرار کاراکترهای خاص برای جلوگیری از تزریق SQL در کوئری‌های رشته‌ای
'-------------------------------------------------------------------------------
Private Function EscapeSQL(ByVal strInput As String) As String
    Dim strResult As String
    strResult = Replace(strInput, "'", "''")
    EscapeSQL = strResult
End Function
