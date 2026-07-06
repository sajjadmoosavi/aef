Attribute VB_Name = "modConcurrency"
Option Compare Database
Option Explicit

'=============================================================================
' modConcurrency
' ماژول مدیریت خطاهای قفل گذرا در عملیات انبوه Access
' محیط چندکاربره — بازتلاح با تاخیر نمایی
'=============================================================================
'
' وقتی چند کاربر همزمان روی جداول Access کار می‌کنند،
' خطاهای قفل موقتی (Transient Lock) رخ می‌دهند.
' این ماژول این خطاها را شناسایی کرده و با تاخیر نمایی دوباره تلاح می‌کند.
'
' کدهای خطای پشتیبانی‌شده:
'   3260 — تعداد تلاش‌های بیش از حد
'   3197 — داده‌ها توسط کاربر دیگری تغییر یافته‌اند
'   3218 — بیش از حد مجاز منتظر قفل بودید
'   3050 — قفل ذخیره‌سازی رد شد
'   3211 — رکورد توسط کاربر دیگری قفل شده است
'
'=============================================================================

'--- تعریف API برای Sleep در ۳۲/۶۴ بیت ------------------------------------
#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

'--- ثابت‌ها ---------------------------------------------------------------
Private Const DEFAULT_MAX_ATTEMPTS As Long = 5    ' حداکثر تعداد تلاش
Private Const RETRY_DELAY_MS As Long = 800         ' تاخیر پایه به میلی‌ثانیه

'=============================================================================
' IsTransientLockError
' بررسی اینکه آیا کد خطا مربوط به قفل گذرا است یا خیر
'=============================================================================
Public Function IsTransientLockError(ByVal errNumber As Long) As Boolean
    Select Case errNumber
        Case 3260   ' بیش از حد مجاز تلاش
            IsTransientLockError = True
        Case 3197   ' داده توسط کاربر دیگر تغییر کرده
            IsTransientLockError = True
        Case 3218   ' زمان انتظار قفل تمام شد
            IsTransientLockError = True
        Case 3050   ' قفل رد شد
            IsTransientLockError = True
        Case 3211   ' رکورد قفل شده
            IsTransientLockError = True
        Case Else
            IsTransientLockError = False
    End Select
End Function

'=============================================================================
' ExecuteWithRetry
' اجرای دستور SQL با بازتلاح خودکار هنگام بروز خطای قفل گذرا
'
' ورودی‌ها:
'   db          — شیء پایگاه داده (DAO.Database یا CurrentDb)
'   SQL         — دستور SQL مورد اجرا
'   Options     — گزینه‌های اجرا (اختیاری، پیش‌فرض=dbSQLPassThrough نیست)
'   MaxAttempts — حداکثر تعداد تلاش (اختیاری، پیش‌فرض=۵)
'
' خروجی:
'   تعداد رکوردهای تحت تاثیر قرار گرفته (RecordsAffected)
'
' در صورت شکست تمام تلاش‌ها، خطای اصلی مجدداً بروز داده می‌شود
'=============================================================================
Public Function ExecuteWithRetry(ByVal db As Object, _
                                  ByVal SQL As String, _
                                  Optional ByVal Options As Long = dbFailOnError, _
                                  Optional ByVal MaxAttempts As Long = DEFAULT_MAX_ATTEMPTS) As Long
    Dim attempt As Long
    Dim recordsAffected As Long
    Dim savedErrNumber As Long
    Dim savedErrDescription As String
    Dim savedErrSource As String

    ' اعتبارسنجی ورودی‌ها
    If db Is Nothing Then
        Err.Raise 91, "ExecuteWithRetry", "شیء پایگاه داده Nothing است"
    End If

    If IsNull(SQL) Or Len(Trim(SQL)) = 0 Then
        Err.Raise 5, "ExecuteWithRetry", "دستور SQL خالی است"
    End If

    ' اطمینان از حداقل یک تلاش
    If MaxAttempts < 1 Then MaxAttempts = 1

    For attempt = 1 To MaxAttempts
        On Error Resume Next
        recordsAffected = 0
        db.Execute SQL, Options
        recordsAffected = db.RecordsAffected

        If Err.Number = 0 Then
            ' اجرا موفق بود
            ExecuteWithRetry = recordsAffected
            On Error GoTo 0
            Exit Function
        End If

        ' ذخیره اطلاعات خطا
        savedErrNumber = Err.Number
        savedErrDescription = Err.Description
        savedErrSource = Err.Source
        On Error GoTo 0

        ' بررسی آیا خطا از نوع قفل گذرا است
        If IsTransientLockError(savedErrNumber) Then
            If attempt < MaxAttempts Then
                ' تاخیر نمایی: تاخیر پایه × شماره تلاح فعلی
                ' این باعث می‌شود هر بار بیشتر منتظر بمانیم
                Sleep RETRY_DELAY_MS * attempt

                ' پردازش رویدادهای معلق (مثلاً پاسخ به پیام‌های ویندوز)
                DoEvents

                ' تلاش مجدد در دور بعدی حلقه
                GoTo ContinueRetry
            End If
        End If

        ' اگر خطا گذرا نبود یا تمام تلاش‌ها مصرف شد
        Err.Raise savedErrNumber, savedErrSource, savedErrDescription

ContinueRetry:
    Next attempt

    ' این خط نباید رسید، اما برای ایمنی:
    Err.Raise savedErrNumber, savedErrSource, savedErrDescription
End Function
