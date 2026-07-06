Attribute VB_Name = "modPersianDate"
Option Compare Database
Option Explicit

'=============================================================================
' modPersianDate
' ماژول تبدیل تاریخ میلادی به شمسی (جلالی) برای Microsoft Access
'=============================================================================
'
' قوانین مهم:
'   • تمام تاریخ‌های ذخیره‌شده در جداول میلادی هستند.
'     این ماژول فقط برای نمایش استفاده می‌شود.
'
'   • توابع Now() و Date() به دلیل وابستگی به نوع تقویم ویندوز ناامن هستند.
'     به جای آن‌ها از GregorianNow() و GregorianToday() استفاده کنید
'     که مستقیماً از API ویندوز زمان را دریافت می‌کنند.
'
'   • الگوریتم استفاده شده: jdf با چرخه ۳۳ ساله
'     برای صدها سال دقیق است.
'
'=============================================================================

'--- تعریف نوع SYSTEMTIME برای دریافت زمان سیستم -------------------------
Private Type SYSTEMTIME
    wYear         As Integer
    wMonth        As Integer
    wDayOfWeek    As Integer
    wDay          As Integer
    wHour         As Integer
    wMinute       As Integer
    wSecond       As Integer
    wMilliseconds As Integer
End Type

'--- تعریف API برای ۳۲/۶۴ بیت ---------------------------------------------
#If VBA7 Then
    Private Declare PtrSafe Sub GetLocalTime Lib "kernel32" (lpSystemTime As SYSTEMTIME)
#Else
    Private Declare Sub GetLocalTime Lib "kernel32" (lpSystemTime As SYSTEMTIME)
#End If

'--- آرایه ثابت نام ماه‌های شمسی -------------------------------------------
Private Const PERSIAN_MONTHS As String = _
    "فروردین,اردیبهشت,خرداد,تیر,مرداد,شهریور,مهر,آبان,آذر,دی,بهمن,اسفند"

'=============================================================================
' GregorianNow
' بازگرداندن تاریخ و زمان میلادی فعلی با استفاده از API ویندوز
' این تابع مستقل از نوع تقویم ویندوز است و همیشه میلادی برمی‌گرداند
'=============================================================================
Public Function GregorianNow() As Date
    Dim st As SYSTEMTIME
    GetLocalTime st
    GregorianNow = DateSerial(st.wYear, st.wMonth, st.wDay) + _
                    TimeSerial(st.wHour, st.wMinute, st.wSecond)
End Function

'=============================================================================
' GregorianToday
' بازگرداندن تاریخ میلادی امروز (بدون ساعت) با استفاده از API ویندوز
'=============================================================================
Public Function GregorianToday() As Date
    Dim st As SYSTEMTIME
    GetLocalTime st
    GregorianToday = DateSerial(st.wYear, st.wMonth, st.wDay)
End Function

'=============================================================================
' CheckCalendarHealth
' بررسی سلامت تقویم ویندوز: مقایسه GregorianNow با Now()
' اگر اختلاف بیش از یک روز باشد، نوع تقویم ویندوز احتمالاً شمسی است
'=============================================================================
Public Function CheckCalendarHealth() As Boolean
    Dim diffDays As Long
    diffDays = Abs(DateDiff("d", GregorianNow(), Now()))
    If diffDays > 1 Then
        ' نوع تقویم ویندوز شمسی است — توابع Now() و Date() ناامن هستند
        CheckCalendarHealth = False
    Else
        CheckCalendarHealth = True
    End If
End Function

'=============================================================================
' IntDiv
' تقسیم صحیح (کف)
'=============================================================================
Private Function IntDiv(ByVal a As Long, ByVal b As Long) As Long
    IntDiv = a \ b
    If (a Mod b) <> 0 And ((a Xor b) < 0) Then
        IntDiv = IntDiv - 1
    End If
End Function

'=============================================================================
' GregorianToJalali
' تبدیل تاریخ میلادی به شمسی (الگوریتم jdf چرخه ۳۳ ساله)
' ورودی: سال، ماه، روز میلادی
' خروجی: رشته تاریخ شمسی در قالب YYYY/MM/DD
'=============================================================================
Public Function GregorianToJalali(ByVal gy As Long, ByVal gm As Long, _
                                   ByVal gd As Long) As String
    Dim g_d_m As Variant
    Dim jy As Long, jm As Long, jd As Long
    Dim gy2 As Long, days As Long
    Dim jy2 As Long, i As Long

    g_d_m = Array(0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 335)

    gy2 = IIf(gm > 2, gy + 1, gy)
    days = 355666 + (365 * gy) + IntDiv(gy2 + 3, 4) _
            - IntDiv(gy2 + 99, 100) + IntDiv(gy2 + 399, 400) _
            + gd + g_d_m(gm - 1)
    jy = -1595 + (33 * IntDiv(days, 12053))
    days = days Mod 12053
    jy = jy + (4 * IntDiv(days, 1461))
    days = days Mod 1461

    If days > 365 Then
        jy = jy + IntDiv(days - 1, 365)
        days = (days - 1) Mod 365
    End If

    If days < 186 Then
        jm = 1 + IntDiv(days, 31)
        jd = 1 + (days Mod 31)
    Else
        jm = 7 + IntDiv(days - 186, 30)
        jd = 1 + ((days - 186) Mod 30)
    End If

    GregorianToJalali = CStr(jy) & "/" & _
                         Right("0" & CStr(jm), 2) & "/" & _
                         Right("0" & CStr(jd), 2)
End Function

'=============================================================================
' JalaliToGregorian
' تبدیل تاریخ شمسی به میلادی (الگوریتم jdf چرخه ۳۳ ساله)
' ورودی: سال، ماه، روز شمسی
' خروجی: تاریخ میلادی (Date)
'=============================================================================
Public Function JalaliToGregorian(ByVal jy As Long, ByVal jm As Long, _
                                   ByVal jd As Long) As Date
    Dim gy As Long, gm As Long, gd As Long
    Dim jy2 As Long, i As Long
    Dim days As Long
    Dim g_d_m As Variant

    g_d_m = Array(0, 31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)

    jy2 = jy + 1595
    days = -355668 + (365 * jy2) + (IntDiv(jy2, 33) * 8) _
            + IntDiv(((jy2 Mod 33) + 3), 4) + jd _
            + ((jm - 1) * 31) - IntDiv((jm - 1), 7)
    gy = 400 * IntDiv(days, 146097)
    days = days Mod 146097

    If days > 36524 Then
        gy = gy + 100 * IntDiv(days - 1, 36524)
        days = (days - 1) Mod 36524
        If days >= 365 Then days = days - 1
    End If

    gy = gy + (4 * IntDiv(days, 1461))
    days = days Mod 1461

    If days > 365 Then
        gy = gy + IntDiv(days - 1, 365)
        days = (days - 1) Mod 365
    End If

    gm = 0
    gd = 0
    For i = 0 To 11
        If days < (g_d_m(i) + IIf(i = 2 And IsLeapYear(gy), 1, 0)) Then
            gm = i + 1
            gd = days + 1 - g_d_m(i - 1)
            Exit For
        End If
    Next i

    ' اصلاح روز برای ماه‌های بعد از فوریه در سال کبیسه
    If gm = 0 Then
        gm = 12
        gd = days - 334
    End If

    ' محاسبه مجدد صحیح gm و gd
    Dim tempDays As Long
    tempDays = days
    gm = 1
    gd = 1

    ' محاسبه مستقیم ماه و روز
    Dim gDayOfYear As Long
    gDayOfYear = days + 1

    For i = 0 To 11
        Dim monthLen As Long
        monthLen = g_d_m(i + 1)
        If i + 1 = 2 And IsLeapYear(gy) Then monthLen = 29
        If gDayOfYear <= monthLen Then
            gm = i + 1
            gd = gDayOfYear
            Exit For
        End If
        gDayOfYear = gDayOfYear - monthLen
    Next i

    JalaliToGregorian = DateSerial(gy, gm, gd)
End Function

'=============================================================================
' IsLeapYear (کمکی)
' بررسی کبیسه بودن سال میلادی
'=============================================================================
Private Function IsLeapYear(ByVal year As Long) As Boolean
    IsLeapYear = ((year Mod 4 = 0) And (year Mod 100 <> 0)) Or (year Mod 400 = 0)
End Function

'=============================================================================
' ToShamsi
' تبدیل تاریخ میلادی (Date) به رشته شمسی در قالب YYYY/MM/DD
'=============================================================================
Public Function ToShamsi(ByVal dt As Date) As String
    If IsNull(dt) Or dt = 0 Then
        ToShamsi = Null
        Exit Function
    End If
    ToShamsi = GregorianToJalali(Year(dt), Month(dt), Day(dt))
End Function

'=============================================================================
' ToShamsiLong
' تبدیل تاریخ میلادی (Date) به رشته شمسی طولانی با نام ماه
' مثال: ۱۴۰۵/۱۰/۱۴ دی
'=============================================================================
Public Function ToShamsiLong(ByVal dt As Date) As Variant
    Dim shamsiDate As String
    Dim parts() As String
    Dim jYear As Long, jMonth As Long, jDay As Long
    Dim monthNames() As String

    If IsNull(dt) Or dt = 0 Then
        ToShamsiLong = Null
        Exit Function
    End If

    shamsiDate = GregorianToJalali(Year(dt), Month(dt), Day(dt))
    parts = Split(shamsiDate, "/")
    jYear = CLng(parts(0))
    jMonth = CLng(parts(1))
    jDay = CLng(parts(2))

    monthNames = Split(PERSIAN_MONTHS, ",")
    ToShamsiLong = jYear & "/" & jMonth & "/" & jDay & " " & monthNames(jMonth - 1)
End Function

'=============================================================================
' TodayShamsi
' بازگرداندن تاریخ شمسی امروز در قالب YYYY/MM/DD
'=============================================================================
Public Function TodayShamsi() As String
    Dim st As SYSTEMTIME
    GetLocalTime st
    TodayShamsi = GregorianToJalali(st.wYear, st.wMonth, st.wDay)
End Function

'=============================================================================
' ShamsiStringToGregorian
' تبدیل رشته تاریخ شمسی (YYYY/MM/DD) به تاریخ میلادی
' اعتبارسنجی: سال ۱۳۰۰-۱۵۰۰، ماه ۱-۱۲، روز ۱-۳۱
' در صورت خطا Err.raise صادر می‌کند
'=============================================================================
Public Function ShamsiStringToGregorian(ByVal shamsiStr As String) As Date
    Dim parts() As String
    Dim jYear As Long, jMonth As Long, jDay As Long

    If IsNull(shamsiStr) Or Len(Trim(shamsiStr)) = 0 Then
        Err.Raise 13, "ShamsiStringToGregorian", "مقدار تاریخ شمسی خالی است"
    End If

    parts = Split(Trim(shamsiStr), "/")
    If UBound(parts) - LBound(parts) <> 2 Then
        Err.Raise 13, "ShamsiStringToGregorian", _
                      "فرمت تاریخ شمسی نامعتبر است. فرمت صحیح: YYYY/MM/DD"
    End If

    If Not IsNumeric(parts(0)) Or Not IsNumeric(parts(1)) Or Not IsNumeric(parts(2)) Then
        Err.Raise 13, "ShamsiStringToGregorian", _
                      "مقادیر سال، ماه و روز باید عددی باشند"
    End If

    jYear = CLng(parts(0))
    jMonth = CLng(parts(1))
    jDay = CLng(parts(2))

    ' اعتبارسنجی محدوده
    If jYear < 1300 Or jYear > 1500 Then
        Err.Raise 13, "ShamsiStringToGregorian", _
                      "سال شمسی باید بین ۱۳۰۰ تا ۱۵۰۰ باشد"
    End If
    If jMonth < 1 Or jMonth > 12 Then
        Err.Raise 13, "ShamsiStringToGregorian", _
                      "ماه شمسی باید بین ۱ تا ۱۲ باشد"
    End If
    If jDay < 1 Or jDay > 31 Then
        Err.Raise 13, "ShamsiStringToGregorian", _
                      "روز شمسی باید بین ۱ تا ۳۱ باشد"
    End If

    ShamsiStringToGregorian = JalaliToGregorian(jYear, jMonth, jDay)
End Function

'=============================================================================
' TryParseShamsiDate
' تجزیه و اعتبارسنجی تاریخ شمسی بدون بروز خطا
' ورودی: رشته تاریخ شمسی (YYYY/MM/DD)
' خروجی: True اگر تاریخ معتبر باشد، در غیر این صورت False
' پارامترهای خروجی: outYear, outMonth, outDay
' محدوده اعتبار: سال ۱۳۰۰-۱۵۰۰، ماه ۱-۱۲، روز ۱-۳۱
'=============================================================================
Public Function TryParseShamsiDate(ByVal shamsiStr As String, _
                                   ByRef outYear As Long, _
                                   ByRef outMonth As Long, _
                                   ByRef outDay As Long) As Boolean
    Dim parts() As String

    ' مقداردهی اولیه خروجی‌ها
    outYear = 0
    outMonth = 0
    outDay = 0
    TryParseShamsiDate = False

    ' بررسی خالی بودن
    If IsNull(shamsiStr) Or Len(Trim(shamsiStr)) = 0 Then Exit Function

    ' بررسی فرمت
    parts = Split(Trim(shamsiStr), "/")
    If UBound(parts) - LBound(parts) <> 2 Then Exit Function

    ' بررسی عددی بودن
    If Not IsNumeric(parts(0)) Or Not IsNumeric(parts(1)) Or Not IsNumeric(parts(2)) Then
        Exit Function
    End If

    outYear = CLng(parts(0))
    outMonth = CLng(parts(1))
    outDay = CLng(parts(2))

    ' اعتبارسنجی سال: ۱۳۰۰-۱۵۰۰
    If outYear < 1300 Or outYear > 1500 Then Exit Function

    ' اعتبارسنجی ماه: ۱-۱۲
    If outMonth < 1 Or outMonth > 12 Then Exit Function

    ' اعتبارسنجی روز: ۱-۳۱
    If outDay < 1 Or outDay > 31 Then Exit Function

    TryParseShamsiDate = True
End Function

'=============================================================================
' SafeShamsiToGregorian
' تبدیل امن تاریخ شمسی به میلادی برای واردات انبوه
' هرگز خطا بروز نمی‌کند — در صورت شکست Null برمی‌گرداند
' مناسب برای استفاده در پرس‌وجوها و حلقه‌های واردات داده
'=============================================================================
Public Function SafeShamsiToGregorian(ByVal shamsiStr As Variant) As Variant
    Dim parts() As String
    Dim jYear As Long, jMonth As Long, jDay As Long

    On Error GoTo Fail

    ' بررسی Null یا خالی
    If IsNull(shamsiStr) Then
        SafeShamsiToGregorian = Null
        Exit Function
    End If

    If Len(Trim(CStr(shamsiStr))) = 0 Then
        SafeShamsiToGregorian = Null
        Exit Function
    End If

    ' تجزیه رشته
    parts = Split(Trim(CStr(shamsiStr)), "/")
    If UBound(parts) - LBound(parts) <> 2 Then GoTo Fail

    If Not IsNumeric(parts(0)) Or Not IsNumeric(parts(1)) Or Not IsNumeric(parts(2)) Then
        GoTo Fail
    End If

    jYear = CLng(parts(0))
    jMonth = CLng(parts(1))
    jDay = CLng(parts(2))

    ' اعتبارسنجی محدوده
    If jYear < 1300 Or jYear > 1500 Then GoTo Fail
    If jMonth < 1 Or jMonth > 12 Then GoTo Fail
    If jDay < 1 Or jDay > 31 Then GoTo Fail

    SafeShamsiToGregorian = JalaliToGregorian(jYear, jMonth, jDay)
    Exit Function

Fail:
    SafeShamsiToGregorian = Null
End Function
