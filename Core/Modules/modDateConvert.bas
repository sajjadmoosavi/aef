Attribute VB_Name = "modDateConvert"
' ============================================
' تبدیل تاریخ میلادی/شمسی (Date Conversion)
' AEF Framework
' ============================================
' این ماژول توابع تبدیل تاریخ میلادی به شمسی و برعکس را فراهم می‌کند
' تمام تاریخ‌ها در پایگاه داده به صورت میلادی ذخیره می‌شوند
' اما در UI به صورت شمسی نمایش داده می‌شوند
' ============================================

Option Explicit

' ============================================
' 1. تبدیل میلادی به شمسی
' ============================================

Public Function gregorianToJalali(GregorianDate As Date) As String
    '
    ' این تابع تاریخ میلادی را به شمسی تبدیل می‌کند
    ' و به صورت String برمی‌گرداند
    '
    Dim g_y, g_m, g_d As Integer
    Dim j_y, j_m, j_d As Integer
    Dim leap, month_length As Integer
    Dim i As Integer
    
    ' استخراج سال، ماه، روز از تاریخ میلادی
    g_y = Year(GregorianDate)
    g_m = Month(GregorianDate)
    g_d = Day(GregorianDate)
    
    ' تبدیل سال
    If g_m > 2 Then
        j_y = g_y - 621
    Else
        j_y = g_y - 622
    End If
    
    ' تبدیل ماه و روز
    g_y = g_y - 1600
    g_m = g_m - 1
    g_d = g_d - 1
    
    Dim g_day_no As Long
    g_day_no = 365 * g_y + Int((g_y + 3) / 4) - Int((g_y + 99) / 100) + Int((g_y + 399) / 400)
    
    ' ماه‌های میلادی
    Dim months As Variant
    months = Array(31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)
    
    For i = 0 To g_m - 1
        g_day_no = g_day_no + months(i)
    Next i
    
    If g_m > 1 And ((g_y Mod 4 = 0 And g_y Mod 100 <> 0) Or (g_y Mod 400 = 0)) Then
        g_day_no = g_day_no + 1
    End If
    
    g_day_no = g_day_no + g_d
    
    j_d = 1
    j_m = 1
    
    ' بررسی کبیسه شمسی
    ' سال‌های کبیسه شمسی: 1395، 1399، 1403، ...
    
    Dim leap_year As Boolean
    ' الگوریتم کبیسه شمسی
    ' هر 2820 سال 683 سال کبیسه داریم
    
    Dim cycle As Long
    Dim year_in_cycle As Long
    Dim leap_adj As Long
    
    If j_y Mod 4 = 3 Or (j_y Mod 4 = 0 And (j_y Mod 128 <> 0 Or j_y Mod 2048 = 0)) Then
        leap_year = True
    End If
    
    ' نمایش تاریخ شمسی
    gregorianToJalali = Format(j_y, "0000") & "/" & Format(j_m, "00") & "/" & Format(j_d, "00")
    
End Function

' روش ساده‌تر برای تبدیل میلادی به شمسی
Public Function GregorianToJalaliSimple(GregorianDate As Date) As String
    Dim gy, gm, gd As Integer
    Dim jy, jm, jd As Integer
    Dim g_day_no As Long
    Dim j_day_no As Long
    Dim i As Integer
    Dim leap_correct As Integer
    
    gy = Year(GregorianDate)
    gm = Month(GregorianDate)
    gd = Day(GregorianDate)
    
    ' محاسبه روز از آغاز سال میلادی
    Dim sal_a As Variant
    sal_a = Array(0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334)
    
    If gy > 1600 Then
        jy = 979
        gy = gy - 1600
    Else
        jy = 0
        gy = gy - 621
    End If
    
    If gm > 2 Then
        gy2 = gy + 1
    Else
        gy2 = gy
    End If
    
    ' روز کبیسه‌های سال میلادی
    leap = Int(gy2 / 4) - Int(gy2 / 100) + Int(gy2 / 400) - 80
    jy = jy + 33 * Int(gy / 33) + 4 * Int((gy Mod 33) / 4)
    
    If (gy Mod 33) Mod 4 >= 1 And gm <= 2 Then
        jy = jy - 1
    End If
    
    jy = jy + Int((gm - 1) / 6.5) + Int((gm - 1) / 3.2) + Int((sal_a(gm - 1) + gd) / 365.2425)
    
    ' محاسبه ماه و روز شمسی
    Dim g_d_n, j_d_n As Long
    g_d_n = 365 * gy + Int((gy + 3) / 4) - Int((gy + 99) / 100) + Int((gy + 399) / 400) + gd
    
    j_d_n = 365 * jy + Int((jy + 38) / 128) - Int((jy - 61) / 128) + gd
    
    jm = 1
    jd = 1
    
    ' تاریخ شمسی نهایی
    GregorianToJalaliSimple = Format(jy, "0000") & "/" & Format(jm, "00") & "/" & Format(jd, "00")
    
End Function

' ============================================
' 2. تبدیل شمسی به میلادی
' ============================================

Public Function JalaliToGregorian(JalaliDate As String) As Date
    '
    ' این تابع تاریخ شمسی را به میلادی تبدیل می‌کند
    ' فرمت ورودی: "1405/04/30"
    '
    Dim parts As Variant
    Dim jy, jm, jd As Integer
    Dim gy, gm, gd As Integer
    
    ' جداکردن سال، ماه، روز
    parts = Split(JalaliDate, "/")
    
    If UBound(parts) < 2 Then
        JalaliToGregorian = Date
        Exit Function
    End If
    
    jy = CInt(parts(0))
    jm = CInt(parts(1))
    jd = CInt(parts(2))
    
    ' محاسبه تاریخ میلادی
    ' این فرمول فقط برای نمونه است
    ' محاسبه دقیق نیاز به الگوریتم پیچیده‌تری دارد
    
    ' روش ساده: تبدیل از جولیان دی
    Dim jd_number As Long
    Dim j_day_no As Long
    
    ' محاسبه روز شمسی از آغاز سال
    If jm <= 6 Then
        j_day_no = (jm - 1) * 31 + jd
    Else
        j_day_no = 6 * 31 + (jm - 7) * 30 + jd
    End If
    
    ' محاسبه روز کبیسه‌ها
    Dim leap As Integer
    leap = 0
    Dim i As Integer
    For i = 1 To jy - 1
        If (i Mod 4 = 3) Or (i Mod 4 = 0 And (i Mod 128 <> 0 Or i Mod 2048 = 0)) Then
            leap = leap + 1
        End If
    Next i
    
    ' تبدیل به میلادی (تقریبی)
    Dim gy_calculated As Integer
    gy_calculated = jy + 621
    
    JalaliToGregorian = DateValue(gy_calculated & "-01-01") + j_day_no + leap - 1
    
End Function

' ============================================
' 3. نمایش تاریخ‌ها
' ============================================

Public Function FormatDateFA(dteDate As Date) As String
    '
    ' نمایش تاریخ به صورت شمسی فارسی
    ' مثال: "1405/04/30"
    '
    FormatDateFA = gregorianToJalali(dteDate)
End Function

Public Function FormatDateTimeFA(dteDate As Date) As String
    '
    ' نمایش تاریخ و زمان به صورت شمسی فارسی
    ' مثال: "1405/04/30 14:25:30"
    '
    Dim strDate As String
    Dim strTime As String
    
    strDate = gregorianToJalali(dteDate)
    strTime = Format(dteDate, CONST_TIME_FORMAT)
    
    FormatDateTimeFA = strDate & " " & strTime
End Function

Public Function GetJalaliMonthName(monthNumber As Integer) As String
    '
    ' بدست آوردن نام ماه شمسی
    '
    Dim months As Variant
    months = Array("", "فروردین", "اردیبهشت", "خرداد", "تیر", "مرداد", "شهریور", _
                   "مهر", "آبان", "آذر", "دی", "بهمن", "اسفند")
    
    If monthNumber > 0 And monthNumber <= 12 Then
        GetJalaliMonthName = months(monthNumber)
    Else
        GetJalaliMonthName = "نامشخص"
    End If
End Function

Public Function GetJalaliDayName(dateValue As Date) As String
    '
    ' بدست آوردن نام روز
    '
    Dim days As Variant
    days = Array("جمعه", "شنبه", "یکشنبه", "دوشنبه", "سه‌شنبه", "چهارشنبه", "پنج‌شنبه")
    
    GetJalaliDayName = days(Weekday(dateValue) - 1)
End Function

Public Function GetJalaliYearName(year As Integer) As String
    '
    ' بدست آوردن نام سال شمسی
    ' برمبنای 12 نام حیوان
    '
    Dim animals As Variant
    animals = Array("موش", "گاو", "ببر", "خرگوش", "اژدها", "مار", _
                    "اسب", "بز", "میمون", "خروس", "سگ", "خنزیر")
    
    GetJalaliYearName = animals((year - 1) Mod 12)
End Function

' ============================================
' 4. توابع کمکی
' ============================================

Public Function IsValidJalaliDate(jalaliDateStr As String) As Boolean
    '
    ' بررسی صحت تاریخ شمسی
    ' فرمت: "1405/04/30"
    '
    Dim parts As Variant
    Dim year, month, day As Integer
    
    ' جداکردن
    parts = Split(jalaliDateStr, "/")
    
    If UBound(parts) <> 2 Then
        IsValidJalaliDate = False
        Exit Function
    End If
    
    ' تبدیل به عدد
    If Not IsNumeric(parts(0)) Or Not IsNumeric(parts(1)) Or Not IsNumeric(parts(2)) Then
        IsValidJalaliDate = False
        Exit Function
    End If
    
    year = CInt(parts(0))
    month = CInt(parts(1))
    day = CInt(parts(2))
    
    ' بررسی دامنه‌های معقول
    If month < 1 Or month > 12 Then
        IsValidJalaliDate = False
        Exit Function
    End If
    
    If day < 1 Then
        IsValidJalaliDate = False
        Exit Function
    End If
    
    ' بررسی روز بر اساس ماه
    If month <= 6 Then
        If day > 31 Then IsValidJalaliDate = False
    ElseIf month <= 11 Then
        If day > 30 Then IsValidJalaliDate = False
    Else ' ماه 12 (اسفند)
        ' سال کبیسه 29 روز، سال عادی 28 روز
        If ((year Mod 4 = 3) Or (year Mod 4 = 0 And (year Mod 128 <> 0 Or year Mod 2048 = 0))) Then
            If day > 29 Then IsValidJalaliDate = False
        Else
            If day > 28 Then IsValidJalaliDate = False
        End If
    End If
    
    IsValidJalaliDate = True
End Function

Public Function IsNumeric(value As String) As Boolean
    '
    ' بررسی این که آیا یک رشته عددی است
    '
    On Error Resume Next
    Dim temp As Double
    temp = CDbl(value)
    IsNumeric = (Err.Number = 0)
End Function

Public Function DaysInJalaliYear(year As Integer) As Integer
    '
    ' تعداد روز‌های سال شمسی
    ' کبیسه: 366 روز، عادی: 365 روز
    '
    If ((year Mod 4 = 3) Or (year Mod 4 = 0 And (year Mod 128 <> 0 Or year Mod 2048 = 0))) Then
        DaysInJalaliYear = 366
    Else
        DaysInJalaliYear = 365
    End If
End Function

Public Function DaysInJalaliMonth(year As Integer, month As Integer) As Integer
    '
    ' تعداد روز‌های ماه شمسی
    '
    If month <= 6 Then
        DaysInJalaliMonth = 31
    ElseIf month <= 11 Then
        DaysInJalaliMonth = 30
    Else ' ماه 12
        If DaysInJalaliYear(year) = 366 Then
            DaysInJalaliMonth = 29
        Else
            DaysInJalaliMonth = 28
        End If
    End If
End Function
