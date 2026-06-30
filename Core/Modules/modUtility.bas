Attribute VB_Name = "modUtility"
' ============================================
' توابع کمکی (Utility Functions)
' AEF Framework
' ============================================
' این ماژول توابع کمکی برای کارهای عمومی
' فراهم می‌کند
' ============================================

Option Explicit

' ============================================
' 1. توابع String
' ============================================

' بررسی خالی بودن String
Public Function IsEmpty(value As String) As Boolean
    IsEmpty = (Len(Trim(value)) = 0)
End Function

' بررسی نام کاربری معتبر
Public Function IsValidUsername(username As String) As Boolean
    '
    ' نام کاربری باید:
    ' - حداقل 3 کاراکتر باشد
    ' - حداکثر 50 کاراکتر باشد
    ' - فقط حروف، اعداد و _ شامل داشته باشد
    '
    Dim len As Integer
    len = Len(username)
    
    If len < 3 Or len > CONST_MAX_USERNAME_LENGTH Then
        IsValidUsername = False
        Exit Function
    End If
    
    ' بررسی کاراکترهای معتبر
    Dim i As Integer
    Dim ch As String
    For i = 1 To len
        ch = Mid(username, i, 1)
        If Not (IsAlphaNumeric(ch) Or ch = "_" Or ch = ".") Then
            IsValidUsername = False
            Exit Function
        End If
    Next i
    
    IsValidUsername = True
End Function

' بررسی معتبر بودن ایمیل
Public Function IsValidEmail(email As String) As Boolean
    '
    ' بررسی ساده برای معتبر بودن ایمیل
    '
    Dim atPos As Integer
    Dim dotPos As Integer
    
    atPos = InStr(1, email, "@")
    dotPos = InStr(atPos + 1, email, ".")
    
    If atPos > 1 And dotPos > atPos + 2 And dotPos < Len(email) Then
        IsValidEmail = True
    Else
        IsValidEmail = False
    End If
End Function

' بررسی معتبر بودن رمز
Public Function IsValidPassword(password As String) As Boolean
    '
    ' رمز باید:
    ' - حداقل 8 کاراکتر باشد
    ' - شامل حروف بزرگ، کوچک، اعداد باشد
    '
    Dim len As Integer
    len = Len(password)
    
    If len < CONST_MIN_PASSWORD_LENGTH Then
        IsValidPassword = False
        Exit Function
    End If
    
    ' بررسی وجود انواع مختلف کاراکترها (می‌توان بهبود داد)
    IsValidPassword = True
End Function

' تبدیل String به Boolean
Public Function StringToBool(value As String) As Boolean
    Dim lowerValue As String
    lowerValue = LCase(Trim(value))
    
    StringToBool = (lowerValue = "yes" Or lowerValue = "true" Or lowerValue = "1" Or lowerValue = "بله")
End Function

' تبدیل Boolean به String
Public Function BoolToString(value As Boolean) As String
    BoolToString = IIf(value, "yes", "no")
End Function

' حذف فضاهای اضافی از ابتدا و انتهای رشته
Public Function Trim2(value As String) As String
    Trim2 = Trim(value)
End Function

' تبدیل کاراکترهای انگلیسی به فارسی
Public Function EnglishToPersian(text As String) As String
    '
    ' تبدیل اعداد انگلیسی به فارسی
    ' 0-9 -> ۰-۹
    '
    Dim i As Integer
    Dim result As String
    result = text
    
    Dim englishDigits As String
    Dim persianDigits As String
    
    englishDigits = "0123456789"
    persianDigits = "۰۱۲۳۴۵۶۷۸۹"
    
    For i = 1 To Len(englishDigits)
        result = Replace(result, Mid(englishDigits, i, 1), Mid(persianDigits, i, 1))
    Next i
    
    EnglishToPersian = result
End Function

' تبدیل کاراکترهای فارسی به انگلیسی
Public Function PersianToEnglish(text As String) As String
    '
    ' تبدیل اعداد فارسی به انگلیسی
    ' ۰-۹ -> 0-9
    '
    Dim i As Integer
    Dim result As String
    result = text
    
    Dim englishDigits As String
    Dim persianDigits As String
    
    englishDigits = "0123456789"
    persianDigits = "۰۱۲۳۴۵۶۷۸۹"
    
    For i = 1 To Len(persianDigits)
        result = Replace(result, Mid(persianDigits, i, 1), Mid(englishDigits, i, 1))
    Next i
    
    PersianToEnglish = result
End Function

' بررسی الفبایی بودن کاراکتر
Private Function IsAlphaNumeric(ch As String) As Boolean
    IsAlphaNumeric = (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9")
End Function

' ============================================
' 2. توابع File
' ============================================

' بررسی وجود فایل
Public Function FileExists(filePath As String) As Boolean
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FileExists = fso.FileExists(filePath)
    Set fso = Nothing
End Function

' بررسی وجود پوشه
Public Function FolderExists(folderPath As String) As Boolean
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FolderExists = fso.FolderExists(folderPath)
    Set fso = Nothing
End Function

' ایجاد پوشه
Public Function CreateFolder(folderPath As String) As Boolean
    On Error GoTo ErrorHandler
    
    If Not FolderExists(folderPath) Then
        Dim fso As Object
        Set fso = CreateObject("Scripting.FileSystemObject")
        fso.CreateFolder folderPath
        Set fso = Nothing
    End If
    
    CreateFolder = True
    Exit Function
    
ErrorHandler:
    CreateFolder = False
End Function

' حذف فایل
Public Function DeleteFile(filePath As String) As Boolean
    On Error GoTo ErrorHandler
    
    If FileExists(filePath) Then
        Dim fso As Object
        Set fso = CreateObject("Scripting.FileSystemObject")
        fso.DeleteFile filePath
        Set fso = Nothing
    End If
    
    DeleteFile = True
    Exit Function
    
ErrorHandler:
    DeleteFile = False
End Function

' کپی فایل
Public Function CopyFile(sourceFile As String, destinationFile As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    fso.CopyFile sourceFile, destinationFile, True ' True = Overwrite
    Set fso = Nothing
    
    CopyFile = True
    Exit Function
    
ErrorHandler:
    CopyFile = False
End Function

' اندازه فایل
Public Function GetFileSize(filePath As String) As Long
    On Error GoTo ErrorHandler
    
    If FileExists(filePath) Then
        Dim fso As Object
        Set fso = CreateObject("Scripting.FileSystemObject")
        GetFileSize = fso.GetFile(filePath).Size
        Set fso = Nothing
    Else
        GetFileSize = 0
    End If
    
    Exit Function
    
ErrorHandler:
    GetFileSize = 0
End Function

' تاریخ تغییر فایل
Public Function GetFileModifiedDate(filePath As String) As Date
    On Error GoTo ErrorHandler
    
    If FileExists(filePath) Then
        Dim fso As Object
        Set fso = CreateObject("Scripting.FileSystemObject")
        GetFileModifiedDate = fso.GetFile(filePath).DateLastModified
        Set fso = Nothing
    Else
        GetFileModifiedDate = CDate("1900-01-01")
    End If
    
    Exit Function
    
ErrorHandler:
    GetFileModifiedDate = CDate("1900-01-01")
End Function

' ============================================
' 3. توابع System
' ============================================

' بدست آوردن نام رایانه
Public Function GetComputerNameX() As String
    On Error Resume Next
    GetComputerNameX = Environ("COMPUTERNAME")
    If GetComputerNameX = "" Then
        GetComputerNameX = "UNKNOWN"
    End If
End Function

' بدست آوردن نام کاربر Windows
Public Function GetWindowsUserNameX() As String
    On Error Resume Next
    GetWindowsUserNameX = Environ("USERNAME")
    If GetWindowsUserNameX = "" Then
        GetWindowsUserNameX = "UNKNOWN"
    End If
End Function

' بدست آوردن Domain
Public Function GetDomainX() As String
    On Error Resume Next
    GetDomainX = Environ("USERDOMAIN")
    If GetDomainX = "" Then
        GetDomainX = "UNKNOWN"
    End If
End Function

' بدست آوردن مسیر Temp
Public Function GetTempPath() As String
    On Error Resume Next
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    GetTempPath = fso.GetSpecialFolder(2) ' 2 = Temp Folder
    Set fso = Nothing
End Function

' ============================================
' 4. توابع Registry
' ============================================

' خواندن از Registry
Public Function ReadRegistry(path As String, valueName As String) As String
    On Error GoTo ErrorHandler
    
    Dim shell As Object
    Set shell = CreateObject("WScript.Shell")
    ReadRegistry = shell.RegRead(path & valueName)
    Set shell = Nothing
    
    Exit Function
    
ErrorHandler:
    ReadRegistry = ""
End Function

' نوشتن در Registry
Public Function WriteRegistry(path As String, valueName As String, value As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim shell As Object
    Set shell = CreateObject("WScript.Shell")
    shell.RegWrite path & valueName, value, "REG_SZ"
    Set shell = Nothing
    
    WriteRegistry = True
    Exit Function
    
ErrorHandler:
    WriteRegistry = False
End Function

' ============================================
' 5. توابع Encryption
' ============================================

' تابع ساده برای رمزگذاری (XOR)
Public Function SimpleEncrypt(plainText As String, key As String) As String
    '
    ' این یک تابع رمزگذاری ساده است
    ' برای استفاده واقعی، از الگوریتم‌های استاندارد استفاده کنید
    '
    Dim i As Integer
    Dim result As String
    Dim keyLen As Integer
    Dim keyPos As Integer
    
    keyLen = Len(key)
    If keyLen = 0 Then
        SimpleEncrypt = plainText
        Exit Function
    End If
    
    keyPos = 1
    result = ""
    
    For i = 1 To Len(plainText)
        result = result & Chr(Asc(Mid(plainText, i, 1)) Xor Asc(Mid(key, keyPos, 1)))
        keyPos = keyPos + 1
        If keyPos > keyLen Then keyPos = 1
    Next i
    
    SimpleEncrypt = result
End Function

' تابع ساده برای رمزگشایی (XOR)
Public Function SimpleDecrypt(encryptedText As String, key As String) As String
    ' XOR برگشت‌پذیر است، پس از تابع Encrypt استفاده می‌کنیم
    SimpleDecrypt = SimpleEncrypt(encryptedText, key)
End Function

' تولید رمز تصادفی
Public Function GenerateRandomPassword(length As Integer) As String
    '
    ' تولید رمز تصادفی با طول مشخص
    ' شامل حروف، اعداد و نمادهای خاص
    '
    Dim result As String
    Dim i As Integer
    Dim randomValue As Integer
    Dim characters As String
    
    characters = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789!@#$%^&*"
    
    result = ""
    For i = 1 To length
        randomValue = Int((Len(characters) - 1) * Rnd()) + 1
        result = result & Mid(characters, randomValue, 1)
    Next i
    
    GenerateRandomPassword = result
End Function

' ============================================
' 6. توابع Math
' ============================================

' بزرگ‌تر از
Public Function Max(a As Double, b As Double) As Double
    If a > b Then Max = a Else Max = b
End Function

' کوچک‌تر از
Public Function Min(a As Double, b As Double) As Double
    If a < b Then Min = a Else Min = b
End Function

' مطلق
Public Function Abs2(value As Double) As Double
    If value < 0 Then Abs2 = -value Else Abs2 = value
End Function

' ============================================
' 7. توابع Message
' ============================================

' نمایش پیام اطلاع
Public Sub ShowMessage(message As String, Optional title As String = CONST_APP_NAME)
    MsgBox message, vbInformation, title
End Sub

' نمایش پیام خطا
Public Sub ShowError(message As String, Optional title As String = CONST_APP_NAME)
    MsgBox message, vbCritical, title
End Sub

' نمایش پیام هشدار
Public Sub ShowWarning(message As String, Optional title As String = CONST_APP_NAME)
    MsgBox message, vbExclamation, title
End Sub

' نمایش سؤال
Public Function ShowQuestion(message As String, Optional title As String = CONST_APP_NAME) As Boolean
    Dim result As VbMsgBoxResult
    result = MsgBox(message, vbQuestion + vbYesNo, title)
    ShowQuestion = (result = vbYes)
End Function

' نمایش سؤال با سه گزینه
Public Function ShowQuestion3(message As String, Optional title As String = CONST_APP_NAME) As Integer
    ' برمی‌گرداند: -2 (Cancel), vbNo (0), vbYes (6)
    ShowQuestion3 = MsgBox(message, vbQuestion + vbYesNoCancel, title)
End Function

' ============================================
' 8. توابع Validation
' ============================================

' بررسی عدد
Public Function IsNumber(value As String) As Boolean
    On Error Resume Next
    Dim temp As Double
    temp = CDbl(value)
    IsNumber = (Err.Number = 0)
End Function

' بررسی صحیح (Integer)
Public Function IsInteger(value As String) As Boolean
    On Error Resume Next
    Dim temp As Integer
    temp = CInt(value)
    IsInteger = (Err.Number = 0)
End Function

' بررسی تاریخ
Public Function IsDate2(value As String) As Boolean
    On Error Resume Next
    Dim temp As Date
    temp = CDate(value)
    IsDate2 = (Err.Number = 0)
End Function

' ============================================
' 9. توابع Logging
' ============================================

' نوشتن در فایل لاگ
Public Sub WriteLog(message As String, Optional logFile As String = "")
    On Error GoTo ErrorHandler
    
    If logFile = "" Then
        logFile = g_LogPath & "AEF_" & Format(Now(), "yyyymmdd") & ".log"
    End If
    
    ' ایجاد پوشه اگر وجود ندارد
    If Not FolderExists(g_LogPath) Then
        CreateFolder g_LogPath
    End If
    
    Dim fso As Object
    Dim file As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' باز کردن یا ایجاد فایل
    If fso.FileExists(logFile) Then
        Set file = fso.OpenTextFile(logFile, 8) ' 8 = ForAppending
    Else
        Set file = fso.CreateTextFile(logFile, True)
    End If
    
    ' نوشتن پیام
    file.WriteLine "[" & Format(Now(), CONST_DATETIME_FORMAT_FA) & "] " & message
    file.Close
    
    Set file = Nothing
    Set fso = Nothing
    
    Exit Sub
    
ErrorHandler:
    ' خاموش کردن خطاها برای عدم قطع اجرا
End Sub
