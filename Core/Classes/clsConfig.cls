VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsConfig"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

' ============================================
' کلاس مدیریت تنظیمات (Config Manager)
' AEF Framework - Phase 02
' ============================================
' این کلاس تنظیمات سیستم را از فایل Config.ini می‌خواند و مدیریت می‌کند
' ============================================

Option Explicit

Inherits clsBase

' متغیرهای خصوصی
Private m_configPath As String
Private m_configData As Object ' Dictionary
Private m_isDirty As Boolean

' ============================================
' Properties
' ============================================

Public Property Get ConfigPath() As String
    ConfigPath = m_configPath
End Property

Public Property Let ConfigPath(value As String)
    m_configPath = value
End Property

Public Property Get IsDirty() As Boolean
    IsDirty = m_isDirty
End Property

' ============================================
' Initialization
' ============================================

Private Sub Class_Initialize()
    ' فراخوانی Class_Initialize کلاس پایه
    MyBase.Class_Initialize
    
    ' تنظیم Config Path
    m_configPath = Application.CurrentProject.Path & "\\"
    
    ' ایجاد Dictionary برای ذخیره‌سازی داده‌ها
    Set m_configData = CreateObject("Scripting.Dictionary")
    
    m_isDirty = False
    
    DebugPrint "clsConfig Initialized"
End Sub

Private Sub Class_Terminate()
    ' پاک‌سازی Dictionary
    If Not m_configData Is Nothing Then
        Set m_configData = Nothing
    End If
    
    DebugPrint "clsConfig Terminated"
End Sub

' ============================================
' متدهای اصلی
' ============================================

' بارگذاری Config.ini
Public Function LoadConfig() As Boolean
    On Error GoTo ErrorHandler
    
    Dim configFile As String
    configFile = m_configPath & CONST_CONFIG_FILE
    
    ' بررسی وجود فایل
    If Not FileExists(configFile) Then
        HandleError CONST_ERROR_CONFIG_NOT_FOUND, "فایل Config.ini پیدا نشد: " & configFile, "LoadConfig"
        LoadConfig = False
        Exit Function
    End If
    
    ' پاک کردن Dictionary قبلی
    Set m_configData = CreateObject("Scripting.Dictionary")
    
    ' خواندن فایل
    Dim fso As Object
    Dim file As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set file = fso.OpenTextFile(configFile, 1) ' 1 = ForReading
    
    Dim line As String
    Dim currentSection As String
    Dim parts As Variant
    Dim key As String
    Dim value As String
    
    currentSection = ""
    
    ' خواندن خط به خط
    While Not file.AtEndOfStream
        line = Trim(file.ReadLine())
        
        ' نادیده گرفتن خطوط خالی و کامنت‌ها
        If line <> "" And Left(line, 1) <> ";" And Left(line, 1) <> "#" Then
            
            ' بررسی بخش [Section]
            If Left(line, 1) = "[" And Right(line, 1) = "]" Then
                currentSection = Mid(line, 2, Len(line) - 2)
                
                ' ایجاد بخش اگر موجود نیست
                If Not m_configData.Exists(currentSection) Then
                    Set m_configData(currentSection) = CreateObject("Scripting.Dictionary")
                End If
            Else
                ' خواندن Key=Value
                If InStr(1, line, "=") > 0 Then
                    parts = Split(line, "=", 2)
                    key = Trim(parts(0))
                    value = Trim(parts(1))
                    
                    If currentSection <> "" Then
                        m_configData(currentSection)(key) = value
                    End If
                End If
            End If
        End If
    Wend
    
    file.Close
    Set file = Nothing
    Set fso = Nothing
    
    m_isDirty = False
    LoadConfig = True
    
    DebugPrint "Config loaded successfully from " & configFile
    Exit Function
    
ErrorHandler:
    HandleError Err.Number, Err.Description, "LoadConfig"
    LoadConfig = False
End Function

' ذخیره‌سازی Config
Public Function SaveConfig() As Boolean
    On Error GoTo ErrorHandler
    
    Dim configFile As String
    configFile = m_configPath & CONST_CONFIG_FILE
    
    ' بکاپ فایل قبلی
    If FileExists(configFile) Then
        Dim backupFile As String
        backupFile = configFile & ".backup"
        CopyFile configFile, backupFile
    End If
    
    ' نوشتن فایل جدید
    Dim fso As Object
    Dim file As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set file = fso.CreateTextFile(configFile, True)
    
    Dim section As Variant
    Dim key As Variant
    Dim sectionDict As Object
    
    ' نوشتن بخش‌ها
    For Each section In m_configData.Keys()
        file.WriteLine "[" & section & "]"
        
        Set sectionDict = m_configData(section)
        
        For Each key In sectionDict.Keys()
            file.WriteLine key & "=" & sectionDict(key)
        Next key
        
        file.WriteLine ""
    Next section
    
    file.Close
    Set file = Nothing
    Set fso = Nothing
    
    m_isDirty = False
    SaveConfig = True
    
    DebugPrint "Config saved successfully to " & configFile
    Exit Function
    
ErrorHandler:
    HandleError Err.Number, Err.Description, "SaveConfig"
    SaveConfig = False
End Function

' ============================================
' متدهای Get/Set
' ============================================

' دریافت مقدار String
Public Function GetValue(section As String, key As String, Optional defaultValue As String = "") As String
    On Error Resume Next
    
    If m_configData.Exists(section) Then
        If m_configData(section).Exists(key) Then
            GetValue = m_configData(section)(key)
            Exit Function
        End If
    End If
    
    GetValue = defaultValue
End Function

' دریافت مقدار Integer
Public Function GetValueInt(section As String, key As String, Optional defaultValue As Integer = 0) As Integer
    On Error Resume Next
    
    Dim value As String
    value = GetValue(section, key, "")
    
    If value <> "" And IsNumeric(value) Then
        GetValueInt = CInt(value)
    Else
        GetValueInt = defaultValue
    End If
End Function

' دریافت مقدار Long
Public Function GetValueLong(section As String, key As String, Optional defaultValue As Long = 0) As Long
    On Error Resume Next
    
    Dim value As String
    value = GetValue(section, key, "")
    
    If value <> "" And IsNumeric(value) Then
        GetValueLong = CLng(value)
    Else
        GetValueLong = defaultValue
    End If
End Function

' دریافت مقدار Double
Public Function GetValueDouble(section As String, key As String, Optional defaultValue As Double = 0) As Double
    On Error Resume Next
    
    Dim value As String
    value = GetValue(section, key, "")
    
    If value <> "" And IsNumeric(value) Then
        GetValueDouble = CDbl(value)
    Else
        GetValueDouble = defaultValue
    End If
End Function

' دریافت مقدار Boolean
Public Function GetValueBool(section As String, key As String, Optional defaultValue As Boolean = False) As Boolean
    On Error Resume Next
    
    Dim value As String
    value = GetValue(section, key, "")
    
    If value <> "" Then
        GetValueBool = (LCase(value) = "true" Or LCase(value) = "1" Or LCase(value) = "yes" Or LCase(value) = "بله")
    Else
        GetValueBool = defaultValue
    End If
End Function

' تنظیم مقدار
Public Sub SetValue(section As String, key As String, value As String)
    On Error Resume Next
    
    ' ایجاد بخش اگر موجود نیست
    If Not m_configData.Exists(section) Then
        Set m_configData(section) = CreateObject("Scripting.Dictionary")
    End If
    
    ' تنظیم مقدار
    m_configData(section)(key) = value
    
    ' علامت‌گذاری تغییر
    m_isDirty = True
    
    DebugPrint "Config value set: [" & section & "] " & key & " = " & value
End Sub

' تنظیم مقدار Integer
Public Sub SetValueInt(section As String, key As String, value As Integer)
    SetValue section, key, CStr(value)
End Sub

' تنظیم مقدار Boolean
Public Sub SetValueBool(section As String, key As String, value As Boolean)
    SetValue section, key, IIf(value, "1", "0")
End Sub

' ============================================
' متدهای بررسی
' ============================================

' بررسی وجود بخش
Public Function SectionExists(section As String) As Boolean
    SectionExists = m_configData.Exists(section)
End Function

' بررسی وجود کلید
Public Function KeyExists(section As String, key As String) As Boolean
    On Error Resume Next
    
    If m_configData.Exists(section) Then
        KeyExists = m_configData(section).Exists(key)
    Else
        KeyExists = False
    End If
End Function

' دریافت تمام بخش‌ها
Public Function GetSections() As Variant
    GetSections = m_configData.Keys()
End Function

' دریافت تمام کلیدهای بخش
Public Function GetKeys(section As String) As Variant
    On Error Resume Next
    
    If m_configData.Exists(section) Then
        GetKeys = m_configData(section).Keys()
    End If
End Function

' ============================================
' متدهای اعتبارسنجی
' ============================================

' بررسی تنظیمات ضروری
Public Function ValidateRequiredSettings() As Boolean
    On Error GoTo ErrorHandler
    
    ' بررسی تنظیمات پایگاه داده
    If Not KeyExists(CONST_CONFIG_SECTION_DATABASE, "BackendPath") Then
        HandleError CONST_ERROR_CONFIG_INVALID, "BackendPath تعریف نشده است", "ValidateRequiredSettings"
        ValidateRequiredSettings = False
        Exit Function
    End If
    
    If Not KeyExists(CONST_CONFIG_SECTION_DATABASE, "ServerName") Then
        HandleError CONST_ERROR_CONFIG_INVALID, "ServerName تعریف نشده است", "ValidateRequiredSettings"
        ValidateRequiredSettings = False
        Exit Function
    End If
    
    ' بررسی تنظیمات امنیتی
    If Not KeyExists(CONST_CONFIG_SECTION_SECURITY, "EncryptionKey") Then
        HandleError CONST_ERROR_CONFIG_INVALID, "EncryptionKey تعریف نشده است", "ValidateRequiredSettings"
        ValidateRequiredSettings = False
        Exit Function
    End If
    
    ValidateRequiredSettings = True
    Exit Function
    
ErrorHandler:
    ValidateRequiredSettings = False
End Function

' تصحیح مسیرها
Public Function CorrectPaths() As Boolean
    On Error GoTo ErrorHandler
    
    ' تصحیح BackendPath
    Dim backendPath As String
    backendPath = GetValue(CONST_CONFIG_SECTION_DATABASE, "BackendPath", "")
    If backendPath <> "" Then
        backendPath = Replace(backendPath, "/", "\\")
        SetValue CONST_CONFIG_SECTION_DATABASE, "BackendPath", backendPath
    End If
    
    ' تصحیح BackupPath
    Dim backupPath As String
    backupPath = GetValue(CONST_CONFIG_SECTION_BACKUP, "BackupPath", "")
    If backupPath <> "" Then
        backupPath = Replace(backupPath, "/", "\\")
        SetValue CONST_CONFIG_SECTION_BACKUP, "BackupPath", backupPath
    End If
    
    ' تصحیح LogPath
    Dim logPath As String
    logPath = GetValue(CONST_CONFIG_SECTION_LOGGING, "LogPath", "")
    If logPath <> "" Then
        logPath = Replace(logPath, "/", "\\")
        SetValue CONST_CONFIG_SECTION_LOGGING, "LogPath", logPath
    End If
    
    CorrectPaths = True
    Exit Function
    
ErrorHandler:
    CorrectPaths = False
End Function

' ============================================
' متدهای نمایش
' ============================================

' نمایش تمام تنظیمات
Public Sub ShowAllSettings()
    Dim section As Variant
    Dim key As Variant
    Dim sectionDict As Object
    Dim output As String
    
    output = "===== Config Settings =====" & vbCrLf & vbCrLf
    
    For Each section In m_configData.Keys()
        output = output & "[" & section & "]" & vbCrLf
        
        Set sectionDict = m_configData(section)
        
        For Each key In sectionDict.Keys()
            ' مخفی کردن رمز‌ها
            Dim displayValue As String
            If LCase(key) = "password" Or LCase(key) = "backendpassword" Or LCase(key) = "encryptionkey" Then
                displayValue = "***"
            Else
                displayValue = sectionDict(key)
            End If
            
            output = output & "  " & key & " = " & displayValue & vbCrLf
        Next key
        
        output = output & vbCrLf
    Next section
    
    MsgBox output, vbInformation, "تنظیمات سیستم"
End Sub

' ============================================
' متدهای کمکی
' ============================================

Private Function IsNumeric(value As String) As Boolean
    On Error Resume Next
    Dim temp As Double
    temp = CDbl(value)
    IsNumeric = (Err.Number = 0)
End Function
