VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsConfig"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

'================================================================================
' clsConfig - خواننده/نویسنده فایل پیکربندی Config.ini
'================================================================================
'
' فرمت فایل INI:
'   ; کامنت
'   [بخش]
'   کلید=مقدار
'
' مقادیر در حافظه با کلید مرکب "بخش|کلید" ذخیره می‌شوند.
' هر تغییر بلافاصله در فایل ذخیره می‌گردد.
'
'================================================================================

'---------- اعضای خصوصی ----------
Private mSettings   As Object          ' Scripting.Dictionary
Private mConfigPath As String
Private mLoaded     As Boolean

'========== مقداردهی اولیه کلاس ==========

Private Sub Class_Initialize()
    Set mSettings = New Scripting.Dictionary
    mSettings.CompareMode = vbTextCompare
    mConfigPath = CurrentProject.Path & "\Config.ini"
    mLoaded = False
End Sub

'========== بارگذاری فایل ==========

' خواندن و تجزیه فایل INI از مسیر مشخص‌شده
' اگر مسیر مشخص نشود، از مسیر پیش‌فرض کنار فایل فعلی استفاده می‌شود
Public Sub Load(ByVal ConfigPath As Variant)
    Dim filePath As String
    Dim fNum As Integer
    Dim lineText As String
    Dim currentSection As String
    Dim eqPos As Long
    Dim keyName As String
    Dim keyVal As String
    Dim combinedKey As String
    
    ' پاک‌سازی تنظیمات قبلی
    mSettings.RemoveAll
    mLoaded = False
    
    If IsMissing(ConfigPath) Or IsEmpty(ConfigPath) Then
        filePath = mConfigPath
    Else
        filePath = CStr(ConfigPath)
    End If
    
    If Dir(filePath) = "" Then
        Exit Sub
    End If
    
    mConfigPath = filePath
    currentSection = ""
    
    fNum = FreeFile
    Open filePath For Input As #fNum
    
    Do While Not EOF(fNum)
        Line Input #fNum, lineText
        lineText = Trim$(lineText)
        
        ' نادیده گرفتن خطوط خالی و کامنت‌ها
        If lineText = "" Then
            GoTo NextLine
        End If
        If Left$(lineText, 1) = ";" Or Left$(lineText, 1) = "#" Or Left$(lineText, 1) = "'" Then
            GoTo NextLine
        End If
        
        ' شناسایی بخش جدید: [Section]
        If Left$(lineText, 1) = "[" And Right$(lineText, 1) = "]" Then
            currentSection = Mid$(lineText, 2, Len(lineText) - 2)
            GoTo NextLine
        End If
        
        ' تجزیه کلید=مقدار
        eqPos = InStr(1, lineText, "=")
        If eqPos > 0 Then
            keyName = Trim$(Left$(lineText, eqPos - 1))
            keyVal = Trim$(Mid$(lineText, eqPos + 1))
            combinedKey = currentSection & "|" & keyName
            
            On Error Resume Next
            mSettings.Add combinedKey, keyVal
            If Err.Number <> 0 Then
                mSettings(combinedKey) = keyVal
            End If
            On Error GoTo 0
        End If
        
NextLine:
    Loop
    
    Close #fNum
    mLoaded = True
End Sub

'========== خواندن مقادیر ==========

' دریافت مقدار متنی از تنظیمات
' اگر کلید یافت نشود، مقدار پیش‌فرض بازگردانده می‌شود
Public Function GetValue(ByVal Section As String, ByVal Key As String, ByVal DefaultValue As Variant) As String
    Dim combinedKey As String
    
    combinedKey = Section & "|" & Key
    
    If mSettings.Exists(combinedKey) Then
        GetValue = CStr(mSettings(combinedKey))
    Else
        GetValue = CStr(DefaultValue)
    End If
End Function

' دریافت مقدار عدد صحیح بلند از تنظیمات
Public Function GetValueLong(ByVal Section As String, ByVal Key As String, ByVal DefaultValue As Long) As Long
    Dim combinedKey As String
    Dim rawVal As String
    
    combinedKey = Section & "|" & Key
    
    If mSettings.Exists(combinedKey) Then
        rawVal = CStr(mSettings(combinedKey))
        If IsNumeric(rawVal) Then
            GetValueLong = CLng(rawVal)
        Else
            GetValueLong = DefaultValue
        End If
    Else
        GetValueLong = DefaultValue
    End If
End Function

' دریافت مقدار بولی از تنظیمات
' مقادیر قابل قبول برای True: True, 1, Yes
Public Function GetValueBool(ByVal Section As String, ByVal Key As String, ByVal DefaultValue As Boolean) As Boolean
    Dim combinedKey As String
    Dim rawVal As String
    
    combinedKey = Section & "|" & Key
    
    If mSettings.Exists(combinedKey) Then
        rawVal = CStr(mSettings(combinedKey))
        Select Case LCase$(Trim$(rawVal))
            Case "true", "1", "yes"
                GetValueBool = True
            Case "false", "0", "no"
                GetValueBool = False
            Case Else
                GetValueBool = DefaultValue
        End Select
    Else
        GetValueBool = DefaultValue
    End If
End Function

'========== نوشتن مقادیر ==========

' تنظیم مقدار جدید: هم در حافظه و هم در فایل ذخیره می‌شود
Public Sub SetValue(ByVal Section As String, ByVal Key As String, ByVal Value As String)
    Dim combinedKey As String
    
    combinedKey = Section & "|" & Key
    
    If mSettings.Exists(combinedKey) Then
        mSettings(combinedKey) = Value
    Else
        mSettings.Add combinedKey, Value
    End If
    
    ' ذخیره فوری در فایل
    SaveToFile
End Sub

'========== ذخیره فایل ==========

' بازنویسی کامل فایل INI بر اساس تنظیمات موجود در حافظه
' بخش‌ها به ترتیب الفبایی مرتب می‌شوند
Public Sub SaveToFile()
    Dim fNum As Integer
    Dim dictEntry As Variant
    Dim combinedKey As String
    Dim sectionName As String
    Dim keyName As String
    Dim pos As Long
    Dim sections As Object
    Dim sectionKeys As Object
    Dim s As Variant
    Dim k As Variant
    
    Set sections = New Scripting.Dictionary
    sections.CompareMode = vbTextCompare
    Set sectionKeys = New Scripting.Dictionary
    sectionKeys.CompareMode = vbTextCompare
    
    ' دسته‌بندی کلیدها بر اساس بخش
    For Each dictEntry In mSettings.Keys
        combinedKey = CStr(dictEntry)
        pos = InStr(1, combinedKey, "|")
        If pos > 0 Then
            sectionName = Left$(combinedKey, pos - 1)
            keyName = Mid$(combinedKey, pos + 1)
            
            If Not sections.Exists(sectionName) Then
                sections.Add sectionName, sectionName
                Set sectionKeys(sectionName) = New Scripting.Dictionary
                sectionKeys(sectionName).CompareMode = vbTextCompare
            End If
            sectionKeys(sectionName).Add keyName, mSettings(combinedKey)
        End If
    Next dictEntry
    
    ' نوشتن فایل
    fNum = FreeFile
    Open mConfigPath For Output As #fNum
    
    For Each s In sections.Keys
        Print #fNum, "[" & CStr(s) & "]"
        
        For Each k In sectionKeys(CStr(s)).Keys
            Print #fNum, CStr(k) & "=" & CStr(sectionKeys(CStr(s))(k))
        Next k
        
        ' خط خالی بین بخش‌ها
        Print #fNum, ""
    Next s
    
    Close #fNum
    mLoaded = True
End Sub

'========== ویژگی‌های عمومی ==========

' آیا تنظیمات از فایل بارگذاری شده است؟
Public Property Get IsLoaded() As Boolean
    IsLoaded = mLoaded
End Property

' مسیر فایل پیکربندی
Public Property Get ConfigFilePath() As String
    ConfigFilePath = mConfigPath
End Property
