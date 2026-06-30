VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsBase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

' ============================================
' کلاس پایه (Base Class) - AEF Framework
' ============================================
' این کلاس پایه برای تمام کلاس‌های دیگر است
' و ویژگی‌های مشترک را فراهم می‌کند
' ============================================

Option Explicit

' متغیرهای خصوصی
Private m_strClassName As String
Private m_strErrorMessage As String
Private m_lngErrorCode As Long
Private m_blnDebugMode As Boolean

' ============================================
' Properties
' ============================================

' نام کلاس
Public Property Get ClassName() As String
    ClassName = m_strClassName
End Property

' پیام خطا
Public Property Get ErrorMessage() As String
    ErrorMessage = m_strErrorMessage
End Property

Public Property Let ErrorMessage(value As String)
    m_strErrorMessage = value
End Property

' کد خطا
Public Property Get ErrorCode() As Long
    ErrorCode = m_lngErrorCode
End Property

Public Property Let ErrorCode(value As Long)
    m_lngErrorCode = value
End Property

' حالت Debug
Public Property Get DebugMode() As Boolean
    DebugMode = m_blnDebugMode
End Property

Public Property Let DebugMode(value As Boolean)
    m_blnDebugMode = value
End Property

' ============================================
' رویدادهای Initialization
' ============================================

Private Sub Class_Initialize()
    ' تنظیم نام کلاس
    m_strClassName = Me.ClassName
    m_blnDebugMode = CONST_DEBUG_MODE
    m_lngErrorCode = 0
    m_strErrorMessage = ""
    
    ' اگر Debug روشن است، پیام نمایش دهید
    If m_blnDebugMode Then
        Debug.Print "[" & m_strClassName & "] Initialized"
    End If
End Sub

Private Sub Class_Terminate()
    If m_blnDebugMode Then
        Debug.Print "[" & m_strClassName & "] Terminated"
    End If
End Sub

' ============================================
' متدهای عمومی
' ============================================

' روش: خطا را مدیریت کن
Public Sub HandleError(errorNumber As Long, errorDescription As String, Optional procedure As String = "")
    m_lngErrorCode = errorNumber
    m_strErrorMessage = errorDescription
    
    Dim strMessage As String
    strMessage = "[Error " & errorNumber & "] " & errorDescription
    
    If procedure <> "" Then
        strMessage = strMessage & " in " & procedure
    End If
    
    If m_blnDebugMode Then
        Debug.Print "[" & m_strClassName & "] " & strMessage
    End If
    
    ' اینجا می‌توانید Logging اضافه کنید
End Sub

' روش: خطا را پاک کن
Public Sub ClearError()
    m_lngErrorCode = 0
    m_strErrorMessage = ""
End Sub

' روش: بررسی خطا
Public Function HasError() As Boolean
    HasError = (m_lngErrorCode <> 0)
End Function

' روش: نمایش معلومات کلاس
Public Sub ShowInfo()
    Dim strInfo As String
    strInfo = "کلاس: " & m_strClassName & vbCrLf
    strInfo = strInfo & "حالت Debug: " & m_blnDebugMode & vbCrLf
    strInfo = strInfo & "کد خطا: " & m_lngErrorCode & vbCrLf
    strInfo = strInfo & "پیام خطا: " & m_strErrorMessage
    
    MsgBox strInfo, vbInformation, "معلومات کلاس"
End Sub

' ============================================
' متدهای کمکی (Helper Methods)
' ============================================

' روش: تبدیل Bool به Text
Public Function BoolToText(value As Boolean) As String
    BoolToText = IIf(value, "بله", "خیر")
End Function

' روش: تبدیل Text به Bool
Public Function TextToBool(value As String) As Boolean
    TextToBool = (LCase(value) = "بله" Or LCase(value) = "yes" Or LCase(value) = "1" Or LCase(value) = "true")
End Function

' روش: چاپ Debug
Public Sub DebugPrint(message As String)
    If m_blnDebugMode Then
        Debug.Print "[" & m_strClassName & "] " & message
    End If
End Sub
