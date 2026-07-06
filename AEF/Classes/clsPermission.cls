VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingMode = 0  'vbNone
  DataSourceBehavior = 0  'vbNone
  MTSTransactionMode = 0  'NoTransaction
END
Attribute VB_Name = "clsPermission"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

'================================================================================
' کلاس: clsPermission
' هدف: بررسی سطح دسترسی کاربر و کنترل باز شدن فرم‌ها بر اساس نقش
'================================================================================

'--------------------------------------------------------------------------------
' HasMinimumLevel
' بررسی اینکه آیا سطح نقش کاربر حداقل برابر با سطح مورد نیاز است یا خیر
' پارامتر: RequiredLevel - حداقل سطح نقش مورد نیاز
'--------------------------------------------------------------------------------
Public Function HasMinimumLevel(ByVal RequiredLevel As Long) As Boolean
    On Error GoTo ErrorHandler
    
    ' بررسی وجود شیء gUser
    If gUser Is Nothing Then
        HasMinimumLevel = False
        Exit Function
    End If
    
    ' مقایسه سطح نقش کاربر با سطح مورد نیاز
    If gUser.RoleLevel >= RequiredLevel Then
        HasMinimumLevel = True
    Else
        HasMinimumLevel = False
    End If
    
    Exit Function
ErrorHandler:
    HasMinimumLevel = False
End Function

'--------------------------------------------------------------------------------
' HasRole
' بررسی اینکه آیا نقش کاربر با یکی از نقش‌های مجاز مطابقت دارد یا خیر
' پارامتر: RoleNames - آرایه‌ای از نام نقش‌های مجاز (String یا Variant)
'--------------------------------------------------------------------------------
Public Function HasRole(ByVal RoleNames As Variant) As Boolean
    Dim i As Long
    Dim arrRoles() As String
    Dim roleName As String
    
    On Error GoTo ErrorHandler
    
    ' بررسی وجود شیء gUser
    If gUser Is Nothing Then
        HasRole = False
        Exit Function
    End If
    
    ' اگر RoleNames آرایه باشد
    If IsArray(RoleNames) Then
        For i = LBound(RoleNames) To UBound(RoleNames)
            If StrComp(CStr(RoleNames(i)), gUser.RoleName, vbTextCompare) = 0 Then
                HasRole = True
                Exit Function
            End If
        Next i
    Else
        ' اگر فقط یک رشته ارسال شده باشد
        If StrComp(CStr(RoleNames), gUser.RoleName, vbTextCompare) = 0 Then
            HasRole = True
            Exit Function
        End If
    End If
    
    HasRole = False
    Exit Function
    
ErrorHandler:
    HasRole = False
End Function

'--------------------------------------------------------------------------------
' CanOpenForm
' بررسی اینکه آیا کاربر مجاز به باز کردن فرم مشخص شده است یا خیر
' پارامترها:
'   FormName - نام فرم مورد نظر
'   DefaultMinLevel - سطح حداقل پیش‌فرض در صورت عدم یافتن رکورد (پیش‌فرض: ۵۰)
'--------------------------------------------------------------------------------
Public Function CanOpenForm(ByVal FormName As String, Optional ByVal DefaultMinLevel As Long = 50) As Boolean
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim strSQL As String
    Dim safeFormName As String
    Dim minLevel As Long
    
    On Error GoTo ErrorHandler
    
    ' بررسی وجود شیء gUser
    If gUser Is Nothing Then
        CanOpenForm = False
        Exit Function
    End If
    
    ' جلوگیری از SQL Injection با escape کردن تک‌کوتیشن‌ها
    safeFormName = Replace(FormName, "'", "''")
    
    ' ساخت کوئری برای خواندن سطح دسترسی فرم از جدول
    strSQL = "SELECT MinRoleLevel FROM tblFormPermissions WHERE FormName = '" & safeFormName & "'"
    
    Set db = CurrentDb()
    Set rs = db.OpenRecordset(strSQL, dbOpenSnapshot)
    
    If Not rs.EOF Then
        ' رکورد یافت شد - استفاده از سطح ذخیره شده
        If Not IsNull(rs!MinRoleLevel) Then
            minLevel = rs!MinRoleLevel
        Else
            ' مقدار خالی - استفاده از پیش‌فرض
            minLevel = DefaultMinLevel
        End If
    Else
        ' رکوردی یافت نشد - استفاده از سطح پیش‌فرض
        minLevel = DefaultMinLevel
    End If
    
    rs.Close
    Set rs = Nothing
    Set db = Nothing
    
    ' مقایسه سطح کاربر با سطح مورد نیاز
    CanOpenForm = (gUser.RoleLevel >= minLevel)
    Exit Function
    
ErrorHandler:
    ' در صورتی که جدول وجود نداشته باشد یا خطای دیگری رخ دهد
    ' از سطح پیش‌فرض استفاده می‌کنیم تا برنامه متوقف نشود
    On Error Resume Next
    If Not rs Is Nothing Then
        rs.Close
        Set rs = Nothing
    End If
    If Not db Is Nothing Then
        Set db = Nothing
    End If
    
    ' بازگشت به مقایسه با سطح پیش‌فرض
    CanOpenForm = (gUser.RoleLevel >= DefaultMinLevel)
End Function

'--------------------------------------------------------------------------------
' DenyAccess
' نمایش پیام عدم دسترسی به کاربر با نمایش نام نقش وی
'--------------------------------------------------------------------------------
Public Sub DenyAccess()
    Dim msg As String
    
    On Error GoTo ErrorHandler
    
    ' ساخت پیام مناسب
    If Not gUser Is Nothing Then
        msg = "شما دسترسی لازم برای انجام این عملیات را ندارید." & vbCrLf & vbCrLf & _
              "نقش شما: " & gUser.RoleName
    Else
        msg = "شما دسترسی لازم برای انجام این عملیات را ندارید." & vbCrLf & vbCrLf & _
              "اطلاعات کاربری یافت نشد."
    End If
    
    MsgBox msg, vbExclamation + vbOKOnly, "عدم دسترسی"
    Exit Sub
    
ErrorHandler:
    MsgBox "خطا در بررسی دسترسی.", vbCritical + vbOKOnly, "خطا"
End Sub
