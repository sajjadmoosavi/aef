VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsDatabase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

'================================================================================
' clsDatabase - موتور اتصال دیتابیس با پشتیبانی از دو بک‌اند
'================================================================================
'
' معماری دو بک‌اند:
'   • بک‌اند System  = جداول کاربران، نقش‌ها، نشست‌ها، گزارش‌ها
'   • بک‌اند Data    = جداول مشترکان، واردات و سایر داده‌های عملیاتی
'
' هر بک‌اند نمونه (Instance) اختصاصی خود را از clsDatabase دریافت می‌کند:
'   • gDatabase      ← بک‌اند System
'   • gDatabaseData  ← بک‌اند Data
'
' SetManagedTables از تداخل جداول بین دو بک‌اند جلوگیری می‌کند.
' فقط جداول ثبت‌شده در این مجموعه، توسط این نمونه مدیریت و لینک می‌شوند.
'
' در صورت عدم فراخوانی SetManagedTables، همه جداول لینک‌شده توسط این نمونه
' مدیریت خواهند شد (سازگاری با نسخه‌های قبلی).
'
' پشتیبانی از بک‌اند رمزنگاری‌شده از طریق ویژگی BackendPassword
'
'================================================================================

'---------- اعضای خصوصی ----------
Private mBackendPath      As String
Private mFallbackPath     As String
Private mBackendPassword  As String
Private mLastError        As String
Private mManagedTables    As Collection  ' در صورت Nothing = مدیریت همه جداول

'========== ویژگی‌های عمومی ==========

' مسیر اصلی بک‌اند
Public Property Let BackendPath(ByVal Value As String)
    mBackendPath = Value
End Property

' مسیر جایگزین (Fallback) در صورت عدم دسترسی به مسیر اصلی
Public Property Let FallbackPath(ByVal Value As String)
    mFallbackPath = Value
End Property

' رمز عبور بک‌اند (اختیاری - برای فایل‌های رمزنگاری‌شده)
Public Property Let BackendPassword(ByVal Value As String)
    mBackendPassword = Value
End Property

' آخرین خطای رخ‌داده
Public Property Get LastError() As String
    LastError = mLastError
End Property

'========== تعیین جداول تحت مدیریت ==========

' ثبت آرایه‌ای از نام جداول که این نمونه مسئول مدیریت آن‌هاست
' این متد از تداخل بین دو بک‌اند جلوگیری می‌کند
Public Sub SetManagedTables(ByVal TableNames As Variant)
    Dim i As Long
    Dim tblName As String
    
    Set mManagedTables = New Collection
    
    If IsMissing(TableNames) Then Exit Sub
    If Not IsArray(TableNames) Then
        On Error Resume Next
        mManagedTables.Add CStr(TableNames), CStr(TableNames)
        On Error GoTo 0
        Exit Sub
    End If
    
    For i = LBound(TableNames) To UBound(TableNames)
        tblName = CStr(TableNames(i))
        On Error Resume Next
        mManagedTables.Add tblName, tblName
        On Error GoTo 0
    Next i
End Sub

' بررسی اینکه آیا جدول مشخص‌شده تحت مدیریت این نمونه است یا خیر
' اگر mManagedTables برابر Nothing باشد، همه جداول مدیریت می‌شوند (سازگاری قبلی)
Private Function IsManagedTable(ByVal TableName As String) As Boolean
    Dim v As Variant
    
    If mManagedTables Is Nothing Then
        ' جدول مدیریت‌نشده = مدیریت همه جداول (حالت پیش‌فرض سازگار با قبل)
        IsManagedTable = True
        Exit Function
    End If
    
    IsManagedTable = False
    For Each v In mManagedTables
        If StrComp(CStr(v), TableName, vbTextCompare) = 0 Then
            IsManagedTable = True
            Exit Function
        End If
    Next v
End Function

'========== متد اصلی: اطمینان از صحت لینک ==========

' بررسی و تازه‌سازی لینک تمام جداول تحت مدیریت
' اگر مسیر فعلی با مسیر مورد انتظار متفاوت باشد، لینک‌ها بازسازی می‌شوند
Public Function EnsureLink() As Boolean
    On Error GoTo ErrHandler
    
    Dim currentPath As String
    Dim expectedPath As String
    
    mLastError = ""
    EnsureLink = False
    
    ' تعیین مسیر مورد انتظار
    expectedPath = ResolveBackendPath()
    If expectedPath = "" Then
        mLastError = "مسیر بک‌اند مشخص نشده است"
        Exit Function
    End If
    
    ' بررسی وجود فایل
    If Not TestConnection(expectedPath) Then
        mLastError = "فایل بک‌اند یافت نشد: " & expectedPath
        Exit Function
    End If
    
    ' تعیین مسیر فعلی لینک‌شده
    currentPath = GetCurrentLinkedPath()
    
    ' اگر مسیرها یکی نیستند، بازسازی لینک
    If StrComp(currentPath, expectedPath, vbTextCompare) <> 0 Then
        If Not RelinkAll(expectedPath) Then
            Exit Function
        End If
    End If
    
    EnsureLink = True
    Exit Function
    
ErrHandler:
    mLastError = "خطا در EnsureLink: " & Err.Description
End Function

'========== توابع کمکی ==========

' تعیین مسیر موثر بک‌اند: ابتدا مسیر اصلی، سپس مسیر جایگزین
Private Function ResolveBackendPath() As String
    ' تلاش اول: مسیر اصلی
    If mBackendPath <> "" Then
        If TestConnection(mBackendPath) Then
            ResolveBackendPath = mBackendPath
            Exit Function
        End If
    End If
    
    ' تلاش دوم: مسیر جایگزین
    If mFallbackPath <> "" Then
        If TestConnection(mFallbackPath) Then
            ResolveBackendPath = mFallbackPath
            Exit Function
        End If
    End If
    
    ' تلاش سوم: مسیر اصلی بدون بررسی وجود (برای خطای مشخص)
    ResolveBackendPath = mBackendPath
End Function

' استخراج مسیر بک‌اند از رشته اتصال اولین جدول تحت مدیریت
Private Function GetCurrentLinkedPath() As String
    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim conn As String
    Dim pos As Long
    
    Set db = CurrentDb
    
    For Each td In db.TableDefs
        If Len(td.Connect) > 0 Then
            If IsManagedTable(td.Name) Then
                conn = td.Connect
                ' استخراج بخش DATABASE= از رشته اتصال
                pos = InStr(1, conn, "DATABASE=", vbTextCompare)
                If pos > 0 Then
                    Dim remaining As String
                    remaining = Mid$(conn, pos + 9)
                    ' جدا کردن مسیر از سایر پارامترها
                    pos = InStr(1, remaining, ";")
                    If pos > 0 Then
                        GetCurrentLinkedPath = Left$(remaining, pos - 1)
                    Else
                        GetCurrentLinkedPath = remaining
                    End If
                    Exit Function
                End If
            End If
        End If
    Next td
    
    GetCurrentLinkedPath = ""
End Function

' بازسازی لینک تمام جداول تحت مدیریت به مسیر جدید
Private Function RelinkAll(ByVal NewBackendPath As String) As Boolean
    On Error GoTo ErrHandler
    
    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim tblNames As Collection
    Dim tblName As String
    Dim cs As String
    
    mLastError = ""
    RelinkAll = False
    
    ' بررسی وجود فایل بک‌اند
    If Not TestConnection(NewBackendPath) Then
        mLastError = "فایل بک‌اند یافت نشد: " & NewBackendPath
        Exit Function
    End If
    
    ' جمع‌آوری نام جداول تحت مدیریت
    Set tblNames = New Collection
    Set db = CurrentDb
    
    For Each td In db.TableDefs
        If Len(td.Connect) > 0 Then
            If IsManagedTable(td.Name) Then
                tblNames.Add td.Name
            End If
        End If
    Next td
    
    ' ساخت رشته اتصال و به‌روزرسانی لینک هر جدول
    cs = BuildConnectString(NewBackendPath)
    
    For Each tblName In tblNames
        Set td = db.TableDefs(tblName)
        td.Connect = cs
        td.RefreshLink
    Next tblName
    
    RelinkAll = True
    Exit Function
    
ErrHandler:
    mLastError = "خطا در RelinkAll: " & Err.Description
End Function

' ساخت رشته اتصال Access
' شامل رمز عبور در صورت تنظیم
Private Function BuildConnectString(ByVal dbPath As String) As String
    If mBackendPassword <> "" Then
        BuildConnectString = ";PWD=" & mBackendPassword & ";DATABASE=" & dbPath & ";"
    Else
        BuildConnectString = ";DATABASE=" & dbPath & ";"
    End If
End Function

' بررسی وجود فایل بک‌اند
Private Function TestConnection(ByVal dbPath As String) As Boolean
    TestConnection = (Dir(dbPath) <> "")
End Function

'========== نسخه عمومی برای استفاده مدیریتی ==========

' بازسازی اجباری لینک تمام جداول تحت مدیریت
' برای استفاده ادمین در تغییر مسیر بک‌اند یا تعویض فایل
Public Function ForceRelink(ByVal NewBackendPath As String) As Boolean
    ForceRelink = RelinkAll(NewBackendPath)
End Function
