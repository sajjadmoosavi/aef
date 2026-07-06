VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsPluginManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

' ============================================================
' clsPluginManager  -  مدیریت پلاگین‌ها
'
' خواندن لیست پلاگین‌های نصب‌شده از tblPlugins، بررسی فعال/غیرفعال بودن
' و فراهم‌سازی اطلاعات برای frmPluginManager (فرم مدیریت پلاگین‌ها)
'
' هر پلاگین با یک ردیف در tblPlugins ثبت می‌شود.
' در آینده می‌توانید پلاگین‌ها را از اینجا غیرفعال کنید بدون حذف کد.
' ============================================================

' ---------- اعضای خصوصی ----------
Private mLastError As String

' ---------- ویژگی LastError ----------
Public Property Get LastError() As String
    LastError = mLastError
End Property

' ---------- لیست پلاگین‌ها ----------
Public Function GetPluginList() As DAO.Recordset
    On Error Resume Next
    Dim sSql As String
    sSql = "SELECT PluginID, PluginName, PluginNameFa, Version, IsEnabled, " & _
           "InstallDate, Description FROM tblPlugins ORDER BY PluginName"
    Set GetPluginList = CurrentDb.OpenRecordset(sSql, dbOpenSnapshot)
End Function

' ---------- بررسی فعال بودن یک پلاگین ----------
Public Function IsPluginEnabled(ByVal PluginName As String) As Boolean
    On Error GoTo Fail
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT IsEnabled FROM tblPlugins WHERE PluginName='" & _
        Replace(PluginName, "'", "''") & "'", dbOpenSnapshot)
    If rs.EOF Then
        IsPluginEnabled = False
    Else
        IsPluginEnabled = rs!IsEnabled
    End If
    rs.Close
    Exit Function
Fail:
    IsPluginEnabled = False
End Function

' ---------- ثبت پلاگین جدید ----------
Public Function RegisterPlugin(ByVal PluginName As String, ByVal PluginNameFa As String, _
    ByVal Version As String, ByVal Description As String) As Boolean
    On Error GoTo ErrHandler
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset("tblPlugins", dbOpenDynaset)

    ' بررسی تکراری نبودن نام
    If DCount("*", "tblPlugins", "PluginName='" & Replace(PluginName, "'", "''") & "'") > 0 Then
        mLastError = "پلاگین '" & PluginName & "' از قبل ثبت شده است."
        RegisterPlugin = False
        Exit Function
    End If

    rs.AddNew
    rs!PluginName = PluginName
    rs!PluginNameFa = PluginNameFa
    rs!Version = Version
    rs!IsEnabled = True
    rs!InstallDate = modPersianDate.GregorianNow()
    rs!Description = Description
    rs.Update
    rs.Close

    RegisterPlugin = True
    Exit Function
ErrHandler:
    RegisterPlugin = False
End Function

' ---------- فعال/غیرفعال کردن پلاگین ----------
Public Function SetPluginEnabled(ByVal PluginName As String, ByVal Enabled As Boolean) As Boolean
    On Error GoTo ErrHandler
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT * FROM tblPlugins WHERE PluginName='" & _
        Replace(PluginName, "'", "''") & "'", dbOpenDynaset)
    If rs.EOF Then
        SetPluginEnabled = False
        Exit Function
    End If
    rs.Edit
    rs!IsEnabled = Enabled
    rs.Update
    rs.Close
    SetPluginEnabled = True
    Exit Function
ErrHandler:
    SetPluginEnabled = False
End Function

' ---------- لیست نام پلاگین‌های فعال (برای Ribbon داینامیک) ----------
Public Function GetEnabledPluginNames() As Collection
    Dim result As New Collection
    On Error GoTo ErrHandler
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT PluginName FROM tblPlugins WHERE IsEnabled=True ORDER BY PluginName", dbOpenSnapshot)
    Do While Not rs.EOF
        result.Add rs!PluginName
        rs.MoveNext
    Loop
    rs.Close
    Set GetEnabledPluginNames = result
    Exit Function
ErrHandler:
    Set GetEnabledPluginNames = result
End Function
