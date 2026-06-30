VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsDatabase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

' ============================================
' کلاس مدیریت پایگاه داده (Database Manager)
' AEF Framework - Phase 03
' ============================================
' این کلاس تمام عملیات اتصال و کوئری را مدیریت می‌کند
' ============================================

Option Explicit

Inherits clsBase

' متغیرهای خصوصی
Private m_connection As Object ' ADODB.Connection
Private m_backendPath As String
Private m_backendPassword As String
Private m_isConnected As Boolean
Private m_lastQueryTime As Double
Private m_lastQuery As String

' ============================================
' Properties
' ============================================

Public Property Get Connection() As Object
    Set Connection = m_connection
End Property

Public Property Get IsConnected() As Boolean
    IsConnected = m_isConnected
End Property

Public Property Get BackendPath() As String
    BackendPath = m_backendPath
End Property

Public Property Let BackendPath(value As String)
    m_backendPath = value
End Property

Public Property Get BackendPassword() As String
    BackendPassword = m_backendPassword
End Property

Public Property Let BackendPassword(value As String)
    m_backendPassword = value
End Property

Public Property Get LastQueryTime() As Double
    LastQueryTime = m_lastQueryTime
End Property

Public Property Get LastQuery() As String
    LastQuery = m_lastQuery
End Property

' ============================================
' Initialization
' ============================================

Private Sub Class_Initialize()
    MyBase.Class_Initialize
    
    m_isConnected = False
    m_lastQueryTime = 0
    m_lastQuery = ""
    m_backendPath = ""
    m_backendPassword = ""
    
    DebugPrint "clsDatabase Initialized"
End Sub

Private Sub Class_Terminate()
    ' بستن اتصال اگر هنوز باز است
    If m_isConnected Then
        DisconnectDatabase
    End If
    
    DebugPrint "clsDatabase Terminated"
End Sub

' ============================================
' متدهای اتصال
' ============================================

' اتصال به پایگاه داده
Public Function ConnectToDatabase() As Boolean
    On Error GoTo ErrorHandler
    
    ' بررسی مسیر Backend
    If m_backendPath = "" Then
        HandleError CONST_ERROR_DATABASE_CONNECTION, "مسیر Backend تعریف نشده است", "ConnectToDatabase"
        ConnectToDatabase = False
        Exit Function
    End If
    
    ' بررسی وجود فایل
    If Not FileExists(m_backendPath) Then
        HandleError CONST_ERROR_DATABASE_CONNECTION, "فایل Backend یافت نشد: " & m_backendPath, "ConnectToDatabase"
        ConnectToDatabase = False
        Exit Function
    End If
    
    ' اگر اتصال قبلی وجود داشت، بسته شود
    If m_isConnected Then
        DisconnectDatabase
    End If
    
    ' ایجاد Connection
    Set m_connection = CreateObject("ADODB.Connection")
    
    Dim connectionString As String
    connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
                      "Data Source=" & m_backendPath & ";" & _
                      "Persist Security Info=False;"
    
    ' اگر رمز وجود داشت، اضافه کنید
    If m_backendPassword <> "" Then
        connectionString = connectionString & "Jet OLEDB:Database Password=" & m_backendPassword & ";"
    End If
    
    ' باز کردن Connection
    With m_connection
        .ConnectionString = connectionString
        .CommandTimeout = CONST_DATABASE_TIMEOUT
        .Open
    End With
    
    m_isConnected = True
    
    DebugPrint "Database connected successfully: " & m_backendPath
    ConnectToDatabase = True
    Exit Function
    
ErrorHandler:
    HandleError Err.Number, Err.Description, "ConnectToDatabase"
    ConnectToDatabase = False
End Function

' بستن اتصال
Public Sub DisconnectDatabase()
    On Error Resume Next
    
    If Not m_connection Is Nothing Then
        If m_connection.State = 1 Then ' adStateOpen
            m_connection.Close
        End If
        Set m_connection = Nothing
    End If
    
    m_isConnected = False
    
    DebugPrint "Database disconnected"
End Sub

' ============================================
' متدهای Query
' ============================================

' اجرای SELECT Query
Public Function ExecuteQuery(query As String) As Object
    On Error GoTo ErrorHandler
    
    If Not m_isConnected Then
        HandleError CONST_ERROR_DATABASE_CONNECTION, "اتصال به پایگاه داده برقرار نیست", "ExecuteQuery"
        Set ExecuteQuery = Nothing
        Exit Function
    End If
    
    Dim startTime As Double
    startTime = Timer
    
    m_lastQuery = query
    
    Dim recordset As Object
    Set recordset = CreateObject("ADODB.Recordset")
    
    With recordset
        .CursorLocation = 3 ' adUseClient
        .CursorType = 0 ' adOpenForwardOnly
        .LockType = 1 ' adLockReadOnly
        .Open query, m_connection
    End With
    
    m_lastQueryTime = Timer - startTime
    
    Set ExecuteQuery = recordset
    
    DebugPrint "Query executed successfully. Time: " & Format(m_lastQueryTime, "0.000s")
    Exit Function
    
ErrorHandler:
    HandleError Err.Number, Err.Description, "ExecuteQuery"
    Set ExecuteQuery = Nothing
End Function

' اجرای INSERT/UPDATE/DELETE Query
Public Function ExecuteNonQuery(query As String) As Long
    On Error GoTo ErrorHandler
    
    If Not m_isConnected Then
        HandleError CONST_ERROR_DATABASE_CONNECTION, "اتصال به پایگاه داده برقرار نیست", "ExecuteNonQuery"
        ExecuteNonQuery = -1
        Exit Function
    End If
    
    Dim startTime As Double
    startTime = Timer
    
    m_lastQuery = query
    
    ' اجرای Query
    m_connection.Execute query
    
    m_lastQueryTime = Timer - startTime
    
    ' برگرداندن تعداد رکوردهای تحت تاثیر
    ExecuteNonQuery = m_connection.RecordsAffected
    
    DebugPrint "Non-query executed. Affected rows: " & ExecuteNonQuery & ". Time: " & Format(m_lastQueryTime, "0.000s")
    Exit Function
    
ErrorHandler:
    HandleError Err.Number, Err.Description, "ExecuteNonQuery"
    ExecuteNonQuery = -1
End Function

' ============================================
' متدهای کمکی
' ============================================

' برگرداندن تعداد رکوردهای جدول
Public Function GetTableRecordCount(tableName As String) As Long
    On Error GoTo ErrorHandler
    
    Dim query As String
    query = "SELECT COUNT(*) as cnt FROM " & tableName
    
    Dim recordset As Object
    Set recordset = ExecuteQuery(query)
    
    If Not recordset Is Nothing And Not recordset.EOF Then
        GetTableRecordCount = recordset("cnt").Value
        recordset.Close
    Else
        GetTableRecordCount = 0
    End If
    
    Exit Function
    
ErrorHandler:
    GetTableRecordCount = -1
End Function

' بررسی وجود جدول
Public Function TableExists(tableName As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim query As String
    query = "SELECT COUNT(*) as cnt FROM MSysObjects WHERE Name='" & tableName & "'"
    
    Dim recordset As Object
    Set recordset = ExecuteQuery(query)
    
    If Not recordset Is Nothing And Not recordset.EOF Then
        If recordset("cnt").Value > 0 Then
            TableExists = True
        Else
            TableExists = False
        End If
        recordset.Close
    Else
        TableExists = False
    End If
    
    Exit Function
    
ErrorHandler:
    TableExists = False
End Function

' برگرداندن تمام جداول
Public Function GetAllTables() As Variant
    On Error GoTo ErrorHandler
    
    Dim query As String
    query = "SELECT Name FROM MSysObjects WHERE Type=1 AND Name NOT LIKE 'MSys*' ORDER BY Name"
    
    Dim recordset As Object
    Set recordset = ExecuteQuery(query)
    
    Dim tables() As String
    Dim i As Integer
    i = 0
    
    If Not recordset Is Nothing Then
        While Not recordset.EOF
            ReDim Preserve tables(i)
            tables(i) = recordset("Name").Value
            recordset.MoveNext
            i = i + 1
        Wend
        recordset.Close
    End If
    
    GetAllTables = tables
    Exit Function
    
ErrorHandler:
    GetAllTables = Array()
End Function

' بررسی وجود فیلد در جدول
Public Function FieldExists(tableName As String, fieldName As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim recordset As Object
    Set recordset = ExecuteQuery("SELECT * FROM " & tableName & " LIMIT 1")
    
    If Not recordset Is Nothing Then
        On Error Resume Next
        Dim value
        value = recordset(fieldName).Value
        
        If Err.Number = 0 Then
            FieldExists = True
        Else
            FieldExists = False
        End If
        
        recordset.Close
    Else
        FieldExists = False
    End If
    
    Exit Function
    
ErrorHandler:
    FieldExists = False
End Function

' ============================================
' متدهای Transaction
' ============================================

' شروع Transaction
Public Sub BeginTransaction()
    On Error Resume Next
    If m_isConnected Then
        m_connection.BeginTrans
        DebugPrint "Transaction started"
    End If
End Sub

' تایید Transaction
Public Sub CommitTransaction()
    On Error Resume Next
    If m_isConnected Then
        m_connection.CommitTrans
        DebugPrint "Transaction committed"
    End If
End Sub

' عقب‌نشینی Transaction
Public Sub RollbackTransaction()
    On Error Resume Next
    If m_isConnected Then
        m_connection.RollbackTrans
        DebugPrint "Transaction rolled back"
    End If
End Sub

' ============================================
' متدهای بخش‌بندی
' ============================================

' نمایش اطلاعات Database
Public Sub ShowDatabaseInfo()
    Dim info As String
    info = "===== Database Information =====" & vbCrLf & vbCrLf
    info = info & "Backend Path: " & m_backendPath & vbCrLf
    info = info & "Is Connected: " & IIf(m_isConnected, "بله", "خیر") & vbCrLf
    info = info & "Last Query Time: " & Format(m_lastQueryTime, "0.000s") & vbCrLf
    info = info & vbCrLf
    info = info & "Last Query:" & vbCrLf
    info = info & m_lastQuery
    
    MsgBox info, vbInformation, "اطلاعات پایگاه داده"
End Sub
