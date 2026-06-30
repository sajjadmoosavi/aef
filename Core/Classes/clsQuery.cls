VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsQuery"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

' ============================================
' کلاس سازنده Query (Query Builder)
' AEF Framework - Phase 03
' ============================================
' این کلاس برای ساخت Query به صورت programmatic استفاده می‌شود
' ============================================

Option Explicit

Inherits clsBase

' متغیرهای خصوصی
Private m_selectFields As New Collection
Private m_fromTable As String
Private m_whereConditions As New Collection
Private m_orderByFields As New Collection
Private m_joinStatements As New Collection
Private m_limit As Long
Private m_offset As Long
Private m_distinct As Boolean

' ============================================
' Properties
' ============================================

Public Property Get FromTable() As String
    FromTable = m_fromTable
End Property

Public Property Let FromTable(value As String)
    m_fromTable = value
End Property

Public Property Get Limit() As Long
    Limit = m_limit
End Property

Public Property Let Limit(value As Long)
    m_limit = value
End Property

Public Property Get Offset() As Long
    Offset = m_offset
End Property

Public Property Let Offset(value As Long)
    m_offset = value
End Property

Public Property Get Distinct() As Boolean
    Distinct = m_distinct
End Property

Public Property Let Distinct(value As Boolean)
    m_distinct = value
End Property

' ============================================
' Initialization
' ============================================

Private Sub Class_Initialize()
    MyBase.Class_Initialize
    
    m_fromTable = ""
    m_limit = 0
    m_offset = 0
    m_distinct = False
    
    DebugPrint "clsQuery Initialized"
End Sub

' ============================================
' متدهای SELECT
' ============================================

' اضافه کردن فیلد به SELECT
Public Sub AddSelectField(fieldName As String)
    On Error Resume Next
    m_selectFields.Add fieldName
    DebugPrint "Select field added: " & fieldName
End Sub

' اضافه کردن چندین فیلد
Public Sub AddSelectFields(ParamArray fieldNames())
    Dim i As Integer
    For i = LBound(fieldNames) To UBound(fieldNames)
        AddSelectField fieldNames(i)
    Next i
End Sub

' پاکسازی فیلدهای انتخاب شده
Public Sub ClearSelectFields()
    Set m_selectFields = New Collection
End Sub

' ============================================
' متدهای WHERE
' ============================================

' اضافه کردن شرط WHERE
Public Sub AddWhereCondition(fieldName As String, operator As String, value As Variant, Optional isNumeric As Boolean = False)
    On Error Resume Next
    
    Dim condition As String
    
    ' تبدیل مقدار به متن مناسب
    Dim stringValue As String
    If IsNull(value) Then
        stringValue = "NULL"
        If LCase(operator) = "<>" Then
            operator = "IS NOT"
        Else
            operator = "IS"
        End If
    ElseIf isNumeric Then
        stringValue = CStr(value)
    Else
        stringValue = "'" & Replace(CStr(value), "'", "''") & "'"
    End If
    
    ' ساخت شرط
    condition = fieldName & " " & operator & " " & stringValue
    
    m_whereConditions.Add condition
    DebugPrint "Where condition added: " & condition
End Sub

' اضافه کردن شرط IN
Public Sub AddWhereIn(fieldName As String, values As Variant)
    On Error Resume Next
    
    Dim valueList As String
    Dim i As Integer
    
    If IsArray(values) Then
        For i = LBound(values) To UBound(values)
            If i > LBound(values) Then valueList = valueList & ","
            If IsNumeric(CStr(values(i))) Then
                valueList = valueList & values(i)
            Else
                valueList = valueList & "'" & Replace(CStr(values(i)), "'", "''") & "'"
            End If
        Next i
    End If
    
    Dim condition As String
    condition = fieldName & " IN (" & valueList & ")"
    m_whereConditions.Add condition
    DebugPrint "Where IN condition added: " & condition
End Sub

' پاکسازی شرایط WHERE
Public Sub ClearWhereConditions()
    Set m_whereConditions = New Collection
End Sub

' ============================================
' متدهای ORDER BY
' ============================================

' اضافه کردن ترتیب
Public Sub AddOrderBy(fieldName As String, Optional descending As Boolean = False)
    On Error Resume Next
    
    Dim orderField As String
    orderField = fieldName & IIf(descending, " DESC", " ASC")
    m_orderByFields.Add orderField
    DebugPrint "Order by added: " & orderField
End Sub

' پاکسازی ترتیب‌ها
Public Sub ClearOrderBy()
    Set m_orderByFields = New Collection
End Sub

' ============================================
' متدهای JOIN
' ============================================

' اضافه کردن JOIN
Public Sub AddJoin(joinType As String, tableName As String, onCondition As String)
    On Error Resume Next
    
    Dim joinStatement As String
    joinStatement = joinType & " JOIN " & tableName & " ON " & onCondition
    m_joinStatements.Add joinStatement
    DebugPrint "Join added: " & joinStatement
End Sub

' پاکسازی JOIN‌ها
Public Sub ClearJoins()
    Set m_joinStatements = New Collection
End Sub

' ============================================
' متد اصلی: ساخت Query
' ============================================

' ساخت Query نهایی
Public Function BuildQuery() As String
    On Error GoTo ErrorHandler
    
    Dim query As String
    Dim i As Integer
    
    ' بررسی که FromTable تعریف شده است
    If m_fromTable = "" Then
        HandleError CONST_ERROR_GENERAL, "FromTable تعریف نشده است", "BuildQuery"
        BuildQuery = ""
        Exit Function
    End If
    
    ' ساخت SELECT
    query = "SELECT "
    If m_distinct Then query = query & "DISTINCT "
    
    If m_selectFields.Count = 0 Then
        query = query & "*"
    Else
        For i = 1 To m_selectFields.Count
            If i > 1 Then query = query & ", "
            query = query & m_selectFields(i)
        Next i
    End If
    
    ' ساخت FROM
    query = query & " FROM " & m_fromTable
    
    ' ساخت JOIN‌ها
    For i = 1 To m_joinStatements.Count
        query = query & " " & m_joinStatements(i)
    Next i
    
    ' ساخت WHERE
    If m_whereConditions.Count > 0 Then
        query = query & " WHERE "
        For i = 1 To m_whereConditions.Count
            If i > 1 Then query = query & " AND "
            query = query & m_whereConditions(i)
        Next i
    End If
    
    ' ساخت ORDER BY
    If m_orderByFields.Count > 0 Then
        query = query & " ORDER BY "
        For i = 1 To m_orderByFields.Count
            If i > 1 Then query = query & ", "
            query = query & m_orderByFields(i)
        Next i
    End If
    
    ' اضافه کردن LIMIT و OFFSET (برای Access)
    If m_limit > 0 Then
        query = query & " LIMIT " & m_limit
        If m_offset > 0 Then
            query = query & " OFFSET " & m_offset
        End If
    End If
    
    DebugPrint "Query built: " & query
    BuildQuery = query
    Exit Function
    
ErrorHandler:
    BuildQuery = ""
End Function

' ============================================
' متدهای کمکی
' ============================================

' پاکسازی کل Query
Public Sub Clear()
    ClearSelectFields
    ClearWhereConditions
    ClearOrderBy
    ClearJoins
    m_fromTable = ""
    m_limit = 0
    m_offset = 0
    m_distinct = False
    DebugPrint "Query cleared"
End Sub

' نمایش Query
Public Sub ShowQuery()
    Dim query As String
    query = BuildQuery()
    MsgBox query, vbInformation, "Query"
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
