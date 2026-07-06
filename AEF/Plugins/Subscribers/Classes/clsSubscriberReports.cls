VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsSubscriberReports"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'================================================================================
' clsSubscriberReports
' لایه گزارش‌گیری مشترکین
' همه‌ی توابع DAO.Recordset برمی‌گردانند تا فرم‌ها مستقیم استفاده کنند
'================================================================================

'================================================================================
' GetSubscriberList — دریافت لیست مشترکین با فیلترهای اختیاری
'================================================================================

Public Function GetSubscriberList(Optional ByVal StatusFilter As Variant = Null, _
                                   Optional ByVal SearchText As Variant = Null) As DAO.Recordset
    Dim db As DAO.Database
    Dim sql As String
    Dim whereClause As String
    Dim rs As DAO.Recordset
    
    Set db = CurrentDb
    
    sql = "SELECT " & _
          "SubscriberID, " & _
          "ShomareEshtrak, " & _
          "FullName, " & _
          "Address, " & _
          "AddressCode, " & _
          "Frequency, " & _
          "ConsumptionType, " & _
          "Capacity, " & _
          "Status, " & _
          "MeterSerial, " & _
          "ToShamsi(SubscriptionDate) AS SubscriptionDateSh, " & _
          "ToShamsi(ModifiedDate, True) AS ModifiedDateSh " & _
          "FROM tblSubscribers"
    
    '--- ساخت بخش WHERE ---
    whereClause = ""
    
    ' فیلتر وضعیت
    If Not IsNull(StatusFilter) Then
        If Len(Trim(Nz(StatusFilter, ""))) > 0 Then
            whereClause = whereClause & " AND Status = '" & _
                Replace(CStr(StatusFilter), "'", "''") & "'"
        End If
    End If
    
    ' جستجوی آزاد (شماره اشتراک، نام، شماره کنتور)
    If Not IsNull(SearchText) Then
        If Len(Trim(Nz(SearchText, ""))) > 0 Then
            Dim safeSearch As String
            safeSearch = Replace(CStr(SearchText), "'", "''")
            whereClause = whereClause & " AND (ShomareEshtrak LIKE '%" & safeSearch & "%' " & _
                "OR FullName LIKE '%" & safeSearch & "%' " & _
                "OR MeterSerial LIKE '%" & safeSearch & "%')"
        End If
    End If
    
    ' اضافه کردن WHERE به SQL
    If Len(whereClause) > 0 Then
        whereClause = Mid(whereClause, 6)  ' حذف اولین " AND "
        sql = sql & " WHERE " & whereClause
    End If
    
    sql = sql & " ORDER BY ShomareEshtrak"
    
    ' خواندن Snapshot (غیرقابل ویرایش)
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)
    
    Set GetSubscriberList = rs
End Function

'================================================================================
' FindSubscriberID — یافتن شناسه مشترک بر اساس شماره اشتراک
'================================================================================

Public Function FindSubscriberID(ByVal ShomareEshtrak As String) As Long
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim sql As String
    
    Set db = CurrentDb
    
    sql = "SELECT SubscriberID FROM tblSubscribers " & _
          "WHERE ShomareEshtrak = '" & Replace(ShomareEshtrak, "'", "''") & "'"
    
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)
    
    If Not rs.EOF Then
        FindSubscriberID = Nz(rs!SubscriberID, 0)
    Else
        FindSubscriberID = 0
    End If
    
    rs.Close
End Function

'================================================================================
' GetStatusSummary — تعداد مشترکین به تفکیک وضعیت
'================================================================================

Public Function GetStatusSummary() As DAO.Recordset
    Dim db As DAO.Database
    Dim sql As String
    Dim rs As DAO.Recordset
    
    Set db = CurrentDb
    
    sql = "SELECT Status, Count(*) AS SubscriberCount " & _
          "FROM tblSubscribers " & _
          "GROUP BY Status " & _
          "ORDER BY Count(*) DESC"
    
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)
    
    Set GetStatusSummary = rs
End Function

'================================================================================
' GetImportHistory — دریافت تاریخچه واردات (آخرین N بچ)
'================================================================================

Public Function GetImportHistory(Optional ByVal TopN As Long = 20) As DAO.Recordset
    Dim db As DAO.Database
    Dim sql As String
    Dim rs As DAO.Recordset
    
    Set db = CurrentDb
    
    sql = "SELECT TOP " & TopN & " " & _
          "ImportBatchID, " & _
          "ToShamsi(ImportDate) AS ImportDateSh, " & _
          "FileName, " & _
          "ImportedBy, " & _
          "Status, " & _
          "RecordCount, " & _
          "InsertedCount, " & _
          "UpdatedCount, " & _
          "SkippedCount, " & _
          "ToShamsi(CompletedDate, True) AS CompletedDateSh, " & _
          "ErrorLog " & _
          "FROM tblImportBatches " & _
          "ORDER BY ImportBatchID DESC"
    
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)
    
    Set GetImportHistory = rs
End Function
