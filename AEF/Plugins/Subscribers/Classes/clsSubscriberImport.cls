VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsSubscriberImport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'================================================================================
' clsSubscriberImport
' موتور واردات داده مشترکین از اکسل — کاملاً Data-Driven
' هیچ اسم ستون هاردکد شده‌ای ندارد؛ همه‌چیز از tblImportFieldMapping خوانده می‌شود
'================================================================================

'--- عضوهای خصوصی -------------------------------------------------------------
Private mLastError           As String
Private mStagingTableName    As String
Private mInsertedCount       As Long
Private mUpdatedCount        As Long
Private mSkippedCount        As Long
Private mTotalRows           As Long
Private mBatchID             As Long
Private mRowWarnings         As String

'--- آرایه‌های Mapping (بارگذاری شده از tblImportFieldMapping) -----------------
Private mExcelHeaders()      As String   ' هدر اکسل
Private mDBFields()          As String   ' نام فیلد در دیتابیس
Private mDataTypes()         As String   ' نوع داده: Text, Number, ShamsiDate, ...
Private mMapCount            As Long     ' تعداد فیلدهای Map شده
Private mKeyExcelHeader      As String   ' هدر اکسل کلید اصلی
Private mKeyDBField          As String   ' نام فیلد کلید اصلی در دیتابیس

'================================================================================
' Properties (فقط خواندنی)
'================================================================================

Public Property Get LastError() As String
    LastError = mLastError
End Property

Public Property Get InsertedCount() As Long
    InsertedCount = mInsertedCount
End Property

Public Property Get UpdatedCount() As Long
    UpdatedCount = mUpdatedCount
End Property

Public Property Get SkippedCount() As Long
    SkippedCount = mSkippedCount
End Property

Public Property Get RowWarnings() As String
    RowWarnings = mRowWarnings
End Property

'================================================================================
' ImportFromExcel — نقطه ورود اصلی
'================================================================================

Public Function ImportFromExcel(ByVal ExcelFilePath As String, _
                                 ByVal UserName As String) As Boolean
    Dim db As DAO.Database
    Dim ws As DAO.Workspace
    
    On Error GoTo ErrHandler
    
    ' 1) اعتبارسنجی فایل
    If Dir(ExcelFilePath, vbNormal) = "" Then
        mLastError = "فایل اکسل یافت نشد: " & ExcelFilePath
        ImportFromExcel = False
        Exit Function
    End If
    
    ' 2) ساخت نام جدول Staging یکتا
    mStagingTableName = "zzz_ImportStaging_" & Format(Now(), "yymmddhhnnss")
    mInsertedCount = 0
    mUpdatedCount = 0
    mSkippedCount = 0
    mTotalRows = 0
    mRowWarnings = ""
    mBatchID = 0
    
    Set db = CurrentDb
    Set ws = DBEngine.Workspaces(0)
    
    ' 3) TransferSpreadsheet → جدول Staging
    DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel12, _
        mStagingTableName, ExcelFilePath, True
    
    mTotalRows = db.TableDefs(mStagingTableName).RecordCount
    If mTotalRows = 0 Then
        mLastError = "فایل اکسل خالی است."
        CleanupStaging db
        ImportFromExcel = False
        Exit Function
    End If
    
    ' 4) بارگذاری Mapping
    If Not LoadFieldMapping(db) Then
        CleanupStaging db
        ImportFromExcel = False
        Exit Function
    End If
    
    ' 5) نرمال‌سازی ستون کلید
    NormalizeKeyColumn db
    
    ' 6) بررسی کلیدهای تکراری در Staging
    If FindDuplicateKeys(db) Then
        mLastError = "کلید تکراری در فایل اکسل یافت شد (AEF_Key). واردات متوقف شد."
        CleanupStaging db
        ImportFromExcel = False
        Exit Function
    End If
    
    ' 7) تبدیل تاریخ‌های شمسی در Staging
    PrepareShamsiDateColumns db
    
    ' 8) ایجاد رکورد Draft در tblImportBatches
    mBatchID = CreateDraftBatch(db, ExcelFilePath, UserName)
    If mBatchID = 0 Then
        mLastError = "خطا در ایجاد رکورد Batch."
        CleanupStaging db
        ImportFromExcel = False
        Exit Function
    End If
    
    ' 9) تراکنش: Update + Insert
    Dim sqlUpdate As String
    Dim sqlInsert As String
    
    sqlUpdate = BuildUpdateSql(db)
    sqlInsert = BuildInsertSql(db)
    
    ws.BeginTrans
    
    On Error GoTo TransErrHandler
    
    ' اجرای Update با Retry
    mUpdatedCount = modConcurrency.ExecuteWithRetry(db, sqlUpdate)
    
    ' اجرای Insert با Retry
    mInsertedCount = modConcurrency.ExecuteWithRetry(db, sqlInsert)
    
    ' 10) FinalizeBatch
    FinalizeBatch db, mBatchID, mInsertedCount, mUpdatedCount, mTotalRows
    
    ws.CommitTrans
    
    ' 11) پاک‌سازی Staging
    CleanupStaging db
    
    ImportFromExcel = True
    Exit Function
    
TransErrHandler:
    ws.Rollback
    LogFailedBatch db, mBatchID, Err.Description
    mLastError = "خطا در تراکنش واردات: " & Err.Description
    CleanupStaging db
    ImportFromExcel = False
    Exit Function
    
ErrHandler:
    mLastError = "خطای عمومی: " & Err.Description & " (شماره " & Err.Number & ")"
    ImportFromExcel = False
End Function

'================================================================================
' LoadFieldMapping — خواندن تنظیمات Mapping از tblImportFieldMapping
' خروجی: آرایه‌های mExcelHeaders, mDBFields, mDataTypes, mMapCount و کلیدها
'================================================================================

Private Function LoadFieldMapping(ByVal db As DAO.Database) As Boolean
    Dim rs As DAO.Recordset
    Dim sql As String
    Dim i As Long
    
    On Error GoTo ErrHandler
    
    ' فقط فیلدهای فعال را بخوان، مرتب‌سازی بر اساس DisplayOrder
    sql = "SELECT ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField " & _
          "FROM tblImportFieldMapping " & _
          "WHERE IsActive = True " & _
          "ORDER BY DisplayOrder"
    
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)
    
    If rs.EOF Then
        mLastError = "هیچ فیلد Mapping فعال در tblImportFieldMapping یافت نشد."
        LoadFieldMapping = False
        rs.Close
        Exit Function
    End If
    
    rs.MoveLast
    mMapCount = rs.RecordCount
    rs.MoveFirst
    
    ReDim mExcelHeaders(0 To mMapCount - 1)
    ReDim mDBFields(0 To mMapCount - 1)
    ReDim mDataTypes(0 To mMapCount - 1)
    
    mKeyExcelHeader = ""
    mKeyDBField = ""
    
    For i = 0 To mMapCount - 1
        mExcelHeaders(i) = Nz(rs!ExcelColumnHeader, "")
        mDBFields(i) = Nz(rs!DBFieldName, "")
        mDataTypes(i) = Nz(rs!FieldDataType, "Text")
        
        ' شناسایی فیلد کلید
        If Nz(rs!IsKeyField, False) = True Then
            mKeyExcelHeader = mExcelHeaders(i)
            mKeyDBField = mDBFields(i)
        End If
        
        rs.MoveNext
    Next i
    
    rs.Close
    
    If mKeyExcelHeader = "" Or mKeyDBField = "" Then
        mLastError = "فیلد کلید (IsKeyField=True) در tblImportFieldMapping تعریف نشده است."
        LoadFieldMapping = False
        Exit Function
    End If
    
    LoadFieldMapping = True
    Exit Function
    
ErrHandler:
    mLastError = "خطا در LoadFieldMapping: " & Err.Description
    LoadFieldMapping = False
End Function

'================================================================================
' FindStagingFieldName — یافتن نام واقعی فیلد در جدول Staging
' مقایسه case-insensitive + نرمال‌سازی (فاصله‌ها، زیرخط، نیم‌فاصله)
'================================================================================

Private Function FindStagingFieldName(ByVal db As DAO.Database, _
                                       ByVal TargetHeader As String) As String
    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field
    Dim normalizedTarget As String
    
    normalizedTarget = NormalizeForCompare(TargetHeader)
    
    Set tdf = db.TableDefs(mStagingTableName)
    
    For Each fld In tdf.Fields
        If NormalizeForCompare(fld.Name) = normalizedTarget Then
            FindStagingFieldName = fld.Name
            Exit Function
        End If
    Next fld
    
    ' یافت نشد — خالی برمی‌گرداند
    FindStagingFieldName = ""
End Function

'================================================================================
' NormalizeForCompare — نرمال‌سازی رشته برای مقایسه
'================================================================================

Private Function NormalizeForCompare(ByVal strInput As String) As String
    Dim result As String
    result = strInput
    ' حذف فاصله‌های اضافی
    result = Replace(result, " ", "")
    result = Replace(result, Chr(160), "")  ' نیم‌فاصله
    result = Replace(result, "_", "")
    result = Replace(result, "-", "")
    result = Replace(result, Chr(8204), "")  ' Zero-width non-joiner
    result = LCase(Trim(result))
    NormalizeForCompare = result
End Function

'================================================================================
' NormalizeKeyColumn — ساخت ستون AEF_Key از ستون کلید اکسل
' اگر کلید عددی است، تبدیل به Text می‌شود تا با ShomareEshtrak هماهنگ باشد
'================================================================================

Private Sub NormalizeKeyColumn(ByVal db As DAO.Database)
    Dim stagingKeyField As String
    Dim sql As String
    
    stagingKeyField = FindStagingFieldName(db, mKeyExcelHeader)
    
    If stagingKeyField = "" Then
        mLastError = "ستون کلید '" & mKeyExcelHeader & "' در اکسل یافت نشد."
        Exit Sub
    End If
    
    ' ساخت ستون AEF_Key در Staging (همیشه Text)
    On Error Resume Next
    db.Execute "ALTER TABLE [" & mStagingTableName & "] ADD COLUMN AEF_Key TEXT(255)"
    On Error GoTo 0
    
    ' پر کردن AEF_Key — تبدیل عدد به رشته اگر لازم باشد
    sql = "UPDATE [" & mStagingTableName & "] SET AEF_Key = CStr([" & stagingKeyField & "])"
    db.Execute sql, dbFailOnError
    
    ' حذف مقادیر null
    sql = "UPDATE [" & mStagingTableName & "] SET AEF_Key = '' WHERE AEF_Key IS NULL"
    db.Execute sql, dbFailOnError
End Sub

'================================================================================
' FindDuplicateKeys — بررسی کلیدهای تکراری در Staging
' بازگرداندن True = تکراری وجود دارد
'================================================================================

Private Function FindDuplicateKeys(ByVal db As DAO.Database) As Boolean
    Dim rs As DAO.Recordset
    Dim sql As String
    Dim dupCount As Long
    
    On Error GoTo ErrHandler
    
    sql = "SELECT AEF_Key, Count(*) AS Cnt " & _
          "FROM [" & mStagingTableName & "] " & _
          "WHERE AEF_Key <> '' " & _
          "GROUP BY AEF_Key " & _
          "HAVING Count(*) > 1"
    
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)
    
    If Not rs.EOF Then
        rs.MoveLast
        dupCount = rs.RecordCount
        mRowWarnings = "تعداد " & dupCount & " کلید تکراری در فایل اکسل."
        FindDuplicateKeys = True
    Else
        FindDuplicateKeys = False
    End If
    
    rs.Close
    Exit Function
    
ErrHandler:
    FindDuplicateKeys = False
End Function

'================================================================================
' PrepareShamsiDateColumns — تبدیل set-based تاریخ‌های شمسی به میلادی
' برای هر فیلد ShamsiDate، ستون AEF_Greg_* در Staging ساخته شده و مقداردهی می‌شود
'================================================================================

Private Sub PrepareShamsiDateColumns(ByVal db As DAO.Database)
    Dim i As Long
    Dim stagingField As String
    Dim gregColName As String
    Dim sql As String
    
    For i = 0 To mMapCount - 1
        If mDataTypes(i) = "ShamsiDate" Then
            stagingField = FindStagingFieldName(db, mExcelHeaders(i))
            If stagingField <> "" Then
                gregColName = "AEF_Greg_" & mDBFields(i)
                
                ' ساخت ستون گریگوری
                On Error Resume Next
                db.Execute "ALTER TABLE [" & mStagingTableName & _
                           "] ADD COLUMN [" & gregColName & "] DATETIME"
                On Error GoTo 0
                
                ' تبدیل تاریخ شمسی به میلادی (set-based)
                sql = "UPDATE [" & mStagingTableName & "] SET [" & gregColName & "] = " & _
                      "SafeShamsiToGregorian([" & stagingField & "]) " & _
                      "WHERE [" & stagingField & "] IS NOT NULL " & _
                      "AND [" & stagingField & "] <> ''"
                db.Execute sql, dbFailOnError
            End If
        End If
    Next i
End Sub

'================================================================================
' BuildUpdateSql — ساخت پرس‌وجوی UPDATE داینامیک
' UPDATE tblSubscribers INNER JOIN [Staging] ON ShomareEshtrak=AEF_Key SET ...
'================================================================================

Private Function BuildUpdateSql(ByVal db As DAO.Database) As String
    Dim i As Long
    Dim stagingField As String
    Dim setClauses As String
    Dim gregColName As String
    
    ' ساخت بخش SET برای هر فیلد غیر-کلید
    For i = 0 To mMapCount - 1
        If Not IsKeyMapping(i) Then
            stagingField = FindStagingFieldName(db, mExcelHeaders(i))
            If stagingField <> "" Then
                If mDataTypes(i) = "ShamsiDate" Then
                    ' استفاده از ستون گریگوری که قبلاً ساخته شد
                    gregColName = "AEF_Greg_" & mDBFields(i)
                    setClauses = setClauses & ", [" & mDBFields(i) & "] = [" & _
                                 mStagingTableName & "].[" & gregColName & "]"
                Else
                    setClauses = setClauses & ", [" & mDBFields(i) & "] = [" & _
                                 mStagingTableName & "].[" & stagingField & "]"
                End If
            End If
        End If
    Next i
    
    ' اضافه کردن ModifiedDate و LastImportBatchID
    If Len(setClauses) > 0 Then
        setClauses = Mid(setClauses, 3)  ' حذف اولین ", "
    End If
    setClauses = setClauses & _
        ", ModifiedDate = " & "#" & modPersianDate.GregorianNow() & "#" & _
        ", LastImportBatchID = " & mBatchID
    
    BuildUpdateSql = "UPDATE tblSubscribers INNER JOIN [" & mStagingTableName & _
        "] ON tblSubscribers.[" & mKeyDBField & "] = [" & mStagingTableName & "].AEF_Key " & _
        "SET " & setClauses
End Function

'================================================================================
' BuildInsertSql — ساخت پرس‌وجوی INSERT داینامیک
' INSERT INTO tblSubscribers SELECT ... FROM [Staging] LEFT JOIN tblSubscribers
' WHERE SubscriberID IS NULL (رکوردهایی که در جدول اصلی نیستند)
'================================================================================

Private Function BuildInsertSql(ByVal db As DAO.Database) As String
    Dim i As Long
    Dim stagingField As String
    Dim gregColName As String
    Dim selectCols As String
    Dim fromCols As String
    
    For i = 0 To mMapCount - 1
        stagingField = FindStagingFieldName(db, mExcelHeaders(i))
        If stagingField <> "" Then
            selectCols = selectCols & ", [" & mDBFields(i) & "]"
            
            If mDataTypes(i) = "ShamsiDate" Then
                ' استفاده از ستون گریگوری
                gregColName = "AEF_Greg_" & mDBFields(i)
                fromCols = fromCols & ", [" & mStagingTableName & "].[" & gregColName & "]"
            ElseIf mDataTypes(i) = "Number" Then
                ' اطمینان از نوع عددی
                fromCols = fromCols & ", Val([" & mStagingTableName & "].[" & stagingField & "])"
            Else
                ' Text و سایر انواع
                fromCols = fromCols & ", [" & mStagingTableName & "].[" & stagingField & "]"
            End If
        End If
    Next i
    
    ' اضافه کردن فیلدهای سیستمی
    selectCols = selectCols & _
        ", CreatedDate" & _
        ", ModifiedDate" & _
        ", LastImportBatchID" & _
        ", IsActive"
    
    fromCols = fromCols & _
        ", #" & modPersianDate.GregorianNow() & "#" & _
        ", #" & modPersianDate.GregorianNow() & "#" & _
        ", " & mBatchID & _
        ", True"
    
    ' حذف اولین ", "
    If Len(selectCols) > 0 Then selectCols = Mid(selectCols, 3)
    If Len(fromCols) > 0 Then fromCols = Mid(fromCols, 3)
    
    BuildInsertSql = "INSERT INTO tblSubscribers (" & selectCols & ") " & _
        "SELECT " & fromCols & " " & _
        "FROM [" & mStagingTableName & "] " & _
        "LEFT JOIN tblSubscribers " & _
        "ON tblSubscribers.[" & mKeyDBField & "] = [" & mStagingTableName & "].AEF_Key " & _
        "WHERE tblSubscribers.SubscriberID IS NULL"
End Function

'================================================================================
' IsKeyMapping — آیا این فیلد Mapping شده، فیلد کلید اصلی است؟
'================================================================================

Private Function IsKeyMapping(ByVal Index As Long) As Boolean
    IsKeyMapping = (mDBFields(Index) = mKeyDBField)
End Function

'================================================================================
' CreateDraftBatch — ایجاد رکورد اولیه در tblImportBatches
'================================================================================

Private Function CreateDraftBatch(ByVal db As DAO.Database, _
                                   ByVal FilePath As String, _
                                   ByVal UserName As String) As Long
    Dim rs As DAO.Recordset
    Dim sql As String
    
    On Error GoTo ErrHandler
    
    sql = "INSERT INTO tblImportBatches (ImportDate, FileName, ImportedBy, Status, RecordCount) " & _
          "VALUES (" & _
          "#" & modPersianDate.GregorianNow() & "#, " & _
          "'" & Replace(FilePath, "'", "''") & "', " & _
          "'" & Replace(UserName, "'", "''") & "', " & _
          "'Draft', " & _
          mTotalRows & ")"
    
    db.Execute sql, dbFailOnError
    
    ' دریافت ID رکورد ایجاد شده
    sql = "SELECT @@IDENTITY"
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)
    If Not rs.EOF Then
        CreateDraftBatch = Nz(rs(0), 0)
    Else
        CreateDraftBatch = 0
    End If
    rs.Close
    
    Exit Function
    
ErrHandler:
    CreateDraftBatch = 0
End Function

'================================================================================
' FinalizeBatch — بروزرسانی رکورد Batch پس از موفقیت
'================================================================================

Private Sub FinalizeBatch(ByVal db As DAO.Database, _
                           ByVal BatchID As Long, _
                           ByVal InsertedCount As Long, _
                           ByVal UpdatedCount As Long, _
                           ByVal TotalRows As Long)
    Dim sql As String
    
    sql = "UPDATE tblImportBatches SET " & _
          "Status = 'Completed', " & _
          "InsertedCount = " & InsertedCount & ", " & _
          "UpdatedCount = " & UpdatedCount & ", " & _
          "SkippedCount = " & (TotalRows - InsertedCount - UpdatedCount) & ", " & _
          "CompletedDate = #" & modPersianDate.GregorianNow() & "# " & _
          "WHERE ImportBatchID = " & BatchID
    
    db.Execute sql, dbFailOnError
End Sub

'================================================================================
' LogFailedBatch — ثبت خطا در رکورد Batch
'================================================================================

Private Sub LogFailedBatch(ByVal db As DAO.Database, _
                            ByVal BatchID As Long, _
                            ByVal ErrorMessage As String)
    Dim sql As String
    Dim safeMsg As String
    
    safeMsg = Left(Replace(ErrorMessage, "'", "''"), 500)
    
    If BatchID > 0 Then
        sql = "UPDATE tblImportBatches SET " & _
              "Status = 'Failed', " & _
              "CompletedDate = #" & modPersianDate.GregorianNow() & "#, " & _
              "ErrorLog = '" & safeMsg & "' " & _
              "WHERE ImportBatchID = " & BatchID
    Else
        ' Batch ساخته نشده بود — رکورد جدید بدون ID
        sql = "INSERT INTO tblImportBatches (ImportDate, Status, CompletedDate, ErrorLog) " & _
              "VALUES (" & _
              "#" & modPersianDate.GregorianNow() & "#, " & _
              "'Failed', " & _
              "#" & modPersianDate.GregorianNow() & "#, " & _
              "'" & safeMsg & "')"
    End If
    
    On Error Resume Next
    db.Execute sql, dbFailOnError
    On Error GoTo 0
End Sub

'================================================================================
' CleanupStaging — حذف جدول Staging موقت
'================================================================================

Private Sub CleanupStaging(ByVal db As DAO.Database)
    On Error Resume Next
    If mStagingTableName <> "" Then
        db.TableDefs.Delete mStagingTableName
    End If
    On Error GoTo 0
    mStagingTableName = ""
End Sub
