# 🗄️ فاز 03: موتور پایگاه داده (Database Engine)

## مقدمه

در این فاز، ما **موتور مدیریت پایگاه داده (Database Engine)** را میسازیم که تمام عملیات دسترسی به پایگاه داده را مدیریت میکند.

---

## 📋 مشمولات فاز 03

### 1. کلاس clsDatabase
- اتصال به پایگاه داده
- مدیریت Connection
- اجرای Query
- اجرای Update/Insert/Delete
- بستن اتصال

### 2. کلاس clsQuery
- ساخت Query به صورت programmatic
- Filter کردن داده‌ها
- Sorting
- Pagination

### 3. کلاس clsRelinker
- تصحیح مسیر خودکار
- Auto-relink
- تشخیص مسیر صحیح

### 4. کلاس clsRecordset
- کار با Recordset
- بروزرسانی رکوردها
- حذف رکوردها

---

## 🔧 کلاس‌های اصلی

### clsDatabase

#### ویژگی‌ها:
- `Connection` - اتصال ADODB
- `IsConnected` - وضعیت اتصال
- `LastQueryTime` - مدت زمان اجرای آخرین Query

#### متدها:

**1. ConnectToDatabase**
```vba
Public Function ConnectToDatabase() As Boolean
```
- اتصال به Backend.accdb
- بررسی وجود فایل
- ایجاد Connection string

**2. DisconnectDatabase**
```vba
Public Sub DisconnectDatabase()
```
- بستن اتصال
- پاکسازی منابع

**3. ExecuteQuery**
```vba
Public Function ExecuteQuery(query As String) As ADODB.Recordset
```
- اجرای SELECT Query
- برگرداندن Recordset

**4. ExecuteNonQuery**
```vba
Public Function ExecuteNonQuery(query As String) As Long
```
- اجرای INSERT/UPDATE/DELETE
- برگرداندن تعداد رکوردهای تحت تاثیر

**5. GetTableRecordCount**
```vba
Public Function GetTableRecordCount(tableName As String) As Long
```
- برگرداندن تعداد رکوردهای جدول

**6. TableExists**
```vba
Public Function TableExists(tableName As String) As Boolean
```
- بررسی وجود جدول

---

### clsQuery

#### ویژگی‌ها:
- `SelectFields` - فیلدهای انتخاب شده
- `FromTable` - جدول اصلی
- `WhereConditions` - شرایط WHERE
- `OrderByFields` - ترتیب
- `Limit` - محدوده نتایج

#### متدها:

**1. AddSelectField**
```vba
Public Sub AddSelectField(fieldName As String)
```
- اضافه کردن فیلد به SELECT

**2. AddWhereCondition**
```vba
Public Sub AddWhereCondition(fieldName As String, operator As String, value As String)
```
- اضافه کردن شرط WHERE
- Operators: =, <>, <, >, <=, >=, LIKE, IN

**3. AddOrderBy**
```vba
Public Sub AddOrderBy(fieldName As String, Optional descending As Boolean = False)
```
- اضافه کردن ترتیب

**4. BuildQuery**
```vba
Public Function BuildQuery() As String
```
- ساخت Query نهایی

**5. Clear**
```vba
Public Sub Clear()
```
- پاکسازی Query

---

### clsRelinker

#### متدها:

**1. AutoRelink**
```vba
Public Function AutoRelink() As Boolean
```
- تصحیح خودکار مسیر

**2. FindBackendPath**
```vba
Public Function FindBackendPath() As String
```
- جستجو برای Backend در مسیرهای مختلف

**3. RelinkTables**
```vba
Public Function RelinkTables(newPath As String) As Boolean
```
- Relink کردن تمام جداول

---

## 💻 نمونه استفاده

### مثال 1: اتصال و Query

```vba
Dim db As New clsDatabase
Dim config As New clsConfig

' بارگذاری Config
config.LoadConfig

' تنظیم مسیر Backend
db.BackendPath = config.GetValue("Database", "BackendPath")
db.BackendPassword = config.GetValue("Database", "BackendPassword")

' اتصال به پایگاه داده
If db.ConnectToDatabase() Then
    ' اجرای Query
    Dim rs As ADODB.Recordset
    Set rs = db.ExecuteQuery("SELECT * FROM tblUsers WHERE IsActive = 1")
    
    ' نمایش نتایج
    While Not rs.EOF
        Debug.Print rs("Username").Value
        rs.MoveNext
    Wend
    
    rs.Close
    db.DisconnectDatabase
Else
    MsgBox "خطا در اتصال به پایگاه داده"
End If
```

### مثال 2: استفاده از clsQuery

```vba
Dim db As New clsDatabase
Dim query As New clsQuery

' اتصال
db.ConnectToDatabase

' ساخت Query
With query
    .FromTable = "tblUsers"
    .AddSelectField "UserID"
    .AddSelectField "Username"
    .AddSelectField "FullName"
    .AddWhereCondition "IsActive", "=", "1"
    .AddWhereCondition "Department", "=", "IT"
    .AddOrderBy "FullName", False
End With

' اجرای Query
Dim rs As ADODB.Recordset
Set rs = db.ExecuteQuery(query.BuildQuery())

' پردازش نتایج
Do While Not rs.EOF
    Debug.Print rs("FullName").Value & " - " & rs("Username").Value
    rs.MoveNext
Loop

rs.Close
db.DisconnectDatabase
```

### مثال 3: Insert/Update/Delete

```vba
Dim db As New clsDatabase
db.ConnectToDatabase

' Insert
Dim insertQuery As String
insertQuery = "INSERT INTO tblUsers (Username, PasswordHash, FullName, Email, IsActive) " & _
              "VALUES ('newuser', 'hash123', 'New User', 'new@email.com', 1)"

Dim affectedRows As Long
affectedRows = db.ExecuteNonQuery(insertQuery)
MsgBox "تعداد رکوردهای وارد شده: " & affectedRows

' Update
Dim updateQuery As String
updateQuery = "UPDATE tblUsers SET FullName = 'Updated Name' WHERE UserID = 1"
affectedRows = db.ExecuteNonQuery(updateQuery)

' Delete
Dim deleteQuery As String
deleteQuery = "DELETE FROM tblUsers WHERE UserID = 2"
affectedRows = db.ExecuteNonQuery(deleteQuery)

db.DisconnectDatabase
```

### مثال 4: Auto-relink

```vba
Dim relinker As New clsRelinker

' تصحیح خودکار مسیر
If relinker.AutoRelink() Then
    MsgBox "مسیر پایگاه داده تصحیح شد"
Else
    MsgBox "خطا در تصحیح مسیر"
End If
```

---

## ⚙️ تنظیمات Database

### Connection String

```vba
Provider=Microsoft.ACE.OLEDB.12.0;
Data Source=C:\Databases\Backend.accdb;
Persist Security Info=False;
Jet OLEDB:Database Password=YourPassword;
```

### ADODB Version

- نسخه: 6.1 یا بالاتر
- Reference: Microsoft ActiveX Data Objects 6.1 Library

---

## 🔒 امنیت

### رمزگذاری Password

```vba
' استفاده از clsEncryption
Dim enc As New clsEncryption
Dim encryptedPassword As String
encryptedPassword = enc.Encrypt(dbPassword, encryptionKey)
```

### Parameterized Queries

```vba
' جلوگیری از SQL Injection
Dim cmd As ADODB.Command
Set cmd = New ADODB.Command
With cmd
    .ActiveConnection = db.Connection
    .CommandText = "SELECT * FROM tblUsers WHERE Username = ? AND IsActive = ?"
    .CommandType = adCmdText
    .Parameters.Append .CreateParameter("Username", adVarChar, adParamInput, 50, username)
    .Parameters.Append .CreateParameter("IsActive", adBoolean, adParamInput, , True)
End With
```

---

## ✅ Checklist فاز 03

- [x] README.md نوشته شده (THIS FILE)
- [ ] clsDatabase.cls نوشته شده
- [ ] clsQuery.cls نوشته شده
- [ ] clsRelinker.cls نوشته شده
- [ ] clsRecordset.cls نوشته شده
- [ ] تمام متدها عملیاتی شده
- [ ] Error handling اضافه شده
- [ ] نمونه‌های کاملی فراهم شده
- [ ] تست‌های واحد انجام شده
- [ ] مستندات کامل شده

---

## 📊 معماری Database Engine

```
┌─────────────────────────────────────────┐
│        Application Layer                │
│      (Forms, Reports, etc.)             │
└────────────────┬────────────────────────┘
                 │
                 ▼
┌─────────────────────────────────────────┐
│      Business Logic Layer               │
│    (clsUser, clsRole, etc.)             │
└────────────────┬────────────────────────┘
                 │
                 ▼
┌─────────────────────────────────────────┐
│      Database Engine Layer              │
│                                         │
│  ┌──────────────────��───────────────┐   │
│  │      clsDatabase                 │   │
│  │  • ConnectToDatabase             │   │
│  │  • ExecuteQuery                  │   │
│  │  • ExecuteNonQuery               │   │
│  └──────────────────────────────────┘   │
│                                         │
│  ┌──────────────────────────────────┐   │
│  │      clsQuery                    │   │
│  │  • BuildQuery                    │   │
│  │  • AddWhereCondition             │   │
│  │  • AddOrderBy                    │   │
│  └──────────────────────────────────┘   │
│                                         │
│  ┌──────────────────────────────────┐   │
│  │      clsRelinker                 │   │
│  │  • AutoRelink                    │   │
│  │  • FindBackendPath               │   │
│  └──────────────────────────────────┘   │
└────────────────┬────────────────────────┘
                 │
                 ▼
┌─────────────────────────────────────────┐
│      Data Access Layer (ADODB)          │
└────────────────┬────────────────────────┘
                 │
                 ▼
┌─────────────────────────────────────────┐
│      Backend.accdb (Encrypted)          │
│                                         │
│  • tblUsers                             │
│  • tblRoles                             │
│  • tblPermissions                       │
│  • ... (دیگر جداول)                    │
└─────────────────────────────────────────┘
```

---

## 🚀 مرحله بعدی

**Phase-04: Security Engine** سشامل:
- clsAuth (احراز هویت)
- clsPermission (مدیریت دسترسی)
- clsEncryption (رمزگذاری)
- clsSession (مدیریت جلسات)

---

**آپدیت: 1405/04/30**
**نویسنده: Sajjad Moosavi**
**وضعیت: 🔄 در حال توسعه**
