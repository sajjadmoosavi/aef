# 📚 توضیح فازهای توسعه (PHASES)

## فاز 01: معماری و طراحی سیستم

### 🎯 هدف
تعریف معماری کامل AEF و طراحی ساختار سیستم

### 📋 مشمولات

#### 1. معماری سه‌لایه (3-Tier Architecture)

```
┌─────────────────────────────────────────────────────┐
│              Presentation Layer                      │
│  (Ribbon, Forms, Reports, Dashboard)               │
│  Frontend.accdb / Frontend.accde                    │
└────────────────────┬────────────────────────────────┘
                     │
         ┌───────────┴──────────┐
         │ Business Logic Layer │
         │ (VBA Classes)        │
         │ (Core Modules)       │
         └───────────┬──────────┘
                     │
┌────────────────────┴────────────────────────────────┐
│              Data Access Layer                       │
│  Backend.accdb (رمزگذاری‌شده)                      │
│  Tables, Queries, Views                            │
└─────────────────────────────────────────────────────┘
```

#### 2. معماری اجزا (Component Architecture)

```
AEF Core
├── Security System
│   ├── Authentication (ورود)
│   ├── Authorization (دسترسی‌بندی)
│   ├── Encryption (رمزگذاری)
│   └── Audit Logging (ثبت فعالیت)
│
├── Configuration Engine
│   ├── Config.ini Parser
│   ├── Settings Manager
│   └── Environment Detection
│
├── Database Engine
│   ├── Connection Manager
│   ├── Auto-Relink
│   ├── Schema Manager
│   └── Query Builder
│
├── User Management
│   ├── User Registry
│   ├── Role Manager
│   ├── Permission Manager
│   └── Session Manager
│
├── System Management
│   ├── Backup Manager
│   ├── Restore Manager
│   ├── Auto-Update
│   └── Logger
│
├── UI Layer
│   ├── Ribbon Manager
│   ├── Form Manager
│   ├── Report Engine
│   └── Dashboard
│
└── Plugin System
    ├── Plugin Loader
    ├── Plugin Registry
    └── Plugin API
```

#### 3. جریان داده (Data Flow)

```
User Action (Form)
        ↓
Business Logic Layer (Class)
        ↓
Validation & Security Check
        ↓
Database Operation (SQL)
        ↓
Backend Database (Encrypted)
        ↓
Response & Logging
        ↓
UI Update & User Feedback
```

### 🗂️ ساختار فایل‌ها

```
AEF/
├── README.md
├── ROADMAP.md
├── PHASES.md
├── CHANGELOG.md
│
├── Phase-01-Architecture/
│   ├── README.md
│   ├── Architecture.md
│   ├── Structure.md
│   ├── Components.md
│   ├── DataFlow.md
│   └── Diagrams/
│       ├── Architecture.png
│       ├── Components.png
│       └── DataFlow.png
│
├── Core/
│   └── Classes/
│       └── clsBase.cls (Base Class)
│
├── Database/
│   └── Schema/
│       └── Core-Tables.sql
│
└── Documentation/
    └── Architecture.md
```

### 📝 نام‌گذاری و قوانین

#### Naming Conventions

```
Classes:         cls{Name}
Modules:         mod{Name}
Forms:           frm{Name}
Reports:         rpt{Name}
Tables:          tbl{Name}
Queries:         qry{Name}
Variables:       {type}{Name}
Constants:       CONST_{NAME}
Functions:       fnc{Name}
Procedures:      sub{Name}
```

#### Prefixes

```
str  = String
int  = Integer
lng  = Long
dbl  = Double
bln  = Boolean
dte  = Date
obj  = Object
col  = Collection
frm  = Form
dbs  = Database
rst  = Recordset
```

### 🔄 چرخه توسعه

```
1. Design (طراحی)
2. Implementation (پیاده‌سازی)
3. Testing (تست)
4. Documentation (مستندات)
5. Review (بررسی)
6. Release (انتشار)
```

### ✅ Checklist فاز 01

- [ ] معماری تایید شده
- [ ] Diagrams ترسیم شده
- [ ] Naming Conventions تعیین شده
- [ ] Folder Structure آماده
- [ ] Base Classes ایجاد شده
- [ ] README.md کامل
- [ ] Phase-02 آماده

---

## فاز 02: موتور Config

### 🎯 هدف
ایجاد سیستم تنظیمات مرکزی Config.ini

### 📋 مشمولات

#### Config.ini ساختار

```ini
[Database]
BackendPath=\\SERVER\Shared\AEF\Backend.accdb
BackendPassword=encrypted_password
AutoRelink=1

[Server]
ServerName=SERVER
SharePath=\Shared\AEF

[Security]
EncryptionKey=your_key_here
SessionTimeout=30

[Email]
SMTPServer=smtp.gmail.com
SMTPPort=587
FromEmail=noreply@company.com

[Backup]
BackupPath=\\SERVER\Shared\AEF\Backups
DailyBackup=1
WeeklyBackup=1
MonthlyBackup=1

[Logging]
LogLevel=1
LogPath=\\SERVER\Shared\AEF\Logs
MaxLogSize=10

[System]
AppVersion=1.0.0
AppName=AEF
Language=FA
```

#### کلاس clsConfig

```vba
Public Class clsConfig
    Private Const INI_FILE = "Config.ini"
    
    Public Property BackendPath As String
    Public Property BackendPassword As String
    Public Property ServerName As String
    
    Public Function LoadConfig() As Boolean
    Public Function SaveConfig() As Boolean
    Public Function GetValue(section, key) As String
    Public Sub SetValue(section, key, value)
End Class
```

### ✅ Checklist فاز 02

- [ ] Config.ini Template ایجاد
- [ ] clsConfig نوشته شده
- [ ] GetValue/SetValue عملیاتی
- [ ] LoadConfig/SaveConfig کار می‌کنند
- [ ] Error Handling اضافه شده
- [ ] تست کامل انجام شده

---

## فاز 03: موتور پایگاه داده

### 🎯 هدف
ایجاد سیستم اتصال و مدیریت پایگاه داده

### 📋 مشمولات

#### جداول اصلی

```sql
-- کاربران
CREATE TABLE tblUsers (
    UserID AUTOINCREMENT PRIMARY KEY,
    Username TEXT NOT NULL UNIQUE,
    PasswordHash TEXT NOT NULL,
    FullName TEXT,
    Email TEXT,
    IsActive BOOLEAN DEFAULT TRUE,
    CreatedDate DATE DEFAULT TODAY(),
    LastLogin DATE
);

-- نقش‌ها
CREATE TABLE tblRoles (
    RoleID AUTOINCREMENT PRIMARY KEY,
    RoleName TEXT NOT NULL UNIQUE,
    Description TEXT,
    IsActive BOOLEAN DEFAULT TRUE
);

-- دسترسی‌ها
CREATE TABLE tblPermissions (
    PermissionID AUTOINCREMENT PRIMARY KEY,
    PermissionName TEXT NOT NULL UNIQUE,
    PermissionCode TEXT NOT NULL UNIQUE,
    Description TEXT
);

-- نسبت نقش-دسترسی
CREATE TABLE tblRolePermissions (
    RoleID LONG,
    PermissionID LONG,
    PRIMARY KEY (RoleID, PermissionID),
    FOREIGN KEY (RoleID) REFERENCES tblRoles(RoleID),
    FOREIGN KEY (PermissionID) REFERENCES tblPermissions(PermissionID)
);

-- جلسات
CREATE TABLE tblSessions (
    SessionID AUTOINCREMENT PRIMARY KEY,
    UserID LONG,
    LoginTime DATE,
    LogoutTime DATE,
    ComputerName TEXT,
    IPAddress TEXT,
    IsActive BOOLEAN DEFAULT TRUE,
    FOREIGN KEY (UserID) REFERENCES tblUsers(UserID)
);

-- لاگ فعالیت
CREATE TABLE tblActivityLog (
    LogID AUTOINCREMENT PRIMARY KEY,
    UserID LONG,
    Activity TEXT,
    Table_Name TEXT,
    RecordID LONG,
    OldValue TEXT,
    NewValue TEXT,
    Timestamp DATE DEFAULT NOW(),
    FOREIGN KEY (UserID) REFERENCES tblUsers(UserID)
);

-- تنظیمات سیستم
CREATE TABLE tblSystemSettings (
    SettingID AUTOINCREMENT PRIMARY KEY,
    SettingKey TEXT NOT NULL UNIQUE,
    SettingValue TEXT,
    SettingType TEXT,
    CreatedDate DATE DEFAULT TODAY(),
    ModifiedDate DATE
);
```

#### کلاس clsDatabase

```vba
Public Class clsDatabase
    Private objConnection As Object
    
    Public Function Connect(path, password) As Boolean
    Public Function Disconnect() As Boolean
    Public Function ExecuteQuery(sql) As Recordset
    Public Function ExecuteNonQuery(sql) As Boolean
    Public Function GetRecordset(tableName) As Recordset
End Class
```

### ✅ Checklist فاز 03

- [ ] Database Schema تعریف شده
- [ ] تمام جداول ایجاد شده
- [ ] Relationships تعریف شده
- [ ] clsDatabase نوشته شده
- [ ] Connect/Disconnect کار می‌کنند
- [ ] تست کامل انجام شده

---

## فاز 04: نصاب و راه‌اندازی

### 🎯 هدف
ایجاد نصاب خودکار برای راه‌اندازی سیستم

### 📋 مشمولات

#### نصاب (Setup.vbs)

```vbs
' AEF Setup Script
' Copy files
' Create database
' Initialize settings
' Create shortcuts
' Set permissions
```

### ✅ Checklist فاز 04

- [ ] Setup.vbs نوشته شده
- [ ] نصاب کار می‌کند
- [ ] فایل‌ها کپی می‌شوند
- [ ] پوشه‌ها ایجاد می‌شوند
- [ ] تست کامل انجام شده

---

## فاز 05: سیستم لاگ و Audit

### 🎯 هدف
ایجاد سیستم ثبت تمام فعالیت‌ها

### 📋 مشمولات

#### کلاس clsLogger

```vba
Public Class clsLogger
    Public Sub LogActivity(userID, activity, tableName, recordID)
    Public Sub LogError(errorNumber, errorDescription, procedure)
    Public Function GetLogs(userID, fromDate, toDate) As Recordset
    Public Sub CleanOldLogs(daysOld)
End Class
```

### ✅ Checklist فاز 05

- [ ] clsLogger نوشته شده
- [ ] LogActivity کار می‌کند
- [ ] LogError کار می‌کند
- [ ] تست کامل انجام شده

---

## فاز 06: سیستم ورود (Login)

### 🎯 هدف
ایجاد سیستم ورود امن برای کاربران

### 📋 مشمولات

#### فرم Login (frmLogin)

```vba
Private Sub btnLogin_Click()
    Dim user As New clsUser
    If user.Login(Me.txtUsername.Value, Me.txtPassword.Value) Then
        MsgBox "ورود موفق"
        DoCmd.OpenForm "frmMain"
    Else
        MsgBox "نام کاربری یا رمز اشتباه"
    End If
End Sub
```

### ✅ Checklist فاز 06

- [ ] frmLogin ایجاد شده
- [ ] clsUser نوشته شده
- [ ] Login عملیاتی
- [ ] تست کامل انجام شده

---

## 📊 خلاصه فازها

| فاز | موضوع | تعداد فایل | تخمین زمان |
|-----|--------|-----------|----------|
| 01 | معماری | 5 | 3 ساعت |
| 02 | Config | 2 | 2 ساعت |
| 03 | Database | 3 | 3 ساعت |
| 04 | Installer | 2 | 2 ساعت |
| 05 | Logger | 2 | 2 ساعت |
| 06 | Login | 2 | 2 ساعت |
| 07 | Security | 3 | 3 ساعت |
| 08 | Users | 3 | 3 ساعت |
| 09 | Permissions | 2 | 2 ساعت |
| 10 | Sessions | 2 | 2 ساعت |

---

**آپدیت: 1405/04/30**
