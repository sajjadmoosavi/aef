# 🎯 فاز 01: معماری و طراحی سیستم

## مقدمه

در این فاز، ما معماری کامل **AEF (Access Enterprise Framework)** را طراحی میکنیم. این فاز بنیاد تمام فازهای بعدی است.

---

## 📊 معماری سیستم

### 1. معماری 3 لایه (3-Tier Architecture)

```
┌─────────────────────────────────────────────────────────────┐
│                  PRESENTATION LAYER                         │
│                   (رابط کاربری)                             │
│                                                             │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐      │
│  │  Ribbon UI   │  │   Forms      │  │  Reports     │      │
│  │  (نوار ابزار)│  │  (فرم‌ها)     │  │ (گزارش‌ها)   │      │
│  └──────────────┘  └──────────────┘  └──────────────┘      │
│                                                             │
│  Frontend.accdb / Frontend.accde                            │
│  (فایل فرانت‌اند)                                          │
└────────────────────────┬────────────────────────────────────┘
                         │
                         ▼
┌─────────────────────────────────────────────────────────────┐
│               BUSINESS LOGIC LAYER                          │
│                 (منطق کسب‌وکار)                             │
│                                                             │
│  ┌──────────────────────────────────────────────────────┐   │
│  │              VBA Classes & Modules                   │   │
│  │                                                      │   │
│  │  • clsUser (کاربر)                                  │   │
│  │  • clsRole (نقش)                                    │   │
│  │  • clsPermission (دسترسی)                           │   │
│  │  • clsSession (جلسه)                                │   │
│  │  • clsDatabase (پایگاه داده)                        │   │
│  │  • clsLogger (لاگ)                                  │   │
│  │  • clsBackup (بکاپ)                                 │   │
│  │  • clsEncryption (رمزگذاری)                         │   │
│  │  • clsNotification (اطلاع‌رسانی)                     │   │
│  │  • و...                                             │   │
│  │                                                      │   │
│  └──────────────────────────────────────────────────────┘   │
│                                                             │
└────────────────────────┬────────────────────────────────────┘
                         │
                         ▼
┌─────────────────────────────────────────────────────────────┐
│               DATA ACCESS LAYER                             │
│              (لایه دسترسی به داده)                          │
│                                                             │
│  Backend.accdb (رمزگذاری‌شده)                              │
│                                                             │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐      │
│  │   Tables     │  │   Queries    │  │   Views      │      │
│  │  (جداول)     │  │  (پرس‌و‌جو)  │  │ (نماها)     │      │
│  └──────────────┘  └──────────────┘  └──────────────┘      │
│                                                             │
└─────────────────────────────────────────────────────────────┘
```

### 2. جریان داده (Data Flow)

```
  ┌─────────────────────────────────────────────────────────┐
  │ 1. کاربر یک کار انجام می‌دهد                           │
  │    (مثلاً: روی دکمه کلیک می‌کند)                        │
  └────────────────────┬────────────────────────────────────┘
                       ▼
  ┌─────────────────────────────────────────────────────────┐
  │ 2. فرم (Form) رویداد را دریافت می‌کند                 │
  │    (مثلاً: btnSave_Click)                               │
  └────────────────────┬────────────────────────────────────┘
                       ▼
  ┌─────────────────────────────────────────────────────────┐
  │ 3. کلاس (Class) فراخوانی می‌شود                        │
  │    (مثلاً: Dim user As New clsUser)                     │
  └────────────────────┬────────────────────────────────────┘
                       ▼
  ┌─────────────────────────────────────────────────────────┐
  │ 4. اعتبارسنجی (Validation) انجام می‌شود               │
  │    (بررسی صحت داده‌ها)                                 │
  └────────────────────┬────────────────────────────────────┘
                       ▼
  ┌─────────────────────────────────────────────────────────┐
  │ 5. بررسی دسترسی (Permission Check)                   │
  │    (کاربر اجازه دارد یا نه؟)                            │
  └───────��────────────┬────────────────────────────────────┘
                       ▼
  ┌─────────────────────────────────────────────────────────┐
  │ 6. دستور SQL ایجاد می‌شود                             │
  │    (مثلاً: UPDATE tblUsers SET ...)                     │
  └────────────────────┬────────────────────────────────────┘
                       ▼
  ┌─────────────────────────────────────────────────────────┐
  │ 7. دستور به Backend اجرا می‌شود                       │
  │    (Backend.accdb)                                      │
  └────────────────────┬────────────────────────────────────┘
                       ▼
  ┌────────────────────────────────────────────────────────���┐
  │ 8. داده‌های ایجاد/تغییر می‌یابند                      │
  │    (INSERT, UPDATE, DELETE)                             │
  └────────────────────┬────────────────────────────────────┘
                       ▼
  ┌─────────────────────────────────────────────────────────┐
  │ 9. فعالیت در لاگ ثبت می‌شود                           │
  │    (tblActivityLog)                                     │
  └────────────────────┬────────────────────────────────────┘
                       ▼
  ┌─────────────────────────────────────────────────────────┐
  │ 10. نتیجه به کاربر نمایش داده می‌شود                 │
  │     (Message Box یا UI Update)                          │
  └─────────────────────────────────────────────────────────┘
```

---

## 🏗️ اجزای سیستم (Components)

### Core Components

#### 1. **Security Component** (مؤلفه امنیتی)
```
┌─────────────────────────────────┐
│     Security Component          │
├─────────────────────────────────┤
│ • Authentication (ورود)        │
│   └─ clsAuth                    │
│                                 │
│ • Authorization (دسترسی‌بندی)    │
│   └─ clsPermission              │
│                                 │
│ • Encryption (رمزگذاری)        │
│   └─ clsEncryption              │
│                                 │
│ • Audit Logging (ثبت فعالیت)   │
│   └─ clsLogger                  │
└─────────────────────────────────┘
```

#### 2. **Configuration Component** (مؤلفه پیکربندی)
```
┌─────────────────────────────────┐
│   Configuration Component       │
├─────────────────────────────────┤
│ • Config.ini Parser             │
│   └─ clsConfig                  │
│                                 │
│ • Settings Manager              │
│   └─ clsSetting                 │
│                                 │
│ • Environment Detection         │
│   └─ clsEnvironment             │
└─────────────────────────────────┘
```

#### 3. **Database Component** (مؤلفه پایگاه داده)
```
┌─────────────────────────────────┐
│    Database Component           │
├─────────────────────────────────┤
│ • Connection Manager            │
│   └─ clsDatabase                │
│                                 │
│ • Auto-Relink                   │
│   └─ clsRelinker                │
│                                 │
│ • Schema Manager                │
│   └─ clsSchema                  │
│                                 │
│ • Query Builder                 │
│   └─ clsQuery                   │
└─────────────────────────────────┘
```

#### 4. **User Management Component** (مؤلفه مدیریت کاربران)
```
┌─────────────────────────────────┐
│  User Management Component      │
├─────────────────────────────────┤
│ • User Registry                 │
│   └─ clsUser                    │
│                                 │
│ • Role Manager                  │
│   └─ clsRole                    │
│                                 │
│ • Permission Manager            │
│   └─ clsPermission              │
│                                 │
│ • Session Manager               │
│   └─ clsSession                 │
└─────────────────────────────────┘
```

#### 5. **System Management Component** (مؤلفه مدیریت سیستم)
```
┌─────────────────────────────────┐
│  System Management Component    │
├─────────────────────────────────┤
│ • Backup Manager                │
│   └─ clsBackup                  │
│                                 │
│ • Restore Manager               │
│   └─ clsRestore                 │
│                                 │
│ • Auto-Update                   │
│   └─ clsUpdater                 │
│                                 │
│ • Logger                        │
│   └─ clsLogger                  │
└─────────────────────────────────┘
```

#### 6. **UI Component** (مؤلفه رابط کاربری)
```
┌─────────────────────────────────┐
│      UI Component               │
├─────────────────────────────────┤
│ • Ribbon Manager                │
│   └─ clsRibbon                  │
│                                 │
│ • Form Manager                  │
│   └─ clsFormManager             │
│                                 │
│ • Report Engine                 │
│   └─ clsReportEngine            │
│                                 │
│ • Dashboard                     │
│   └─ frmDashboard               │
└─────────────────────────────────┘
```

#### 7. **Plugin System Component** (مؤلفه Plugin)
```
┌─────────────────────────────────┐
│   Plugin System Component       │
├─────────────────────────────────┤
│ • Plugin Loader                 │
│   └─ clsPluginLoader            │
│                                 │
│ • Plugin Registry               │
│   └─ clsPluginRegistry          │
│                                 │
│ • Plugin Interface              │
│   └─ IPlugin (Interface)        │
└─────────────────────────────────┘
```

---

## 🗂️ ساختار فایل‌ها و پوشه‌ها

```
AEF/
│
├── 📄 README.md
├── 📄 ROADMAP.md
├── 📄 PHASES.md
├── 📄 CHANGELOG.md
├── 📄 LICENSE
│
├── 📁 Phase-01-Architecture/
│   ├── 📄 README.md ✅ (THIS FILE)
│   ├── 📄 Architecture.md
│   ├── 📄 Structure.md
│   ├── 📄 Components.md
│   ├── 📄 NamingConventions.md
│   └── 📁 Diagrams/
│       ├── 📊 Architecture.png
│       ├── 📊 DataFlow.png
│       └── 📊 Components.png
│
├── 📁 Phase-02-Config-Engine/
│   ├── 📄 README.md
│   └── 🔧 (Files will be added)
│
├── 📁 Phase-03-Database-Engine/
│   ├── 📄 README.md
│   └── 🔧 (Files will be added)
│
├── 📁 ... (تا Phase-25)
│
├── 📁 Core/
│   ├── 📁 Classes/
│   │   ├── 📝 clsBase.cls
│   │   ├── 📝 clsUser.cls
│   │   ├── 📝 clsRole.cls
│   │   ├── 📝 clsSession.cls
│   │   ├── 📝 clsDatabase.cls
│   │   ├── 📝 clsConfig.cls
│   │   ├── 📝 clsLogger.cls
│   │   ├── 📝 clsPermission.cls
│   │   ├── 📝 clsBackup.cls
│   │   ├── 📝 clsEncryption.cls
│   │   └── 📝 clsNotification.cls
│   │
│   └── 📁 Modules/
│       ├── 📝 modConstants.bas
│       ├── 📝 modGlobals.bas
│       ├── 📝 modUtility.bas
│       └── 📝 modDateConvert.bas
│
├── 📁 Security/
│   ├── 📝 clsAuth.cls
│   ├── 📝 clsEncryption.cls
│   └── 📝 clsPermission.cls
│
├── 📁 Database/
│   ├── 📁 Schema/
│   │   ├── 📝 CoreTables.sql
│   │   ├── 📝 SecurityTables.sql
│   │   ├── 📝 AuditTables.sql
│   │   └── 📝 RelationShips.sql
│   │
│   └── 🔒 Backend.accdb (Encrypted)
│
├── 📁 Frontend/
│   ├── 🔐 AEF.accdb (Development)
│   ├── 🔒 AEF.accde (Production - Compiled)
│   ├── 📁 Forms/
│   │   ├── 📝 frmMain.frm
│   │   ├── 📝 frmLogin.frm
│   │   ├── 📝 frmUserManager.frm
│   │   └── 📝 ...
│   │
│   ├── 📁 Reports/
│   │   ├── 📝 rptActivity.rpt
│   │   ├── 📝 rptUsers.rpt
│   │   └── 📝 ...
│   │
│   └── 📁 Modules/
│       ├── 📝 modMain.bas
│       ├── 📝 modRibbon.bas
│       └── 📝 ...
│
├── 📁 Plugins/
│   ├── 📁 MeterReading/
│   │   ├── 📄 README.md
│   │   ├── 📝 clsMeterReading.cls
│   │   └── 📝 frmMeterReading.frm
│   │
│   ├── 📁 Subscribers/
│   │   ├── 📄 README.md
│   │   ├── 📝 clsSubscriber.cls
│   │   └── 📝 frmSubscribers.frm
│   │
│   ├── 📁 Billing/
│   │   ├── 📄 README.md
│   │   └── 📝 ...
│   │
│   └── 📁 Reports/
│       ├── 📄 README.md
│       └── 📝 ...
│
├── 📁 Tools/
│   ├── 🔧 Setup.vbs (نصاب)
│   ├── 🔧 Backup.vbs (بکاپ)
│   ├── 🔧 Update.vbs (به‌روزرسانی)
│   ├── 🔧 Uninstall.vbs (حذف)
│   └── 🔧 ...
│
├── 📁 Configuration/
│   ├── 📝 Config.ini (نمونه)
│   ├── 📝 Settings.xml
│   └── 📝 ...
│
├── 📁 Documentation/
│   ├── 📄 Installation.md
│   ├── 📄 UserGuide.md
│   ├── 📄 AdminGuide.md
│   ├── 📄 DeveloperGuide.md
│   ├── 📄 API.md
│   ├── 📄 PluginDevelopment.md
│   └── 📄 ...
│
├── 📁 Examples/
│   ├── 📁 MeterReading-Example/
│   ├── 📁 Subscribers-Example/
│   └── 📁 Billing-Example/
│
└── 📁 Backups/
    ├── 📁 Daily/
    ├── 📁 Weekly/
    └── 📁 Monthly/
```

---

## 📝 قوانین نام‌گذاری (Naming Conventions)

### الف) نام‌گذاری کلاس‌ها (Classes)

```vba
' Format: cls{Name}
' Examples:
clsUser              ' کلاس کاربر
clsRole              ' کلاس نقش
clsDatabase          ' کلاس پایگاه داده
clsLogger            ' کلاس لاگ
clsBackup            ' کلاس بکاپ
clsEncryption        ' کلاس رمزگذاری
```

### ب) نام‌گذاری ماژول‌ها (Modules)

```vba
' Format: mod{Name}
' Examples:
modConstants         ' ثابت‌ها
modGlobals           ' متغیرهای سراسری
modUtility           ' توابع کمکی
modDateConvert       ' تبدیل تاریخ
modReporting         ' گزارش‌ها
```

### ج) نام‌گذاری فرم‌ها (Forms)

```vba
' Format: frm{Name}
' Examples:
frmMain              ' فرم اصلی
frmLogin             ' فرم ورود
frmUserManager       ' فرم مدیریت کاربران
frmDashboard         ' فرم داشبورد
```

### د) نام‌گذاری گزارش‌ها (Reports)

```vba
' Format: rpt{Name}
' Examples:
rptUsers             ' گزارش کاربران
rptActivity          ' گزارش فعالیت
rptAudit             ' گزارش Audit
```

### ه) نام‌گذاری جداول (Tables)

```sql
' Format: tbl{Name}
' Examples:
tblUsers             ' جدول کاربران
tblRoles             ' جدول نقش‌ها
tblPermissions       ' جدول دسترسی‌ها
tblActivityLog       ' جدول لاگ فعالیت
```

### و) نام‌گذاری پرس‌و‌جوها (Queries)

```sql
' Format: qry{Name}
' Examples:
qryActiveUsers       ' کاربران فعال
qryUserPermissions   ' دسترسی‌های کاربر
qryActivityReport    ' گزارش فعالیت
```

### ز) نام‌گذاری متغیرها (Variables)

```vba
' Format: {type}{Name}
' Examples:
strUsername          ' String - نام کاربری
intUserID            ' Integer - شناسه کاربر
lngRecordCount       ' Long - تعداد رکوردها
dblSalary            ' Double - حقوق
blnIsActive          ' Boolean - فعال است
dteLoginDate         ' Date - تاریخ ورود
objDatabase          ' Object - پایگاه داده
colUsers             ' Collection - مجموعه کاربران
frmMain              ' Form - فرم
rstUsers             ' Recordset - مجموعه رکوردها
```

### ح) نام‌گذاری توابع (Functions)

```vba
' Format: fnc{Name}
' Examples:
fncValidateEmail     ' بررسی ایمیل
fncGeneratePassword  ' تولید رمز
fncConvertDate       ' تبدیل تاریخ
fncCheckPermission   ' بررسی دسترسی
```

### ط) نام‌گذاری رویه‌ها (Procedures/Subroutines)

```vba
' Format: sub{Name}
' Examples:
subInitialize        ' شروع سیستم
subLoadData          ' بارگذاری داده‌ها
subSaveChanges       ' ذخیره تغییرات
subRefreshUI         ' بروزرسانی رابط کاربری
```

### ی) نام‌گذاری ثابت‌ها (Constants)

```vba
' Format: CONST_{NAME}
' Examples:
CONST_APP_NAME       = "AEF"
CONST_APP_VERSION    = "1.0.0"
CONST_MAX_LOGIN_ATTEMPTS = 3
CONST_SESSION_TIMEOUT = 30 ' minutes
CONST_MIN_PASSWORD_LENGTH = 8
```

---

## ✅ Checklist فاز 01

- [x] معماری سیستم تعریف شده
- [x] 3-Tier Architecture طراحی شده
- [x] Data Flow تعریف شده
- [x] Components مشخص شده
- [x] ساختار فایل‌ها تعیین شده
- [x] Naming Conventions تعریف شده
- [x] README.md نوشته شده
- [ ] Diagrams ترسیم شده (PNG)
- [ ] Architecture.md نوشته شده
- [ ] Components.md نوشته شده
- [ ] NamingConventions.md نوشته شده

---

## 🚀 مرحله بعدی

بعد از تکمیل این فاز، ما به **فاز 02: موتور Config** می‌رویم که شامل:
- Config.ini Parser
- Settings Manager
- clsConfig Class

---

## 📞 سؤالات و بحث

اگر سؤالی دارید:
1. یک GitHub Issue ایجاد کنید
2. برچسب `Phase-01` اضافه کنید
3. توضیح دقیق سؤال دهید

---

**آپدیت: 1405/04/30**
**نویسنده: Sajjad Moosavi**
**وضعیت: ✅ تکمیل شده**
