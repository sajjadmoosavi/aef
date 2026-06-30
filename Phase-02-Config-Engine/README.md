# 🎯 فاز 02: موتور Config (Configuration Engine)

## مقدمه

در این فاز، ما **موتور پیکربندی (Config Engine)** را میسازیم که تمام تنظیمات سیستم را مدیریت میکند.

---

## 📋 مشمولات فاز 02

### 1. فایل Config.ini
- تنظیمات پایگاه داده
- تنظیمات سرور
- تنظیمات امنیتی
- تنظیمات Email
- تنظیمات Backup
- تنظیمات Logging
- تنظیمات سیستم

### 2. کلاس clsConfig
- خواندن فایل Config.ini
- نوشتن در فایل Config.ini
- دریافت مقدار
- تنظیم مقدار
- اعتبارسنجی تنظیمات

### 3. کلاس clsSetting
- ذخیره‌سازی تنظیمات
- خواندن تنظیمات
- رمزگذاری تنظیمات حساس

---

## 🔧 فایل Config.ini

```ini
[Database]
; مسیر پایگاه داده Backend
BackendPath=\\SERVER\Shared\AEF\Backend.accdb
; رمز پایگاه داده
BackendPassword=YourPassword123
; Server Name
ServerName=SERVER
; Share Path
SharePath=\Shared\AEF
; Auto Relink
AutoRelink=1
; Connection Timeout
ConnectionTimeout=30

[Server]
; نام سرور
ServerName=SERVER
; مسیر Share
SharePath=\Shared\AEF
; Port (اگر لازم باشد)
Port=445

[Security]
; کلید رمزگذاری
EncryptionKey=YourEncryptionKey123
; Session Timeout (دقیقه)
SessionTimeout=30
; Max Login Attempts
MaxLoginAttempts=3
; Require Password Change
RequirePasswordChange=0
; Minimum Password Length
MinPasswordLength=8
; Require Password Complexity
RequireComplexPassword=1

[Email]
; SMTP Server
SMTPServer=smtp.gmail.com
; SMTP Port
SMTPPort=587
; From Email
FromEmail=noreply@company.com
; From Name
FromName=AEF System
; Username
Username=your_email@gmail.com
; Password
Password=your_password
; Use SSL
UseSSL=1
; Timeout
Timeout=30

[Backup]
; مسیر Backup
BackupPath=\\SERVER\Shared\AEF\Backups
; Backup روزانه؟
DailyBackup=1
; Backup هفتگی؟
WeeklyBackup=1
; Backup ماهانه؟
MonthlyBackup=1
; ساعت Backup (24-hour format)
BackupTime=02:00
; Retention Days برای Daily
DailyRetention=7
; Retention Weeks برای Weekly
WeeklyRetention=4
; Retention Months برای Monthly
MonthlyRetention=12

[Logging]
; Log Level (1=Debug, 2=Info, 3=Warning, 4=Error, 5=Critical)
LogLevel=2
; مسیر Log
LogPath=\\SERVER\Shared\AEF\Logs
; Max Log Size (MB)
MaxLogSize=10
; Log Retention (days)
LogRetention=90
; Enable File Logging
EnableFileLogging=1
; Enable Database Logging
EnableDatabaseLogging=1

[System]
; نام App
AppName=AEF
; نسخه App
AppVersion=1.0.0
; زبان (FA=فارسی, EN=انگلیسی)
Language=FA
; فرهنگ لغت
Culture=fa-IR
; Time Zone
TimeZone=Iran Standard Time
; Debug Mode
DebugMode=0
; Maintenance Mode
MaintenanceMode=0
; Maintenance Message
MaintenanceMessage=سیستم در حال تعمیر است

[Plugins]
; Enable Plugins
EnablePlugins=1
; Plugin Folder
PluginFolder=Plugins
; Auto Load Plugins
AutoLoadPlugins=1
```

---

## 💻 کلاس clsConfig

### خصوصیات:
- `ConfigPath` - مسیر فایل Config.ini
- `ConfigData` - داده‌های Config (Dictionary)

### متدها:

#### 1. LoadConfig
```vba
Public Function LoadConfig() As Boolean
```
- فایل Config.ini را بارگذاری میکند
- داده‌ها را در Dictionary ذخیره میکند
- بازمی‌گرداند True اگر موفق بود

#### 2. SaveConfig
```vba
Public Function SaveConfig() As Boolean
```
- تنظیمات را در فایل Config.ini ذخیره میکند
- بازمی‌گرداند True اگر موفق بود

#### 3. GetValue
```vba
Public Function GetValue(section As String, key As String) As String
```
- مقدار را از Config دریافت میکند
- مثال: `GetValue("Database", "BackendPath")`

#### 4. SetValue
```vba
Public Sub SetValue(section As String, key As String, value As String)
```
- مقدار را در Config تنظیم میکند
- مثال: `SetValue "Database", "BackendPath", "C:\\Databases\\Backend.accdb"`

#### 5. GetValueInt
```vba
Public Function GetValueInt(section As String, key As String, defaultValue As Integer) As Integer
```
- مقدار را به Integer تبدیل میکند

#### 6. GetValueBool
```vba
Public Function GetValueBool(section As String, key As String, defaultValue As Boolean) As Boolean
```
- مقدار را به Boolean تبدیل میکند

#### 7. SectionExists
```vba
Public Function SectionExists(section As String) As Boolean
```
- بررسی میکند که آیا بخش موجود است

#### 8. KeyExists
```vba
Public Function KeyExists(section As String, key As String) As Boolean
```
- بررسی میکند که آیا کلید موجود است

---

## 📝 نمونه استفاده

```vba
' ایجاد instance
Dim config As New clsConfig

' بارگذاری Config
If config.LoadConfig() Then
    ' دریافت Backend Path
    Dim backendPath As String
    backendPath = config.GetValue("Database", "BackendPath")
    
    ' دریافت Session Timeout
    Dim timeout As Integer
    timeout = config.GetValueInt("Security", "SessionTimeout", 30)
    
    ' دریافت Auto Relink
    Dim autoRelink As Boolean
    autoRelink = config.GetValueBool("Database", "AutoRelink", True)
    
    ' تنظیم مقدار جدید
    config.SetValue "System", "LastLoginTime", Format(Now(), "yyyy-mm-dd hh:mm:ss")
    
    ' ذخیره Config
    config.SaveConfig()
Else
    MsgBox "خطا در بارگذاری Config"
End If
```

---

## ✅ Checklist فاز 02

- [x] README.md نوشته شده (THIS FILE)
- [ ] Config.ini Template ایجاد شده
- [ ] clsConfig نوشته شده
- [ ] LoadConfig عملیاتی
- [ ] SaveConfig عملیاتی
- [ ] GetValue/SetValue کار میکند
- [ ] اعتبارسنجی تنظیمات اضافه شده
- [ ] تست کامل انجام شده
- [ ] مستندات کامل شده

---

## 🚀 نکات مهم

⚠️ **Encoding**: فایل Config.ini باید UTF-8 با BOM باشد تا از حروف فارسی پشتیبانی کند.

⚠️ **رمز**: رمز پایگاه داده باید رمزگذاری شود (استفاده از clsEncryption)

⚠️ **Backup**: هر زمان Config تغییر کند، نسخه قبلی باید backup شود.

---

## 📞 سؤالات

اگر سؤالی دارید:
1. GitHub Issues ایجاد کنید
2. برچسب `Phase-02` اضافه کنید
3. توضیح دقیق بدهید

---

**آپدیت: 1405/04/30**
**نویسنده: Sajjad Moosavi**
**وضعیت: 🔄 در حال توسعه**
