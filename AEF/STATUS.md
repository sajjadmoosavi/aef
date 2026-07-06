# وضعیت پروژه AEF — سامانه سازمانی مبتنی بر Access
> آخرین به‌روزرسانی: 1405/04/16 | نسخه: 2.0.0

> **نحوه استفاده:** هر بار فقط این فایل رو به مدل بده و بگو «با توجه به STATUS.md پروژه رو جلو ببر». نیازی به خواندن تمام فایل‌ها نیست.

---

## معماری پروژه

```
AEF/
├── Frontend/           ← فایل فرانت‌اند (AEF_Frontend.accde) — هنوز ساخته نشده
├── Backend/            ← نگهداری فایل‌های accdb بک‌اند — خالی
├── Classes/            ← کلاس‌های VBA (10 فایل)
├── Modules/            ← ماژول‌های استاندارد VBA (9 فایل)
├── UI/                 ← طراحی فرم‌ها (spec + کد VBA در فایل .md)
├── SQL/                ← اسکریپت ساخت جداول بک‌اند (3 فایل)
├── Plugins/Subscribers/← پلاگین مشترکین
└── Deployment/         ← اسکریپت نصب
```

---

## 📊 وضعیت کلی

| دسته | تعداد کل | کامل ✅ | باگ‌دار ⚠️ | خالی ❌ |
|---|---|---|---|---|
| ماژول‌ها (.bas) | 9 | 7 | 2 | 0 |
| کلاس‌ها (.cls) | 10 | 6 | 4 | 0 |
| فرم‌ها (.md) | 19 | 6 | 0 | 13 |
| SQL | 3 | 3 | 0 | 0 |
| فایل‌های پیکربندی | 3 | 3 | 0 | 0 |
| فایل‌های باینری (.accdb) | 3 | 0 | 0 | 3 |

---

## ✅ فایل‌های کامل (نیازی به تغییر ندارند)

### ماژول‌ها
- [x] `Modules/modPersianDate.bas` — تبدیل تاریخ شمسی/میلادی با API ویندوز
- [x] `Modules/modSecurity.bas` — هش SHA-256 رمز عبور با Salt (CryptoAPI)
- [x] `Modules/modBackendSecurity.bas` — XOR obfuscation رمز بک‌اند
- [x] `Modules/modConcurrency.bas` — بازتلاح هنگام قفل گذرا
- [x] `Modules/modBootstrap.bas` — ساخت اولین کاربر مدیر
- [x] `Modules/modMaintenanceMode.bas` — فعال/غیرفعال حالت نگهداری (بعد از رفع gMaintenanceReason)
- [x] `Modules/modErrorHandler.bas` — ثبت خطا + پیام فارسی (بعد از رفع نام ستون‌ها)

### کلاس‌ها
- [x] `Classes/clsConfig.cls` — خواندن/نوشتن Config.ini
- [x] `Classes/clsDatabase.cls` — اتصال و relink جداول
- [x] `Classes/clsDatabaseHealth.cls` — مانیتورینگ سلامت ارتباط
- [x] `Classes/clsPermission.cls` — بررسی سطح دسترسی فرم‌ها
- [x] `Classes/clsAutoUpdate.cls` — بروزرسانی خودکار فرانت‌اند
- [x] `Classes/clsLogger.cls` — ثبت فعالیت (بعد از رفع Optional)
- [x] `Classes/clsSession.cls` — مدیریت نشست (بعد از رفع #)
- [x] `Classes/clsUser.cls` — احراز هویت (بعد از رفع Hash)
- [x] `Classes/clsBackup.cls` — بکاپ/ریستور (بعد از رفع Retention)
- [x] `Classes/clsPluginManager.cls` — مدیریت پلاگین (بعد از رفع mLastError)

### فرم‌ها (کامل با spec + کد VBA)
- [x] `UI/frmLogin.md` — فرم ورود
- [x] `UI/frmDashboard.md` — داشبورد اصلی
- [x] `UI/frmBackupRestore.md` — بکاپ و بازگردانی
- [x] `UI/frmMaintenanceNotice.md` — هشدار قطعی ارتباط
- [x] `UI/frmUserManager.md` — مدیریت کاربران
- [x] `UI/frmSubscriberList.md` — لیست مشترکین

### SQL
- [x] `SQL/01_CreateSystemSchema.sql` — 8 جدول بک‌اند سیستم
- [x] `SQL/02_CreateDataSchema.sql` — 3 جدول بک‌اند داده
- [x] `SQL/03_SeedFormPermissions.sql` — سطح دسترسی فرم‌ها

### پلاگین Subscribers
- [x] `Plugins/Subscribers/Classes/clsSubscriberImport.cls` — موتور Import اکسل
- [x] `Plugins/Subscribers/Classes/clsSubscriberReports.cls` — گزارش‌گیری مشترکین

### سایر
- [x] `Frontend/Config.ini`
- [x] `Frontend/Version.txt`
- [x] `Deployment/Install.vbs`
- [x] `Plugins/Subscribers/SQL/01_CreateSubscribers.sql` (فقط comment — جداول در 02 هستند)

---

## 🔧 باگ‌های رفع‌شده

> این بخش هر بار به‌روز می‌شود. هر آیتم رفع‌شده با ✅ علامت‌گذاری می‌شود.

| # | فایل | مشکل | وضعیت |
|---|---|---|---|
| 1 | `Classes/clsPluginManager.cls` | متغیر `mLastError` تعریف نشده + `Property Get LastError` گم شده | ⬜ |
| 2 | `Classes/clsSession.cls` خط ۱۱۰ | علامت `#` بسته نشده در SQL متد EndSession | ⬜ |
| 3 | `Classes/clsLogger.cls` | پارامترهای `TableName` و `RecordID` در `Log` Optional نیستند | ⬜ |
| 4 | `Classes/clsUser.cls` | رمز عبور plaintext ذخیره می‌شود — باید از `modSecurity.HashPassword` استفاده کند | ⬜ |
| 5 | `Modules/modGlobals.bas` Application_Startup | ۷+ ناهماهنگی نام متد/پراپرتی با کلاس‌ها | ⬜ |
| 6 | `Modules/modRibbonCallbacks.bas` | ارجاع به `modMaintenance` بجای `modMaintenanceMode` (2 مورد) | ⬜ |
| 7 | `Modules/modMaintenanceMode.bas` خط ۹۸ | متغیر سراسری `gMaintenanceReason` تعریف نشده | ⬜ |
| 8 | `Modules/modErrorHandler.bas` | نام ستون‌ها اشتباه: `ErrorDate`→`ErrorDateTime`, `ErrorNumber`→`ErrNumber`, `ErrorDescription`→`ErrDescription` | ⬜ |
| 9 | `Classes/clsBackup.cls` | `WeeklyRetention` و `MonthlyRetention` دریافتی ولی استفاده نمی‌شوند | ⬜ |

---

## ❌ فایل‌های ساخته‌شده

> این بخش هر بار به‌روز می‌شود. هر آیتم ساخته‌شده با ✅ علامت‌گذاری می‌شود.

| # | فایل | توضیح | وضعیت |
|---|---|---|---|
| 1 | `UI/AEF_Ribbon.xml` | Ribbon XML نوار ابزار اصلی | ⬜ |
| 2 | `UI/Ribbon_Setup.md` | راهنمای نصب و تنظیم Ribbon | ⬜ |
| 3 | `UI/frmErrorLog.md` | فرم نمایش لاگ خطاهای فنی | ⬜ |
| 4 | `UI/frmFieldMapping.md` | فرم مدیریت نگاشت فیلدهای Import | ⬜ |
| 5 | `UI/frmSubscriberImport.md` | فرم واردات اکسل مشترکین | ⬜ |
| 6 | `UI/frmOnlineUsersList.md` | فرم لیست کاربران آنلاین | ⬜ |
| 7 | `UI/frmActivityLog.md` | فرم لاگ فعالیت‌ها | ⬜ |
| 8 | `UI/frmPluginManager.md` | فرم مدیریت پلاگین‌ها | ⬜ |

---

## 🚫 کارهایی که فقط دستی در Access انجام می‌شوند (خارج از محدوده سورس متنی)

| کار | توضیح |
|---|---|
| ساخت فایل فرانت‌اند | ایجاد `AEF_Frontend.accdb` در Access و وارد کردن ماژول‌ها/کلاس‌ها/فرم‌ها |
| ساخت فایل بک‌اند سیستم | ایجاد `AEF_Backend_System.accdb` و اجرای `01_CreateSystemSchema.sql` + `03_SeedFormPermissions.sql` |
| ساخت فایل بک‌اند داده | ایجاد `AEF_Backend_Data.accdb` و اجرای `02_CreateDataSchema.sql` |
| لینک جداول | لینک کردن جداول بک‌اند‌ها در فرانت‌اند |
| Ribbon loading | بارگذاری AEF_Ribbon.xml از طریق USysRibbons یا Table |
| ارجاعات Reference | افزودن Microsoft DAO x.x Object Library (اگر نیاز باشد) |

---

## 📝 تاریخچه تغییرات

| تاریخ | عملیات |
|---|---|
| 1405/04/16 | ایجاد فایل STATUS — تحلیل اولیه کامل پروژه |
| ... | ... |
