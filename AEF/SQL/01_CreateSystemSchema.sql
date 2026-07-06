-- ============================================================
-- AEF Backend 1 - SYSTEM (AEF_Backend_System.accdb)
-- جداول امنیتی، کاربران، نقش‌ها، Session، لاگ‌ها، تنظیمات سیستم
--
-- این اسکریپت را در یک فایل Access خالی جدید به نام AEF_Backend_System.accdb اجرا کنید
-- (هر دستور CREATE/INSERT را جداگانه در یک Query در حالت SQL View اجرا کنید)
--
-- نکته مهم: عمداً از DEFAULT NOW() روی فیلدهای تاریخ استفاده نشده. NOW() موتور JET
-- تحت تاثیر Calendar Type ویندوز قرار می‌گیرد. تمام تاریخ‌ها صریحاً از
-- modPersianDate.GregorianNow() در VBA نوشته می‌شوند.
-- ============================================================

-- ---------- جدول نقش‌ها ----------
CREATE TABLE tblRoles (
    RoleID AUTOINCREMENT PRIMARY KEY,
    RoleName TEXT(30) NOT NULL,
    RoleLevel INTEGER NOT NULL,   -- 100=Admin, 75=Manager, 50=Operator, 10=Viewer
    Description TEXT(150)
);

-- ---------- جدول کاربران ----------
-- IsPrimaryAdmin: فقط یک کاربر با این پرچم بکاپ اجباری را هنگام ورود بررسی می‌کند
CREATE TABLE tblUsers (
    UserID AUTOINCREMENT PRIMARY KEY,
    UserName TEXT(50) NOT NULL,
    FullName TEXT(100),
    PasswordHash TEXT(128) NOT NULL,
    PasswordSalt TEXT(64) NOT NULL,
    RoleID LONG NOT NULL,
    IsActive YESNO DEFAULT TRUE,
    IsPrimaryAdmin YESNO DEFAULT FALSE,
    CreatedDate DATETIME,
    LastLoginDate DATETIME,
    FailedLoginCount INTEGER DEFAULT 0,
    LockedUntil DATETIME,
    CONSTRAINT FK_Users_Roles FOREIGN KEY (RoleID) REFERENCES tblRoles(RoleID)
);

-- ---------- جدول Session های فعال / آنلاین ----------
CREATE TABLE tblSessions (
    SessionID AUTOINCREMENT PRIMARY KEY,
    UserID LONG NOT NULL,
    ComputerName TEXT(60),
    WindowsUser TEXT(60),
    LoginTime DATETIME,
    LastHeartbeat DATETIME,
    LogoutTime DATETIME,
    IsActive YESNO DEFAULT TRUE,
    CONSTRAINT FK_Sessions_Users FOREIGN KEY (UserID) REFERENCES tblUsers(UserID)
);

-- ---------- جدول لاگ فعالیت (Audit Log) ----------
CREATE TABLE tblActivityLog (
    LogID AUTOINCREMENT PRIMARY KEY,
    LogDateTime DATETIME,
    UserID LONG,
    UserName TEXT(50),
    ActionType TEXT(50),      -- مثال: "ویرایش مشترک", "ورود", "خروج", "بکاپ"
    TableName TEXT(60),
    RecordID TEXT(50),
    Details MEMO,
    ComputerName TEXT(60)
);

-- ---------- جدول لاگ خطاهای فنی (جدا از ActivityLog) ----------
CREATE TABLE tblErrorLog (
    ErrorID AUTOINCREMENT PRIMARY KEY,
    ErrorDateTime DATETIME,
    ErrNumber LONG,
    ErrDescription MEMO,
    ModuleName TEXT(80),
    ProcedureName TEXT(80),
    AdditionalInfo MEMO,
    UserName TEXT(50),
    ComputerName TEXT(60),
    ErrorRef TEXT(20)          -- شناسه کوتاه نمایشی، مثال: ERR-140513-0930
);

-- ---------- جدول سطح دسترسی فرم‌ها (در نسخه قبلی مفقود بود) ----------
-- اگر رکوردی برای فرمی نباشد، CanOpenForm از DefaultMinLevel استفاده می‌کند
CREATE TABLE tblFormPermissions (
    FormPermissionID AUTOINCREMENT PRIMARY KEY,
    FormName TEXT(80) NOT NULL,
    MinRoleLevel INTEGER NOT NULL,   -- حداقل RoleLevel لازم برای باز کردن این فرم
    Description TEXT(150)
);
CREATE UNIQUE INDEX IX_FormPermissions_FormName ON tblFormPermissions (FormName);

-- ---------- جدول وضعیت سیستم (Maintenance Mode و Flag های سراسری) ----------
-- فقط یک رکورد همیشه باید وجود داشته باشد (Singleton). این جدول برای هماهنگی
-- بین تمام Frontend ها استفاده می‌شود - مثلاً وقتی ادمین بکاپ می‌گیرد، یک رکورد
-- MaintenanceMode=True می‌گذارد تا همه کاربران بلافاصلهً هشدار قطعی را ببینند.
CREATE TABLE tblSystemState (
    StateID AUTOINCREMENT PRIMARY KEY,
    IsMaintenanceMode YESNO DEFAULT FALSE,
    MaintenanceReason TEXT(255),
    MaintenanceStartedBy TEXT(50),
    MaintenanceStartTime DATETIME,
    LastBackupDateTime DATETIME,        -- زمان آخرین بکاپ موفق (هر دو بک‌اند)
    LastBackupBy TEXT(50),
    SchemaVersion TEXT(20)
);

-- داده‌های اولیه نقش‌ها
INSERT INTO tblRoles (RoleName, RoleLevel, Description) VALUES ('Admin', 100, 'مدیر سیستم - دسترسی کامل');
INSERT INTO tblRoles (RoleName, RoleLevel, Description) VALUES ('Manager', 75, 'مدیر - مدیریت کاربران و گزارش‌ها');
INSERT INTO tblRoles (RoleName, RoleLevel, Description) VALUES ('Operator', 50, 'اپراتور - ثبت و ویرایش داده');
INSERT INTO tblRoles (RoleName, RoleLevel, Description) VALUES ('Viewer', 10, 'فقط مشاهده');

-- رکورد Singleton برای tblSystemState (الزاماً باید ساخته شود)
INSERT INTO tblSystemState (IsMaintenanceMode, SchemaVersion) VALUES (FALSE, '2.0.0');

-- ---------- جدول رجیستری پلاگین‌ها ----------
-- در بک‌اند سیستم قرار دارد چون وضعیت پلاگین (فعال/غیرفعال) یک تنظیم سراسری است
CREATE TABLE tblPlugins (
    PluginID AUTOINCREMENT PRIMARY KEY,
    PluginName TEXT(60) NOT NULL,      -- نام فنی یکتا: "Subscribers", "MeterChange", ...
    PluginNameFa TEXT(100),
    Version TEXT(20),
    IsEnabled YESNO DEFAULT TRUE,
    InstallDate DATETIME,
    Description MEMO
);
CREATE UNIQUE INDEX IX_Plugins_Name ON tblPlugins (PluginName);
