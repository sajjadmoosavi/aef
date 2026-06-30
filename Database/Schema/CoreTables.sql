-- ============================================
-- Database Schema - AEF Framework
-- ============================================
-- جداول پایه و اساسی برای AEF
-- تمام جداول به صورت میلادی اطلاعات را ذخیره می‌کنند
-- ============================================

-- ============================================
-- 1. جدول کاربران (tblUsers)
-- ============================================
CREATE TABLE tblUsers (
    UserID AUTOINCREMENT PRIMARY KEY,
    Username TEXT(50) NOT NULL UNIQUE,
    PasswordHash TEXT(500) NOT NULL,
    FullName TEXT(100),
    Email TEXT(100),
    PhoneNumber TEXT(20),
    Department TEXT(100),
    IsActive BOOLEAN DEFAULT TRUE,
    IsLocked BOOLEAN DEFAULT FALSE,
    LoginAttempts INTEGER DEFAULT 0,
    LastLoginDate DATE,
    LastPasswordChangeDate DATE,
    MustChangePassword BOOLEAN DEFAULT FALSE,
    CreatedDate DATE DEFAULT TODAY(),
    CreatedBy TEXT(50),
    ModifiedDate DATE,
    ModifiedBy TEXT(50),
    Notes TEXT(500)
);

-- ============================================
-- 2. جدول نقش‌ها (tblRoles)
-- ============================================
CREATE TABLE tblRoles (
    RoleID AUTOINCREMENT PRIMARY KEY,
    RoleName TEXT(100) NOT NULL UNIQUE,
    RoleCode TEXT(50) NOT NULL UNIQUE,
    Description TEXT(500),
    IsActive BOOLEAN DEFAULT TRUE,
    IsSystemRole BOOLEAN DEFAULT FALSE,
    CreatedDate DATE DEFAULT TODAY(),
    CreatedBy TEXT(50),
    ModifiedDate DATE,
    ModifiedBy TEXT(50)
);

-- ============================================
-- 3. جدول دسترسی‌ها (tblPermissions)
-- ============================================
CREATE TABLE tblPermissions (
    PermissionID AUTOINCREMENT PRIMARY KEY,
    PermissionName TEXT(100) NOT NULL UNIQUE,
    PermissionCode TEXT(100) NOT NULL UNIQUE,
    Description TEXT(500),
    Category TEXT(50),
    IsActive BOOLEAN DEFAULT TRUE,
    CreatedDate DATE DEFAULT TODAY(),
    CreatedBy TEXT(50),
    ModifiedDate DATE,
    ModifiedBy TEXT(50)
);

-- ============================================
-- 4. جدول نسبت نقش-دسترسی (tblRolePermissions)
-- ============================================
CREATE TABLE tblRolePermissions (
    RoleID LONG NOT NULL,
    PermissionID LONG NOT NULL,
    GrantedDate DATE DEFAULT TODAY(),
    GrantedBy TEXT(50),
    PRIMARY KEY (RoleID, PermissionID),
    FOREIGN KEY (RoleID) REFERENCES tblRoles(RoleID),
    FOREIGN KEY (PermissionID) REFERENCES tblPermissions(PermissionID)
);

-- ============================================
-- 5. جدول نسبت کاربر-نقش (tblUserRoles)
-- ============================================
CREATE TABLE tblUserRoles (
    UserID LONG NOT NULL,
    RoleID LONG NOT NULL,
    AssignedDate DATE DEFAULT TODAY(),
    AssignedBy TEXT(50),
    PRIMARY KEY (UserID, RoleID),
    FOREIGN KEY (UserID) REFERENCES tblUsers(UserID),
    FOREIGN KEY (RoleID) REFERENCES tblRoles(RoleID)
);

-- ============================================
-- 6. جدول جلسات (tblSessions)
-- ============================================
CREATE TABLE tblSessions (
    SessionID AUTOINCREMENT PRIMARY KEY,
    UserID LONG NOT NULL,
    LoginTime DATE NOT NULL DEFAULT NOW(),
    LogoutTime DATE,
    ComputerName TEXT(100),
    IPAddress TEXT(50),
    UserAgent TEXT(500),
    IsActive BOOLEAN DEFAULT TRUE,
    SessionToken TEXT(500),
    FOREIGN KEY (UserID) REFERENCES tblUsers(UserID)
);

-- ============================================
-- 7. جدول کاربران آنلاین (tblOnlineUsers)
-- ============================================
CREATE TABLE tblOnlineUsers (
    OnlineUserID AUTOINCREMENT PRIMARY KEY,
    UserID LONG NOT NULL,
    SessionID LONG,
    ComputerName TEXT(100),
    IPAddress TEXT(50),
    LoginTime DATE NOT NULL DEFAULT NOW(),
    LastActivityTime DATE NOT NULL DEFAULT NOW(),
    IsOnline BOOLEAN DEFAULT TRUE,
    FOREIGN KEY (UserID) REFERENCES tblUsers(UserID),
    FOREIGN KEY (SessionID) REFERENCES tblSessions(SessionID)
);

-- ============================================
-- 8. جدول لاگ فعالیت (tblActivityLog)
-- ============================================
CREATE TABLE tblActivityLog (
    LogID AUTOINCREMENT PRIMARY KEY,
    UserID LONG NOT NULL,
    Action TEXT(100),
    TableName TEXT(100),
    RecordID LONG,
    OldValue TEXT(2000),
    NewValue TEXT(2000),
    Description TEXT(500),
    ComputerName TEXT(100),
    IPAddress TEXT(50),
    Timestamp DATE NOT NULL DEFAULT NOW(),
    FOREIGN KEY (UserID) REFERENCES tblUsers(UserID)
);

-- ============================================
-- 9. جدول لاگ خطا (tblErrorLog)
-- ============================================
CREATE TABLE tblErrorLog (
    ErrorLogID AUTOINCREMENT PRIMARY KEY,
    ErrorNumber LONG,
    ErrorDescription TEXT(1000),
    ErrorProcedure TEXT(500),
    UserID LONG,
    ComputerName TEXT(100),
    IPAddress TEXT(50),
    Timestamp DATE NOT NULL DEFAULT NOW(),
    FOREIGN KEY (UserID) REFERENCES tblUsers(UserID)
);

-- ============================================
-- 10. جدول تنظیمات سیستم (tblSystemSettings)
-- ============================================
CREATE TABLE tblSystemSettings (
    SettingID AUTOINCREMENT PRIMARY KEY,
    SettingKey TEXT(100) NOT NULL UNIQUE,
    SettingValue TEXT(500),
    SettingType TEXT(50),
    Description TEXT(500),
    IsEncrypted BOOLEAN DEFAULT FALSE,
    CreatedDate DATE DEFAULT TODAY(),
    ModifiedDate DATE,
    ModifiedBy TEXT(50)
);

-- ============================================
-- 11. جدول تاریخچه بکاپ (tblBackupHistory)
-- ============================================
CREATE TABLE tblBackupHistory (
    BackupID AUTOINCREMENT PRIMARY KEY,
    BackupName TEXT(200) NOT NULL,
    BackupPath TEXT(500),
    BackupType TEXT(50),
    BackupSize LONG,
    BackupDate DATE NOT NULL DEFAULT NOW(),
    BackupBy TEXT(50),
    IsSuccessful BOOLEAN DEFAULT FALSE,
    ErrorMessage TEXT(1000),
    Notes TEXT(500)
);

-- ============================================
-- 12. جدول تاریخچه بازیابی (tblRestoreHistory)
-- ============================================
CREATE TABLE tblRestoreHistory (
    RestoreID AUTOINCREMENT PRIMARY KEY,
    BackupID LONG,
    RestoreDate DATE NOT NULL DEFAULT NOW(),
    RestoreBy TEXT(50),
    IsSuccessful BOOLEAN DEFAULT FALSE,
    ErrorMessage TEXT(1000),
    Notes TEXT(500),
    FOREIGN KEY (BackupID) REFERENCES tblBackupHistory(BackupID)
);

-- ============================================
-- 13. جدول تاریخچه تغییرات (tblChangeLog)
-- ============================================
CREATE TABLE tblChangeLog (
    ChangeID AUTOINCREMENT PRIMARY KEY,
    ChangeType TEXT(50),
    ChangeDescription TEXT(500),
    ChangeDate DATE NOT NULL DEFAULT NOW(),
    ChangedBy TEXT(50),
    Version TEXT(20),
    Notes TEXT(500)
);

-- ============================================
-- 14. جدول پیغام‌های سیستم (tblSystemMessages)
-- ============================================
CREATE TABLE tblSystemMessages (
    MessageID AUTOINCREMENT PRIMARY KEY,
    MessageType TEXT(50),
    MessageTitle TEXT(200),
    MessageBody TEXT(2000),
    MessageDate DATE NOT NULL DEFAULT NOW(),
    IsRead BOOLEAN DEFAULT FALSE,
    ReadBy TEXT(50),
    ReadDate DATE
);

-- ============================================
-- 15. جدول تنظیمات کاربر (tblUserPreferences)
-- ============================================
CREATE TABLE tblUserPreferences (
    PreferenceID AUTOINCREMENT PRIMARY KEY,
    UserID LONG NOT NULL,
    PreferenceKey TEXT(100),
    PreferenceValue TEXT(500),
    FOREIGN KEY (UserID) REFERENCES tblUsers(UserID)
);

-- ============================================
-- Indexes
-- ============================================

CREATE INDEX idx_Users_Username ON tblUsers(Username);
CREATE INDEX idx_Users_Email ON tblUsers(Email);
CREATE INDEX idx_Users_IsActive ON tblUsers(IsActive);
CREATE INDEX idx_Sessions_UserID ON tblSessions(UserID);
CREATE INDEX idx_Sessions_LoginTime ON tblSessions(LoginTime);
CREATE INDEX idx_ActivityLog_UserID ON tblActivityLog(UserID);
CREATE INDEX idx_ActivityLog_Timestamp ON tblActivityLog(Timestamp);
CREATE INDEX idx_ActivityLog_TableName ON tblActivityLog(TableName);
CREATE INDEX idx_ErrorLog_Timestamp ON tblErrorLog(Timestamp);
CREATE INDEX idx_OnlineUsers_UserID ON tblOnlineUsers(UserID);
CREATE INDEX idx_OnlineUsers_IsOnline ON tblOnlineUsers(IsOnline);

-- ============================================
-- Views
-- ============================================

-- نمایی برای نمایش کاربران فعال
CREATE VIEW vwActiveUsers AS
SELECT 
    UserID,
    Username,
    FullName,
    Email,
    Department,
    LastLoginDate
FROM tblUsers
WHERE IsActive = TRUE AND IsLocked = FALSE;

-- نمایی برای نمایش دسترسی‌های هر نقش
CREATE VIEW vwRolePermissions AS
SELECT 
    r.RoleID,
    r.RoleName,
    p.PermissionID,
    p.PermissionName,
    p.PermissionCode,
    p.Category
FROM tblRoles r
INNER JOIN tblRolePermissions rp ON r.RoleID = rp.RoleID
INNER JOIN tblPermissions p ON rp.PermissionID = p.PermissionID
WHERE r.IsActive = TRUE AND p.IsActive = TRUE;

-- نمایی برای نمایش دسترسی‌های هر کاربر
CREATE VIEW vwUserPermissions AS
SELECT 
    u.UserID,
    u.Username,
    p.PermissionID,
    p.PermissionName,
    p.PermissionCode,
    p.Category
FROM tblUsers u
INNER JOIN tblUserRoles ur ON u.UserID = ur.UserID
INNER JOIN tblRolePermissions rp ON ur.RoleID = rp.RoleID
INNER JOIN tblPermissions p ON rp.PermissionID = p.PermissionID
WHERE u.IsActive = TRUE;

-- نمایی برای نمایش کاربران آنلاین
CREATE VIEW vwOnlineUsersList AS
SELECT 
    u.UserID,
    u.Username,
    u.FullName,
    ou.ComputerName,
    ou.IPAddress,
    ou.LoginTime,
    ou.LastActivityTime
FROM tblOnlineUsers ou
INNER JOIN tblUsers u ON ou.UserID = u.UserID
WHERE ou.IsOnline = TRUE
ORDER BY ou.LastActivityTime DESC;

-- ============================================
-- Queries (Stored Procedures آنالوگ)
-- ============================================

-- پرس‌و‌جوی لاگ فعالیت روزانه
CREATE QUERY qryDailyActivityLog AS
SELECT 
    a.LogID,
    u.Username,
    a.Action,
    a.TableName,
    a.Description,
    a.Timestamp
FROM tblActivityLog a
INNER JOIN tblUsers u ON a.UserID = u.UserID
WHERE DATE(a.Timestamp) = TODAY()
ORDER BY a.Timestamp DESC;

-- ============================================
-- Insert Default Data
-- ============================================

-- نقش‌های پیش‌فرض
INSERT INTO tblRoles (RoleName, RoleCode, Description, IsSystemRole)
VALUES ('مدیر', 'ADMIN', 'دسترسی کامل به سیستم', TRUE);

INSERT INTO tblRoles (RoleName, RoleCode, Description, IsSystemRole)
VALUES ('مدیر داده‌ها', 'MANAGER', 'مدیریت داده‌ها و کاربران', TRUE);

INSERT INTO tblRoles (RoleName, RoleCode, Description, IsSystemRole)
VALUES ('اپراتور', 'OPERATOR', 'ورود و ویرایش داده‌ها', TRUE);

INSERT INTO tblRoles (RoleName, RoleCode, Description, IsSystemRole)
VALUES ('مشاهده‌گر', 'VIEWER', 'فقط مشاهده داده‌ها', TRUE);

-- دسترسی‌های پیش‌فرض
INSERT INTO tblPermissions (PermissionName, PermissionCode, Category, Description)
VALUES ('مشاهده داشبورد', 'VIEW_DASHBOARD', 'Dashboard', 'دسترسی به صفحه اصلی');

INSERT INTO tblPermissions (PermissionName, PermissionCode, Category, Description)
VALUES ('مدیریت کاربران', 'MANAGE_USERS', 'Users', 'ایجاد و ویرایش کاربران');

INSERT INTO tblPermissions (PermissionName, PermissionCode, Category, Description)
VALUES ('مدیریت نقش‌ها', 'MANAGE_ROLES', 'Roles', 'ایجاد و ویرایش نقش‌ها');

INSERT INTO tblPermissions (PermissionName, PermissionCode, Category, Description)
VALUES ('مدیریت دسترسی‌ها', 'MANAGE_PERMISSIONS', 'Permissions', 'ایجاد و ویرایش دسترسی‌ها');

INSERT INTO tblPermissions (PermissionName, PermissionCode, Category, Description)
VALUES ('مشاهده لاگ', 'VIEW_LOGS', 'Logs', 'مشاهده لاگ‌های سیستم');

INSERT INTO tblPermissions (PermissionName, PermissionCode, Category, Description)
VALUES ('بکاپ سیستم', 'BACKUP_SYSTEM', 'Backup', 'انجام بکاپ');

INSERT INTO tblPermissions (PermissionName, PermissionCode, Category, Description)
VALUES ('بازیابی سیستم', 'RESTORE_SYSTEM', 'Backup', 'بازیابی از بکاپ');
