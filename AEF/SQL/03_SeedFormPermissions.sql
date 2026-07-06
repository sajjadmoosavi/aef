-- ============================================================
-- 03 - داده‌های اولیه جدول tblFormPermissions
-- (در Backend System اجرا شود)
-- سطح دسترسی پیش‌فرض هر فرم. اگر فرمی در این جدول نباشد،
-- clsPermission.CanOpenForm از DefaultMinLevel استفاده می‌کند.
-- سطح نقش‌ها: Admin=100, Manager=75, Operator=50, Viewer=10
-- ============================================================

-- فرم‌های ادمین فقط (سطح 100)
INSERT INTO tblFormPermissions (FormName, MinRoleLevel, Description) VALUES ('frmUserManager', 75, 'مدیریت کاربران');
INSERT INTO tblFormPermissions (FormName, MinRoleLevel, Description) VALUES ('frmBackupRestore', 100, 'بکاپ و بازگردانی - فقط ادمین اصلی');
INSERT INTO tblFormPermissions (FormName, MinRoleLevel, Description) VALUES ('frmErrorLog', 100, 'مشاهده لاگ خطاهای فنی');
INSERT INTO tblFormPermissions (FormName, MinRoleLevel, Description) VALUES ('frmFieldMapping', 100, 'مدیریت نگاشت فیلدهای Import');
INSERT INTO tblFormPermissions (FormName, MinRoleLevel, Description) VALUES ('frmOnlineUsersList', 75, 'لیست کاربران آنلاین');
INSERT INTO tblFormPermissions (FormName, MinRoleLevel, Description) VALUES ('frmActivityLog', 75, 'لاگ فعالیت‌ها');
INSERT INTO tblFormPermissions (FormName, MinRoleLevel, Description) VALUES ('frmPluginManager', 100, 'مدیریت پلاگین‌ها');

-- فرم‌های اپراتور و بالاتر (سطح 50)
INSERT INTO tblFormPermissions (FormName, MinRoleLevel, Description) VALUES ('frmSubscriberImport', 75, 'Import مشترکین - مدیر و بالاتر');
INSERT INTO tblFormPermissions (FormName, MinRoleLevel, Description) VALUES ('frmDashboard', 10, 'داشبورد - همه');

-- فرم‌های همه کاربران (سطح 10)
INSERT INTO tblFormPermissions (FormName, MinRoleLevel, Description) VALUES ('frmSubscriberList', 10, 'لیست مشترکین - همه');
