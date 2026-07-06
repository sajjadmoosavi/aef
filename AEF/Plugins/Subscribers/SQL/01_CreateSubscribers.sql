-- این جداول در 02_CreateDataSchema.sql ساخته شده‌اند.
-- این فایل فقط برای reference و ALTER TABLE های آینده استفاده می‌شود.

-- فیلدهای آینده (وقتی اضافه شدند):
-- ALTER TABLE tblSubscribers ADD COLUMN MeterManufacturer TEXT(100);
-- ALTER TABLE tblSubscribers ADD COLUMN LastReadingValue DOUBLE;
-- ALTER TABLE tblSubscribers ADD COLUMN LastReadingDate DATETIME;

-- هر فیلد جدید اکسل = یک ردیف در tblImportFieldMapping:
-- INSERT INTO tblImportFieldMapping (ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField, IsActive, DisplayOrder)
-- VALUES ('کارخانه سازنده کنتور', 'MeterManufacturer', 'Text', False, True, 11);

-- ثبت پلاگین در tblPlugins (بک‌اند سیستم):
-- INSERT INTO tblPlugins (PluginName, PluginNameFa, Version, IsEnabled, Description)
-- VALUES ('Subscribers', 'مشترکین', '2.0.0', True, 'جدول مرکزی مشترکین + Import از اکسل');
