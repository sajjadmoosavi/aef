-- ============================================================
-- AEF Backend 2 - DATA (AEF_Backend_Data.accdb)
-- جداول داده‌محور: مشترکین، تاریخچه Import، نگاشت فیلدها، و جداول آینده پلاگین‌ها
--
-- این اسکریپت را در یک فایل Access خالی جدید به نام AEF_Backend_Data.accdb اجرا کنید
-- (هر دستور CREATE/INSERT را جداگانه در یک Query در حالت SQL View اجرا کنید)
--
-- دلیل جداسازی: بک‌اند سیستم کم‌حجم و کم‌تغییر است (کاربران، لاگ‌ها) و باید سریع
-- بکاپ/ری‌استور شود. بک‌اند داده پرحجم و پرتغییر است (۲۰۰ هزار مشترک). جداسازی
-- باعث می‌شود بکاپ هر کدام مستقل و سبک باشد.
-- ============================================================

-- ---------- جدول تاریخچه Import (قبل از tblSubscribers، چون FK به آن دارد) ----------
CREATE TABLE tblImportBatches (
    ImportBatchID AUTOINCREMENT PRIMARY KEY,
    ImportDateTime DATETIME,
    UserName TEXT(50),
    SourceFileName TEXT(255),
    TotalRowsInFile LONG,
    InsertedCount LONG,
    UpdatedCount LONG,
    SkippedCount LONG,
    Status TEXT(20),            -- InProgress / Success / Failed / PartialSuccess
    ErrorDetails MEMO
);

-- ---------- جدول مرکزی مشترکین ----------
-- SubscriberID: کلید داخلی (همه پلاگین‌ها به این وصل می‌شوند)
-- ShomareEshtrak: کلید کسب‌وکاری بیرونی (منحصربه‌فرد)
-- تمام فیلدهای تاریخ میلادی ذخیره می‌شوند (طبق قرارداد Phase22)
--
-- فیلدهای اکسل فعلی شما:
--   اشتراک - نام - آدرس - کدآدرس - فرکانس - نوع مصرف - ظرفیت - وضعیت
--   سریال کنتور - تاریخ شروع مصرف
--
-- فیلدهای آماده برای آینده (با کامنت "آینده"):
--   کارخانه سازنده کنتور، آخرین رقم قرائت، تاریخ آخرین قرائت
CREATE TABLE tblSubscribers (
    SubscriberID AUTOINCREMENT PRIMARY KEY,
    ShomareEshtrak TEXT(20) NOT NULL,        -- اشتراک
    FullName TEXT(150),                       -- نام
    Address MEMO,                             -- آدرس
    AddressCode TEXT(30),                     -- کدآدرس
    Frequency TEXT(30),                       -- فرکانس (در صورت عددی شدن → DOUBLE)
    ConsumptionType TEXT(50),                 -- نوع مصرف
    Capacity TEXT(30),                        -- ظرفیت
    Status TEXT(50),                          -- وضعیت
    MeterSerial TEXT(50),                     -- سریال کنتور
    SubscriptionDate DATETIME,                -- تاریخ شروع مصرف (شمسی در اکسل → میلادی)
    -- فیلدهای آینده (همین حالا در جدول هستند تا ALTER TABLE لازم نباشد):
    MeterManufacturer TEXT(100),              -- کارخانه سازنده کنتور (آینده)
    LastReadingValue DOUBLE,                  -- آخرین رقم قرائت (آینده)
    LastReadingDate DATETIME,                 -- تاریخ آخرین قرائت (آینده)
    -- فیلدهای سیستمی:
    IsActive YESNO DEFAULT TRUE,
    CreatedDate DATETIME,
    ModifiedDate DATETIME,
    LastImportBatchID LONG,
    CONSTRAINT FK_Subscribers_ImportBatch FOREIGN KEY (LastImportBatchID) REFERENCES tblImportBatches(ImportBatchID)
);

-- کلید یکتا روی شماره اشتراک (Defense in Depth: حتی اگر کد VBA اشتباه کند، خود بانک جلوی تکراری را می‌گیرد)
CREATE UNIQUE INDEX IX_Subscribers_ShomareEshtrak ON tblSubscribers (ShomareEshtrak);

-- ایندکس‌های کمکی برای گزارش‌گیری و جست‌وجوی پرتکرار
CREATE INDEX IX_Subscribers_Status ON tblSubscribers (Status);
CREATE INDEX IX_Subscribers_MeterSerial ON tblSubscribers (MeterSerial);
CREATE INDEX IX_Subscribers_ConsumptionType ON tblSubscribers (ConsumptionType);
CREATE INDEX IX_Subscribers_Frequency ON tblSubscribers (Frequency);

-- ---------- جدول نگاشت ستون‌های اکسل به فیلدهای بانک (Data-Driven) ----------
-- این جدول قلب انعطاف‌پذیری سیستم Import است:
--   - افزودن فیلد جدید = یک ALTER TABLE + یک INSERT در این جدول (بدون تغییر کد VBA)
--   - غیرفعال‌کردن فیلد = IsActive=False
--   - تغییر نام هدر اکسل = ویرایش ExcelColumnHeader
-- FieldDataType مقادیر مجاز: 'Text' | 'Number' | 'Decimal' | 'ShamsiDate' | 'Boolean'
CREATE TABLE tblImportFieldMapping (
    MappingID AUTOINCREMENT PRIMARY KEY,
    ExcelColumnHeader TEXT(100) NOT NULL,
    DBFieldName TEXT(60) NOT NULL,
    FieldDataType TEXT(20) DEFAULT 'Text',
    IsKeyField YESNO DEFAULT FALSE,
    IsActive YESNO DEFAULT TRUE,
    DisplayOrder INTEGER,
    Description TEXT(150)
);

-- داده‌های اولیه نگاشت، دقیقاً منطبق با ستون‌های فعلی اکسل شما
INSERT INTO tblImportFieldMapping (ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField, IsActive, DisplayOrder) VALUES ('اشتراک', 'ShomareEshtrak', 'Text', True, True, 1);
INSERT INTO tblImportFieldMapping (ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField, IsActive, DisplayOrder) VALUES ('نام', 'FullName', 'Text', False, True, 2);
INSERT INTO tblImportFieldMapping (ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField, IsActive, DisplayOrder) VALUES ('آدرس', 'Address', 'Text', False, True, 3);
INSERT INTO tblImportFieldMapping (ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField, IsActive, DisplayOrder) VALUES ('کدآدرس', 'AddressCode', 'Text', False, True, 4);
INSERT INTO tblImportFieldMapping (ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField, IsActive, DisplayOrder) VALUES ('فرکانس', 'Frequency', 'Text', False, True, 5);
INSERT INTO tblImportFieldMapping (ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField, IsActive, DisplayOrder) VALUES ('نوع مصرف', 'ConsumptionType', 'Text', False, True, 6);
INSERT INTO tblImportFieldMapping (ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField, IsActive, DisplayOrder) VALUES ('ظرفیت', 'Capacity', 'Text', False, True, 7);
INSERT INTO tblImportFieldMapping (ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField, IsActive, DisplayOrder) VALUES ('وضعیت', 'Status', 'Text', False, True, 8);
INSERT INTO tblImportFieldMapping (ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField, IsActive, DisplayOrder) VALUES ('سریال کنتور', 'MeterSerial', 'Text', False, True, 9);
INSERT INTO tblImportFieldMapping (ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField, IsActive, DisplayOrder) VALUES ('تاریخ شروع مصرف', 'SubscriptionDate', 'ShamsiDate', False, True, 10);

-- نکته: وقتی فیلد جدیدی اضافه کردید (مثلاً "کارخانه سازنده کنتور")، فقط کافی است:
--   1) ALTER TABLE tblSubscribers ADD COLUMN MeterManufacturer TEXT(100)
--   2) INSERT INTO tblImportFieldMapping ... VALUES ('کارخانه سازنده کنتور', 'MeterManufacturer', 'Text', False, True, 11)
-- هیچ تغییری در کد VBA لازم نیست.
