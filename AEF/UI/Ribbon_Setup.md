# راهنمای نصب و تنظیم Ribbon در AEF

این راهنما نحوه بارگذاری `AEF_Ribbon.xml` در فرانت‌اند Access را توضیح می‌دهد.

---

## روش ۱: استفاده از جدول USysRibbons (توصیه‌شده)

### مرحله ۱: ساخت جدول USysRibbons
1. در فرانت‌اند Access، یک جدول جدید با نام دقیقاً `USysRibbons` بسازید.
2. فیلدهای زیر را ایجاد کنید:

| فیلد نام | نوع داده | توضیح |
|---|---|---|
| RibbonName | متن (Short Text) | نام Ribbon — مثلاً: `AEFRibbon` |
| RibbonXML | مِمُ (Long Text) | محتوای فایل AEF_Ribbon.xml |

### مرحله ۲: وارد کردن داده‌ها
1. یک رکورد جدید در `USysRibbons` اضافه کنید:
   - `RibbonName` = `AEFRibbon`
   - `RibbonXML` = محتوای کامل فایل `UI/AEF_Ribbon.xml`

### مرحله ۳: فعال‌سازی Ribbon
1. به **File → Options → Current Database** بروید.
2. در بخش **Ribbon and Toolbar Options**:
   - **Ribbon Name** = `AEFRibbon`
3. فایل را ذخیره و بستن/باز کردن کنید.

---

## روش ۲: استفاده از LoadCustomUI در VBA

### مرحله ۱: ساخت ماکرو AutoExec
یک ماکرو جدید به نام `AutoExec` بسازید با عملکرد:
```
RunCode: LoadRibbon()
```

### مرحله ۲: تابع LoadRibbon در ماژول
```vb
Public Function LoadRibbon()
    Dim xmlPath As String
    Dim xmlContent As String
    Dim fNum As Integer

    xmlPath = CurrentProject.Path & "\UI\AEF_Ribbon.xml"

    If Dir(xmlPath) = "" Then
        MsgBox "فایل Ribbon XML یافت نشد: " & xmlPath, vbCritical
        Exit Function
    End If

    fNum = FreeFile
    Open xmlPath For Input As #fNum
    xmlContent = Input$(LOF(fNum), fNum)
    Close #fNum

    Application.LoadCustomUI "AEFRibbon", xmlContent
End Function
```

---

## نکات مهم
- اگر `USysRibbons` یک جدول سیستمی است (پیشوند `USys`)، باید **Navigation Options → Show System Objects** را فعال کنید تا جدول دیده شود.
- پس از هر تغییر در `AEF_Ribbon.xml`، باید Access را باز و بسته کنید (یا `Application.LoadCustomUI` دوباره صدا زده شود).
- ماژول `modRibbonCallbacks.bas` حاوی تمام توابع `onAction` و `getEnabled` مورد نیاز Ribbon است.
