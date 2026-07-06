# فرم frmSubscriberList — لیست مشترکین

> **دسترسی:** تمام نقش‌ها (حتی Viewer)
> **نمای پیش‌فرض:** Continuous Forms یا Datasheet

---

## مشخصات فرم

| ویژگی | مقدار |
|---|---|
| فرم اصلی | `frmSubscriberList` |
| نمای پیش‌فرض | Continuous Forms |
| PopUp | No |
| Modal | No |
| RecordSource | _(باردار نشده — زیرفرم نتایج نمایش داده می‌شود)_ |

---

## کنترل‌های فرم اصلی

| کنترل | نوع | نام | توضیحات |
|---|---|---|---|
| ComboBox | `cboStatusFilter` | فیلتر وضعیت | RowSource: `SELECT DISTINCT Status FROM tblSubscribers` |
| TextBox | `txtSearch` | جستجو | فیلد متنی آزاد (نام، شماره تلفن و…) |
| Button | `cmdSearch` | جستجو | اجرای فیلتر و بارگذاری مجدد زیرفرم |
| Subform | `sfResults` | نتایج | نمایش لیست مشترکین از `clsSubscriberReports.GetSubscriberList` |

---

## لیست ستون‌های زیرفرم (sfResults)

| ستون | عنوان | فرمت |
|---|---|---|
| SubscriberID | شناسه | عدد |
| FullName | نام و نام‌خانوادگی | متن |
| PhoneNumber | شماره تلفن | متن |
| Status | وضعیت | متن |
| RegisterDateShamsi | تاریخ ثبت | شمسی |
| LastActivityDateShamsi | آخرین فعالیت | شمسی |
| NationalCode | کد ملی | متن |

---

## طراحی بصری

- **cboStatusFilter** در گوشه بالا-چپ فرم قرار گیرد.
- **txtSearch** و **cmdSearch** در کنار آن به صورت افقی.
- **sfResults** بقیه فضای فرم را اشغال کند.
- ستون‌های تاریخ در زیرفرم باید با فرمت شمسی نمایش داده شوند.

---

## کد VBA کامل

```vb
Option Compare Database
Option Explicit

' ============================================================
' فرم: frmSubscriberList
' هدف: نمایش لیست مشترکین با قابلیت فیلتر و جستجو
' دسترسی: تمام نقش‌ها (حتی Viewer)
' ============================================================

Private m_objReports As clsSubscriberReports

' ------------------------------------------------------------
' Form_Load — بارگذاری اولیه فرم
' ------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo EH
    
    ' مقداردهی اولیه شیء گزارش‌ها
    Set m_objReports = New clsSubscriberReports
    
    ' پاک‌سازی فیلترها
    Me.cboStatusFilter = Null
    Me.txtSearch = vbNullString
    
    ' بارگذاری تمام وضعیت‌ها در کمبوباکس فیلتر
    Call LoadStatusFilter
    
    ' بارگذاری تمام مشترکین بدون فیلتر
    Call LoadSubscriberList
    
    Exit Sub
EH:
    Call modErrorHandler.LogError("frmSubscriberList", "Form_Load", Err.Number, Err.Description)
    MsgBox "خطا در بارگذاری فرم: " & Err.Description, vbCritical, "خطا"
End Sub

' ------------------------------------------------------------
' LoadStatusFilter — پر کردن کمبوباکس وضعیت
' ------------------------------------------------------------
Private Sub LoadStatusFilter()
On Error GoTo EH
    
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim strSQL As String
    
    Set db = CurrentDb()
    
    ' دریافت لیست یکتای وضعیت‌ها
    strSQL = "SELECT DISTINCT Status FROM tblSubscribers ORDER BY Status"
    Set rs = db.OpenRecordset(strSQL, dbOpenSnapshot)
    
    ' پاک‌سازی آیتم‌های قبلی
    Me.cboStatusFilter.RowSource = vbNullString
    
    ' افزودن آیتم خالی (همه)
    Me.cboStatusFilter.AddItem "(همه)"
    
    ' افزودن وضعیت‌ها
    Do While Not rs.EOF And Not rs.BOF
        If Not IsNull(rs!Status) Then
            Me.cboStatusFilter.AddItem rs!Status
        End If
        rs.MoveNext
    Loop
    
    ' انتخاب اولین آیتم (همه)
    Me.cboStatusFilter = "(همه)"
    
    rs.Close
    Set rs = Nothing
    Set db = Nothing
    
    Exit Sub
EH:
    Call modErrorHandler.LogError("frmSubscriberList", "LoadStatusFilter", Err.Number, Err.Description)
End Sub

' ------------------------------------------------------------
' LoadSubscriberList — بارگذاری لیست مشترکین با فیلترها
' ------------------------------------------------------------
Private Sub LoadSubscriberList()
On Error GoTo EH
    
    Dim rs As DAO.Recordset
    Dim strStatus As String
    Dim strSearch As String
    
    ' دریافت مقادیر فیلترها
    strStatus = Nz(Me.cboStatusFilter, vbNullString)
    strSearch = Trim(Nz(Me.txtSearch, vbNullString))
    
    ' اگر "(همه)" انتخاب شده باشد، فیلتر وضعیت را خالی می‌کنیم
    If strStatus = "(همه)" Then
        strStatus = vbNullString
    End If
    
    ' دریافت داده از کلاس گزارش‌ها
    Set rs = m_objReports.GetSubscriberList(strStatus, strSearch)
    
    ' تخصیص رکوردست به زیرفرم
    Set Me.sfResults.Form.Recordset = rs
    
    ' قالب‌بندی ستون‌های تاریخ به شمسی
    Call FormatDatesAsShamsi
    
    ' تنظیم عرض ستون‌ها
    Call SetColumnWidths
    
    Set rs = Nothing
    
    Exit Sub
EH:
    Call modErrorHandler.LogError("frmSubscriberList", "LoadSubscriberList", Err.Number, Err.Description)
    MsgBox "خطا در بارگذاری لیست مشترکین: " & Err.Description, vbCritical, "خطا"
End Sub

' ------------------------------------------------------------
' FormatDatesAsShamsi — تبدیل تاریخ میلادی به شمسی در زیرفرم
' ------------------------------------------------------------
Private Sub FormatDatesAsShamsi()
On Error GoTo EH
    
    ' حلقه روی تمام رکوردها و تبدیل تاریخ ستون‌ها به شمسی
    ' فرض: ستون‌های RegisterDateShamsi و LastActivityDateShamsi
    ' از قبل توسط clsSubscriberReports به شمسی تبدیل شده‌اند
    
    ' اگر رکوردست باز باشد، فرمت ستون‌ها را تنظیم می‌کنیم
    With Me.sfResults.Form
        ' تنظیم فرمت ستون‌های تاریخ
        If .Controls("RegisterDateShamsi").Tag <> "shamsi" Then
            .Controls("RegisterDateShamsi").Format = "yyyy/mm/dd"
            .Controls("RegisterDateShamsi").Tag = "shamsi"
        End If
        
        If .Controls("LastActivityDateShamsi").Tag <> "shamsi" Then
            .Controls("LastActivityDateShamsi").Format = "yyyy/mm/dd"
            .Controls("LastActivityDateShamsi").Tag = "shamsi"
        End If
    End With
    
    Exit Sub
EH:
    ' اگر کنترل وجود نداشت، صرف‌نظر می‌کنیم
    Resume Next
End Sub

' ------------------------------------------------------------
' SetColumnWidths — تنظیم عرض ستون‌های زیرفرم
' ------------------------------------------------------------
Private Sub SetColumnWidths()
On Error GoTo EH
    
    With Me.sfResults.Form
        .Controls("SubscriberID").ColumnWidth = 800
        .Controls("FullName").ColumnWidth = 2500
        .Controls("PhoneNumber").ColumnWidth = 1500
        .Controls("Status").ColumnWidth = 1200
        .Controls("RegisterDateShamsi").ColumnWidth = 1200
        .Controls("LastActivityDateShamsi").ColumnWidth = 1200
        .Controls("NationalCode").ColumnWidth = 1200
    End With
    
    Exit Sub
EH:
    Resume Next
End Sub

' ------------------------------------------------------------
' cmdSearch_Click — کلیک دکمه جستجو
' ------------------------------------------------------------
Private Sub cmdSearch_Click()
On Error GoTo EH
    
    ' بارگذاری مجدد لیست با فیلترهای جدید
    Call LoadSubscriberList
    
    ' نمایش تعداد نتایج در نوار وضعیت
    If Me.sfResults.Form.Recordset.RecordCount > 0 Then
        Me.sfResults.Form.Recordset.MoveLast
        Me.sfResults.Form.Recordset.MoveFirst
        SysCmd acSysCmdSetStatus, "تعداد نتایج: " & Me.sfResults.Form.Recordset.RecordCount
    Else
        SysCmd acSysCmdSetStatus, "نتیجه‌ای یافت نشد."
    End If
    
    Exit Sub
EH:
    Call modErrorHandler.LogError("frmSubscriberList", "cmdSearch_Click", Err.Number, Err.Description)
    MsgBox "خطا در جستجو: " & Err.Description, vbCritical, "خطا"
End Sub

' ------------------------------------------------------------
' txtSearch_KeyDown — جستجو با کلید Enter
' ------------------------------------------------------------
Private Sub txtSearch_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        Call cmdSearch_Click
    End If
End Sub

' ------------------------------------------------------------
' cboStatusFilter_AfterUpdate — تغییر فیلتر وضعیت
' ------------------------------------------------------------
Private Sub cboStatusFilter_AfterUpdate()
    ' خودکار جستجو پس از تغییر فیلتر وضعیت
    Call LoadSubscriberList
End Sub

' ------------------------------------------------------------
' Form_Unload — پاک‌سازی منابع
' ------------------------------------------------------------
Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    Set m_objReports = Nothing
    SysCmd acSysCmdClearStatus
End Sub

' ------------------------------------------------------------
' Form_KeyDown — کلید میانبرها
' ------------------------------------------------------------
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    ' Ctrl+F = تمرکز روی جستجو
    If KeyCode = vbKeyF And (Shift And acCtrlMask) <> 0 Then
        KeyCode = 0
        Me.txtSearch.SetFocus
        Me.txtSearch.SelStart = 0
        Me.txtSearch.SelLength = Len(Me.txtSearch)
    End If
End Sub

' ============================================================
' تابع کمکی: Helper_ShamsiDate — تبدیل تاریخ میلادی به شمسی
' ============================================================
Public Function Helper_ShamsiDate(ByVal dDate As Variant) As String
    ' اگر تاریخ خالی یا نامعتبر باشد
    If IsNull(dDate) Or Not IsDate(dDate) Then
        Helper_ShamsiDate = vbNullString
        Exit Function
    End If
    
    ' استفاده از ماژول تبدیل تاریخ شمسی (modPersianDate)
    Helper_ShamsiDate = modPersianDate.ToShamsi(CDate(dDate))
End Function
```

---

## یادداشت‌های طراحی

1. **شکستگی داده‌ها (Data Sharding):** فرم از `clsSubscriberReports.GetSubscriberList` برای دریافت داده استفاده می‌کند — منطق کوئری در کلاس گزارش متمرکز است.

2. **تاریخ شمسی:** تبدیل تاریخ در لایه کلاس انجام می‌شود. ستون‌های `RegisterDateShamsi` و `LastActivityDateShamsi` از قبل در SQL به شمسی تبدیل شده‌اند.

3. **عملکرد:** برای مجموعه‌داده‌های بزرگ، مکانیزم صفحه‌بندی (Paging) در کلاس `clsSubscriberReports` پیشنهاد می‌شود.

4. **امنیت:** فرم خواندنی است و تمام نقش‌ها به آن دسترسی دارند — هیچ دکمه ویرایشی وجود ندارد.
