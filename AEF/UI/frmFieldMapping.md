# frmFieldMapping — مدیریت نگاشت فیلدهای Import

فرم مودال برای مدیریت نگاشت ستون‌های اکسل به فیلدهای بانک (tblImportFieldMapping). فقط مدیران سیستم (سطح ۱۰۰) اجازه باز کردن دارند.

---

## ۱. خواص فرم (Form Properties)

| Property | Value | توضیح |
|---|---|---|
| Name | frmFieldMapping | |
| Caption | مدیریت نگاشت فیلدهای Import | |
| Default View | Continuous Forms | نمایش لیستی |
| PopUp | Yes | |
| Modal | Yes | |
| Auto Center | Yes | |
| Auto Resize | Yes | |
| Border Style | Dialog | |
| Record Selectors | No | |
| Navigation Buttons | No | |
| Width | 18 cm | |
| Detail Height | 1.2 cm | |
| Allow Additions | No | از طریق دکمه اضافه می‌شود |
| Allow Deletions | No | از طریق دکمه غیرفعال می‌شود |

---

## ۲. طراحی بصری (ASCII Layout)

```
┌──────────────────────────────────────────────────────────────┐
│ ▓▓▓▓▓▓▓▓▓▓▓▓ boxHeader ▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓ │
│  مدیریت نگاشت فیلدهای Import                       ✕ بستن  │
│  lblTitle                                        cmdClose   │
├──────────────────────────────────────────────────────────────┤
│ ┌──────────────────────────────────────────────────────────┐ │
│ │ ترتیب │ هدر اکسل        │ فیلد بانک       │ نوع  │ کلید│ │
│ │ [1]    │ اشتراک          │ ShomareEshtrak   │ Text │ ✓  │ │
│ │ [2]    │ نام              │ FullName         │ Text │    │ │
│ │ [3]    │ آدرس            │ Address          │ Text │    │ │
│ │ [4]    │ کدآدرس          │ AddressCode      │ Text │    │ │
│ │ ...    │                  │                  │      │    │ │
│ └──────────────────────────────────────────────────────────┘ │
│  (Bound to tblImportFieldMapping)                             │
│                                                              │
│  ─────────────────────────────────────────────────────────── │
│  [+ افزودن فیلد جدید]   [✕ غیرفعال‌سازی]   [🔄 به‌روز]      │
│  cmdAddNew               cmdToggleActive      cmdRefresh      │
└──────────────────────────────────────────────────────────────┘
```

**رنگ‌بندی:**
- `boxHeader`: آبی تیره `RGB(33, 64, 95)`
- `lblTitle`: سفید، Font Size=14، Bold
- سطرهای فعال: پس‌زمینه سفید
- سطرهای غیرفعال (`IsActive=False`): پس‌زمینه `RGB(230, 230, 230)` خاکستری

---

## ۳. لیست کنترل‌ها و خواص

| Control | Type | Properties | توضیح |
|---|---|---|---|
| boxHeader | Rectangle | BackColor=RGB(33,64,95) | نوار هدر |
| lblTitle | Label | Caption="مدیریت نگاشت فیلدهای Import", ForeColor=white, Size=14, Bold | عنوان |
| cmdClose | CommandButton | Caption="✕" | بستن فرم |
| txtDisplayOrder | TextBox | ControlSource=DisplayOrder, Width=1cm | ترتیب |
| txtExcelHeader | TextBox | ControlSource=ExcelColumnHeader, Width=4cm | هدر ستون اکسل |
| txtDBFieldName | TextBox | ControlSource=DBFieldName, Width=4cm | نام فیلد بانک |
| cboDataType | ComboBox | ControlSource=FieldDataType, RowSource="Text;Number;Decimal;ShamsiDate;Boolean" | نوع داده |
| chkIsKey | CheckBox | ControlSource=IsKeyField | فیلد کلید |
| chkIsActive | CheckBox | ControlSource=IsActive | فعال/غیرفعال |
| cmdAddNew | CommandButton | Caption="+ افزودن فیلد جدید" | افزودن ردیف جدید |
| cmdToggleActive | CommandButton | Caption="✕ غیرفعال‌سازی" | غیرفعال کردن فیلد انتخاب‌شده |
| cmdRefresh | CommandButton | Caption="🔄 به‌روزرسانی" | بارگذاری مجدد |

---

## ۴. کد کامل VBA پشت فرم

```vb
Option Compare Database
Option Explicit

' ============================================
' frmFieldMapping - مدیریت نگاشت فیلدهای Import
' فقط ادمین (سطح 100) اجازه باز کردن دارد
' ============================================

Private Sub Form_Open(Cancel As Integer)
    On Error GoTo ErrHandler

    ' بررسی سطح دسترسی
    If Not gPermission.CanOpenForm("frmFieldMapping") Then
        gPermission.DenyAccess
        Cancel = True
        Exit Sub
    End If

    ' بارگذاری داده‌ها
    Me.RecordSource = "SELECT * FROM tblImportFieldMapping ORDER BY DisplayOrder"

    Exit Sub
ErrHandler:
    Cancel = True
    modErrorHandler.LogError "frmFieldMapping", "Form_Open"
End Sub

Private Sub Form_Current()
    On Error Resume Next
    ' تغییر رنگ پس‌زمینه بر اساس IsActive
    If Nz(Me.chkIsActive, True) Then
        Me.Detail.BackColor = RGB(255, 255, 255)
    Else
        Me.Detail.BackColor = RGB(230, 230, 230)
    End If
End Sub

Private Sub cmdAddNew_Click()
    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim nextOrder As Long

    Set db = CurrentDb()
    ' دریافت آخرین ترتیب + 1
    nextOrder = Nz(DMax("DisplayOrder", "tblImportFieldMapping"), 0) + 1

    Set rs = db.OpenRecordset("tblImportFieldMapping", dbOpenDynaset, dbAppendOnly)
    With rs
        .AddNew
        !ExcelColumnHeader = "هدر جدید"
        !DBFieldName = "NewField"
        !FieldDataType = "Text"
        !IsKeyField = False
        !IsActive = True
        !DisplayOrder = nextOrder
        .Update
    End With
    rs.Close

    ' رفتن به رکورد جدید و ویرایش
    Me.Requery
    DoCmd.GoToRecord , , acLast

    gLogger.Log "INSERT", "tblImportFieldMapping", , "افزودن نگاشت فیلد جدید"

    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmFieldMapping", "cmdAddNew_Click"
End Sub

Private Sub cmdToggleActive_Click()
    On Error GoTo ErrHandler

    If IsNull(Me.MappingID) Then Exit Sub

    Dim db As DAO.Database
    Set db = CurrentDb()
    db.Execute "UPDATE tblImportFieldMapping SET IsActive = NOT IsActive WHERE MappingID = " & Me.MappingID, dbFailOnError

    Me.Requery
    gLogger.Log "UPDATE", "tblImportFieldMapping", Me.MappingID, "تغییر وضعیت فعال بودن"

    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmFieldMapping", "cmdToggleActive_Click"
End Sub

Private Sub cmdRefresh_Click()
    Me.Requery
End Sub

Private Sub cmdClose_Click()
    DoCmd.Close acForm, Me.Name
End Sub

Private Sub Form_Error(DataErr As Integer, Response As Integer)
    Response = acDataErrContinue
End Sub
```

---

## ۵. نکات پیاده‌سازی
- فرم از طریق `modRibbonCallbacks.Ribbon_OpenFieldMapping` با سطح ۱۰۰ باز می‌شود.
- تغییرات در این فرم مستقیماً روی عملکرد Import (clsSubscriberImport) تأثیر می‌گذارد.
- هرگز فیلد کلید (`IsKeyField=True`) را غیرفعال نکنید.
- برای افزودن فیلد جدید به tblSubscribers، ابتدا ALTER TABLE اجرا شود، سپس نگاشت در این فرم اضافه شود.
