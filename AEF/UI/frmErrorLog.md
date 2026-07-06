# frmErrorLog — نمایش لاگ خطاهای فنی

فرم مودال برای مشاهده خطاهای ثبت‌شده در tblErrorLog. فقط مدیران سیستم (سطح ۱۰۰) اجازه باز کردن دارند.

---

## ۱. خواص فرم (Form Properties)

| Property | Value | توضیح |
|---|---|---|
| Name | frmErrorLog | |
| Caption | لاگ خطاهای فنی | |
| Default View | Single Form | |
| PopUp | Yes | |
| Modal | Yes | اجازه تعامل با فرم‌های پشت فقط بعد از بستن |
| Auto Center | Yes | |
| Auto Resize | Yes | |
| Border Style | Dialog | |
| Scroll Bars | Vertical only | |
| Record Selectors | No | |
| Navigation Buttons | No | |
| Width | 18 cm | |
| Detail Height | 12 cm |

---

## ۲. طراحی بصری (ASCII Layout)

```
┌──────────────────────────────────────────────────────────────┐
│ ▓▓▓▓▓▓▓▓▓▓▓▓ boxHeader ▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓ │
│  لاگ خطاهای فنی                                   ✕ بستن    │
│  lblTitle                                        cmdClose   │
├──────────────────────────────────────────────────────────────┤
│                                                              │
│  تعداد نمایش: [50 ▾]                           [🔄 به‌روز]  │
│  cboTopN                                          cmdRefresh│
│                                                              │
│  ┌──────────────────────────────────────────────────────┐   │
│  │ شناسه    │ تاریخ/زمان        │ شماره │ ماژول  │ شرح  │   │
│  │ ERR-... │ 1405/04/13 09:30  │  3022 │ modXX  │ ...   │   │
│  │ ERR-... │ 1405/04/13 09:25  │  3200 │ clsYY  │ ...   │   │
│  │ ERR-... │ 1405/04/13 09:20  │   94  │ frmZZ  │ ...   │   │
│  └──────────────────────────────────────────────────────┘   │
│  lstErrors (ListBox)                                         │
│                                                              │
│  ─────────────────────────────────────────────────────────── │
│  جزئیات خطا:                                                 │
│  ┌──────────────────────────────────────────────────────┐   │
│  │ txtDetails (TextBox - MultiLine, ReadOnly)            │   │
│  │ Error #3022 - رکورد تکراری                           │   │
│  │ Module: modUsers, Procedure: CreateUser               │   │
│  │ Full Description: ...                                 │   │
│  └──────────────────────────────────────────────────────┘   │
└──────────────────────────────────────────────────────────────┘
```

**رنگ‌بندی:**
- `boxHeader`: آبی تیره `RGB(33, 64, 95)`
- `lblTitle`: سفید، Font Size=14، Bold
- `lstErrors`: پس‌زمینه سفید، Row Source در runtime
- `txtDetails`: پس‌زمینه `RGB(245, 245, 245)`، ReadOnly

---

## ۳. لیست کنترل‌ها و خواص

| Control | Type | Properties | توضیح |
|---|---|---|---|
| boxHeader | Rectangle | BackColor=RGB(33,64,95) | نوار هدر |
| lblTitle | Label | Caption="لاگ خطاهای فنی", ForeColor=white, Size=14, Bold | عنوان |
| cmdClose | CommandButton | Caption="✕", Name=cmdClose, Top=..., Left=Right | بستن فرم |
| cboTopN | ComboBox | Name=cboTopN, RowSourceType=Value List, RowSource="20;50;100;200" | تعداد رکوردها |
| cmdRefresh | CommandButton | Caption="🔄 به‌روزرسانی", Name=cmdRefresh | بارگذاری مجدد |
| lstErrors | ListBox | Name=lstErrors, ColumnCount=5, ColumnWidths="2;4;1;3;6" | لیست خطاها |
| lblDetailsTitle | Label | Caption="جزئیات خطا:", Font Bold=Yes | عنوان جزئیات |
| txtDetails | TextBox | Name=txtDetails, MultiLine=Yes, ScrollBars=Vertical, ReadOnly=Yes | نمایش جزئیات |

---

## ۴. کد کامل VBA پشت فرم

```vb
Option Compare Database
Option Explicit

' ============================================
' frmErrorLog - نمایش لاگ خطاهای فنی
' فقط ادمین (سطح 100) اجازه باز کردن دارد
' ============================================

Private Sub Form_Load()
    On Error GoTo ErrHandler

    ' مقداردهی اولیه
    cboTopN = "50"
    Call LoadErrors

    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmErrorLog", "Form_Load"
End Sub

Private Sub Form_Open(Cancel As Integer)
    On Error GoTo ErrHandler

    ' بررسی سطح دسترسی
    If Not gPermission.CanOpenForm("frmErrorLog") Then
        gPermission.DenyAccess
        Cancel = True
    End If

    Exit Sub
ErrHandler:
    Cancel = True
    modErrorHandler.LogError "frmErrorLog", "Form_Open"
End Sub

Private Sub cmdRefresh_Click()
    Call LoadErrors
End Sub

Private Sub cboTopN_Change()
    Call LoadErrors
End Sub

Private Sub lstErrors_Click()
    On Error GoTo ErrHandler

    If lstErrors.ItemsSelected.Count > 0 Then
        Dim idx As Long
        idx = lstErrors.ItemsSelected(0)
        txtDetails = Nz(lstErrors.Column(4, idx), "") & vbCrLf & vbCrLf & _
                     "شناسه رهگیری: " & Nz(lstErrors.Column(0, idx), "") & vbCrLf & _
                     "شماره خطا: " & Nz(lstErrors.Column(2, idx), "") & vbCrLf & _
                     "ماژول: " & Nz(lstErrors.Column(3, idx), "")
    End If

    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmErrorLog", "lstErrors_Click"
End Sub

Private Sub cmdClose_Click()
    DoCmd.Close acForm, Me.Name
End Sub

' ---------- بارگذاری خطاها ----------
Private Sub LoadErrors()
    On Error GoTo ErrHandler

    Dim topN As Long
    topN = Nz(cboTopN, 50)

    Dim rs As DAO.Recordset
    Set rs = modErrorHandler.GetRecentErrors(topN)

    If Not rs Is Nothing Then
        Set Me.Recordset = rs
        ' ستون‌ها: ErrorRef, ErrorDateTime, ErrNumber, ModuleName, ErrDescription
        lstErrors.RowSourceType = "Table/Query"
        lstErrors.RowSource = "SELECT ErrorRef, ErrorDateTime, ErrNumber, ModuleName, " & _
                              "ErrDescription FROM tblErrorLog ORDER BY ErrorDateTime DESC"
        lstErrors.ColumnCount = 5
        lstErrors.ColumnWidths = "2500;3200;1200;2500;5000"
    End If

    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmErrorLog", "LoadErrors"
End Sub

Private Sub Form_Error(DataErr As Integer, Response As Integer)
    Response = acDataErrContinue
End Sub
```

---

## ۵. نکات پیاده‌سازی
- فرم از طریق `modRibbonCallbacks.Ribbon_OpenErrorLog` با سطح ۱۰۰ باز می‌شود.
- `lstErrors.RowSource` در runtime از طریق SQL پویا مقداردهی می‌شود.
- اگر `tblErrorLog` خالی باشد، فرم بدون خطا باز می‌شود.
