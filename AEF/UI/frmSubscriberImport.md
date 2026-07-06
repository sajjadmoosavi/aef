# frmSubscriberImport — واردات مشترکین از اکسل

فرم مودال برای واردات انبوه مشترکین از فایل اکسل. فقط مدیران و بالاتر (سطح ۷۵) اجازه باز کردن دارند. از کلاس `clsSubscriberImport` استفاده می‌کند.

---

## ۱. خواص فرم (Form Properties)

| Property | Value | توضیح |
|---|---|---|
| Name | frmSubscriberImport | |
| Caption | واردات مشترکین | |
| Default View | Single Form | |
| PopUp | Yes | |
| Modal | Yes | |
| Auto Center | Yes | |
| Auto Resize | Yes | |
| Border Style | Dialog | |
| Scroll Bars | Vertical only | |
| Record Selectors | No | |
| Navigation Buttons | No | |
| Width | 18 cm | |
| Detail Height | 14 cm | |

---

## ۲. طراحی بصری (ASCII Layout)

```
┌──────────────────────────────────────────────────────────────┐
│ ▓▓▓▓▓▓▓▓▓▓▓▓ boxHeader ▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓ │
│  واردات مشترکین                                   ✕ بستن    │
│  lblTitle                                        cmdClose   │
├──────────────────────────────────────────────────────────────┤
│                                                              │
│  فایل اکسل:  [                          ] [📁 انتخاب فایل] │
│  lblFileName   txtFilePath                   cmdBrowse      │
│                                                              │
│  ─────────────────────────────────────────────────────────── │
│  وضعیت نگاشت فیلدها:                                        │
│  ┌──────────────────────────────────────────────────────┐   │
│  │ هدر اکسل: اشتراک  →  فیلد بانک: ShomareEshtrak  ✓  │   │
│  │ هدر اکسل: نام      →  فیلد بانک: FullName         │   │
│  │ هدر اکسل: آدرس    →  فیلد بانک: Address           │   │
│  │ ...                                               │   │
│  └──────────────────────────────────────────────────────┘   │
│  lstMapping (ListBox)                                        │
│                                                              │
│  [▶ شروع واردات]                                            │
│  cmdImport                                                  │
│                                                              │
│  ─────────────────────────────────────────────────────────── │
│  نتایج:                                                      │
│  درج شده: ۱۲۰  │  بروزرسانی: ۳۵  │  رد شده: ۵              │
│  lblInserted    lblUpdated            lblSkipped            │
│                                                              │
│  ▶ پیشرفت:  [████████████░░░░░░░░] 65%                      │
│  lblProgress   txtProgress                                    │
│                                                              │
│  هشدارها:                                                    │
│  ┌──────────────────────────────────────────────────────┐   │
│  │ txtWarnings (TextBox, MultiLine, Height=3cm)          │   │
│  └──────────────────────────────────────────────────────┘   │
└──────────────────────────────────────────────────────────────┘
```

**رنگ‌بندی:**
- `boxHeader`: آبی تیره `RGB(33, 64, 95)`
- `lblTitle`: سفید، Font Size=14، Bold
- `cmdImport`: سبز `RGB(40, 167, 69)`
- `txtProgress`: پس‌زمینه `RGB(33, 64, 95)`، ForeColor=white
- `txtWarnings`: پس‌زمینه `RGB(255, 248, 220)` (زرد کم‌رنگ)

---

## ۳. لیست کنترل‌ها و خواص

| Control | Type | Properties | توضیح |
|---|---|---|---|
| boxHeader | Rectangle | BackColor=RGB(33,64,95) | نوار هدر |
| lblTitle | Label | Caption="واردات مشترکین", ForeColor=white, Size=14, Bold | عنوان |
| cmdClose | CommandButton | Caption="✕" | بستن فرم |
| lblFileName | Label | Caption="فایل اکسل:" | برچسب |
| txtFilePath | TextBox | Name=txtFilePath, Width=12cm, Locked=True | مسیر فایل |
| cmdBrowse | CommandButton | Caption="📁 انتخاب فایل", Name=cmdBrowse | انتخاب فایل |
| lstMapping | ListBox | Name=lstMapping, ColumnCount=4, ColumnWidths="4;4;2;1" | لیست نگاشت |
| cmdImport | CommandButton | Caption="▶ شروع واردات", Name=cmdImport | شروع عملیات |
| lblInserted | Label | Caption="درج شده: ۰" | تعداد درج |
| lblUpdated | Label | Caption="بروزرسانی: ۰" | تعداد بروزرسانی |
| lblSkipped | Label | Caption="رد شده: ۰" | تعداد رد شده |
| lblProgress | Label | Caption="پیشرفت:" | برچسب |
| txtProgress | TextBox | Name=txtProgress, Locked=True, BackColor=RGB(33,64,95), ForeColor=white | درصد پیشرفت |
| lblWarningsTitle | Label | Caption="هشدارها:", Font Bold=Yes | عنوان |
| txtWarnings | TextBox | Name=txtWarnings, MultiLine=Yes, Height=3cm, ScrollBars=Vertical, ReadOnly=Yes | هشدارها |

---

## ۴. کد کامل VBA پشت فرم

```vb
Option Compare Database
Option Explicit

' ============================================
' frmSubscriberImport - واردات مشترکین از اکسل
' فقط مدیر و بالاتر (سطح 75) اجازه باز کردن دارند
' ============================================

Private mImport As clsSubscriberImport
Private mIsImporting As Boolean

Private Sub Form_Load()
    On Error GoTo ErrHandler
    Set mImport = New clsSubscriberImport
    mIsImporting = False
    Call LoadFieldMappings
    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmSubscriberImport", "Form_Load"
End Sub

Private Sub Form_Open(Cancel As Integer)
    On Error GoTo ErrHandler

    ' بررسی سطح دسترسی
    If Not gPermission.CanOpenForm("frmSubscriberImport") Then
        gPermission.DenyAccess
        Cancel = True
    End If

    Exit Sub
ErrHandler:
    Cancel = True
    modErrorHandler.LogError "frmSubscriberImport", "Form_Open"
End Sub

Private Sub cmdBrowse_Click()
    On Error GoTo ErrHandler

    Dim filePath As String
    filePath = BrowseForExcelFile()
    If Len(filePath) > 0 Then
        txtFilePath = filePath
        Call LoadFieldMappings
    End If

    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmSubscriberImport", "cmdBrowse_Click"
End Sub

Private Sub cmdImport_Click()
    On Error GoTo ErrHandler

    ' جلوگیری از اجرای همزمان
    If mIsImporting Then Exit Sub
    If Len(Trim(txtFilePath)) = 0 Then
        MsgBox "لطفاً ابتدا فایل اکسل را انتخاب کنید.", vbExclamation, "خطا"
        Exit Sub
    End If

    mIsImporting = True
    cmdImport.Enabled = False
    cmdBrowse.Enabled = False
    txtWarnings = ""
    txtProgress = "در حال آماده‌سازی..."

    ' ریست نتایج
    lblInserted.Caption = "درج شده: ۰"
    lblUpdated.Caption = "بروزرسانی: ۰"
    lblSkipped.Caption = "رد شده: ۰"

    DoEvents

    ' اجرای واردات
    Dim success As Boolean
    success = mImport.ImportFromExcel(txtFilePath, gUser.UserName)

    ' نمایش نتایج
    If success Then
        lblInserted.Caption = "درج شده: " & mImport.InsertedCount
        lblUpdated.Caption = "بروزرسانی: " & mImport.UpdatedCount
        lblSkipped.Caption = "رد شده: " & mImport.SkippedCount
        txtProgress = "تکمیل شد ✓"
        txtWarnings = mImport.RowWarnings

        gLogger.Log "IMPORT", "tblSubscribers", , _
            "واردات از: " & txtFilePath & " | درج: " & mImport.InsertedCount & _
            " | بروزرسانی: " & mImport.UpdatedCount & " | رد: " & mImport.SkippedCount

        MsgBox "واردات با موفقیت انجام شد." & vbCrLf & _
               "درج: " & mImport.InsertedCount & vbCrLf & _
               "بروزرسانی: " & mImport.UpdatedCount & vbCrLf & _
               "رد شده: " & mImport.SkippedCount, vbInformation, "نتیجه"
    Else
        txtProgress = "شکست ✗"
        txtWarnings = mImport.LastError
        MsgBox "واردات با خطا مواجه شد:" & vbCrLf & mImport.LastError, vbCritical, "خطا"
    End If

    ' بازگشت به حالت عادی
    mIsImporting = False
    cmdImport.Enabled = True
    cmdBrowse.Enabled = True

    Exit Sub
ErrHandler:
    mIsImporting = False
    cmdImport.Enabled = True
    cmdBrowse.Enabled = True
    modErrorHandler.LogError "frmSubscriberImport", "cmdImport_Click"
End Sub

Private Sub cmdClose_Click()
    DoCmd.Close acForm, Me.Name
End Sub

' ---------- بارگذاری لیست نگاشت ----------
Private Sub LoadFieldMappings()
    On Error GoTo ErrHandler

    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField " & _
        "FROM tblImportFieldMapping WHERE IsActive = True ORDER BY DisplayOrder", dbOpenSnapshot)

    If Not rs.EOF Then
        lstMapping.RowSourceType = "Table/Query"
        lstMapping.RowSource = "SELECT ExcelColumnHeader, DBFieldName, FieldDataType, IsKeyField " & _
                               "FROM tblImportFieldMapping WHERE IsActive = True ORDER BY DisplayOrder"
        lstMapping.ColumnCount = 4
        lstMapping.ColumnWidths = "4000;4000;2000;1000"
    Else
        lstMapping.RowSource = ""
    End If

    rs.Close
    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmSubscriberImport", "LoadFieldMappings"
End Sub

' ---------- انتخاب فایل اکسل ----------
Private Function BrowseForExcelFile() As String
    On Error Resume Next

    Dim fd As Object
    Set fd = Application.FileDialog(3) ' msoFileDialogFilePicker
    With fd
        .Title = "انتخاب فایل اکسل مشترکین"
        .Filters.Clear
        .Filters.Add "فایل‌های اکسل", "*.xlsx;*.xls"
        .AllowMultiSelect = False
        If .Show = -1 Then
            BrowseForExcelFile = .SelectedItems(1)
        End If
    End With
End Function

Private Sub Form_Error(DataErr As Integer, Response As Integer)
    Response = acDataErrContinue
End Sub
```

---

## ۵. نکات پیاده‌سازی
- فرم از طریق `modRibbonCallbacks.Ribbon_OpenSubscriberImport` با سطح ۷۵ باز می‌شود.
- کلاس `clsSubscriberImport` تمام عملیات (خواندن اکسل، staging، mapping، import) را انجام می‌دهد.
- فایل اکسل باید ستون‌هایی مطابق با `tblImportFieldMapping` داشته باشد.
- در صورت نبود فیلد کلید (شماره اشتراک) در اکسل، ردیف رد می‌شود.
