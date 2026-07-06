# frmPluginManager — مدیریت افزونه‌ها

فرم مودال برای مشاهده، فعال/غیرفعال‌سازی و ثبت پلاگین‌های سامانه. فقط مدیران سیستم (سطح ۱۰۰) اجازه باز کردن دارند.

---

## ۱. خواص فرم (Form Properties)

| Property | Value | توضیح |
|---|---|---|
| Name | frmPluginManager | |
| Caption | مدیریت افزونه‌ها | |
| Default View | Continuous Forms | نمایش لیستی |
| PopUp | Yes | |
| Modal | Yes | |
| Auto Center | Yes | |
| Auto Resize | Yes | |
| Border Style | Dialog | |
| Record Selectors | No | |
| Navigation Buttons | No | |
| Width | 18 cm | |
| Detail Height | 1.5 cm | |
| Allow Additions | No | از طریق دکمه |
| Allow Edits | No | از طریق دکمه |

---

## ۲. طراحی بصری (ASCII Layout)

```
┌──────────────────────────────────────────────────────────────┐
│ ▓▓▓▓▓▓▓▓▓▓▓▓ boxHeader ▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓ │
│  مدیریت افزونه‌ها                                ✕ بستن    │
│  lblTitle                                        cmdClose   │
├──────────────────────────────────────────────────────────────┤
│                                                              │
│  ┌──────────────────────────────────────────────────────┐   │
│  │ نام فنی  │ نام فارسی       │ نسخه  │ وضعیت  │ تاریخ  │   │
│  │ Subsc..  │ مشترکین        │ 1.0   │ ✓ فعال │ ...   │   │
│  │          │                  │       │        │       │   │
│  └──────────────────────────────────────────────────────┘   │
│  lstPlugins (ListBox)                                         │
│                                                              │
│  ─────────────────────────────────────────────────────────── │
│  توضیحات:                                                    │
│  ┌──────────────────────────────────────────────────────┐   │
│  │ txtDescription (MultiLine, ReadOnly, Height=2cm)      │   │
│  │ مدیریت واردات انبوه مشترکین از فایل اکسل...          │   │
│  └──────────────────────────────────────────────────────┘   │
│                                                              │
│  [✓ فعال کردن]  [✕ غیرفعال کردن]  [➕ ثبت پلاگین جدید]     │
│  cmdEnable      cmdDisable          cmdRegister               │
│                                                              │
│  [🔄 به‌روزرسانی]                                             │
│  cmdRefresh                                                 │
└──────────────────────────────────────────────────────────────┘
```

**رنگ‌بندی:**
- `boxHeader`: آبی تیره `RGB(33, 64, 95)`
- `lblTitle`: سفید، Font Size=14، Bold
- سطر فعال: پس‌زمینه سفید
- سطر غیرفعال: پس‌زمینه `RGB(230, 230, 230)` خاکستری

---

## ۳. لیست کنترل‌ها و خواص

| Control | Type | Properties | توضیح |
|---|---|---|---|
| boxHeader | Rectangle | BackColor=RGB(33,64,95) | نوار هدر |
| lblTitle | Label | Caption="مدیریت افزونه‌ها", ForeColor=white, Size=14, Bold | عنوان |
| cmdClose | CommandButton | Caption="✕" | بستن فرم |
| lstPlugins | ListBox | ColumnCount=6, ColumnWidths="3;4;2;2;3;6" | لیست پلاگین‌ها |
| txtDescription | TextBox | Name=txtDescription, MultiLine=Yes, ReadOnly=Yes | توضیحات |
| cmdEnable | CommandButton | Caption="✓ فعال کردن" | فعال کردن |
| cmdDisable | CommandButton | Caption="✕ غیرفعال کردن" | غیرفعال کردن |
| cmdRegister | CommandButton | Caption="➕ ثبت پلاگین جدید" | ثبت پلاگین |
| cmdRefresh | CommandButton | Caption="🔄 به‌روزرسانی" | بارگذاری مجدد |

---

## ۴. کد کامل VBA پشت فرم

```vb
Option Compare Database
Option Explicit

' ============================================
' frmPluginManager - مدیریت افزونه‌ها
' فقط ادمین (سطح 100) اجازه باز کردن دارد
' ============================================

Private mSelectedPluginName As String

Private Sub Form_Load()
    On Error GoTo ErrHandler
    Call LoadPlugins
    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmPluginManager", "Form_Load"
End Sub

Private Sub Form_Open(Cancel As Integer)
    On Error GoTo ErrHandler

    If Not gPermission.CanOpenForm("frmPluginManager") Then
        gPermission.DenyAccess
        Cancel = True
    End If

    Exit Sub
ErrHandler:
    Cancel = True
    modErrorHandler.LogError "frmPluginManager", "Form_Open"
End Sub

Private Sub Form_Current()
    On Error Resume Next
    ' به‌روزرسانی وضعیت دکمه‌ها
    If lstPlugins.ListCount > 0 And lstPlugins.ItemsSelected.Count > 0 Then
        Dim idx As Long
        idx = lstPlugins.ItemsSelected(0)
        Dim isEnabled As Boolean
        isEnabled = (lstPlugins.Column(3, idx) = "✓ فعال")
        cmdEnable.Enabled = Not isEnabled
        cmdDisable.Enabled = isEnabled
        mSelectedPluginName = Nz(lstPlugins.Column(0, idx), "")
        txtDescription = Nz(lstPlugins.Column(5, idx), "")
    Else
        cmdEnable.Enabled = False
        cmdDisable.Enabled = False
        mSelectedPluginName = ""
        txtDescription = ""
    End If
End Sub

Private Sub lstPlugins_Click()
    Call Form_Current
End Sub

Private Sub cmdEnable_Click()
    On Error GoTo ErrHandler
    If Len(mSelectedPluginName) = 0 Then Exit Sub

    If gPluginManager.SetPluginEnabled(mSelectedPluginName, True) Then
        gLogger.Log "UPDATE", "tblPlugins", , "فعال‌سازی پلاگین: " & mSelectedPluginName
        Call LoadPlugins
        MsgBox "پلاگین '" & mSelectedPluginName & "' فعال شد.", vbInformation, "موفق"
    Else
        MsgBox "خطا در فعال‌سازی پلاگین.", vbCritical, "خطا"
    End If

    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmPluginManager", "cmdEnable_Click"
End Sub

Private Sub cmdDisable_Click()
    On Error GoTo ErrHandler
    If Len(mSelectedPluginName) = 0 Then Exit Sub

    Dim result As VbMsgBoxResult
    result = MsgBox("آیا از غیرفعال‌سازی پلاگین '" & mSelectedPluginName & "' مطمئن هستید؟", _
                    vbQuestion + vbYesNo, "تأیید")
    If result <> vbYes Then Exit Sub

    If gPluginManager.SetPluginEnabled(mSelectedPluginName, False) Then
        gLogger.Log "UPDATE", "tblPlugins", , "غیرفعال‌سازی پلاگین: " & mSelectedPluginName
        Call LoadPlugins
        MsgBox "پلاگین '" & mSelectedPluginName & "' غیرفعال شد.", vbInformation, "موفق"
    Else
        MsgBox "خطا در غیرفعال‌سازی پلاگین.", vbCritical, "خطا"
    End If

    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmPluginManager", "cmdDisable_Click"
End Sub

Private Sub cmdRegister_Click()
    On Error GoTo ErrHandler

    ' فرم ساده ثبت پلاگین جدید
    Dim pluginName As String
    Dim pluginNameFa As String
    Dim pluginVersion As String
    Dim pluginDesc As String

    pluginName = InputBox("نام فنی پلاگین (انگلیسی، بدون فاصله):", "ثبت پلاگین جدید")
    If Len(Trim(pluginName)) = 0 Then Exit Sub

    pluginNameFa = InputBox("نام فارسی پلاگین:", "ثبت پلاگین جدید", pluginName)
    pluginVersion = InputBox("نسخه پلاگین:", "ثبت پلاگین جدید", "1.0.0")
    pluginDesc = InputBox("توضیحات:", "ثبت پلاگین جدید", "")

    If gPluginManager.RegisterPlugin(pluginName, pluginNameFa, pluginVersion, pluginDesc) Then
        gLogger.Log "INSERT", "tblPlugins", , "ثبت پلاگین جدید: " & pluginName
        Call LoadPlugins
        MsgBox "پلاگین '" & pluginName & "' با موفقیت ثبت شد.", vbInformation, "موفق"
    Else
        MsgBox "خطا در ثبت پلاگین: " & gPluginManager.LastError, vbCritical, "خطا"
    End If

    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmPluginManager", "cmdRegister_Click"
End Sub

Private Sub cmdRefresh_Click()
    Call LoadPlugins
End Sub

Private Sub cmdClose_Click()
    DoCmd.Close acForm, Me.Name
End Sub

' ---------- بارگذاری لیست پلاگین‌ها ----------
Private Sub LoadPlugins()
    On Error GoTo ErrHandler

    Dim rs As DAO.Recordset
    Set rs = gPluginManager.GetPluginList()

    If Not rs Is Nothing Then
        lstPlugins.RowSourceType = "Table/Query"
        lstPlugins.RowSource = "SELECT PluginName, PluginNameFa, Version, " & _
            "IIf(IsEnabled, '✓ فعال', '✕ غیرفعال') AS StatusText, " & _
            "InstallDate, Description FROM tblPlugins ORDER BY PluginName"
        lstPlugins.ColumnCount = 6
        lstPlugins.ColumnWidths = "3000;4000;1500;2000;3000;6000"
    End If

    rs.Close
    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmPluginManager", "LoadPlugins"
End Sub

Private Sub Form_Error(DataErr As Integer, Response As Integer)
    Response = acDataErrContinue
End Sub
```

---

## ۵. نکات پیاده‌سازی
- فرم از طریق `modRibbonCallbacks.Ribbon_OpenPluginManager` با سطح ۱۰۰ باز می‌شود.
- `gPluginManager.RegisterPlugin` از جدول `tblPlugins` استفاده می‌کند.
- پلاگین Subscribers به‌صورت پیش‌فرض در SQL ثبت شده و فعال است.
- غیرفعال‌سازی یک پلاگین، فقط رکورد را در tblPlugins به‌روزرسانی می‌کند — کد پلاگین همچنان در پروژه وجود دارد.
