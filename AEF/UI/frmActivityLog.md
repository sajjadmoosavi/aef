# frmActivityLog — لاگ فعالیت کاربران

فرم مودال برای مشاهده تاریخچه فعالیت کاربران در tblActivityLog. فقط مدیران و بالاتر (سطح ۷۵) اجازه باز کردن دارند.

---

## ۱. خواص فرم (Form Properties)

| Property | Value | توضیح |
|---|---|---|
| Name | frmActivityLog | |
| Caption | لاگ فعالیت‌ها | |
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
| Detail Height | 12 cm |

---

## ۲. طراحی بصری (ASCII Layout)

```
┌──────────────────────────────────────────────────────────────┐
│ ▓▓▓▓▓▓▓▓▓▓▓▓ boxHeader ▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓ │
│  لاگ فعالیت‌ها                                   ✕ بستن    │
│  lblTitle                                        cmdClose   │
├──────────────────────────────────────────────────────────────┤
│                                                              │
│  تعداد: [100 ▾]    کاربر: [همه ▾]    [🔍 جستجو_________]   │
│  cboTopN            cboUserFilter     txtSearch   cmdSearch │
│                                                              │
│  ┌──────────────────────────────────────────────────────┐   │
│  │ تاریخ/زمان        │ کاربر    │ نوع   │ جزئیات       │   │
│  │ 1405/04/13 09:45  │ admin    │ LOGIN │ ورود به...   │   │
│  │ 1405/04/13 09:40  │ sammad   │ IMPRT │ واردات...   │   │
│  │ 1405/04/13 09:35  │ admin    │ EDIT  │ ویرایش...   │   │
│  └──────────────────────────────────────────────────────┘   │
│  lstActivities (ListBox)                                     │
│                                                              │
│  ─────────────────────────────────────────────────────────── │
│  جزئیات کامل:                                                │
│  ┌──────────────────────────────────────────────────────┐   │
│  │ txtDetails (MultiLine, ReadOnly, Height=3cm)           │   │
│  └──────────────────────────────────────────────────────┘   │
└──────────────────────────────────────────────────────────────┘
```

**رنگ‌بندی:**
- `boxHeader`: آبی تیره `RGB(33, 64, 95)`
- `lblTitle`: سفید، Font Size=14، Bold
- `txtDetails`: پس‌زمینه `RGB(245, 245, 245)`

---

## ۳. لیست کنترل‌ها و خواص

| Control | Type | Properties | توضیح |
|---|---|---|---|
| boxHeader | Rectangle | BackColor=RGB(33,64,95) | نوار هدر |
| lblTitle | Label | Caption="لاگ فعالیت‌ها", ForeColor=white, Size=14, Bold | عنوان |
| cmdClose | CommandButton | Caption="✕" | بستن فرم |
| cboTopN | ComboBox | Name=cboTopN, RowSource="20;50;100;200;500" | تعداد رکوردها |
| cboUserFilter | ComboBox | Name=cboUserFilter, RowSourceType=Value List, RowSource=";همه" | فیلتر کاربر |
| txtSearch | TextBox | Name=txtSearch | جستجو |
| cmdSearch | CommandButton | Caption="🔍 جستجو" | اعمال فیلتر |
| lstActivities | ListBox | Name=lstActivities, ColumnCount=4, ColumnWidths="4;2;2;8" | لیست فعالیت‌ها |
| txtDetails | TextBox | Name=txtDetails, MultiLine=Yes, Height=3cm, ReadOnly=Yes | جزئیات |

---

## ۴. کد کامل VBA پشت فرم

```vb
Option Compare Database
Option Explicit

' ============================================
' frmActivityLog - لاگ فعالیت کاربران
' فقط مدیر و بالاتر (سطح 75) اجازه باز کردن دارند
' ============================================

Private Sub Form_Load()
    On Error GoTo ErrHandler

    ' مقداردهی اولیه
    cboTopN = "100"
    Call LoadUsersList
    Call LoadActivities

    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmActivityLog", "Form_Load"
End Sub

Private Sub Form_Open(Cancel As Integer)
    On Error GoTo ErrHandler

    If Not gPermission.CanOpenForm("frmActivityLog") Then
        gPermission.DenyAccess
        Cancel = True
    End If

    Exit Sub
ErrHandler:
    Cancel = True
    modErrorHandler.LogError "frmActivityLog", "Form_Open"
End Sub

Private Sub cmdRefresh_Click()
    Call LoadActivities
End Sub

Private Sub cmdSearch_Click()
    Call LoadActivities
End Sub

Private Sub cboTopN_Change()
    Call LoadActivities
End Sub

Private Sub cboUserFilter_Change()
    Call LoadActivities
End Sub

Private Sub lstActivities_Click()
    On Error Resume Next
    If lstActivities.ItemsSelected.Count > 0 Then
        Dim idx As Long
        idx = lstActivities.ItemsSelected(0)
        txtDetails = Nz(lstActivities.Column(3, idx), "")
    End If
End Sub

Private Sub cmdClose_Click()
    DoCmd.Close acForm, Me.Name
End Sub

' ---------- بارگذاری لیست فعالیت‌ها ----------
Private Sub LoadActivities()
    On Error GoTo ErrHandler

    Dim topN As Long
    Dim userName As String
    Dim rs As DAO.Recordset

    topN = Nz(cboTopN, 100)
    userName = Nz(cboUserFilter, "")

    If Len(Trim(userName)) > 0 And userName <> "همه" Then
        Set rs = gLogger.GetRecentActivity(topN, userName)
    Else
        Set rs = gLogger.GetRecentActivity(topN)
    End If

    If Not rs Is Nothing Then
        lstActivities.RowSourceType = "Table/Query"
        lstActivities.RowSource = "SELECT TOP " & topN & _
            " Format(LogDateTime, 'yyyy/mm/dd hh:nn'), UserName, ActionType, Details " & _
            "FROM tblActivityLog "
        If Len(Trim(userName)) > 0 And userName <> "همه" Then
            lstActivities.RowSource = lstActivities.RowSource & _
                "WHERE UserName = '" & Replace(userName, "'", "''") & "' "
        End If
        lstActivities.RowSource = lstActivities.RowSource & _
            "ORDER BY LogDateTime DESC"
        lstActivities.ColumnCount = 4
        lstActivities.ColumnWidths = "4000;2000;2000;8000"
    End If

    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmActivityLog", "LoadActivities"
End Sub

' ---------- بارگذاری لیست کاربران ----------
Private Sub LoadUsersList()
    On Error GoTo ErrHandler

    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset( _
        "SELECT DISTINCT UserName FROM tblActivityLog ORDER BY UserName", dbOpenSnapshot)

    cboUserFilter.RowSourceType = "Value List"
    cboUserFilter.RowSource = "همه"

    Do While Not rs.EOF
        cboUserFilter.AddItem Nz(rs!UserName, "")
        rs.MoveNext
    Loop

    rs.Close
    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmActivityLog", "LoadUsersList"
End Sub

Private Sub Form_Error(DataErr As Integer, Response As Integer)
    Response = acDataErrContinue
End Sub
```

---

## ۵. نکات پیاده‌سازی
- فرم از طریق `modRibbonCallbacks.Ribbon_OpenActivityLog` با سطح ۷۵ باز می‌شود.
- `gLogger.GetRecentActivity()` از clsLogger برای دریافت داده‌ها استفاده می‌کند.
- فیلتر کاربر از طریق `cboUserFilter` اعمال می‌شود.
