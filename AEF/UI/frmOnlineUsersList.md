# frmOnlineUsersList — لیست کاربران آنلاین

فرم مودال برای مشاهده لیست کاربران متصل فعلی به سیستم. فقط مدیران و بالاتر (سطح ۷۵) اجازه باز کردن دارند.

---

## ۱. خواص فرم (Form Properties)

| Property | Value | توضیح |
|---|---|---|
| Name | frmOnlineUsersList | |
| Caption | کاربران آنلاین | |
| Default View | Single Form | |
| PopUp | Yes | |
| Modal | Yes | |
| Auto Center | Yes | |
| Auto Resize | Yes | |
| Border Style | Dialog | |
| Scroll Bars | Vertical only | |
| Record Selectors | No | |
| Navigation Buttons | No | |
| Width | 14 cm | |
| Detail Height | 10 cm |

---

## ۲. طراحی بصری (ASCII Layout)

```
┌──────────────────────────────────────────────────────────────┐
│ ▓▓▓▓▓▓▓▓▓▓▓▓ boxHeader ▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓ │
│  کاربران آنلاین                                   ✕ بستن    │
│  lblTitle                                        cmdClose   │
├──────────────────────────────────────────────────────────────┤
│                                                              │
│  تعداد آنلاین: ۳                                             │
│  lblCount                                                   │
│                                                              │
│  ┌──────────────────────────────────────────────────────┐   │
│  │ نام کاربری │ نام کامل       │ کامپیوتر   │ ورود      │   │
│  │ admin      │ رضا محمدی      │ PC-REZA   │ 09:30    │   │
│  │ sammad     │ سامد احمدی     │ PC-SAM    │ 09:15    │   │
│  │ operator1  │ علی رضایی      │ PC-ALI    │ 09:00    │   │
│  └──────────────────────────────────────────────────────┘   │
│  lstUsers (ListBox - Datasheet style)                         │
│                                                              │
│  [🔄 به‌روزرسانی]                                             │
│  cmdRefresh                                                 │
└──────────────────────────────────────────────────────────────┘
```

**رنگ‌بندی:**
- `boxHeader`: آبی تیره `RGB(33, 64, 95)`
- `lblTitle`: سفید، Font Size=14، Bold
- `lstUsers`: پس‌زمینه سفید، AlternatingRowColor=`RGB(240, 248, 255)`

---

## ۳. لیست کنترل‌ها و خواص

| Control | Type | Properties | توضیح |
|---|---|---|---|
| boxHeader | Rectangle | BackColor=RGB(33,64,95) | نوار هدر |
| lblTitle | Label | Caption="کاربران آنلاین", ForeColor=white, Size=14, Bold | عنوان |
| cmdClose | CommandButton | Caption="✕" | بستن فرم |
| lblCount | Label | Caption="تعداد آنلاین: ۰" | تعداد |
| lstUsers | ListBox | ColumnCount=5, ColumnWidths="3;4;3;3" | لیست کاربران |
| cmdRefresh | CommandButton | Caption="🔄 به‌روزرسانی" | بارگذاری مجدد |

---

## ۴. کد کامل VBA پشت فرم

```vb
Option Compare Database
Option Explicit

' ============================================
' frmOnlineUsersList - لیست کاربران آنلاین
' فقط مدیر و بالاتر (سطح 75) اجازه باز کردن دارند
' ============================================

Private Sub Form_Load()
    On Error GoTo ErrHandler
    Call LoadOnlineUsers
    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmOnlineUsersList", "Form_Load"
End Sub

Private Sub Form_Open(Cancel As Integer)
    On Error GoTo ErrHandler

    If Not gPermission.CanOpenForm("frmOnlineUsersList") Then
        gPermission.DenyAccess
        Cancel = True
    End If

    Exit Sub
ErrHandler:
    Cancel = True
    modErrorHandler.LogError "frmOnlineUsersList", "Form_Open"
End Sub

Private Sub cmdRefresh_Click()
    Call LoadOnlineUsers
End Sub

Private Sub cmdClose_Click()
    DoCmd.Close acForm, Me.Name
End Sub

' ---------- بارگذاری لیست ----------
Private Sub LoadOnlineUsers()
    On Error GoTo ErrHandler

    Dim rs As DAO.Recordset
    Set rs = gSession.GetOnlineUsers()

    If Not rs Is Nothing Then
        lstUsers.RowSourceType = "Value List"
        lstUsers.RowSource = ""
        lstUsers.ColumnCount = 4
        lstUsers.ColumnWidths = "3000;4000;3000;3000"

        Dim line As String
        Do While Not rs.EOF
            line = Nz(rs!UserName, "") & ";" & _
                    Nz(rs!FullName, "") & ";" & _
                    Nz(rs!ComputerName, "") & ";" & _
                    Format(Nz(rs!LoginTime, 0), "hh:nn")
            lstUsers.AddItem line
            rs.MoveNext
        Loop

        lblCount.Caption = "تعداد آنلاین: " & lstUsers.ListCount
    Else
        lblCount.Caption = "تعداد آنلاین: ۰"
        lstUsers.RowSource = ""
    End If

    Exit Sub
ErrHandler:
    modErrorHandler.LogError "frmOnlineUsersList", "LoadOnlineUsers"
End Sub

Private Sub Form_Error(DataErr As Integer, Response As Integer)
    Response = acDataErrContinue
End Sub
```

---

## ۵. نکات پیاده‌سازی
- فرم از طریق `modRibbonCallbacks.Ribbon_OpenOnlineUsers` با سطح ۷۵ باز می‌شود.
- `gSession.GetOnlineUsers()` ابتدا نشست‌های منقضی را پاک کرده و سپس لیست را برمی‌گرداند.
- هر ۳۰ ثانیه سابفرم داشبورد هم همین لیست را تازه می‌کند.
