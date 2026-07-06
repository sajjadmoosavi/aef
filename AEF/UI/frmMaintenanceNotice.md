# frmMaintenanceNotice — هشدار قطعی/حالت تعمیر

فرم هشدار که هنگام قطع ارتباط با سرور یا فعال شدن حالت تعمیر نمایش داده می‌شود. PopUp و قابل جابجایی ولی غیرمودال (تا کاربر بتواند وضعیت را زیرنظر داشته باشد).

---

## ۱. خواص فرم (Form Properties)

| Property | Value | توضیح |
|---|---|---|
| Name | frmMaintenanceNotice | |
| Caption | هشدار | |
| Default View | Single Form | |
| PopUp | Yes | روی سایر پنجره‌ها |
| Modal | No | غیرمودال — کاربر می‌تواند زیر آن کار کند |
| Auto Center | Yes | |
| Border Style | Dialog | |
| Scroll Bars | Neither | |
| Record Selectors | No | |
| Navigation Buttons | No | |
| Width | 10 cm | |
| Detail Height | 8 cm | |
| Timer Interval | 0 | (اختیاری: برای بررسی خودکار وضعیت در صورت نیاز) |

---

## ۲. طراحی بصری (ASCII Layout)

```
┌──────────────────────────────────────┐
│                                      │
│              ⚠  هشدار                │  ← lblTitle (نارنجی/زرد، بزرگ)
│                                      │
│  ارتباط با سرور قطع شده است.         │
│                                      │
│  دلیل: (پیام از MaintenanceMode)     │
│  شروع توسط: ادمین                    │
│  زمان شروع: 1405/04/13 09:30         │
│                                      │
│  لطفاً صبر کنید...                   │  ← lblMessage
│                                      │
│  ┌──────────────┐  ┌──────────────┐  │
│  │ تلاش مجدد    │  │ بستن برنامه  │  │
│  └──────────────┘  └──────────────┘  │
│   cmdRetry          cmdClose         │
│                                      │
└──────────────────────────────────────┘
```

**رنگ‌بندی:**
- پس‌زمینه فرم: سفید/خاکستری روشن `RGB(248, 249, 250)`
- `lblTitle` در حالت قطع: نارنجی `RGB(253, 126, 20)`
- `lblTitle` در حالت تعمیر: زرد/آبی `RGB(255, 193, 7)`
- دکمه Retry: سبز `RGB(40, 167, 69)` با متن سفید
- دکمه Close: قرمز `RGB(220, 53, 69)` با متن سفید

---

## ۳. لیست کنترل‌ها و خواص

| Control | Type | Properties | توضیح |
|---|---|---|---|
| lblTitle | Label | Caption="⚠ هشدار", Font Size=16, Font Bold=Yes, TextAlign=Center, ForeColor=orange | عنوان بزرگ |
| lblMessage | Label | Caption="", Font Size=11, ForeColor=dark, Width=full, Height=3.5cm | پیام چندخطی |
| cmdRetry | CommandButton | Caption="تلاش مجدد", Name=cmdRetry | تلاش مجدد اتصال |
| cmdClose | CommandButton | Caption="بستن برنامه", Name=cmdClose | خروج از برنامه |
| boxSeparator | Rectangle | Height=0.03cm, BackColor=gray | خط جداکننده بالای دکمه‌ها |

---

## ۴. کد کامل VBA پشت فرم

```vb
Option Compare Database
Option Explicit

' ============================================
' frmMaintenanceNotice - کد پشت فرم
' نمایش هشدار قطعی یا حالت تعمیر
' ============================================

Private mReason As String  ' "maintenance" یا "disconnect"

' --------------------------------------------
' تعیین دلیل نمایش فرم (پارامتر OpenArgs یا Property)
' --------------------------------------------
Public Property Let NoticeReason(ByVal Value As String)
    mReason = Value
End Property

Private Sub Form_Load()
    ' خواندن دلیل از OpenArgs اگر مستقیم پاس داده شده
    If Len(Nz(Me.OpenArgs, "")) > 0 Then
        mReason = Me.OpenArgs
    End If
    
    ' پیش‌فرض: قطعی
    If Len(mReason) = 0 Then mReason = "disconnect"
    
    Select Case mReason
        Case "maintenance"
            ' حالت تعمیر
            lblTitle.Caption = "🔧 حالت تعمیر فعال است"
            lblTitle.ForeColor = RGB(255, 193, 7)   ' زرد
            lblMessage.Caption = _
                "برنامه در حال بکاپ‌گیری یا تعمیر است." & vbCrLf & vbCrLf & _
                modMaintenanceMode.GetMaintenanceInfo() & vbCrLf & vbCrLf & _
                "لطفاً چند دقیقه صبر کنید و سپس دوباره تلاش کنید."
            cmdRetry.Visible = False
        
        Case Else  ' "disconnect"
            ' قطع ارتباط
            lblTitle.Caption = "⚠ ارتباط با سرور قطع شده"
            lblTitle.ForeColor = RGB(253, 126, 20)  ' نارنجی
            lblMessage.Caption = _
                "ارتباط با بانک اطلاعاتی مرکزی قطع شده است." & vbCrLf & vbCrLf & _
                "آخرین خطا: " & gDatabaseHealth.LastError & vbCrLf & vbCrLf & _
                "لطفاً اتصال شبکه را بررسی کنید و سپس روی «تلاش مجدد» کلیک کنید."
            cmdRetry.Visible = True
    End Select
    
    ' لاگ
    gLogger.LogError "MaintenanceNotice", "Shown", "Reason=" & mReason
End Sub

' --------------------------------------------
' دکمه تلاش مجدد اتصال
' --------------------------------------------
Private Sub cmdRetry_Click()
    Screen.MousePointer = 11  ' hourglass
    
    If gDatabaseHealth.TryReconnect() Then
        Screen.MousePointer = 0
        MsgBox "ارتباط برقرار شد!", vbInformation, "موفق"
        gLogger.LogActivity "MaintenanceNotice", "ReconnectSuccess", "اتصال مجدد موفق"
        DoCmd.Close acForm, Me.Name
    Else
        Screen.MousePointer = 0
        gLogger.LogError "MaintenanceNotice", "ReconnectFailed", "تلاش مجدد ناموفف"
        MsgBox "هنوز اتصال برقرار نشده. لطفاً دوباره تلاش کنید.", _
               vbExclamation, "ناموفق"
    End If
    
    Screen.MousePointer = 0
End Sub

' --------------------------------------------
' دکمه بستن برنامه
' --------------------------------------------
Private Sub cmdClose_Click()
    If MsgBox("آیا از بستن برنامه مطمئن هستید؟", _
              vbYesNo + vbQuestion, "تأیید خروج") = vbYes Then
        gLogger.LogError "MaintenanceNotice", "UserQuit", "خروج کاربر به دلیل قطعی"
        DoCmd.Quit acQuitSaveNone
    End If
End Sub

' --------------------------------------------
' (اختیاری) تایمر برای بررسی خودکار وضعیت
' در صورت تنظیم TimerInterval > 0 فعال می‌شود
' --------------------------------------------
Private Sub Form_Timer()
    If mReason = "disconnect" Then
        If gDatabaseHealth.TryReconnect() Then
            MsgBox "ارتباط مجدداً برقرار شد!", vbInformation, "موفق"
            DoCmd.Close acForm, Me.Name
        End If
    ElseIf mReason = "maintenance" Then
        If Not modMaintenanceMode.IsMaintenanceModeActive() Then
            MsgBox "حالت تعمیر پایان یافت. می‌توانید ادامه دهید.", _
                   vbInformation, "پایان تعمیر"
            DoCmd.Close acForm, Me.Name
        End If
    End If
End Sub
```

---

## ۵. نحوه فراخوانی

```vb
' حالت قطع ارتباط:
DoCmd.OpenForm "frmMaintenanceNotice", acNormal, , , , acDialog, "disconnect"

' حالت تعمیر:
DoCmd.OpenForm "frmMaintenanceNotice", acNormal, , , , acDialog, "maintenance"

' یا با استفاده از Property:
DoCmd.OpenForm "frmMaintenanceNotice"
Forms!frmMaintenanceNotice.NoticeReason = "disconnect"
```

## ۶. نکات پیاده‌سازی

- **OpenArgs**: دلیل هشدار را از طریق `OpenArgs` پاس می‌دهیم تا در `Form_Load` تشخیص داده شود.
- `**Modal=No`**: عمداً غیرمودال است تا کاربر بتواند در حالی که هشدار نمایش داده می‌شود، پنجره‌های دیگر را ببیند (مثلاً برای عیب‌یابی شبکه). اما با `acDialog` باز می‌شود تا فوکوس بگیرد.
- **cmdRetry.Visible**: در حالت تعمیر پنهان می‌شود چون تلاش مجدد بی‌فایده است.
- **لاگ‌گیری**: هر دو حالت نمایش و نتیجه تلاش مجدد لاگ می‌شود.
- **TryReconnect**: این متد چند بار با تأخیر تلاش می‌کند تا اتصال را برقرار کند.
