# frmDashboard — داشبورد اصلی

فرم اصلی برنامه (غیر مودال). شامل نمایش وضعیت اتصال، کاربران آنلاین، فعالیت‌های اخیر و مانیتورینگ سلامت با Timer.

---

## ۱. خواص فرم (Form Properties)

| Property | Value | توضیح |
|---|---|---|
| Name | frmDashboard | |
| Caption | داشبورد اصلی | |
| Default View | Single Form | |
| PopUp | No | فرم معمولی داخل پنجره Access |
| Modal | No | اجازه تعامل با سایر فرم‌ها |
| Auto Center | Yes | |
| Auto Resize | Yes | |
| Border Style | Sizable | |
| Scroll Bars | Neither | |
| Record Selectors | No | |
| Navigation Buttons | No | |
| Timer Interval | 30000 | هر ۳۰ ثانیه (در Form_Load از Config بازنویسی می‌شود) |
| Width | 18 cm | |
| Detail Height | 11 cm | |

---

## ۲. طراحی بصری (ASCII Layout)

```
┌──────────────────────────────────────────────────────────────┐
│ ▓▓▓▓▓▓▓▓▓▓▓▓▓ boxHeader (مستطیل آبی تیره) ▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓▓ │
│                                                              │
│  داشبورد اصلی               کاربر: رضا محمدی (مدیر)  ● متصل │
│  lblHeaderTitle             lblCurrentUser         lblConn.. │
│                                                              │
│                                       ────────────────────── │
│                                       1405/04/13  09:45      │
│                                       lblClock               │
├────────────────────────┬─────────────────────────────────────┤
│ کاربران آنلاین          │ فعالیت‌های اخیر                     │
│ lblOnlineTitle          │ lblActivityTitle                    │
├────────────────────────┼─────────────────────────────────────┤
│ ┌────────────────────┐ │ ┌────────────────────────────────┐ │
│ │ admin   - مدیر     │ │ │ 09:45 ورود کاربر admin         │ │
│ │ sammad  - اپراتور  │ │ │ 09:40 ایجاد سفارش #1024        │ │
│ │ reza    - اپراتور  │ │ │ 09:35 ویرایش مشتری #512        │ │
│ │                    │ │ │ 09:30 خروج کاربر ali            │ │
│ └────────────────────┘ │ └────────────────────────────────┘ │
│  sfOnlineUsers          │  sfRecentActivity                   │
├────────────────────────┴─────────────────────────────────────┤
│  وضعیت: ۳ کاربر آنلاین • اتصال پایدار • [🔄 به‌روزرسانی] cmdRefresh │
└──────────────────────────────────────────────────────────────┘
```

**رنگ‌بندی:**
- `boxHeader`: آبی تیره `RGB(33, 64, 95)`
- `lblHeaderTitle`, `lblCurrentUser`, `lblConnectionStatus`, `lblClock`: سفید
- وضعیت متصل: سبز `RGB(40, 167, 69)`
- وضعیت قطع: قرمز `RGB(220, 53, 69)`

---

## ۳. لیست کنترل‌ها و خواص

| Control | Type | Properties | توضیح |
|---|---|---|---|
| boxHeader | Rectangle | BackColor=RGB(33,64,95), BackStyle=Normal, SpecialEffect=Flat | نوار هدر |
| lblHeaderTitle | Label | Caption="داشبورد اصلی", ForeColor=white, Font Size=14, Font Bold=Yes | عنوان |
| lblCurrentUser | Label | Caption="کاربر: —", ForeColor=white | نام و نقش کاربر |
| lblConnectionStatus | Label | Caption="● متصل", ForeColor=green | وضعیت اتصال |
| lblClock | Label | Caption="—", ForeColor=white, TextAlign=Right | تاریخ شمسی و ساعت |
| lblOnlineTitle | Label | Caption="کاربران آنلاین", Font Bold=Yes | سرتیتر پنل چپ |
| lblActivityTitle | Label | Caption="فعالیت‌های اخیر", Font Bold=Yes | سرتیتر پنل راست |
| sfOnlineUsers | Subform | SourceObject=[], DefaultView=Datasheet | لیست کاربران آنلاین |
| sfRecentActivity | Subform | SourceObject=[], DefaultView=Datasheet | لاگ فعالیت اخیر |
| lblStatusSummary | Label | Caption="وضعیت: —" | خلاصه وضعیت پایین |
| cmdRefresh | CommandButton | Caption="🔄 به‌روزرسانی", Name=cmdRefresh | دکمه تازه‌سازی |

> **نکته:** سابفرم‌ها در حالت Runtime از طریق `Set Form.Recordset = ...` به داده متصل می‌شوند، نه از طریق `SourceObject`.

---

## ۴. کد کامل VBA پشت فرم

```vb
Option Compare Database
Option Explicit

' ============================================
' frmDashboard - کد پشت فرم
' فرم اصلی برنامه با مانیتورینگ سلامت
' ============================================

Private Sub Form_Load()
    ' تنظیم عنوان کاربر
    lblCurrentUser.Caption = "کاربر: " & gUser.FullName & " (" & gUser.RoleName & ")"
    
    ' وضعیت اولیه
    UpdateConnectionStatus
    RefreshClock
    RefreshSubforms
    
    ' TimerInterval از Config خوانده می‌شود (میلی‌ثانیه)
    Me.TimerInterval = gConfig.GetValueLong("Health", "CheckIntervalSeconds", 30) * 1000
    
    ' لاگ ورود به داشبورد
    gLogger.LogActivity "Dashboard", "Open", "ورود به داشبورد توسط " & gUser.UserName
End Sub

Private Sub Form_Timer()
    ' بررسی سلامت اتصال
    gDatabaseHealth.CheckHealth
    
    ' هارت‌بیت سشن (فعال نگه‌داشتن سشن کاربر)
    gSession.Heartbeat
    
    ' به‌روزرسانی وضعیت و ساعت
    UpdateConnectionStatus
    RefreshClock
    
    ' بررسی حالت تعمیر
    CheckMaintenanceFlag
    
    ' تازه‌سازی سابفرم‌ها در هر تیک
    RefreshSubforms
End Sub

' --------------------------------------------
' به‌روزرسانی نشانگر وضعیت اتصال
' --------------------------------------------
Private Sub UpdateConnectionStatus()
    If gDatabaseHealth.IsConnected Then
        lblConnectionStatus.Caption = "● متصل"
        lblConnectionStatus.ForeColor = RGB(40, 167, 69)   ' سبز
    Else
        lblConnectionStatus.Caption = "● قطع"
        lblConnectionStatus.ForeColor = RGB(220, 53, 69)   ' قرمز
    End If
End Sub

' --------------------------------------------
' به‌روزرسانی ساعت و تاریخ شمسی
' --------------------------------------------
Private Sub RefreshClock()
    lblClock.Caption = modPersianDate.ToShamsiLong(modPersianDate.GregorianNow()) & _
                       "  " & Format(modPersianDate.GregorianNow(), "hh:nn")
End Sub

' --------------------------------------------
' تازه‌سازی سابفرم‌ها با رکوردمست تابعی
' --------------------------------------------
Private Sub RefreshSubforms()
    On Error Resume Next
    Set sfOnlineUsers.Form.Recordset = gSession.GetOnlineUsers()
    Set sfRecentActivity.Form.Recordset = gLogger.GetRecentActivity(20)
    On Error GoTo 0
    
    ' به‌روزرسانی خلاصه پایین
    UpdateStatusSummary
End Sub

' --------------------------------------------
' ساخت خلاصه وضعیت
' --------------------------------------------
Private Sub UpdateStatusSummary()
    Dim nOnline As Long
    On Error Resume Next
    nOnline = gSession.GetOnlineUsers().RecordCount
    On Error GoTo 0
    
    If gDatabaseHealth.IsConnected Then
        lblStatusSummary.Caption = "وضعیت: " & nOnline & " کاربر آنلاین • اتصال پایدار"
    Else
        lblStatusSummary.Caption = "وضعیت: ارتباط قطع • تلاش برای اتصال مجدد..."
    End If
End Sub

' --------------------------------------------
' بررسی فعال بودن حالت تعمیر
' --------------------------------------------
Private Sub CheckMaintenanceFlag()
    If modMaintenanceMode.IsMaintenanceModeActive() Then
        ' فقط یک بار نمایش بده
        If Not CurrentProject.AllForms("frmMaintenanceNotice").IsLoaded Then
            DoCmd.OpenForm "frmMaintenanceNotice", acNormal, , , , acDialog, "maintenance"
        End If
    End If
End Sub

Private Sub Form_Close()
    gLogger.LogActivity "Dashboard", "Close", "خروج از داشبورد"
    modGlobals.Application_Shutdown
End Sub

' --------------------------------------------
' دکمه به‌روزرسانی دستی
' --------------------------------------------
Private Sub cmdRefresh_Click()
    Screen.MousePointer = 11  ' hourglass
    gDatabaseHealth.CheckHealth
    RefreshSubforms
    UpdateConnectionStatus
    RefreshClock
    Screen.MousePointer = 0
End Sub
```

---

## ۵. نکات پیاده‌سازی

- **Timer Interval**: مقدار پیش‌فرض ۳۰۰۰۰ میلی‌ثانیه است اما در `Form_Load` از `gConfig.GetValueLong("Health", "CheckIntervalSeconds", 30)` بازنویسی می‌شود.
- **سابفرم‌ها بدون SourceObject**: در زمان طراحی، `SourceObject` سابفرم‌ها خالی است. در Runtime با `Set Form.Recordset = ...` به رکوردها متصل می‌شوند.
- **Heartbeat**: در هر تایمر، `gSession.Heartbeat` سشن کاربر را تازه می‌کند تا در `tblSessions` به‌عنوان آنلاین باقی بماند.
- **جلوگیری از نمایش چندباره Notice**: در `CheckMaintenanceFlag` ابتدا بررسی می‌شود که فرم قبلاً باز نشده باشد.
- **بستن برنامه**: `Form_Close` از `modGlobals.Application_Shutdown` برای Shutdown تمیز (لاگ خروج، بستن سشن) استفاده می‌کند.
