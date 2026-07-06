# frmLogin — فرم ورود به سیستم

> **نوع فرم:** فرم پاپ‌آپ مودال — اولین فرمی که پس از اجرای برنامه نمایش داده می‌شود
> **وابستگی‌ها:** `modGlobals` ، `clsUser` ، `modMaintenanceMode` ، `modConfig`

---

## ویژگی‌های فرم (Form Properties)

| ویژگی | مقدار |
|---|---|
| Popup | Yes |
| Modal | Yes |
| Border Style | Dialog |
| Record Selectors | No |
| Navigation Buttons | No |
| Dividing Lines | No |
| Scroll Bars | Neither |
| Control Box | Yes |
| Min Max Buttons | None |
| Close Button | No |
| Auto Center | Yes |
| Auto Resize | Yes |
| Fit to Screen | Yes |
| Caption | (خالی) |

---

## طراحی بصری (Visual Design)

### طرح کلی

```
┌──────────────────────────────────────────┐
│ ██ ██ ██  سامانه AEF - ورود به سیستم  ██ │  ← هدر (Dark Blue #1B3A5C)
│ ██ ██ ██                              ██ │     ارتفاع: ۶۰ پیکسل
├──────────────────────────────────────────┤
│                                          │
│     نام کاربری                           │  ← بدنه سفید (#FFFFFF)
│     ┌──────────────────────────────┐     │     حاشیه: ۲۴ پیکسل
│     │                              │     │
│     └──────────────────────────────┘     │
│                                          │
│     رمز عبور                             │
│     ┌──────────────────────────────┐     │
│     │                              │     │
│     └──────────────────────────────┘     │
│                                          │
│     ┌──────────┐  ┌──────────┐          │
│     │  ورود    │  │  انصراف  │          │  ← دکمه‌ها
│     └──────────┘  └──────────┘          │
│                                          │
│     ⚠ نام کاربری یا رمز عبور اشتباه است   │  ← lblMessage (مخفی)
│                                          │
│                  نسخه 1.0.0              │  ← lblVersion (خاکستری)
└──────────────────────────────────────────┘
```

### رنگ‌بندی

| بخش | رنگ | کد |
|---|---|---|
| هدر فرم (بک‌گراند) | Dark Blue | `#1B3A5C` |
| عنوان هدر (متن) | White | `#FFFFFF` |
| بدنه فرم (بک‌گراند) | White | `#FFFFFF` |
| برچسب‌ها (متن) | Dark Gray | `#333333` |
| جعبه‌های متن (بک‌گراند) | Light Gray | `#F5F5F5` |
| جعبه‌های متن (حاشیه) | Medium Gray | `#CCCCCC` |
| دکمه ورود (بک‌گراند) | Green | `#28A745` |
| دکمه ورود (متن) | White | `#FFFFFF` |
| دکمه انصراف (بک‌گراند) | Light Gray | `#E0E0E0` |
| دکمه انصراف (متن) | Dark Gray | `#333333` |
| پیام خطا (متن) | Red | `#DC3545` |
| نسخه (متن) | Light Gray | `#999999` |

### فونت‌ها

| عنصر | فونت | اندازه | وزن |
|---|---|---|---|
| عنوان هدر | B Nazanin / Tahoma | 16pt | Bold |
| برچسب فیلدها | B Nazanin / Tahoma | 11pt | Regular |
| جعبه‌های متن | Tahoma | 11pt | Regular |
| دکمه‌ها | B Nazanin / Tahoma | 11pt | Bold |
| پیام خطا | B Nazanin / Tahoma | 10pt | Regular |
| نسخه | Tahoma | 9pt | Regular |

### ابعاد فرم

- **عرض:** 420 پیکسل (dialog units ~7500)
- **ارتفاع:** 320 پیکسل (dialog units ~5500)

---

## کنترل‌ها (Controls)

### 1. Rectangle — رکتنگل هدر

| ویژگی | مقدار |
|---|---|
| Name | `boxHeader` |
| Back Color | `#1B3A5C` (Dark Blue) |
| Left | 0 |
| Top | 0 |
| Width | فرم عرض |
| Height | 1200 (حدود ۶۰ پیکسل) |

---

### 2. Label — عنوان هدر

| ویژگی | مقدار |
|---|---|
| Name | `lblHeaderTitle` |
| Caption | `سامانه AEF - ورود به سیستم` |
| Back Style | Transparent |
| Fore Color | `#FFFFFF` |
| Font Name | B Nazanin |
| Font Size | 16 |
| Font Weight | Bold |
| Top | 150 |
| Left | 600 |

---

### 3. TextBox — نام کاربری

| ویژگی | مقدار |
|---|---|
| Name | `txtUserName` |
| Attached Label | lblUserName |
| Label Caption | `نام کاربری` |

**برچسب lblUserName:**

| ویژگی | مقدار |
|---|---|
| Name | `lblUserName` |
| Caption | `نام کاربری` |
| Fore Color | `#333333` |
| Font Size | 11 |

**تنظیمات جعبه متن:**

| ویژگی | مقدار |
|---|---|
| Back Color | `#F5F5F5` |
| Border Color | `#CCCCCC` |
| Font Name | Tahoma |
| Font Size | 11 |
| Auto Tab | No |
| Top | 1800 |
| Left | 1200 |
| Width | 4000 |
| Height | 300 |

---

### 4. TextBox — رمز عبور

| ویژگی | مقدار |
|---|---|
| Name | `txtPassword` |
| Attached Label | lblPassword |
| Label Caption | `رمز عبور` |
| Input Mask | `Password` |

**برچسب lblPassword:**

| ویژگی | مقدار |
|---|---|
| Name | `lblPassword` |
| Caption | `رمز عبور` |
| Fore Color | `#333333` |
| Font Size | 11 |

**تنظیمات جعبه متن:**

| ویژگی | مقدار |
|---|---|
| Back Color | `#F5F5F5` |
| Border Color | `#CCCCCC` |
| Font Name | Tahoma |
| Font Size | 11 |
| Input Mask | `Password` |
| Top | 2800 |
| Left | 1200 |
| Width | 4000 |
| Height | 300 |

---

### 5. CommandButton — دکمه ورود

| ویژگی | مقدار |
|---|---|
| Name | `cmdLogin` |
| Caption | `ورود` |
| Default | Yes |
| Back Color | `#28A745` |
| Fore Color | `#FFFFFF` |
| Font Weight | Bold |
| Font Size | 11 |
| Top | 3600 |
| Left | 1200 |
| Width | 1800 |
| Height | 400 |

---

### 6. CommandButton — دکمه انصراف

| ویژگی | مقدار |
|---|---|
| Name | `cmdCancel` |
| Caption | `انصراف` |
| Cancel | Yes |
| Back Color | `#E0E0E0` |
| Fore Color | `#333333` |
| Font Weight | Bold |
| Font Size | 11 |
| Top | 3600 |
| Left | 3200 |
| Width | 1800 |
| Height | 400 |

---

### 7. Label — پیام خطا

| ویژگی | مقدار |
|---|---|
| Name | `lblMessage` |
| Caption | (خالی) |
| Visible | No |
| Fore Color | `#DC3545` |
| Font Size | 10 |
| Back Style | Transparent |
| Top | 4200 |
| Left | 1200 |
| Width | 4000 |
| Height | 300 |

---

### 8. Label — نسخه برنامه

| ویژگی | مقدار |
|---|---|
| Name | `lblVersion` |
| Caption | `نسخه 1.0.0` |
| Fore Color | `#999999` |
| Font Size | 9 |
| Font Name | Tahoma |
| Back Style | Transparent |
| Text Align | Center |
| Top | 4800 |
| Left | 0 |
| Width | فرم عرض |
| Height | 250 |

---

## کد VBA پشت فرم

```vb
Option Compare Database
Option Explicit

' ============================================
' فرم ورود به سیستم - frmLogin
' نسخه: 1.0.0
' تاریخ ایجاد: ۱۴۰۵
' ============================================

' -------------------------------------------
' رویداد بارگذاری فرم
' -------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrorHandler
    
    ' بررسی وضعیت نگهداری سیستم
    If modMaintenanceMode.IsMaintenanceModeActive Then
        MsgBox "سیستم هم‌اکنون در حالت نگهداری است." & vbCrLf & _
               "لطفاً چند دقیقه دیگر مجدداً تلاش کنید." & vbCrLf & vbCrLf & _
               "دلیل: " & modMaintenanceMode.GetMaintenanceInfo(), _
               vbExclamation + vbOKOnly, "حالت نگهداری"
        Application.Quit acQuitSaveNone
        Exit Sub
    End If
    
    ' تنظیم نسخه برنامه
    lblVersion.Caption = "نسخه " & GetAppVersion()
    
    ' مخفی کردن پیام خطا
    lblMessage.Visible = False
    lblMessage.Caption = ""
    
    ' پاک کردن فیلدها
    txtUserName.Value = ""
    txtPassword.Value = ""
    
    ' تمرکز روی فیلد نام کاربری
    txtUserName.SetFocus
    
    Exit Sub
    
ErrorHandler:
    ' در صورت بروز خطا، برنامه را ببند
    MsgBox "خطا در بارگذاری فرم ورود: " & Err.Description, _
           vbCritical + vbOKOnly, "خطای سیستمی"
    Application.Quit acQuitSaveNone
End Sub

' -------------------------------------------
' رویداد کلیک دکمه ورود
' -------------------------------------------
Private Sub cmdLogin_Click()
On Error GoTo ErrorHandler
    
    Dim maxFailed As Long
    Dim lockoutMinutes As Long
    Dim loginResult As Boolean
    
    ' --- مرحله ۱: اعتبارسنجی فیلدها ---
    
    ' بررسی خالی بودن نام کاربری
    If Nz(txtUserName.Value, "") = "" Then
        ShowErrorMessage "لطفاً نام کاربری را وارد کنید."
        txtUserName.SetFocus
        Exit Sub
    End If
    
    ' بررسی خالی بودن رمز عبور
    If Nz(txtPassword.Value, "") = "" Then
        ShowErrorMessage "لطفاً رمز عبور را وارد کنید."
        txtPassword.SetFocus
        Exit Sub
    End If
    
    ' --- مرحله ۲: خواندن تنظیمات از پیکربندی ---
    maxFailed = CLng(modConfig.GetSetting("MaxFailedLogin", "5"))
    lockoutMinutes = CLng(modConfig.GetSetting("LockoutMinutes", "30"))
    
    ' --- مرحله ۳: تایید هویت ---
    Set gUser = New clsUser
    loginResult = gUser.Authenticate( _
        Nz(txtUserName.Value, ""), _
        Nz(txtPassword.Value, ""), _
        maxFailed, _
        lockoutMinutes _
    )
    
    If loginResult Then
        ' --- ورود موفق ---
        ' ثبت لاگ ورود
        gLogger.LogAction "LOGIN_SUCCESS", "ورود کاربر: " & txtUserName.Value
        
        ' بستن فرم ورود — کنترل به modGlobals برمی‌گردد
        DoCmd.Close acForm, Me.Name, acSaveNo
        
    Else
        ' --- ورود ناموفق ---
        Dim errText As String
        errText = gUser.LastError
        
        ' ثبت لاگ تلاش ناموفق
        gLogger.LogAction "LOGIN_FAILED", "تلاش ناموفق ورود: " & txtUserName.Value & _
                          " - دلیل: " & errText
        
        ShowErrorMessage errText
        
        ' پاک کردن رمز عبور
        txtPassword.Value = ""
        
        ' تمرکز روی نام کاربری برای ورود مجدد
        txtUserName.SetFocus
        
        ' آزادسازی شیء کاربر
        Set gUser = Nothing
    End If
    
    Exit Sub
    
ErrorHandler:
    ShowErrorMessage "خطای سیستمی در زمان ورود: " & Err.Description
    gLogger.LogError "frmLogin.cmdLogin_Click", Err.Number, Err.Description
End Sub

' -------------------------------------------
' رویداد کلیک دکمه انصراف
' -------------------------------------------
Private Sub cmdCancel_Click()
    ' خروج از برنامه
    Application.Quit acQuitSaveNone
End Sub

' -------------------------------------------
' رویداد فشردن Enter در فیلد نام کاربری
' -------------------------------------------
Private Sub txtUserName_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        txtPassword.SetFocus
    End If
End Sub

' -------------------------------------------
' نمایش پیام خطا به کاربر
' -------------------------------------------
Private Sub ShowErrorMessage(ByVal msgText As String)
    lblMessage.Caption = "⚠ " & msgText
    lblMessage.Visible = True
    lblMessage.ForeColor = RGB(220, 53, 69)  ' قرمز
End Sub

' -------------------------------------------
' دریافت نسخه برنامه از فایل Version.txt
' -------------------------------------------
Private Function GetAppVersion() As String
On Error GoTo ErrorHandler
    
    Dim fso As Object
    Dim ts As Object
    Dim filePath As String
    Dim versionStr As String
    
    ' مسیر فایل نسخه — کنار فایل جاری دیتابیس
    filePath = CurrentProject.Path & "\Version.txt"
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' بررسی وجود فایل
    If Not fso.FileExists(filePath) Then
        GetAppVersion = "نامشخص"
        Exit Function
    End If
    
    ' خواندن محتوای فایل
    Set ts = fso.OpenTextFile(filePath, 1)  ' ForReading
    If Not ts.AtEndOfStream Then
        versionStr = ts.ReadAll
        ' حذف فاصله‌ها و خطوط اضافی
        versionStr = Trim(Replace(versionStr, vbCrLf, ""))
        versionStr = Trim(Replace(versionStr, vbLf, ""))
    End If
    ts.Close
    
    GetAppVersion = versionStr
    
    Exit Function
    
ErrorHandler:
    GetAppVersion = "نامشخص"
    
    ' آزادسازی اشیاء
    If Not ts Is Nothing Then
        On Error Resume Next
        ts.Close
    End If
    Set ts = Nothing
    Set fso = Nothing
End Function
```

---

## نکات پیاده‌سازی

1. **ترتیب Tab Order:** `txtUserName` → `txtPassword` → `cmdLogin` → `cmdCancel`
2. **دکمه پیش‌فرض:** `cmdLogin` دارای `Default=Yes` — فشردن Enter باعث ورود می‌شود
3. **دکمه لغو:** `cmdCancel` دارای `Cancel=Yes` — فشردن Escape باعث خروج می‌شود
4. **امنیت:** فیلد رمز عبور با `Input Mask=Password` نمایش داده نمی‌شود
5. **نگهداری:** در حالت نگهداری، فرم اصلاً باز نمی‌شود و برنامه بسته می‌شود
6. **لاگ‌گذاری:** تمام تلاش‌های ورود (موفق و ناموفق) ثبت می‌شوند
7. **فایل Version.txt:** باید در کنار فایل دیتابیس اصلی قرار داشته باشد
