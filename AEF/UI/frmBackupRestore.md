# frmBackupRestore — بکاپ و بازگردانی

فرم مدیریت بکاپ/ریستور، فقط برای مدیران. شامل دو صفحه: بکاپ فوری و لیست بکاپ‌های موجود. از `modMaintenanceMode` برای قفل کردن برنامه حین عملیات استفاده می‌کند.

---

## ۱. خواص فرم (Form Properties)

| Property | Value | توضیح |
|---|---|---|
| Name | frmBackupRestore | |
| Caption | بکاپ و بازگردانی | |
| Default View | Single Form | |
| PopUp | Yes | |
| Modal | Yes | مودال — جلوگیری از تعامل با سایر فرم‌ها حین بکاپ |
| Auto Center | Yes | |
| Border Style | Dialog | |
| Scroll Bars | Neither | |
| Record Selectors | No | |
| Navigation Buttons | No | |
| Width | 16 cm | |
| Detail Height | 12 cm | |

> **دسترسی:** این فرم فقط برای نقش مدیر (`Admin`) یا `PrimaryAdmin` قابل دسترسی است. در `Form_Load` بررسی شود.

---

## ۲. طراحی بصری (ASCII Layout)

```
┌──────────────────────────────────────────────────────────────┐
│  بکاپ و بازگردانی                                            │  ← lblFormTitle
├──────────────────────────────────────────────────────────────┤
│  [ بکاپ فوری ]  [ بکاپ‌های موجود ]                            │  ← TabControl (tabBackupRestore)
├──────────────────────────────────────────────────────────────┤
│                                                              │
│  Page 1 (بکاپ فوری):                                         │
│                                                              │
│  آخرین بکاپ: 1405/04/13 09:30 (۲ ساعت پیش)                   │  ← lblLastBackup
│                                                              │
│                         ┌────────────────┐                   │
│                         │   بکاپ فوری    │                   │  ← cmdBackupNow
│                         └────────────────┘                   │
│                                                              │
│  وضعیت: عملیات با موفقیت انجام شد.                            │  ← lblStatus
│                                                              │
├──────────────────────────────────────────────────────────────┤
│                                                              │
│  Page 2 (بکاپ‌های موجود):                                    │
│                                                              │
│  نوع بکاپ: [System ▼]                                        │  ← cboBackupKind
│                                                              │
│  ┌────────────────────────────────────────────────────────┐ │
│  │ AEF_Backend_System_1405-04-13.accdb                   │ │
│  │ AEF_Backend_System_1405-04-12.accdb                   │ │  ← lstBackups
│  │ AEF_Backend_System_1405-04-11.accdb                   │ │
│  │ AEF_Backend_System_1405-04-10.accdb                   │ │
│  └────────────────────────────────────────────────────────┘ │
│                                                              │
│                         ┌────────────────┐                   │
│                         │   بازگردانی    │                   │  ← cmdRestore
│                         └────────────────┘                   │
│                                                              │
└──────────────────────────────────────────────────────────────┘
```

**رنگ‌بندی:**
- پس‌زمینه: سفید
- `lblFormTitle`: آبی تیره `RGB(33, 64, 95)`, Font Size=14, Bold
- `cmdBackupNow`: سبز `RGB(40, 167, 69)`, متن سفید
- `cmdRestore`: نارنجی `RGB(253, 126, 20)`, متن سفید
- `lblStatus`: متغیر (سبز برای موفقیت، قرمز برای خطا)
- زبانه فعال TabControl: آبی روشن

---

## ۳. لیست کنترل‌ها و خواص

| Control | Type | Properties | توضیح |
|---|---|---|---|
| lblFormTitle | Label | Caption="بکاپ و بازگردانی", Font Bold=Yes, Font Size=14 | عنوان فرم |
| tabBackupRestore | TabControl | Name=tabBackupRestore, 2 Pages | ظرف دو زبانه |
| └ pagBackupNow | Page | Caption="بکاپ فوری" | زبانه ۱ |
| └ pagExistingBackups | Page | Caption="بکاپ‌های موجود" | زبانه ۲ |
| lblLastBackup | Label | Caption="آخرین بکاپ: —" | زمان آخرین بکاپ |
| cmdBackupNow | CommandButton | Caption="بکاپ فوری", Name=cmdBackupNow | دکمه بکاپ |
| lblStatus | Label | Caption="وضعیت: آماده", ForeColor=gray | پیام نتیجه عملیات |
| lblBackupKind | Label | Caption="نوع بکاپ:" | برچسب کمبوباکس |
| cboBackupKind | ComboBox | RowSourceType=Value List, RowSource="System;Data;Full" | انتخاب نوع بکاپ |
| lstBackups | ListBox | RowSourceType=Value List, Column Count=1 | لیست فایل‌های بکاپ |
| cmdRestore | CommandButton | Caption="بازگردانی", Name=cmdRestore | دکمه ریستور |

---

## ۴. کد کامل VBA پشت فرم

```vb
Option Compare Database
Option Explicit

' ============================================
' frmBackupRestore - کد پشت فرم
' بکاپ و بازگردانی (فقط مدیر)
' ============================================

Private Sub Form_Load()
    ' بررسی دسترسی
    If Not gUser.IsInRole("Admin") And Not gUser.IsPrimaryAdmin Then
        MsgBox "شما دسترسی به این بخش ندارید.", vbExclamation, "ممنوع"
        DoCmd.Close acForm, Me.Name
        Exit Sub
    End If
    
    ' نمایش آخرین بکاپ
    ShowLastBackup
    
    ' مقداردهی اولیه کمبوباکس
    cboBackupKind.Value = "System"
    
    ' تازه‌سازی لیست بکاپ‌ها
    RefreshBackupList
    
    lblStatus.Caption = "وضعیت: آماده"
    lblStatus.ForeColor = RGB(108, 117, 125)  ' خاکستری
End Sub

' --------------------------------------------
' نمایش زمان آخرین بکاپ به همراه نسبت زمانی
' --------------------------------------------
Private Sub ShowLastBackup()
    Dim lastTime As Variant
    lastTime = modBackup.GetLastBackupTime("System")
    
    If IsNull(lastTime) Then
        lblLastBackup.Caption = "آخرین بکاپ: هنوز بکاپی گرفته نشده"
    Else
        Dim ago As String
        ago = modPersianDate.RelativeShamsi(lastTime)
        lblLastBackup.Caption = "آخرین بکاپ: " & _
            modPersianDate.ToShamsiShort(lastTime) & " " & _
            Format(lastTime, "hh:nn") & " (" & ago & ")"
    End If
End Sub

' --------------------------------------------
' تازه‌سازی لیست بکاپ‌های موجود
' --------------------------------------------
Private Sub RefreshBackupList()
    Dim kind As String
    kind = Nz(cboBackupKind.Value, "System")
    
    Dim files As Collection
    Set files = modBackup.ListBackups(kind)
    
    Dim items As String
    Dim f As Variant
    For Each f In files
        items = items & ";" & f
    Next f
    
    If Len(items) > 0 Then
        items = Mid(items, 2)  ' حذف اولین ;
    End If
    
    lstBackups.RowSource = items
    
    If files.Count = 0 Then
        lblStatus.Caption = "وضعیت: هیچ بکاپی از نوع " & kind & " یافت نشد"
        lblStatus.ForeColor = RGB(108, 117, 125)
        cmdRestore.Enabled = False
    Else
        lstBackups.ListIndex = 0
        cmdRestore.Enabled = True
    End If
End Sub

' --------------------------------------------
' تغییر انتخاب نوع بکاپ
' --------------------------------------------
Private Sub cboBackupKind_Change()
    RefreshBackupList
End Sub

' --------------------------------------------
' دکمه بکاپ فوری
' --------------------------------------------
Private Sub cmdBackupNow_Click()
    ' تأیید کاربر
    If MsgBox("آیا از گرفتن بکاپ فوری مطمئن هستید؟" & vbCrLf & vbCrLf & _
              "برنامه به طور موقت در حالت تعمیر قرار می‌گیرد.", _
              vbYesNo + vbQuestion, "تأیید بکاپ") = vbNo Then
        Exit Sub
    End If
    
    Screen.MousePointer = 11  ' hourglass
    lblStatus.Caption = "وضعیت: در حال آماده‌سازی بکاپ..."
    lblStatus.ForeColor = RGB(108, 117, 125)
    cmdBackupNow.Enabled = False
    DoEvents
    
    Dim success As Boolean
    success = False
    
    On Error GoTo BackupError
    
    ' ۱) ورود به حالت تعمیر
    modMaintenanceMode.EnterMaintenanceMode "Backup", _
        "بکاپ فوری توسط " & gUser.UserName
    
    ' ۲) انتظار کوتاه برای اتمام سشن‌های فعال
    modMaintenanceMode.WaitForActiveSessions 30  ' حداکثر ۳۰ ثانیه
    
    ' ۳) گرفتن بکاپ
    Dim backupFile As String
    backupFile = modBackup.BackupNow("System")
    
    ' ۴) خروج از حالت تعمیر
    modMaintenanceMode.ExitMaintenanceMode
    
    success = True
    GoTo BackupDone

BackupError:
    ' در صورت خطا حتماً از حالت تعمیر خارج شو
    On Error Resume Next
    modMaintenanceMode.ExitMaintenanceMode
    On Error GoTo 0
    
    lblStatus.Caption = "وضعیت: خطا — " & Err.Description
    lblStatus.ForeColor = RGB(220, 53, 69)  ' قرمز
    gLogger.LogError "Backup", "BackupNowFailed", Err.Description
    
    Screen.MousePointer = 0
    cmdBackupNow.Enabled = True
    Exit Sub

BackupDone:
    Screen.MousePointer = 0
    cmdBackupNow.Enabled = True
    
    If success Then
        lblStatus.Caption = "وضعیت: بکاپ با موفقیت گرفته شد → " & backupFile
        lblStatus.ForeColor = RGB(40, 167, 69)  ' سبز
        gLogger.LogActivity "Backup", "BackupSuccess", backupFile
        
        ' به‌روزرسانی نمایش‌ها
        ShowLastBackup
        RefreshBackupList
        
        MsgBox "بکاپ با موفقیت گرفته شد:" & vbCrLf & backupFile, _
               vbInformation, "موفق"
    End If
End Sub

' --------------------------------------------
' دکمه بازگردانی
' --------------------------------------------
Private Sub cmdRestore_Click()
    If IsNull(lstBackups.Value) Or Len(lstBackups.Value) = 0 Then
        MsgBox "لطفاً یک بکاپ را انتخاب کنید.", vbExclamation
        Exit Sub
    End If
    
    Dim selectedBackup As String
    selectedBackup = CStr(lstBackups.Value)
    
    ' تأیید اول
    Dim msg1 As String
    msg1 = "آیا از بازگردانی این بکاپ مطمئن هستید؟" & vbCrLf & vbCrLf & _
           "فایل: " & selectedBackup & vbCrLf & vbCrLf & _
           "⚠ تمام تغییرات از زمان این بکاپ تا کنون از بین خواهد رفت!" & vbCrLf & _
           "⚠ همه کاربران از برنامه خارج می‌شوند."
    
    If MsgBox(msg1, vbYesNo + vbExclamation, "تأیید اول") = vbNo Then
        Exit Sub
    End If
    
    ' تأیید دوم (تایپ کلمه)
    Dim confirm As String
    confirm = InputBox("برای تأیید نهایی، عبارت «RESTORE» را تایپ کنید:", "تأیید نهایی")
    If StrComp(confirm, "RESTORE", vbTextCompare) <> 0 Then
        MsgBox "عملیات لغو شد.", vbInformation
        Exit Sub
    End If
    
    ' اجرای ریستور
    Screen.MousePointer = 11
    lblStatus.Caption = "وضعیت: در حال بازگردانی..."
    cmdRestore.Enabled = False
    DoEvents
    
    On Error GoTo RestoreError
    
    modMaintenanceMode.EnterMaintenanceMode "Restore", _
        "بازگردانی توسط " & gUser.UserName
    modMaintenanceMode.WaitForActiveSessions 60  ' حداکثر ۶۰ ثانیه
    
    modBackup.RestoreBackup selectedBackup
    
    ' پس از ریستور معمولاً برنامه باید ری‌استارت شود
    modMaintenanceMode.ExitMaintenanceMode
    
    Screen.MousePointer = 0
    lblStatus.Caption = "وضعیت: بازگردانی انجام شد. برنامه باید ری‌استارت شود."
    lblStatus.ForeColor = RGB(40, 167, 69)
    gLogger.LogError "Backup", "RestoreDone", selectedBackup
    
    MsgBox "بازگردانی با موفقیت انجام شد." & vbCrLf & vbCrLf & _
           "برنامه باید بسته و مجدداً باز شود.", vbInformation, "موفق"
    
    DoCmd.Quit acQuitSaveNone
    Exit Sub

RestoreError:
    On Error Resume Next
    modMaintenanceMode.ExitMaintenanceMode
    On Error GoTo 0
    
    Screen.MousePointer = 0
    cmdRestore.Enabled = True
    lblStatus.Caption = "وضعیت: خطا در بازگردانی — " & Err.Description
    lblStatus.ForeColor = RGB(220, 53, 69)
    gLogger.LogError "Backup", "RestoreFailed", Err.Description
    
    MsgBox "خطا در بازگردانی:" & vbCrLf & Err.Description, vbCritical, "خطا"
End Sub

Private Sub Form_Close()
    ' اطمینان از خروج از حالت تعمیر در صورت بسته شدن ناگهانی
    On Error Resume Next
    modMaintenanceMode.ExitMaintenanceMode
End Sub
```

---

## ۵. نکات پیاده‌سازی

- **کنترل دسترسی**: در `Form_Load` نقش کاربر بررسی می‌شود؛ فقط `Admin` یا `PrimaryAdmin` دسترسی دارند.
- **دو مرحله‌ای تأیید ریستور**: ابتدا `MsgBox` تأیید، سپس `InputBox` برای تایپ دقیق کلمه `RESTORE`. این الگوی تأیید مضاعف برای عملیات تخریبی استاندارد است.
- **EnterMaintenanceMode / ExitMaintenanceMode**: قبل از بکاپ/ریستور وارد حالت تعمیر می‌شویم تا کاربران دیگر نتوانند داده را تغییر دهند. در هر مسیر خطا حتماً `ExitMaintenanceMode` فراخوانی می‌شود (با `On Error Resume Next`).
- **WaitForActiveSessions**: به سشن‌های فعال زمان می‌دهد تا منقضی شوند یا خارج شوند.
- **BackupNow/RestoreBackup**: متدهای `modBackup` هستند که فایل بکاپ را می‌سازند/بازمی‌گردانند و نام فایل را برمی‌گردانند.
- **بعد از Restore**: برنامه باید `Quit` شود چون اتصالات جاری به بک‌اند قدیمی است.
- **نام فایل بکاپ**: قالب `AEF_Backend_<Kind>_<YYYY-MM-DD>.accdb` که در `modBackup` ساخته می‌شود.
