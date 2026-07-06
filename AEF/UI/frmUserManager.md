# frmUserManager — مدیریت کاربران

فرم مدیریت کاربران برای مدیران (`Admin`/`Manager`). شامل لیست کاربران در سمت چپ و جزئیات/ویرایش در سمت راست. امکان افزودن، ویرایش، فعال/غیرفعال، ریست رمز و باز کردن قفل حساب.

---

## ۱. خواص فرم (Form Properties)

| Property | Value | توضیح |
|---|---|---|
| Name | frmUserManager | |
| Caption | مدیریت کاربران | |
| Default View | Single Form | |
| PopUp | Yes | |
| Modal | Yes | مودال — تمرکز کاربر روی این فرم |
| Auto Center | Yes | |
| Border Style | Dialog | |
| Scroll Bars | Neither | |
| Record Selectors | No | |
| Navigation Buttons | No | |
| Width | 20 cm | |
| Detail Height | 12 cm | |

> **دسترسی:** نقش `Admin` یا `Manager`. فقط `PrimaryAdmin` می‌تواند `chkIsPrimaryAdmin` را تغییر دهد.

---

## ۲. طراحی بصری (ASCII Layout)

```
┌──────────────────────────────────────────────────────────────────┐
│  مدیریت کاربران                                                  │  ← lblFormTitle
├────────────────────────────────┬─────────────────────────────────┤
│  لیست کاربران:                 │  جزئیات کاربر:                  │
│  lblUsersTitle                 │  lblDetailsTitle                │
│                                │                                 │
│  ┌──────────────────────────┐  │  نام کاربری: [_________]        │  ← txtUserName
│  │ admin    - مدیر          │  │                                 │
│  │ sammad   - اپراتور        │  │  نام کامل:  [_______________]  │  ← txtFullName
│  │ reza     - اپراتور        │  │                                 │
│  │ ali      - اپراتور (قفل)  │  │  نقش:      [اپراتور     ▼]     │  ← cboRole
│  │ maryam   - اپراتور        │  │                                 │
│  │                          │  │  فعال:      [✓]                 │  ← chkIsActive
│  │                          │  │                                 │
│  │                          │  │  ادمین اصلی: [ ]                │  ← chkIsPrimaryAdmin
│  └──────────────────────────┘  │                                 │
│   lstUsers                     │  ┌──────────┐  ┌──────────┐     │
│                                │  │ افزودن   │  │  ذخیره   │     │  ← cmdAddNew, cmdSave
│  [🔄 به‌روزرسانی] cmdRefresh    │  └──────────┘  └──────────┘     │
│                                │                                 │
│                                │  ┌──────────────┐               │
│                                │  │ ریست رمز عبور│               │  ← cmdResetPassword
│                                │  └──────────────┘               │
│                                │                                 │
│                                │  ┌──────────────┐               │
│                                │  │ باز کردن قفل │               │  ← cmdUnlock
│                                │  └──────────────┘               │
│                                │                                 │
│                                │  ┌──────────────────────┐       │
│                                │  │ فعال/غیرفعال کردن    │       │  ← cmdToggleActive
│                                │  └──────────────────────┘       │
└────────────────────────────────┴─────────────────────────────────┘
```

**رنگ‌بندی:**
- پس‌زمینه: سفید
- `lblFormTitle`, `lblUsersTitle`, `lblDetailsTitle`: آبی تیره `RGB(33, 64, 95)`, Bold
- `cmdSave`: سبز `RGB(40, 167, 69)`, متن سفید
- `cmdAddNew`: آبی `RGB(0, 123, 255)`, متن سفید
- `cmdResetPassword`: نارنجی `RGB(253, 126, 20)`, متن سفید
- `cmdUnlock`: زرد `RGB(255, 193, 7)`
- `cmdToggleActive`: خاکستری `RGB(108, 117, 125)`
- کاربر قفل‌شده در لیست: نمایش با رنگ قرمز

---

## ۳. لیست کنترل‌ها و خواص

| Control | Type | Properties | توضیح |
|---|---|---|---|
| lblFormTitle | Label | Caption="مدیریت کاربران", Font Bold=Yes, Font Size=14 | عنوان |
| lblUsersTitle | Label | Caption="لیست کاربران:" | سرتیتر پنل چپ |
| lblDetailsTitle | Label | Caption="جزئیات کاربر:" | سرتیتر پنل راست |
| lstUsers | ListBox | RowSourceType=Value List, Column Count=2, Column Widths="3cm;4cm", Name=lstUsers | لیست کاربران |
| cmdRefresh | CommandButton | Caption="🔄 به‌روزرسانی" | تازه‌سازی لیست |
| lblUserName | Label | Caption="نام کاربری:" | برچسب |
| txtUserName | TextBox | Name=txtUserName | نام کاربری |
| lblFullName | Label | Caption="نام کامل:" | برچسب |
| txtFullName | TextBox | Name=txtFullName | نام کامل |
| lblRole | Label | Caption="نقش:" | برچسب |
| cboRole | ComboBox | RowSource=SELECT RoleID, RoleName FROM tblRoles, Column Count=2, Bound Column=1, Name=cboRole | انتخاب نقش |
| lblIsActive | Label | Caption="فعال:" | برچسب |
| chkIsActive | CheckBox | Name=chkIsActive, Default Value=True | وضعیت فعال |
| lblIsPrimaryAdmin | Label | Caption="ادمین اصلی:" | برچسب |
| chkIsPrimaryAdmin | CheckBox | Name=chkIsPrimaryAdmin | ادمین اصلی |
| cmdAddNew | CommandButton | Caption="افزودن", Name=cmdAddNew | افزودن کاربر جدید |
| cmdSave | CommandButton | Caption="ذخیره", Name=cmdSave | ذخیره تغییرات |
| cmdResetPassword | CommandButton | Caption="ریست رمز عبور", Name=cmdResetPassword | ریست پسورد |
| cmdUnlock | CommandButton | Caption="باز کردن قفل", Name=cmdUnlock | باز کردن قفل حساب |
| cmdToggleActive | CommandButton | Caption="فعال/غیرفعال کردن", Name=cmdToggleActive | فعال/غیرفعال |

---

## ۴. کد کامل VBA پشت فرم

```vb
Option Compare Database
Option Explicit

' ============================================
' frmUserManager - کد پشت فرم
' مدیریت کاربران (مدیر/اپراتور)
' ============================================

' شناسه کاربر در حال ویرایش (0 = حالت افزودن)
Private mSelectedUserId As Long
Private mIsDirty As Boolean

Private Sub Form_Load()
    ' بررسی دسترسی
    If Not gUser.IsInRole("Admin") And Not gUser.IsInRole("Manager") Then
        MsgBox "شما دسترسی به مدیریت کاربران ندارید.", vbExclamation, "ممنوع"
        DoCmd.Close acForm, Me.Name
        Exit Sub
    End If
    
    ' فقط PrimaryAdmin می‌تواند chkIsPrimaryAdmin را تغییر دهد
    chkIsPrimaryAdmin.Enabled = gUser.IsPrimaryAdmin
    
    ' مقداردهی اولیه
    mSelectedUserId = 0
    ClearDetailFields
    
    ' پر کردن لیست کاربران
    PopulateUserList
    
    ' انتخاب اولین کاربر در صورت وجود
    If lstUsers.ListCount > 0 Then
        lstUsers.ListIndex = 0
    End If
End Sub

' --------------------------------------------
' پر کردن لیست کاربران (Value Lists)
' --------------------------------------------
Private Sub PopulateUserList()
    Dim rs As Object
    Set rs = gUser.ListUsers()  ' بازگشت Recordset: UserID, UserName, RoleName, IsActive
    
    Dim items As String
    items = ""
    
    Do While Not rs.EOF
        Dim display As String
        display = rs!UserName.Value & " - " & rs!RoleName.Value
        If Not CBool(rs!IsActive.Value) Then
            display = display & " (غیرفعال)"
        End If
        
        ' کاربر قفل شده با علامت
        If gUser.IsAccountLocked(CLng(rs!UserID.Value)) Then
            display = display & " 🔒"
        End If
        
        If Len(items) > 0 Then items = items & ";"
        items = items & rs!UserID.Value & ";" & display
        
        rs.MoveNext
    Loop
    
    lstUsers.RowSource = items
    lstUsers.Requery
    
    Set rs = Nothing
End Sub

' --------------------------------------------
' کلیک روی کاربر در لیست → بارگذاری جزئیات
' --------------------------------------------
Private Sub lstUsers_Click()
    If IsNull(lstUsers.Value) Then Exit Sub
    
    ' اگر تغییرات ذخیره نشده، هشدار بده
    If mIsDirty Then
        If MsgBox("تغییرات ذخیره نشده. ادامه می‌دهید؟", _
                  vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If
    
    mSelectedUserId = CLng(lstUsers.Value)
    LoadUserDetails mSelectedUserId
    mIsDirty = False
End Sub

' --------------------------------------------
' بارگذاری جزئیات کاربر در فیلدها
' --------------------------------------------
Private Sub LoadUserDetails(ByVal userId As Long)
    Dim u As Object  ' یا کلاس User
    Set u = gUser.GetUserById(userId)
    
    If u Is Nothing Then
        MsgBox "کاربر یافت نشد.", vbExclamation
        ClearDetailFields
        Exit Sub
    End If
    
    txtUserName.Value = u.UserName
    txtFullName.Value = u.FullName
    cboRole.Value = u.RoleID
    chkIsActive.Value = u.IsActive
    chkIsPrimaryAdmin.Value = u.IsPrimaryAdmin
    
    ' وضعیت دکمه‌ها
    cmdResetPassword.Enabled = True
    cmdUnlock.Enabled = gUser.IsAccountLocked(userId)
    cmdToggleActive.Enabled = True
    
    ' جلوگیری از غیرفعال کردن خود ادمین اصلی
    If u.IsPrimaryAdmin And userId = gUser.UserID Then
        chkIsActive.Enabled = False
        chkIsPrimaryAdmin.Enabled = False
    Else
        chkIsActive.Enabled = True
    End If
End Sub

' --------------------------------------------
' پاک کردن فیلدهای جزئیات (حالت افزودن)
' --------------------------------------------
Private Sub ClearDetailFields()
    txtUserName.Value = Null
    txtFullName.Value = Null
    cboRole.Value = Null
    chkIsActive.Value = True
    chkIsPrimaryAdmin.Value = False
    
    cmdResetPassword.Enabled = False
    cmdUnlock.Enabled = False
    cmdToggleActive.Enabled = False
End Sub

' --------------------------------------------
' دکمه افزودن کاربر جدید
' --------------------------------------------
Private Sub cmdAddNew_Click()
    mSelectedUserId = 0
    ClearDetailFields
    txtUserName.SetFocus
    mIsDirty = False
    lblDetailsTitle.Caption = "جزئیات کاربر: (کاربر جدید)"
End Sub

' --------------------------------------------
' دکمه ذخیره (افزودن یا ویرایش)
' --------------------------------------------
Private Sub cmdSave_Click()
    ' اعتبارسنجی
    If IsNull(txtUserName.Value) Or Len(Trim(txtUserName.Value)) = 0 Then
        MsgBox "نام کاربری را وارد کنید.", vbExclamation
        txtUserName.SetFocus
        Exit Sub
    End If
    
    If IsNull(txtFullName.Value) Or Len(Trim(txtFullName.Value)) = 0 Then
        MsgBox "نام کامل را وارد کنید.", vbExclamation
        txtFullName.SetFocus
        Exit Sub
    End If
    
    If IsNull(cboRole.Value) Then
        MsgBox "نقش را انتخاب کنید.", vbExclamation
        cboRole.SetFocus
        Exit Sub
    End If
    
    On Error GoTo SaveError
    
    Dim userId As Long
    
    If mSelectedUserId = 0 Then
        ' حالت افزودن — نیاز به رمز اولیه
        Dim pwd As String
        pwd = InputBox("رمز عبور اولیه را وارد کنید (حداقل ۶ کاراکتر):", "رمز عبور")
        If Len(pwd) < 6 Then
            MsgBox "رمز عبور باید حداقل ۶ کاراکتر باشد.", vbExclamation
            Exit Sub
        End If
        
        ' بررسی یکتا بودن نام کاربری
        If gUser.UserNameExists(CStr(txtUserName.Value)) Then
            MsgBox "این نام کاربری قبلاً استفاده شده.", vbExclamation
            txtUserName.SetFocus
            Exit Sub
        End If
        
        userId = gUser.CreateUser( _
            userName:=CStr(txtUserName.Value), _
            fullName:=CStr(txtFullName.Value), _
            roleId:=CLng(cboRole.Value), _
            password:=pwd, _
            isActive:=CBool(chkIsActive.Value), _
            isPrimaryAdmin:=CBool(chkIsPrimaryAdmin.Value))
        
        gLogger.LogActivity "UserManager", "CreateUser", _
            "ایجاد کاربر " & txtUserName.Value & " توسط " & gUser.UserName
        
        MsgBox "کاربر با موفقیت ایجاد شد.", vbInformation, "موفق"
    Else
        ' حالت ویرایش
        gUser.UpdateUser _
            userId:=mSelectedUserId, _
            userName:=CStr(txtUserName.Value), _
            fullName:=CStr(txtFullName.Value), _
            roleId:=CLng(cboRole.Value), _
            isActive:=CBool(chkIsActive.Value), _
            isPrimaryAdmin:=CBool(chkIsPrimaryAdmin.Value)
        
        gLogger.LogActivity "UserManager", "UpdateUser", _
            "ویرایش کاربر ID=" & mSelectedUserId & " توسط " & gUser.UserName
        
        MsgBox "تغییرات ذخیره شد.", vbInformation, "موفق"
    End If
    
    ' تازه‌سازی لیست
    PopulateUserList
    mIsDirty = False
    Exit Sub

SaveError:
    MsgBox "خطا در ذخیره:" & vbCrLf & Err.Description, vbCritical, "خطا"
    gLogger.LogError "UserManager", "SaveFailed", Err.Description
End Sub

' --------------------------------------------
' دکمه ریست رمز عبور
' --------------------------------------------
Private Sub cmdResetPassword_Click()
    If mSelectedUserId = 0 Then Exit Sub
    
    Dim newPwd As String
    newPwd = InputBox("رمز عبور جدید را وارد کنید (حداقل ۶ کاراکتر):", "ریست رمز")
    If StrPtr(newPwd) = 0 Then Exit Sub  ' لغو
    
    If Len(newPwd) < 6 Then
        MsgBox "رمز عبور باید حداقل ۶ کاراکتر باشد.", vbExclamation
        Exit Sub
    End If
    
    If MsgBox("رمز عبور این کاربر تغییر کند؟", vbYesNo + vbQuestion) = vbNo Then
        Exit Sub
    End If
    
    On Error GoTo PwdError
    
    gUser.ChangePassword mSelectedUserId, newPwd
    
    ' باز کردن قفل در صورت قفل بودن
    If gUser.IsAccountLocked(mSelectedUserId) Then
        gUser.UnlockAccount mSelectedUserId
    End If
    
    gLogger.LogActivity "UserManager", "ResetPassword", _
        "ریست رمز کاربر ID=" & mSelectedUserId & " توسط " & gUser.UserName
    
    MsgBox "رمز عبور با موفقیت تغییر کرد.", vbInformation, "موفق"
    PopulateUserList
    Exit Sub

PwdError:
    MsgBox "خطا در ریست رمز:" & vbCrLf & Err.Description, vbCritical, "خطا"
End Sub

' --------------------------------------------
' دکمه باز کردن قفل حساب
' --------------------------------------------
Private Sub cmdUnlock_Click()
    If mSelectedUserId = 0 Then Exit Sub
    
    If Not gUser.IsAccountLocked(mSelectedUserId) Then
        MsgBox "این حساب قفل نیست.", vbInformation
        Exit Sub
    End If
    
    If MsgBox("قفل این حساب باز شود؟", vbYesNo + vbQuestion) = vbNo Then
        Exit Sub
    End If
    
    On Error GoTo UnlockError
    
    gUser.UnlockAccount mSelectedUserId
    
    gLogger.LogActivity "UserManager", "UnlockAccount", _
        "باز کردن قفل کاربر ID=" & mSelectedUserId & " توسط " & gUser.UserName
    
    MsgBox "قفل حساب باز شد.", vbInformation, "موفق"
    
    cmdUnlock.Enabled = False
    PopulateUserList
    Exit Sub

UnlockError:
    MsgBox "خطا در باز کردن قفل:" & vbCrLf & Err.Description, vbCritical, "خطا"
End Sub

' --------------------------------------------
' دکمه فعال/غیرفعال کردن سریع
' --------------------------------------------
Private Sub cmdToggleActive_Click()
    If mSelectedUserId = 0 Then Exit Sub
    
    ' جلوگیری از غیرفعال کردن خود
    If mSelectedUserId = gUser.UserID Then
        MsgBox "شما نمی‌توانید حساب خودتان را غیرفعال کنید.", vbExclamation
        Exit Sub
    End If
    
    Dim newState As Boolean
    newState = Not CBool(chkIsActive.Value)
    
    Dim verb As String
    If newState Then verb = "فعال" Else verb = "غیرفعال"
    
    If MsgBox("این حساب " & verb & " شود؟", vbYesNo + vbQuestion) = vbNo Then
        Exit Sub
    End If
    
    On Error GoTo ToggleError
    
    gUser.SetActive mSelectedUserId, newState
    chkIsActive.Value = newState
    
    gLogger.LogActivity "UserManager", "ToggleActive", _
        "تغییر وضعیت کاربر ID=" & mSelectedUserId & " به " & verb
    
    MsgBox "حساب " & verb & " شد.", vbInformation, "موفق"
    PopulateUserList
    Exit Sub

ToggleError:
    MsgBox "خطا:" & vbCrLf & Err.Description, vbCritical, "خطا"
End Sub

' --------------------------------------------
' دکمه به‌روزرسانی لیست
' --------------------------------------------
Private Sub cmdRefresh_Click()
    PopulateUserList
End Sub

' --------------------------------------------
' علامت‌گذاری تغییرات (Dirty)
' --------------------------------------------
Private Sub Field_Change()
    mIsDirty = True
End Sub

Private Sub txtUserName_Change(): Field_Change: End Sub
Private Sub txtFullName_Change(): Field_Change: End Sub
Private Sub cboRole_Change():   Field_Change: End Sub
Private Sub chkIsActive_Click(): Field_Change: End Sub
Private Sub chkIsPrimaryAdmin_Click(): Field_Change: End Sub

Private Sub Form_Close(Cancel As Integer)
    ' هشدار در صورت تغییر ذخیره نشده
    If mIsDirty Then
        If MsgBox("تغییرات ذخیره نشده. بسته شود؟", _
                  vbYesNo + vbQuestion) = vbNo Then
            Cancel = True
        End If
    End If
End Sub
```

---

## ۵. نکات پیاده‌سازی

- **کنترل دسترسی**: در `Form_Load` نقش کاربر بررسی می‌شود؛ فقط `Admin` یا `Manager`.
- **chkIsPrimaryAdmin**: فقط `PrimaryAdmin` فعلی می‌تواند آن را تغییر دهد (در `Form_Load` غیرفعال می‌شود برای بقیه).
- **جلوگیری از خود-غیرفعال‌سازی**: در `cmdToggleActive_Click` و `LoadUserDetails` بررسی می‌شود که کاربر حساب خودش را غیرفعال یا سلب ادمین‌اصلی نکند.
- **Dirty Tracking**: با روال‌های `_Change` و `_Click` پرچم `mIsDirty` تنظیم می‌شود و هنگام تعویض کاربر یا بستن فرم، هشدار داده می‌شود.
- **تأیید رمز در افزودن**: در حالت افزودن کاربر، رمز اولیه با `InputBox` پرسیده می‌شود (حداقل ۶ کاراکتر).
- **ریست رمز + آنلاک**: در `cmdResetPassword_Click` اگر حساب قفل باشد، به‌طور خودکار هم آنلاک می‌شود.
- **Value List برای lstUsers**: قالب `UserID;Display;UserID;Display;...`. Bound Column=1، پس `lstUsers.Value` برابر `UserID` انتخاب‌شده است.
- **cboRole**: با کوئری `SELECT RoleID, RoleName FROM tblRoles` پر می‌شود (می‌تواند در زمان طراحی RowSource تنظیم شود).
- **نمایش کاربر قفل‌شده**: در `PopulateUserList`، اگر `IsAccountLocked` مقدار True برگرداند، علامت 🔒 به نمایش اضافه می‌شود.
- **لاگ‌گیری**: هر چهار عملیات مهم (افزودن، ویرایش، ریست رمز، آنلاک) لاگ می‌شوند با `gLogger.LogActivity`.
- **توابع gUser استفاده‌شده**: `ListUsers`, `GetUserById`, `CreateUser`, `UpdateUser`, `ChangePassword`, `UnlockAccount`, `SetActive`, `UserNameExists`, `IsAccountLocked`, `IsInRole`, `IsPrimaryAdmin`, `UserID`, `UserName`.
