Attribute VB_Name = "modRibbonCallbacks"
Option Compare Database
Option Explicit

' ============================================
' ماژول فراخوانی‌های Ribbon — کنترل نوار ابزار
' ============================================

' --- ارجاع ذخیره‌شده به رابط Ribbon ---
Private mRibbon As IRibbonUI

' ============================================
' Ribbon_OnLoad — ذخیره ارجاع Ribbon هنگام بارگذاری
' ============================================
Public Sub Ribbon_OnLoad(ByVal ribbon As IRibbonUI)
    On Error Resume Next
    Set mRibbon = ribbon
End Sub

' ============================================
' Ribbon_OpenDashboard — باز کردن داشبورد
' ============================================
Public Sub Ribbon_OpenDashboard(ByVal control As IRibbonControl)
    On Error Resume Next
    DoCmd.OpenForm "frmDashboard"
End Sub

' ============================================
' Ribbon_OpenUsers — باز کردن مدیریت کاربران (سطح ۷۵+)
' ============================================
Public Sub Ribbon_OpenUsers(ByVal control As IRibbonControl)
    modGlobals.TryOpenForm "frmUserManager", 75
End Sub

' ============================================
' Ribbon_OpenOnlineUsers — باز کردن لیست کاربران آنلاین (سطح ۷۵+)
' ============================================
Public Sub Ribbon_OpenOnlineUsers(ByVal control As IRibbonControl)
    modGlobals.TryOpenForm "frmOnlineUsersList", 75
End Sub

' ============================================
' Ribbon_OpenActivityLog — باز کردن گزارش فعالیت (سطح ۷۵+)
' ============================================
Public Sub Ribbon_OpenActivityLog(ByVal control As IRibbonControl)
    modGlobals.TryOpenForm "frmActivityLog", 75
End Sub

' ============================================
' Ribbon_OpenErrorLog — باز کردن گزارش خطاها (سطح ۱۰۰+)
' ============================================
Public Sub Ribbon_OpenErrorLog(ByVal control As IRibbonControl)
    modGlobals.TryOpenForm "frmErrorLog", 100
End Sub

' ============================================
' Ribbon_OpenRestore — باز کردن بازیابی پشتیبان (سطح ۱۰۰+)
' ============================================
Public Sub Ribbon_OpenRestore(ByVal control As IRibbonControl)
    modGlobals.TryOpenForm "frmBackupRestore", 100
End Sub

' ============================================
' Ribbon_CheckUpdate — بررسی دستی بروزرسانی (فقط ادمین)
' ============================================
Public Sub Ribbon_CheckUpdate(ByVal control As IRibbonControl)
    On Error GoTo ErrHandler
    
    ' بررسی سطح دسترسی ادمین
    If Not gPermission.HasMinimumLevel(100) Then
        MsgBox "این عملیات فقط برای مدیران سیستم مجاز است.", vbExclamation, "عدم دسترسی"
        Exit Sub
    End If
    
    ' بررسی بروزرسانی
    gAutoUpdate.CheckForUpdates
    
    MsgBox "بررسی بروزرسانی انجام شد.", vbInformation, "بررسی بروزرسانی"
    
ExitProc:
    Exit Sub
    
ErrHandler:
    MsgBox "خطا در بررسی بروزرسانی: " & Err.Description, vbCritical, "خطا"
End Sub

' ============================================
' Ribbon_BackupNow — پشتیبان‌گیری فوری (فقط ادمین)
' ============================================
Public Sub Ribbon_BackupNow(ByVal control As IRibbonControl)
    On Error GoTo ErrHandler
    
    ' بررسی سطح دسترسی ادمین
    If Not gPermission.HasMinimumLevel(100) Then
        MsgBox "این عملیات فقط برای مدیران سیستم مجاز است.", vbExclamation, "عدم دسترسی"
        Exit Sub
    End If
    
    ' ورود به حالت نگهداری
    modMaintenanceMode.EnterMaintenanceMode

    ' انجام پشتیبان‌گیری
    gBackup.BackupNow

    ' خروج از حالت نگهداری
    modMaintenanceMode.ExitMaintenanceMode
    
    MsgBox "پشتیبان‌گیری با موفقیت انجام شد.", vbInformation, "پشتیبان‌گیری"
    
ExitProc:
    On Error Resume Next
    modMaintenanceMode.ExitMaintenanceMode
    Exit Sub
    
ErrHandler:
    MsgBox "خطا در پشتیبان‌گیری: " & Err.Description, vbCritical, "خطا"
    Resume ExitProc
End Sub

' ============================================
' Ribbon_Logout — خروج از سیستم
' ============================================
Public Sub Ribbon_Logout(ByVal control As IRibbonControl)
    On Error GoTo ErrHandler
    
    Dim result As VbMsgBoxResult
    
    result = MsgBox("آیا مطمئن هستید که می‌خواهید از سیستم خارج شوید؟", _
        vbQuestion + vbYesNo, "خروج")
    
    If result = vbYes Then
        ' پایان نشست و ثبت خروج
        modGlobals.Application_Shutdown
        ' بستن برنامه
        Application.Quit acQuitSaveNone
    End If
    
ExitProc:
    Exit Sub
    
ErrHandler:
    MsgBox "خطا در خروج: " & Err.Description, vbCritical, "خطا"
End Sub

' ============================================
' Ribbon_OpenSubscriberList — باز کردن لیست مشترکین (سطح ۱۰+)
' ============================================
Public Sub Ribbon_OpenSubscriberList(ByVal control As IRibbonControl)
    modGlobals.TryOpenForm "frmSubscriberList", 10
End Sub

' ============================================
' Ribbon_OpenSubscriberImport — باز کردن ورود مشترکین (سطح ۷۵+)
' ============================================
Public Sub Ribbon_OpenSubscriberImport(ByVal control As IRibbonControl)
    modGlobals.TryOpenForm "frmSubscriberImport", 75
End Sub

' ============================================
' Ribbon_OpenFieldMapping — باز کردن نگاشت فیلدها (سطح ۱۰۰+)
' ============================================
Public Sub Ribbon_OpenFieldMapping(ByVal control As IRibbonControl)
    modGlobals.TryOpenForm "frmFieldMapping", 100
End Sub

' ============================================
' Ribbon_OpenPluginManager — باز کردن مدیریت افزونه‌ها (سطح ۱۰۰+)
' ============================================
Public Sub Ribbon_OpenPluginManager(ByVal control As IRibbonControl)
    modGlobals.TryOpenForm "frmPluginManager", 100
End Sub

' ============================================
' Ribbon_GetEnabledManager — فعال بودن دکمه‌های مدیر (سطح ۷۵+)
' ============================================
Public Sub Ribbon_GetEnabledManager(ByVal control As IRibbonControl, ByRef returnedVal As Variant)
    On Error Resume Next
    returnedVal = gPermission.HasMinimumLevel(75)
End Sub

' ============================================
' Ribbon_GetEnabledAdmin — فعال بودن دکمه‌های ادمین (سطح ۱۰۰+)
' ============================================
Public Sub Ribbon_GetEnabledAdmin(ByVal control As IRibbonControl, ByRef returnedVal As Variant)
    On Error Resume Next
    returnedVal = gPermission.HasMinimumLevel(100)
End Sub

' ============================================
' RefreshRibbon — بازسازی Ribbon (بروزرسانی وضعیت دکمه‌ها)
' ============================================
Public Sub RefreshRibbon()
    On Error Resume Next
    If Not mRibbon Is Nothing Then
        mRibbon.Invalidate
    End If
End Sub
