VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsDatabaseHealth"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

' ============================================================
' clsDatabaseHealth  -  مانیتورینگ زنده ارتباط با Backend
'
' مشکل: اگر ارتباط شبکه با Backend قطع شود (کابل، سرور، Share)
' کاربر همچنان می‌تواند با Frontend کار کند، اما هر عملیات دیتابیسی
' با خطای نامفهوم شکست می‌خورد و داده‌ها از بین می‌روند.
'
' راه‌حل: هر ۳۰ ثانیه یک SELECT سبک روی tblSystemState اجرا می‌کنیم.
' اگر ۲ بار پشت سر هم شکست خورد، ارتباط قطع فرض می‌شود و:
'   1) رویداد OnConnectionLost.raise می‌شود (فرم اصلی نمایش هشدار)
'   2) Frontend به حالت "فقط‌خواندنی" می‌رود
'   3) وقتی ارتباط برگشت، OnConnectionRestored.raise می‌شود
'
' نحوه استفاده: در رویداد Timer فرم اصلی (Dashboard)،
'   gDatabaseHealth.CheckHealth را صدا بزنید.
' ============================================================

' رویدادهای قابل Subscribe توسط فرم‌ها
Public Event OnConnectionLost(ByVal Reason As String)
Public Event OnConnectionRestored()
Public Event OnMaintenanceMode(ByVal Reason As String, ByVal StartedBy As String)

Private mIsConnected As Boolean
Private mFailureCount As Integer
Private mLastCheckTime As Date
Private mCheckIntervalSeconds As Integer
Private mMaxFailures As Integer          ' تعداد شکست متوالی قبل از اعلام قطعی
Private mInMaintenanceNoticeShown As Boolean
Private mLastError As String

Public Property Get IsConnected() As Boolean
    IsConnected = mIsConnected
End Property

Public Property Get LastError() As String
    LastError = mLastError
End Property

Public Property Get LastCheckTime() As Date
    LastCheckTime = mLastCheckTime
End Property

' ---------- راه‌اندازی اولیه ----------
Public Sub Initialize(Optional ByVal CheckIntervalSeconds As Integer = 30, _
                      Optional ByVal MaxFailures As Integer = 2)
    mCheckIntervalSeconds = CheckIntervalSeconds
    mMaxFailures = MaxFailures
    mFailureCount = 0
    mIsConnected = True   ' خوش‌بینانه شروع می‌کنیم
    mInMaintenanceNoticeShown = False
End Sub

' ---------- بررسی سلامت اتصال ----------
' این تابع را در Timer فرم اصلی صدا بزنید.
' Interval توصیه‌شده: 30000 میلی‌ثانیه (۳۰ ثانیه)
Public Sub CheckHealth()
    On Error Resume Next

    Dim gNow As Date
    gNow = modPersianDate.GregorianNow()

    ' جلوگیری از چک بیش از حد (حداقل فاصله بین چک‌ها)
    If DateDiff("s", mLastCheckTime, gNow) < mCheckIntervalSeconds Then Exit Sub
    mLastCheckTime = gNow

    ' ---------- اول: بررسی Maintenance Mode ----------
    ' اگر ادمین وارد حالت تعمیر شده، به همه کاربران اطلاع بده
    If modMaintenanceMode.IsMaintenanceModeActive() Then
        If Not mInMaintenanceNoticeShown Then
            mInMaintenanceNoticeShown = True
            Dim sInfo As String
            sInfo = modMaintenanceMode.GetMaintenanceInfo()
            RaiseEvent OnMaintenanceMode(sInfo, "")
        End If
        Exit Sub   ' در حالت تعمیر، چک اتصال عادی را انجام نده
    Else
        mInMaintenanceNoticeShown = False
    End If

    ' ---------- دوم: بررسی اتصال واقعی به Backend ----------
    Dim bOk As Boolean
    bOk = PingBackend()

    If bOk Then
        ' اتصال برقرار است
        mFailureCount = 0
        If Not mIsConnected Then
            ' بازگشت از قطعی
            mIsConnected = True
            RaiseEvent OnConnectionRestored
        End If
    Else
        ' اتصال شکست خورد
        mFailureCount = mFailureCount + 1
        If mFailureCount >= mMaxFailures Then
            If mIsConnected Then
                mIsConnected = False
                RaiseEvent OnConnectionLost(mLastError)
            End If
        End If
    End If
End Sub

' ---------- پینگ سبک به Backend ----------
' یک SELECT خیلی سبک روی یک جدول کوچک اجرا می‌کند.
' اگر با خطا مواجه شد، یعنی ارتباط قطع است.
Private Function PingBackend() As Boolean
    On Error GoTo Fail
    Dim rs As DAO.Recordset
    ' جدول tblSystemState همیشه یک رکورد دارد و در Backend سیستم قرار دارد
    ' یک SELECT سبک سریع‌ترین راه برای تست اتصال است
    Set rs = CurrentDb.OpenRecordset("SELECT TOP 1 StateID FROM tblSystemState", dbOpenSnapshot)
    If Not rs Is Nothing Then
        If Not rs.EOF Then
            rs.Close
            PingBackend = True
            Exit Function
        End If
        rs.Close
    End If
    PingBackend = True
    Exit Function
Fail:
    mLastError = Err.Description
    PingBackend = False
End Function

' ---------- تلاش دستی برای اتصال مجدد ----------
' وقتی کاربر روی دکمه "تلاش مجدد" در فرم هشدار کلیک می‌کند
Public Function TryReconnect() As Boolean
    On Error Resume Next

    ' ابتدا Relink جدول‌ها را امتحان کن (شاید مسیر عوض شده)
    If Not gDatabase Is Nothing Then
        gDatabase.EnsureLink
    End If
    If Not gDatabaseData Is Nothing Then
        gDatabaseData.EnsureLink
    End If

    ' حالا دوباره پینگ کن
    If PingBackend() Then
        mFailureCount = 0
        If Not mIsConnected Then
            mIsConnected = True
            RaiseEvent OnConnectionRestored
        End If
        TryReconnect = True
    Else
        TryReconnect = False
    End If
End Function

' ---------- وضعیت فعلی به‌صورت متن ----------
Public Function GetStatusText() As String
    If mIsConnected Then
        GetStatusText = "متصل"
    Else
        GetStatusText = "قطع (آخرین خطا: " & mLastError & ")"
    End If
End Function
