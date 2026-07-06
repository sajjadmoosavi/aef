Attribute VB_Name = "modSecurity"
Option Compare Database
Option Explicit

' ============================================================
' modSecurity  -  امنیت رمز عبور
'
' - هش SHA-256 با Salt از طریق Windows CryptoAPI
' - Salt تولید شده با CryptGenRandom (نه Rnd) — امن در برابر پیش‌بینی
' - پشتیبانی کامل ۳۲/۶۴ بیت با Conditional Compilation
'
' رمز عبور هرگز به‌صورت متن ساده ذخیره نمی‌شود.
' الگوریتم: SHA-256(Salt + "|" + PlainPassword + "|AEF")
' ============================================================

' ---------- Conditional Compilation برای ۳۲/۶۴ بیت ----------
#If VBA7 Then
    Private Declare PtrSafe Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextA" _
        (ByRef phProv As LongPtr, ByVal pszContainer As String, ByVal pszProvider As String, _
         ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function CryptCreateHash Lib "advapi32.dll" _
        (ByVal hProv As LongPtr, ByVal Algid As Long, ByVal hKey As LongPtr, _
         ByVal dwFlags As Long, ByRef phHash As LongPtr) As Long
    Private Declare PtrSafe Function CryptHashData Lib "advapi32.dll" _
        (ByVal hHash As LongPtr, ByRef pbData As Any, ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function CryptGetHashParam Lib "advapi32.dll" _
        (ByVal hHash As LongPtr, ByVal dwParam As Long, ByRef pbData As Any, ByRef pdwDataLen As Long, _
         ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function CryptDestroyHash Lib "advapi32.dll" (ByVal hHash As LongPtr) As Long
    Private Declare PtrSafe Function CryptReleaseContext Lib "advapi32.dll" _
        (ByVal hProv As LongPtr, ByVal dwFlags As Long) As Long
    Private Declare PtrSafe Function CryptGenRandom Lib "advapi32.dll" _
        (ByVal hProv As LongPtr, ByVal dwLen As Long, ByRef pbBuffer As Any) As Long
#Else
    Private Declare Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextA" _
        (ByRef phProv As Long, ByVal pszContainer As String, ByVal pszProvider As String, _
         ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
    Private Declare Function CryptCreateHash Lib "advapi32.dll" _
        (ByVal hProv As Long, ByVal Algid As Long, ByVal hKey As Long, _
         ByVal dwFlags As Long, ByRef phHash As Long) As Long
    Private Declare Function CryptHashData Lib "advapi32.dll" _
        (ByVal hHash As Long, ByRef pbData As Any, ByVal dwDataLen As Long, ByVal dwFlags As Long) As Long
    Private Declare Function CryptGetHashParam Lib "advapi32.dll" _
        (ByVal hHash As Long, ByVal dwParam As Long, ByRef pbData As Any, ByRef pdwDataLen As Long, _
         ByVal dwFlags As Long) As Long
    Private Declare Function CryptDestroyHash Lib "advapi32.dll" (ByVal hHash As Long) As Long
    Private Declare Function CryptReleaseContext Lib "advapi32.dll" _
        (ByVal hProv As Long, ByVal dwFlags As Long) As Long
    Private Declare Function CryptGenRandom Lib "advapi32.dll" _
        (ByVal hProv As Long, ByVal dwLen As Long, ByRef pbBuffer As Any) As Long
#End If

Private Const PROV_RSA_AES As Long = 24
Private Const CRYPT_VERIFYCONTEXT As Long = &HF0000000
Private Const CALG_SHA_256 As Long = &H800C
Private Const HP_HASHVAL As Long = 2
Private Const SALT_LENGTH As Integer = 16

' ---------- تولید Salt امن با CryptGenRandom ----------
' تفاوت با نسخه قبلی: قبلاً از Rnd() استفاده می‌شد که قابل پیش‌بینی است.
' CryptGenRandom از منبع ا entropy سیستم‌عامل (Cryptographic Service Provider) استفاده می‌کند.
Public Function GenerateSalt() As String
    #If VBA7 Then
        Dim hProv As LongPtr
    #Else
        Dim hProv As Long
    #End If
    Dim b(0 To SALT_LENGTH - 1) As Byte
    Dim i As Integer
    Dim sResult As String

    sResult = ""
    hProv = 0

    If CryptAcquireContext(hProv, vbNullString, vbNullString, PROV_RSA_AES, CRYPT_VERIFYCONTEXT) <> 0 Then
        If CryptGenRandom(hProv, SALT_LENGTH, b(0)) <> 0 Then
            For i = 0 To SALT_LENGTH - 1
                sResult = sResult & Right$("0" & Hex$(b(i)), 2)
            Next i
        End If
        CryptReleaseContext hProv, 0
    End If

    ' Fallback نادر: اگر CryptoAPI در دسترس نبود (سیستم بسیار قدیمی)، از Timer + Rnd
    ' ترکیبی استفاده می‌شود — هنوز عالی نیست ولی بهتر از Rnd خالی
    If Len(sResult) = 0 Then
        Randomize Timer + GetTickCount_Fallback
        For i = 1 To SALT_LENGTH * 2
            sResult = sResult & Hex$(Int(Rnd() * 16))
        Next i
    End If

    GenerateSalt = LCase$(sResult)
End Function

' تابع کمکی Fallback برای Timer (بدون API اضافی)
Private Function GetTickCount_Fallback() As Long
    On Error Resume Next
    GetTickCount_Fallback = CLng(Timer * 1000) Mod &H7FFF
End Function

' ---------- محاسبه SHA-256 یک رشته ----------
Public Function SHA256(ByVal Text As String) As String
    #If VBA7 Then
        Dim hProv As LongPtr, hHash As LongPtr
    #Else
        Dim hProv As Long, hHash As Long
    #End If
    Dim bData() As Byte
    Dim bHash(0 To 31) As Byte
    Dim dwHashLen As Long
    Dim i As Integer
    Dim sResult As String

    bData = StrConv(Text, vbFromUnicode)
    hProv = 0: hHash = 0

    If CryptAcquireContext(hProv, vbNullString, vbNullString, PROV_RSA_AES, CRYPT_VERIFYCONTEXT) = 0 Then
        Err.Raise vbObjectError + 2001, "modSecurity.SHA256", "خطا در CryptAcquireContext"
    End If

    If CryptCreateHash(hProv, CALG_SHA_256, 0, 0, hHash) = 0 Then
        CryptReleaseContext hProv, 0
        Err.Raise vbObjectError + 2002, "modSecurity.SHA256", "خطا در CryptCreateHash"
    End If

    If CryptHashData(hHash, bData(0), UBound(bData) + 1, 0) = 0 Then
        CryptDestroyHash hHash
        CryptReleaseContext hProv, 0
        Err.Raise vbObjectError + 2003, "modSecurity.SHA256", "خطا در CryptHashData"
    End If

    dwHashLen = 32
    If CryptGetHashParam(hHash, HP_HASHVAL, bHash(0), dwHashLen, 0) = 0 Then
        CryptDestroyHash hHash
        CryptReleaseContext hProv, 0
        Err.Raise vbObjectError + 2004, "modSecurity.SHA256", "خطا در CryptGetHashParam"
    End If

    sResult = ""
    For i = 0 To dwHashLen - 1
        sResult = sResult & Right$("0" & Hex$(bHash(i)), 2)
    Next i

    CryptDestroyHash hHash
    CryptReleaseContext hProv, 0

    SHA256 = LCase$(sResult)
End Function

' ---------- هش رمز عبور با Salt ----------
Public Function HashPassword(ByVal PlainPassword As String, ByVal Salt As String) As String
    HashPassword = SHA256(Salt & "|" & PlainPassword & "|AEF")
End Function

' ---------- تایید رمز عبور ----------
Public Function VerifyPassword(ByVal PlainPassword As String, ByVal Salt As String, ByVal StoredHash As String) As Boolean
    VerifyPassword = (HashPassword(PlainPassword, Salt) = StoredHash)
End Function
