Attribute VB_Name = "modBackendSecurity"
Option Compare Database
Option Explicit

'==============================================================================
' Module    : modBackendSecurity
' Purpose   : Obfuscation of backend database passwords
'
' *** SECURITY DISCLAIMER ***
' This module uses XOR obfuscation ONLY - it is NOT real encryption.
' It is "security through obscurity" designed so that ordinary employees
' cannot read the plaintext password in Config.ini or the VBA code.
'
' The REAL security layer is NTFS Permissions on the .accdb backend files.
' Do NOT rely on this obfuscation as a substitute for proper file permissions.
'
' ENCODED_PWD values default to empty (compatible with unencrypted backends).
'
' To set a password for a backend:
'   1. Run in the Immediate Window:
'      ? modBackendSecurity.EncodePassword("your-real-password", OBFUSCATION_KEY_SYSTEM)
'      ? modBackendSecurity.EncodePassword("your-real-password", OBFUSCATION_KEY_DATA)
'   2. Copy the returned hex string and paste it as the ENCODED_PWD_ value.
'==============================================================================

'--- Obfuscation keys (change these to your own unique values) -----------------
Private Const OBFUSCATION_KEY_SYSTEM As String = "SysBk3y!#"
Private Const OBFUSCATION_KEY_DATA As String = "DatBk7k@!"

'--- Encoded passwords (empty = no password, i.e. unencrypted backend) -------
Private Const ENCODED_PWD_SYSTEM As String = ""
Private Const ENCODED_PWD_DATA As String = ""

'==============================================================================
' Public Functions
'==============================================================================

' Returns the decoded password for the SYSTEM backend.
' If ENCODED_PWD_SYSTEM is empty, returns "" (no password).
Public Function GetSystemBackendPassword() As String
    If ENCODED_PWD_SYSTEM = "" Then
        GetSystemBackendPassword = ""
        Exit Function
    End If
    GetSystemBackendPassword = XorTransform(ENCODED_PWD_SYSTEM, OBFUSCATION_KEY_SYSTEM, False)
End Function

' Returns the decoded password for the DATA backend.
' If ENCODED_PWD_DATA is empty, returns "" (no password).
Public Function GetDataBackendPassword() As String
    If ENCODED_PWD_DATA = "" Then
        GetDataBackendPassword = ""
        Exit Function
    End If
    GetDataBackendPassword = XorTransform(ENCODED_PWD_DATA, OBFUSCATION_KEY_DATA, False)
End Function

' Helper for generating encoded password values.
' Run in the Immediate Window to obtain the hex string for a given password.
' Example: ? modBackendSecurity.EncodePassword("myPassword", OBFUSCATION_KEY_SYSTEM)
Public Function EncodePassword(ByVal PlainPassword As String, ByVal KeyText As String) As String
    EncodePassword = XorTransform(PlainPassword, KeyText, True)
End Function

'==============================================================================
' Core Function
'==============================================================================

' XOR transform with rotating key.
' Encode=True  : each char XOR with key char -> 4-digit hex string
' Encode=False : read 4-char hex blocks, XOR back with key char -> original char
' Uses AscW / ChrW for full Unicode support.
Private Function XorTransform(ByVal InputText As String, ByVal KeyText As String, ByVal Encode As Boolean) As String
    Dim i As Long
    Dim k As Long
    Dim keyLen As Long
    Dim result As String
    Dim charVal As Long
    Dim keyVal As Long
    Dim xored As Long

    keyLen = Len(KeyText)

    If Encode Then
        '--- Encode path: plaintext -> 4-digit hex per character ---------------
        result = ""
        For i = 1 To Len(InputText)
            k = ((i - 1) Mod keyLen) + 1
            charVal = AscW(Mid$(InputText, i, 1))
            keyVal = AscW(Mid$(KeyText, k, 1))
            xored = charVal Xor keyVal
            result = result & Right$("0000" & Hex$(xored), 4)
        Next i
        XorTransform = result
    Else
        '--- Decode path: 4-digit hex blocks -> plaintext ------------------------
        result = ""
        For i = 1 To Len(InputText) Step 4
            k = ((i - 1) \ 4 Mod keyLen) + 1
            charVal = CLng("&H" & Mid$(InputText, i, 4))
            keyVal = AscW(Mid$(KeyText, k, 1))
            xored = charVal Xor keyVal
            result = result & ChrW$(xored)
        Next i
        XorTransform = result
    End If
End Function
