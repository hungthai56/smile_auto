Attribute VB_Name = "modWindowsCredential"
Option Explicit

' Win32 only. CREDENTIALW contains 13 DWORD-sized fields (FILETIME = two).
Private Type TCredential32
    Flags As Long
    Kind As Long
    TargetName As Long
    Comment As Long
    LastWrittenLow As Long
    LastWrittenHigh As Long
    BlobSize As Long
    Blob As Long
    Persist As Long
    AttributeCount As Long
    Attributes As Long
    TargetAlias As Long
    UserName As Long
End Type

Private Declare Function CredWriteW Lib "advapi32.dll" (ByVal credential As Long, ByVal flags As Long) As Long
Private Declare Function CredReadW Lib "advapi32.dll" (ByVal target As Long, ByVal kind As Long, ByVal flags As Long, ByRef credential As Long) As Long
Private Declare Function CredDeleteW Lib "advapi32.dll" (ByVal target As Long, ByVal kind As Long, ByVal flags As Long) As Long
Private Declare Sub CredFree Lib "advapi32.dll" (ByVal buffer As Long)
Private Declare Sub CopyBytes Lib "kernel32.dll" Alias "RtlMoveMemory" (ByVal destination As Long, ByVal source As Long, ByVal count As Long)
Private Declare Function WideLength Lib "kernel32.dll" Alias "lstrlenW" (ByVal value As Long) As Long
Private Const CRED_TYPE_GENERIC As Long = 1
Private Const CRED_PERSIST_LOCAL_MACHINE As Long = 2
Private Const ERROR_NOT_FOUND As Long = 1168
Private Const TargetKey As String = "SmileAuto/SmileLocal/SMILE_BO"

' The process is Win32; WScript.Shell reads the corresponding ODBC registry view.
' Only non-secret Server and Driver metadata are read. Prefer User DSN over System DSN.
Private Function RegistryText(ByVal key As String) As String
    Dim sh As Object, v As Variant
    On Error GoTo Missing
    Set sh = CreateObject("WScript.Shell")
    v = sh.RegRead(key)
    If VarType(v) = vbString Then RegistryText = Trim$(CStr(v))
Missing:
End Function

Private Function DSNBinding() As String
    Dim root As String, server As String, driver As String
    root = "HKCU\Software\ODBC\ODBC.INI\SmileLocal\"
    server = RegistryText(root & "Server")
    driver = RegistryText(root & "Driver")
    If Len(server) = 0 And Len(driver) = 0 Then
        root = "HKLM\Software\ODBC\ODBC.INI\SmileLocal\"
        server = RegistryText(root & "Server")
        driver = RegistryText(root & "Driver")
    End If
    If Len(server) = 0 Or Len(driver) = 0 Then Exit Function
    If InStr(server, "|") > 0 Or InStr(driver, "|") > 0 Then Exit Function
    DSNBinding = LCase$(server & "|" & driver)
End Function

Private Function ReadWide(ByVal ptr As Long, ByVal maxChars As Long) As String
    Dim n As Long, result As String
    If ptr = 0 Then Exit Function
    n = WideLength(ptr)
    If n < 1 Or n > maxChars Then Exit Function
    result = String$(n, vbNullChar)
    CopyBytes StrPtr(result), ptr, n * 2
    ReadWide = result
End Function

' Return values: 1 = usable, 0 = not saved, -1 = invalid/unavailable.
' Password returned only to the connection caller, never to UI/logs.
Public Function ReadSmileCredential(ByRef user As String, ByRef password As String, ByRef hotel As String, ByRef reason As String) As Long
    Dim c As TCredential32, ptr As Long, target As String, binding As String, meta As String, sep As Long, apiError As Long
    On Error GoTo Failed
    user = "": password = "": hotel = "": reason = ""
    target = TargetKey
    If LenB(c) <> 52 Then GoTo Invalid
    If CredReadW(StrPtr(target), CRED_TYPE_GENERIC, 0, ptr) = 0 Then
        apiError = Err.LastDllError
        If apiError = ERROR_NOT_FOUND Then Exit Function
        reason = "Windows Credential Manager read error " & CStr(apiError)
        ReadSmileCredential = -1
        Exit Function
    End If
    If ptr = 0 Then GoTo Invalid
    CopyBytes VarPtr(c), ptr, LenB(c)
    If c.Kind <> CRED_TYPE_GENERIC Or c.Blob = 0 Then GoTo Invalid
    If c.BlobSize < 2 Or c.BlobSize > 2560 Or c.BlobSize Mod 2 <> 0 Then GoTo Invalid
    meta = ReadWide(c.Comment, 1024)
    sep = InStr(meta, "|")
    If sep < 2 Then GoTo Invalid
    hotel = Left$(meta, sep - 1)
    binding = DSNBinding()
    If Not ValidHotelCode(hotel) Or Len(binding) = 0 Then GoTo Invalid
    If StrComp(Mid$(meta, sep + 1), binding, vbBinaryCompare) <> 0 Then
        reason = "SmileLocal server or driver changed. Reconfigure the saved connection."
        GoTo Invalid
    End If
    user = ReadWide(c.UserName, 512)
    If Len(user) = 0 Then GoTo Invalid
    password = String$(c.BlobSize \ 2, vbNullChar)
    CopyBytes StrPtr(password), c.Blob, c.BlobSize
    If InStr(password, vbNullChar) > 0 Then GoTo Invalid
    ReadSmileCredential = 1
    CredFree ptr
    Exit Function
Invalid:
    If Len(reason) = 0 Then reason = "Saved connection cannot be validated. Configure it again."
    GoTo Cleanup
Failed:
    reason = "Windows Credential Manager unavailable."
Cleanup:
    On Error Resume Next
    If ptr <> 0 Then CredFree ptr
    user = "": password = "": hotel = ""
    ReadSmileCredential = -1
End Function

Public Function SaveSmileCredential(ByVal user As String, ByVal password As String, ByVal hotel As String, ByRef reason As String) As Boolean
    Dim c As TCredential32, target As String, meta As String, binding As String, apiError As Long
    On Error GoTo Failed
    reason = ""
    binding = DSNBinding()
    If LenB(c) <> 52 Or Len(binding) = 0 Or Not ValidHotelCode(hotel) Then
        reason = "Cannot verify the Win32 SmileLocal server/driver binding."
        Exit Function
    End If
    If Len(user) = 0 Or Len(user) > 512 Or InStr(user, vbNullChar) > 0 Then GoTo Invalid
    If LenB(password) < 2 Or LenB(password) > 2560 Or InStr(password, vbNullChar) > 0 Then GoTo Invalid
    target = TargetKey: meta = UCase$(Trim$(hotel)) & "|" & binding
    If Len(meta) > 256 Then GoTo Invalid
    c.Kind = CRED_TYPE_GENERIC
    c.TargetName = StrPtr(target): c.Comment = StrPtr(meta)
    c.UserName = StrPtr(user)
    c.BlobSize = LenB(password): c.Blob = StrPtr(password)
    c.Persist = CRED_PERSIST_LOCAL_MACHINE
    If CredWriteW(VarPtr(c), 0) = 0 Then
        apiError = Err.LastDllError
        reason = "Windows Credential Manager write error " & CStr(apiError)
        Exit Function
    End If
    SaveSmileCredential = True
    Exit Function
Invalid:
    reason = "Credential length or format is invalid."
    Exit Function
Failed:
    reason = "Windows Credential Manager unavailable."
End Function

Public Function ForgetSmileCredential(ByRef reason As String) As Boolean
    Dim target As String, apiError As Long
    On Error GoTo Failed
    target = TargetKey: reason = ""
    If CredDeleteW(StrPtr(target), CRED_TYPE_GENERIC, 0) <> 0 Then
        ForgetSmileCredential = True
        Exit Function
    End If
    apiError = Err.LastDllError
    If apiError = ERROR_NOT_FOUND Then
        ForgetSmileCredential = True
    Else
        reason = "Windows Credential Manager delete error " & CStr(apiError)
    End If
    Exit Function
Failed:
    reason = "Windows Credential Manager unavailable."
End Function
