Attribute VB_Name = "modSQLSession"
Option Explicit
' One read-only connection per session. Optional SQL credentials in Windows Credential Manager.
Private mConnection As Object
Private mDSN As String
Private mDB As String
Private mHotel As String
Private mUser As String
Private mWindows As Boolean
Public Const SmileDSN As String = "SmileLocal"
Public Const SmileDB As String = "SMILE_BO"

Public Sub CloseSQLSession()
    On Error Resume Next
    If Not mConnection Is Nothing Then mConnection.Close
    Set mConnection = Nothing
    mDSN = "": mDB = "": mHotel = "": mUser = "": mWindows = False
End Sub

Public Function SQLSessionOpen() As Boolean
    On Error GoTo Closed
    If mConnection Is Nothing Then Exit Function
    If mConnection.State = 1 Then
        SQLSessionOpen = True
        Exit Function
    End If
Closed:
    CloseSQLSession
End Function

Public Function ValidHotelCode(ByVal value As String) As Boolean
    value = Trim$(value)
    If Len(value) < 1 Or Len(value) > 20 Then Exit Function
    ValidHotelCode = Not (value Like "*[!A-Za-z0-9_-]*")
End Function

Public Sub StartSQLSession(ByVal dsn As String, ByVal db As String, ByVal hotel As String, ByVal windowsAuth As Boolean, ByVal user As String, ByVal password As String)
    If SQLSessionOpen() Then Err.Raise vbObjectError + 975, , "Disconnect the current SQL session first."
    hotel = UCase$(Trim$(hotel))
    If Not ValidHotelCode(hotel) Then Err.Raise vbObjectError + 975, , "Enter expected HotelID (for example GLT)."
    If StrComp(dsn, SmileDSN, vbTextCompare) <> 0 Or StrComp(db, SmileDB, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 975, , "Use configured SmileLocal / SMILE_BO."
    Dim cn As Object, rs As Object, why As String
    On Error GoTo Failed
    Set cn = OpenPOReadConnection(SmileDSN, SmileDB, windowsAuth, user, password)
    password = ""
    Set rs = cn.Execute("SELECT TOP 1 HotelID FROM dbo.tmpPO WHERE LTRIM(RTRIM(HotelID))='" & hotel & "'")
    If rs.EOF Then Err.Raise vbObjectError + 975, , "HotelID not found in this database."
    rs.Close: Set rs = Nothing
    Set mConnection = cn
    mDSN = SmileDSN: mDB = SmileDB: mHotel = hotel: mUser = user: mWindows = windowsAuth
    Exit Sub
Failed:
    why = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not cn Is Nothing Then cn.Close
    CloseSQLSession
    On Error GoTo 0
    Err.Raise vbObjectError + 975, , why
End Sub

' Use the installed DSN without overriding its authentication method.
' Select automatically only if one valid hotel exists; otherwise require explicit scope.
Public Function TryStartConfiguredSmile(ByRef reason As String, Optional ByVal selectedHotel As String = "") As Boolean
    Dim cn As Object, rs As Object, hotel As String
    On Error GoTo Failed
    reason = ""
    If SQLSessionOpen() Then
        TryStartConfiguredSmile = True
        Exit Function
    End If
    Set cn = OpenPOReadConnection(SmileDSN, SmileDB, False, "", "", True)
    selectedHotel = UCase$(Trim$(selectedHotel))
    If Len(selectedHotel) > 0 Then
        If Not ValidHotelCode(selectedHotel) Then Err.Raise vbObjectError + 975, , "Invalid HotelID."
        Set rs = cn.Execute("SELECT DISTINCT TOP 2 LTRIM(RTRIM(HotelID)) AS HotelCode FROM dbo.tmpPO WHERE LTRIM(RTRIM(HotelID))='" & selectedHotel & "'")
    Else
        Set rs = cn.Execute("SELECT DISTINCT TOP 2 LTRIM(RTRIM(HotelID)) AS HotelCode FROM dbo.tmpPO WHERE HotelID IS NOT NULL AND LTRIM(RTRIM(HotelID))<>''")
    End If
    If rs.EOF Then Err.Raise vbObjectError + 975, , "No matching HotelID found."
    hotel = UCase$(Trim$(CStr(rs.Fields("HotelCode").Value)))
    If Not ValidHotelCode(hotel) Then Err.Raise vbObjectError + 975, , "Invalid HotelID."
    rs.MoveNext
    If Not rs.EOF Then Err.Raise vbObjectError + 975, , "Multiple HotelID values; select the hotel explicitly."
    rs.Close: Set rs = Nothing
    Set mConnection = cn
    mDSN = SmileDSN: mDB = SmileDB: mHotel = hotel
    mUser = "": mWindows = False
    TryStartConfiguredSmile = True
    Exit Function
Failed:
    reason = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not cn Is Nothing Then cn.Close
    CloseSQLSession
End Function

' Try a saved authorized SQL connection first; do not silently switch credentials on error.
Public Function TryStartRememberedSmile(ByRef reason As String, Optional ByVal selectedHotel As String = "") As Boolean
    Dim user As String, password As String, hotel As String, state As Long
    On Error GoTo Failed
    reason = ""
    If SQLSessionOpen() Then
        TryStartRememberedSmile = True
        Exit Function
    End If
    state = ReadSmileCredential(user, password, hotel, reason)
    If state = 0 Then
        TryStartRememberedSmile = TryStartConfiguredSmile(reason, selectedHotel)
        Exit Function
    End If
    If state <> 1 Then GoTo Finished
    If Len(Trim$(selectedHotel)) > 0 Then
        If StrComp(Trim$(selectedHotel), hotel, vbTextCompare) <> 0 Then
            reason = "Saved HotelID differs. Enter authorized SQL credentials for the selected hotel."
            GoTo Finished
        End If
    End If
    StartSQLSession SmileDSN, SmileDB, hotel, False, user, password
    TryStartRememberedSmile = True
Finished:
    password = ""
    Exit Function
Failed:
    reason = "Saved SQL connection failed. Open connection settings to update it."
    password = ""
End Function

Public Function CurrentSQLConnection() As Object
    If Not SQLSessionOpen() Then Err.Raise vbObjectError + 975, , "SQL session is closed. Connect again."
    Set CurrentSQLConnection = mConnection
End Function
Public Function SessionDSN() As String
    SessionDSN = mDSN
End Function
Public Function SessionDB() As String
    SessionDB = mDB
End Function
Public Function SessionHotel() As String
    SessionHotel = mHotel
End Function
Public Function SessionUser() As String
    SessionUser = mUser
End Function
Public Function SessionWindows() As Boolean
    SessionWindows = mWindows
End Function
Public Function SQLSessionLabel() As String
    If SQLSessionOpen() Then
        SQLSessionLabel = mDSN & " / .\SQLEXPRESS / " & mDB & " | Hotel: " & mHotel & " | LOCAL TEST"
    Else
        SQLSessionLabel = "SQL: disconnected"
    End If
End Function

' Validate the actual PO, not merely the database name or typed expected hotel.
' No SQL mutation and no implicit switch to a different hotel.
Public Sub RequirePOHotel(ByVal cn As Object, ByVal id As Long, ByVal expectedHotel As String)
    Dim rs As Object, actual As String, reason As String, number As Long
    On Error GoTo Failed
    If Not ValidHotelCode(expectedHotel) Then
        reason = "Expected HotelID missing.": GoTo Rejected
    End If
    Set rs = ReadPOHeader(cn, id)
    If rs.EOF Then
        reason = "PO not found in this connection.": GoTo Rejected
    End If
    If IsNull(rs.Fields("HotelID").Value) Then
        reason = "PO HotelID missing.": GoTo Rejected
    End If
    actual = Trim$(CStr(rs.Fields("HotelID").Value))
    If Len(actual) = 0 Then
        reason = "PO HotelID empty.": GoTo Rejected
    End If
    If StrComp(actual, expectedHotel, vbTextCompare) <> 0 Then
        reason = "Wrong hotel. Expected " & expectedHotel & "; PO HotelID=" & actual & ".": GoTo Rejected
    End If
    rs.MoveNext
    If Not rs.EOF Then
        reason = "Multiple PO headers; cannot confirm hotel.": GoTo Rejected
    End If
    rs.Close
    Exit Sub
Failed:
    number = Err.Number
    reason = "Hotel check failed: " & SafeAdoDiagnostic(cn, number)
Rejected:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise vbObjectError + 974, , reason & " No draft accepted."
End Sub
