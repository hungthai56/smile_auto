Attribute VB_Name = "modSQLSession"
Option Explicit
' A single in-memory SELECT-only connection. No saved password or automatic reconnect.
Private mConnection As Object
Private mDSN As String
Private mDB As String
Private mHotel As String
Private mUser As String
Private mWindows As Boolean
Private mTestWrite As Boolean

Public Sub CloseSQLSession()
    On Error Resume Next
    If Not mConnection Is Nothing Then mConnection.Close
    Set mConnection = Nothing
    mDSN = "": mDB = "": mHotel = "": mUser = "": mWindows = False: mTestWrite = False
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

Public Sub StartSQLSession(ByVal dsn As String, ByVal db As String, ByVal hotel As String, ByVal windowsAuth As Boolean, ByVal user As String, ByVal password As String, Optional ByVal testWrite As Boolean = False)
    If SQLSessionOpen() Then Err.Raise vbObjectError + 975, , "Disconnect the current SQL session first."
    hotel = UCase$(Trim$(hotel))
    If Not ValidHotelCode(hotel) Then Err.Raise vbObjectError + 975, , "Enter expected HotelID (for example GLT)."
    If testWrite And StrComp(db, "SMILE_BO_TEST", vbTextCompare) <> 0 Then Err.Raise vbObjectError + 975, , "Test writes require SMILE_BO_TEST."
    Set mConnection = OpenPOReadConnection(dsn, db, windowsAuth, user, password, testWrite)
    mTestWrite = testWrite
    password = ""
    mDSN = dsn: mDB = db: mHotel = hotel: mUser = user: mWindows = windowsAuth
End Sub

Public Function CurrentSQLConnection() As Object
    If Not SQLSessionOpen() Then Err.Raise vbObjectError + 975, , "SQL session is closed. Connect again."
    Set CurrentSQLConnection = mConnection
End Function
Public Function SessionTestWrite() As Boolean
    If SQLSessionOpen() Then SessionTestWrite = mTestWrite And StrComp(mDB, "SMILE_BO_TEST", vbTextCompare) = 0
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
        SQLSessionLabel = mDSN & " / " & mDB & " | Expected hotel: " & mHotel
        If mTestWrite Then SQLSessionLabel = SQLSessionLabel & " | TEST WRITE ENABLED"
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
