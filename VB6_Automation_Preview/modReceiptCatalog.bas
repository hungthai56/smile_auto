Attribute VB_Name = "modReceiptCatalog"
Option Explicit

' Read-only catalogs. A matching name is not proof of receiving permission.
Private Function CatalogQuote(ByVal value As String) As String
    CatalogQuote = "N'" & Replace(value, "'", "''") & "'"
End Function

Public Function ReceiptCatalog(ByVal cn As Object, ByVal hotel As String, ByVal kind As String, Optional ByVal itemCode As String = "") As Collection
    Dim rs As Object, q As String, scope As String, code As String, displayName As String
    Dim rows As New Collection, n As Long, why As String
    On Error GoTo Failed
    If Not ValidHotelCode(hotel) Then Err.Raise vbObjectError + 1120, , "Invalid hotel."
    scope = CatalogQuote(hotel)
    Select Case kind
    Case "LOCATION"
        q = "SELECT TOP 1001 LTRIM(RTRIM(LocationCode)) AS CodeText,LocationName AS NameText FROM dbo.Location WHERE HotelID=" & scope & " AND LocationCode IS NOT NULL AND LocationName IS NOT NULL ORDER BY LocationCode"
    Case "UNIT"
        If Len(itemCode) = 0 Or Len(itemCode) > 20 Then
            Set ReceiptCatalog = rows
            Exit Function
        End If
        q = "SELECT TOP 1001 CONVERT(varchar(20),u.UnitCode) AS CodeText,u.UnitName AS NameText FROM dbo.IUnitDef u WHERE u.HotelID=" & scope & " AND u.UnitCode IS NOT NULL AND u.UnitName IS NOT NULL"
        q = q & " AND (SELECT COUNT(*) FROM dbo.ItemDef i WHERE i.HotelID=" & scope & " AND i.ICode=" & CatalogQuote(itemCode) & ")=1"
        q = q & " AND EXISTS (SELECT 1 FROM dbo.ItemDef i WHERE i.HotelID=" & scope & " AND i.ICode=" & CatalogQuote(itemCode) & " AND (i.IUnit=u.UnitCode OR i.IUnit1=u.UnitCode OR i.IUnit2=u.UnitCode)) ORDER BY u.UnitCode"
    Case Else
        Err.Raise vbObjectError + 1120, , "Invalid catalog."
    End Select
    Set rs = cn.Execute(q)
    Do Until rs.EOF
        n = n + 1
        If n > 1000 Then Err.Raise vbObjectError + 1120, , "Catalog limit exceeded."
        code = Trim$(RcvField(rs, "CodeText"))
        displayName = Trim$(RcvDisplay(rs, "NameText"))
        If Len(code) > 0 And Len(displayName) > 0 And InStr(code, "|") = 0 And InStr(displayName, "|") = 0 Then
            rows.Add Array(code, displayName)
        End If
        rs.MoveNext
    Loop
    rs.Close
    Set ReceiptCatalog = rows
    Exit Function
Failed:
    why = SafeAdoDiagnostic(cn, Err.Number)
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise vbObjectError + 1120, , "Cannot read " & kind & " catalog. " & why
End Function

' Exact code or name only. Never guess a warehouse/unit from a similar string.
Public Function CatalogDisplay(ByVal rows As Collection, ByVal value As String) As String
    Dim row As Variant, hit As Long, candidate As String
    CatalogDisplay = value
    If rows Is Nothing Then Exit Function
    For Each row In rows
        If StrComp(Trim$(value), CStr(row(0)), vbTextCompare) = 0 Or StrComp(Trim$(value), CStr(row(1)), vbTextCompare) = 0 Or StrComp(Trim$(value), CStr(row(0)) & " | " & CStr(row(1)), vbTextCompare) = 0 Then
            hit = hit + 1
            candidate = CStr(row(0)) & " | " & CStr(row(1))
        End If
    Next row
    If hit = 1 Then CatalogDisplay = candidate
End Function
