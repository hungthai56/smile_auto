Attribute VB_Name = "modPOAutomation"
Option Explicit

Public Type TPurchaseDraft
    OrderNo As String
    OrderDate As String
    DeliveryDate As String
    Period As String
    VendorGlyph As String
    DescriptionGlyph As String
    Total As String
    RowCount As String
    RowsGlyph As String
    VendorMode As String
    CaseFolded As Boolean
    ReferenceStatus As String
    CandidateVendorCode As String
    LineCheck As String
    VendorUnicode As String
    DescriptionUnicode As String
    RowsUnicode As String
End Type
Public Draft As TPurchaseDraft
Public DraftReady As Boolean

Private Type OPENFILENAME
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As String
    lpstrCustomFilter As String
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As String
    nMaxFile As Long
    lpstrFileTitle As String
    nMaxFileTitle As Long
    lpstrInitialDir As String
    lpstrTitle As String
    Flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As String
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type
Private Declare Function GetOpenFileName Lib "comdlg32.dll" Alias "GetOpenFileNameA" (ByRef ofn As OPENFILENAME) As Long

Public Function PickPDF(ByVal owner As Long) As String
    Dim dlg As OPENFILENAME, p As Long
    dlg.lStructSize = Len(dlg)
    dlg.hwndOwner = owner
    dlg.lpstrFilter = "PDF files (*.pdf)" & Chr$(0) & "*.pdf" & Chr$(0) & Chr$(0)
    dlg.nFilterIndex = 1
    dlg.lpstrFile = String$(1024, Chr$(0))
    dlg.nMaxFile = 1024
    dlg.lpstrTitle = "Select purchase order PDF"
    dlg.Flags = &H1000 Or &H800 Or &H8
    If GetOpenFileName(dlg) <> 0 Then
        p = InStr(dlg.lpstrFile, Chr$(0))
        If p > 0 Then PickPDF = Left$(dlg.lpstrFile, p - 1)
    End If
End Function

Private Function QuoteArg(ByVal s As String) As String
    If InStr(s, Chr$(34)) > 0 Or InStr(s, "%") > 0 Or InStr(s, vbCr) > 0 Or InStr(s, vbLf) > 0 Then
        Err.Raise vbObjectError + 810, , "Unsupported path character."
    End If
    QuoteArg = Chr$(34) & s & Chr$(34)
End Function

Private Function DecodeGlyph(ByVal h As String) As String
    Dim i As Long, pair As String, n As Long, result As String
    If Len(h) Mod 2 <> 0 Then Err.Raise vbObjectError + 811, , "Invalid PO payload."
    For i = 1 To Len(h) Step 2
        pair = Mid$(h, i, 2)
        If pair Like "*[!0-9A-F]*" Then Err.Raise vbObjectError + 812, , "Invalid PO glyph."
        n = CLng("&H" & pair)
        If n < 32 And n <> 13 And n <> 10 Then Err.Raise vbObjectError + 813, , "Invalid PO control byte."
        result = result & ChrW(n)
    Next
    DecodeGlyph = result
End Function

Public Function DecodeUnicodeHex(ByVal h As String) As String
    Dim i As Long, wordHex As String, n As Long
    If Len(h) Mod 4 <> 0 Then Err.Raise vbObjectError + 823, , "Invalid Unicode payload."
    For i = 1 To Len(h) Step 4
        wordHex = Mid$(h, i, 4)
        If wordHex Like "*[!0-9A-F]*" Then Err.Raise vbObjectError + 824, , "Invalid Unicode hex."
        n = CLng("&H" & Left$(wordHex, 2)) * 256 + CLng("&H" & Right$(wordHex, 2))
        If n > 32767 Then n = n - 65536
        DecodeUnicodeHex = DecodeUnicodeHex & ChrW(n)
    Next i
End Function

Public Function ReadPurchasePDF(ByVal pdf As String, ByVal mode As String, ByRef errorText As String) As Boolean
    Dim fs As Object, sh As Object, temp As String, py As String, script As String
    Dim rc As Long, f As Integer, opened As Boolean, marker As String, s As String, caseFlag As String
    On Error GoTo Failed
    DraftReady = False
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FileExists(pdf) Then Err.Raise vbObjectError + 814, , "PDF not found."
    If LCase$(fs.GetExtensionName(pdf)) <> "pdf" Then Err.Raise vbObjectError + 815, , "Select a PDF."
    If mode <> "auto" And mode <> "unicode" And mode <> "tcvn3" Then Err.Raise vbObjectError + 816, , "Invalid vendor encoding."
    py = fs.BuildPath(App.Path, ".venv\Scripts\python.exe")
    script = fs.BuildPath(App.Path, "tools\po_guard.py")
    If Not fs.FileExists(py) Or Not fs.FileExists(script) Then Err.Raise vbObjectError + 817, , "Run SETUP_PDF_ENGINE.bat in the project folder first."
    temp = fs.BuildPath(fs.GetSpecialFolder(2).Path, fs.GetTempName)
    Set sh = CreateObject("WScript.Shell")
    rc = sh.Run(QuoteArg(py) & " -I " & QuoteArg(script) & " " & QuoteArg(pdf) & " " & QuoteArg(temp) & " --vendor-mode " & mode & " --protocol 4 --reference " & QuoteArg(fs.BuildPath(App.Path, "reference.json")), 0, True)
    If Not fs.FileExists(temp) Then Err.Raise vbObjectError + 818, , "PDF reader did not return a result."
    f = FreeFile
    Open temp For Input As #f
    opened = True
    Line Input #f, marker
    If marker = "ERROR" Then
        Line Input #f, s
        If Left$(s, 4) = "U16:" Then s = DecodeUnicodeHex(Mid$(s, 5))
        Err.Raise vbObjectError + 819, , s
    End If
    If rc <> 0 Or marker <> "SMILEPO4" Then Err.Raise vbObjectError + 820, , "Invalid PDF reader result."
    Line Input #f, Draft.OrderNo
    Line Input #f, Draft.OrderDate
    Line Input #f, Draft.DeliveryDate
    Line Input #f, Draft.Period
    Line Input #f, s
    Draft.VendorGlyph = DecodeGlyph(s)
    Line Input #f, s
    Draft.DescriptionGlyph = DecodeGlyph(s)
    Line Input #f, Draft.Total
    Line Input #f, Draft.RowCount
    Line Input #f, s
    Draft.RowsGlyph = DecodeGlyph(s)
    Line Input #f, Draft.VendorMode
    Line Input #f, caseFlag
    Draft.CaseFolded = (caseFlag = "1")
    Line Input #f, Draft.ReferenceStatus
    Line Input #f, Draft.CandidateVendorCode
    Line Input #f, s
    Draft.LineCheck = DecodeGlyph(s)
    Line Input #f, s
    Draft.VendorUnicode = DecodeUnicodeHex(s)
    Line Input #f, s
    Draft.DescriptionUnicode = DecodeUnicodeHex(s)
    Line Input #f, s
    Draft.RowsUnicode = DecodeUnicodeHex(s)
    If Len(Draft.OrderNo) = 0 Or Draft.OrderNo Like "*[!0-9]*" Then Err.Raise vbObjectError + 821, , "Invalid order number."
    If Not EOF(f) Then Err.Raise vbObjectError + 822, , "Unexpected payload fields."
    Close #f
    opened = False
    fs.DeleteFile temp, True
    DraftReady = True
    ReadPurchasePDF = True
    Exit Function
Failed:
    errorText = Err.Description
    DraftReady = False
    On Error Resume Next
    If opened Then Close #f
    If Len(temp) > 0 Then fs.DeleteFile temp, True
End Function

Public Function PickPDFs(ByVal owner As Long) As Collection
    Dim dlg As OPENFILENAME, parts() As String, i As Long
    Dim fs As Object, result As New Collection
    Set PickPDFs = result
    dlg.lStructSize = Len(dlg)
    dlg.hwndOwner = owner
    dlg.lpstrFilter = "PDF files (*.pdf)" & Chr$(0) & "*.pdf" & Chr$(0) & Chr$(0)
    dlg.nFilterIndex = 1
    dlg.lpstrFile = String$(32760, Chr$(0))
    dlg.nMaxFile = 32760
    dlg.lpstrTitle = "Select purchase order PDFs"
    dlg.Flags = &H80000 Or &H200 Or &H1000 Or &H800 Or &H8
    If GetOpenFileName(dlg) = 0 Then Exit Function
    parts = Split(dlg.lpstrFile, Chr$(0))
    If UBound(parts) < 1 Then Exit Function
    If Len(parts(1)) = 0 Then
        result.Add parts(0)
    Else
        Set fs = CreateObject("Scripting.FileSystemObject")
        For i = 1 To UBound(parts)
            If Len(parts(i)) = 0 Then Exit For
            result.Add fs.BuildPath(parts(0), parts(i))
        Next i
    End If
End Function

Public Sub CopyDraft(ByRef source As TPurchaseDraft, ByRef target As TPurchaseDraft)
    target.OrderNo = source.OrderNo
    target.OrderDate = source.OrderDate
    target.DeliveryDate = source.DeliveryDate
    target.Period = source.Period
    target.VendorGlyph = source.VendorGlyph
    target.DescriptionGlyph = source.DescriptionGlyph
    target.Total = source.Total
    target.RowCount = source.RowCount
    target.RowsGlyph = source.RowsGlyph
    target.VendorMode = source.VendorMode
    target.CaseFolded = source.CaseFolded
    target.ReferenceStatus = source.ReferenceStatus
    target.CandidateVendorCode = source.CandidateVendorCode
    target.LineCheck = source.LineCheck
    target.VendorUnicode = source.VendorUnicode
    target.DescriptionUnicode = source.DescriptionUnicode
    target.RowsUnicode = source.RowsUnicode
End Sub
