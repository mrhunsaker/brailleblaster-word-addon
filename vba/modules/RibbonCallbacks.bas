Attribute VB_Name = "RibbonCallbacks"
Option Explicit

Public gRibbon As Object

Public Sub BBOnLoad(ByVal ribbon As Object)
    Set gRibbon = ribbon
End Sub

Public Sub BBApplyNumericIndent(ByVal control As Object, ByVal selectedId As String, ByVal selectedIndex As Integer)
    Dim styleName As String
    styleName = BBIndentName(selectedId)
    If Len(styleName) = 0 Then
        MsgBox "Unknown numeric indent selection: " & selectedId, vbExclamation, "BrailleBlaster"
        Exit Sub
    End If
    On Error GoTo MissingStyle
    Selection.Paragraphs(1).Style = ActiveDocument.Styles(styleName)
    Exit Sub
MissingStyle:
    MsgBox "The exact paragraph style '" & styleName & "' is missing. Add it to the template; do not rename it.", vbExclamation, "BrailleBlaster"
End Sub

Private Function BBIndentName(ByVal itemId As String) As String
    Select Case itemId
        Case "i11": BBIndentName = "1-1"
        Case "i13": BBIndentName = "1-3"
        Case "i15": BBIndentName = "1-5"
        Case "i17": BBIndentName = "1-7"
        Case "i19": BBIndentName = "1-9"
        Case "i111": BBIndentName = "1-11"
        Case "i31": BBIndentName = "3-1"
        Case "i33": BBIndentName = "3-3"
        Case "i35": BBIndentName = "3-5"
        Case "i37": BBIndentName = "3-7"
        Case "i39": BBIndentName = "3-9"
        Case "i311": BBIndentName = "3-11"
        Case "i53": BBIndentName = "5-3"
        Case "i55": BBIndentName = "5-5"
        Case "i57": BBIndentName = "5-7"
        Case "i59": BBIndentName = "5-9"
        Case "i511": BBIndentName = "5-11"
        Case "i75": BBIndentName = "7-5"
        Case "i77": BBIndentName = "7-7"
        Case "i79": BBIndentName = "7-9"
        Case "i711": BBIndentName = "7-11"
        Case "i97": BBIndentName = "9-7"
        Case "i99": BBIndentName = "9-9"
        Case "i911": BBIndentName = "9-11"
        Case "i119": BBIndentName = "11-9"
        Case "i1111": BBIndentName = "11-11"
    End Select
End Function

Public Sub BBInsertPageBreak(ByVal control As Object)
    On Error GoTo Failed
    Selection.InsertBreak Type:=wdPageBreak
    Selection.Paragraphs(1).Style = "BB Page Break First Paragraph"
    Exit Sub
Failed:
    MsgBox "Could not insert and mark the page break. Confirm that the custom paragraph style exists.", vbExclamation, "BrailleBlaster"
End Sub

Public Sub BBInsertPrintPageMarker(ByVal control As Object)
    BBInsertPageMarker "BB Print Page Number", "[BB-PRINT-PAGE:", "print-page"
End Sub

Public Sub BBInsertReferencePageMarker(ByVal control As Object)
    BBInsertPageMarker "BB Reference Page Number", "[BB-REFERENCE-PAGE:", "reference-page"
End Sub

Private Sub BBInsertPageMarker(ByVal styleName As String, ByVal prefix As String, ByVal markerKind As String)
    Dim pageValue As String, markerText As String
    Dim insertAt As Long, markerRange As Range

    pageValue = InputBox("Place the cursor in the first paragraph on the page, then enter its literal " & markerKind & " value:", "BrailleBlaster")
    If Len(Trim$(pageValue)) = 0 Then Exit Sub

    On Error GoTo Failed
    insertAt = Selection.Paragraphs(1).Range.Start
    markerText = prefix & Trim$(pageValue) & "]"
    ActiveDocument.Range(insertAt, insertAt).InsertBefore markerText & vbCr
    Set markerRange = ActiveDocument.Range(insertAt, insertAt + Len(markerText) + 1)
    markerRange.Paragraphs(1).Style = ActiveDocument.Styles(styleName)
    Exit Sub
Failed:
    MsgBox "Could not insert marker. Confirm that the paragraph style '" & styleName & "' exists.", vbExclamation, "BrailleBlaster"
End Sub

Public Sub BBCheckTables(ByVal control As Object)
    Dim tbl As Table, report As String, idx As Long
    For Each tbl In ActiveDocument.Tables
        idx = idx + 1
        report = report & "Table " & idx & ": nesting level " & tbl.NestingLevel & _
                 "; uniform grid=" & CStr(tbl.Uniform) & "; rows=" & tbl.Rows.Count & vbCrLf
    Next tbl
    If Len(report) = 0 Then report = "No tables found."
    MsgBox report & vbCrLf & "This command audits only. Manually unmerge every cell and ensure each row has the same number of cells before import.", vbInformation, "BrailleBlaster table check"
End Sub

Public Sub BBPreflight(ByVal control As Object)
    Dim report As String, tbl As Table, sec As Section, hf As HeaderFooter, p As Paragraph
    Dim eqCount As Long, pageFields As Long, nonUniform As Long, nested As Long, unmarked As Long
    eqCount = ActiveDocument.OMaths.Count
    For Each tbl In ActiveDocument.Tables
        If tbl.NestingLevel > 1 Then nested = nested + 1
        If Not tbl.Uniform Then nonUniform = nonUniform + 1
    Next tbl
    For Each sec In ActiveDocument.Sections
        For Each hf In sec.Headers
            pageFields = pageFields + BBCountPageFields(hf.Range)
        Next hf
        For Each hf In sec.Footers
            pageFields = pageFields + BBCountPageFields(hf.Range)
        Next hf
    Next sec
    For Each p In ActiveDocument.Paragraphs
        If InStr(1, p.Range.Text, Chr(12), vbBinaryCompare) > 0 Then
            If p.Next Is Nothing Then
                unmarked = unmarked + 1
            ElseIf CStr(p.Next.Style) <> "BB Page Break First Paragraph" Then
                unmarked = unmarked + 1
            End If
        End If
    Next p
    report = "Native Word OMML equations: " & eqCount & vbCrLf & _
             "Non-uniform tables (possible merges): " & nonUniform & vbCrLf & _
             "Nested tables: " & nested & vbCrLf & _
             "PAGE fields in headers/footers: " & pageFields & vbCrLf & _
             "Page breaks without marked next paragraph: " & unmarked & vbCrLf & vbCrLf & _
             "Preflight is advisory. Validate the DOCX through Pandoc and BrailleBlaster."
    MsgBox report, vbInformation, "BrailleBlaster compatibility preflight"
End Sub

Private Function BBCountPageFields(ByVal rng As Range) As Long
    Dim f As Field
    For Each f In rng.Fields
        If InStr(1, f.Code.Text, "PAGE", vbTextCompare) > 0 Then BBCountPageFields = BBCountPageFields + 1
    Next f
End Function
