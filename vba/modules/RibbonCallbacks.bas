Attribute VB_Name = "RibbonCallbacks"
Option Explicit

Public gRibbon As Object

' Custom Ribbon images are BMP files in a sibling folder named
' BrailleBlasterRibbonIcons. LoadPicture supports BMP in desktop Word VBA.
Public Function BBGetImage(ByVal control As Object) As stdole.IPictureDisp
    Dim iconName As String, iconPath As String
    Select Case CStr(control.Id)
        Case "bbBreak": iconName = "bbBreak.bmp"
        Case "bbPrint": iconName = "bbPrint.bmp"
        Case "bbReference": iconName = "bbReference.bmp"
        Case "bbTables": iconName = "bbTables.bmp"
        Case "bbPreflight": iconName = "bbPreflight.bmp"
        Case Else: Exit Function
    End Select

    If Len(ThisDocument.Path) = 0 Then Exit Function
    iconPath = ThisDocument.Path & Application.PathSeparator & _
               "BrailleBlasterRibbonIcons" & Application.PathSeparator & iconName
    On Error Resume Next
    Set BBGetImage = LoadPicture(iconPath)
    On Error GoTo 0
End Function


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
    Dim pageStyle As Style
    On Error GoTo Failed
    If Selection.StoryType <> wdMainTextStory Then
        MsgBox "Page breaks can only be inserted in the main document body.", vbExclamation, "BrailleBlaster"
        Exit Sub
    End If
    If Selection.Information(wdWithInTable) Then
        MsgBox "Insert a body paragraph before the table, then place the page break there.", vbExclamation, "BrailleBlaster"
        Exit Sub
    End If
    If Selection.Start <> Selection.Paragraphs(1).Range.Start Then
        MsgBox "Place the cursor at the beginning of the paragraph that must start on the new page.", vbExclamation, "BrailleBlaster"
        Exit Sub
    End If
    Set pageStyle = ActiveDocument.Styles("BB Page Break First Paragraph")
    Selection.InsertBreak Type:=wdPageBreak
    Selection.Collapse Direction:=wdCollapseEnd
    Selection.Paragraphs(1).Style = pageStyle
    Exit Sub
Failed:
    MsgBox "Could not insert and mark the page break. Confirm that the custom paragraph style exists.", vbExclamation, "BrailleBlaster"
End Sub

Public Sub BBInsertPrintPageMarker(ByVal control As Object)
    BBInsertPageMarker "BB Print Page Number", "print-page"
End Sub

Public Sub BBInsertReferencePageMarker(ByVal control As Object)
    BBInsertPageMarker "BB Reference Page Number", "reference-page"
End Sub

Private Sub BBInsertPageMarker(ByVal styleName As String, ByVal markerKind As String)
    Dim pageValue As String, markerText As String
    Dim insertAt As Long, markerRange As Range, markerStyle As Style

    pageValue = InputBox("Place the cursor in the first paragraph on the page, then enter its literal " & markerKind & " value:", "BrailleBlaster")
    If Len(Trim$(pageValue)) = 0 Then Exit Sub
    If Not BBIsValidPageLabel(pageValue) Then
        MsgBox "Enter one page label using only letters, digits, periods, or hyphens.", vbExclamation, "BrailleBlaster"
        Exit Sub
    End If

    On Error GoTo Failed
    If Selection.StoryType <> wdMainTextStory Then
        MsgBox "Print-page markers must be inserted in the main document body, not a header or footer.", vbExclamation, "BrailleBlaster"
        Exit Sub
    End If
    If Selection.Information(wdWithInTable) Then
        MsgBox "Insert a body paragraph before the table, then place the page marker there.", vbExclamation, "BrailleBlaster"
        Exit Sub
    End If
    Set markerStyle = ActiveDocument.Styles(styleName)
    insertAt = Selection.Paragraphs(1).Range.Start
    markerText = Trim$(pageValue)
    ActiveDocument.Range(insertAt, insertAt).InsertBefore markerText & vbCr
    Set markerRange = ActiveDocument.Range(insertAt, insertAt + Len(markerText) + 1)
    markerRange.Paragraphs(1).Style = markerStyle
    Exit Sub
Failed:
    MsgBox "Could not insert marker. Confirm that the paragraph style '" & styleName & "' exists.", vbExclamation, "BrailleBlaster"
End Sub

Public Sub BBCheckTables(ByVal control As Object)
    Dim tbl As Table, report As String, idx As Long
    For Each tbl In ActiveDocument.Tables
        idx = idx + 1
        report = report & "Table " & idx & ": nesting level " & tbl.NestingLevel & _
                 "; uniform grid=" & CStr(BBTableIsUniform(tbl)) & "; rows=" & BBTableRowCount(tbl) & vbCrLf
    Next tbl
    If Len(report) = 0 Then report = "No tables found."
    MsgBox report & vbCrLf & "This command audits only. Manually unmerge every cell and ensure each row has the same number of cells before import.", vbInformation, "BrailleBlaster table check"
End Sub

Public Sub BBPreflight(ByVal control As Object)
    Dim report As String, tbl As Table, sec As Section, hf As HeaderFooter, p As Paragraph
    Dim eqCount As Long, pageFields As Long, nonUniform As Long, nested As Long, unmarked As Long
    Dim printMarkers As Long, referenceMarkers As Long, malformedMarkers As Long
    eqCount = ActiveDocument.OMaths.Count
    For Each tbl In ActiveDocument.Tables
        If tbl.NestingLevel > 1 Then nested = nested + 1
        If Not BBTableIsUniform(tbl) Then nonUniform = nonUniform + 1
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
        If CStr(p.Style) = "BB Print Page Number" Then
            printMarkers = printMarkers + 1
            If Not BBIsValidPageLabel(p.Range.Text) Then malformedMarkers = malformedMarkers + 1
        ElseIf CStr(p.Style) = "BB Reference Page Number" Then
            referenceMarkers = referenceMarkers + 1
            If Not BBIsValidPageLabel(p.Range.Text) Then malformedMarkers = malformedMarkers + 1
        End If
        If InStr(1, p.Range.Text, Chr(12), vbBinaryCompare) > 0 Then
            If CStr(p.Style) <> "BB Page Break First Paragraph" Then
                unmarked = unmarked + 1
            End If
        End If
    Next p
    report = "Native Word OMML equations: " & eqCount & vbCrLf & _
             "Non-uniform tables (possible merges): " & nonUniform & vbCrLf & _
             "Nested tables: " & nested & vbCrLf & _
             "PAGE fields in headers/footers: " & pageFields & vbCrLf & _
             "Print page markers in body: " & printMarkers & vbCrLf & _
             "Reference page markers in body: " & referenceMarkers & vbCrLf & _
             "Malformed page markers: " & malformedMarkers & vbCrLf & _
             "Page breaks without marked next paragraph: " & unmarked & vbCrLf & vbCrLf & _
             "Preflight is advisory. Validate the DOCX through Pandoc and BrailleBlaster."
    MsgBox report, vbInformation, "BrailleBlaster compatibility preflight"
End Sub



Private Function BBTableRowCount(ByVal tbl As Table) As String
    On Error Resume Next
    BBTableRowCount = CStr(tbl.Rows.Count)
    If Err.Number <> 0 Then
        Err.Clear
        BBTableRowCount = "unavailable (vertically merged cells)"
    End If
    On Error GoTo 0
End Function

Private Function BBTableIsUniform(ByVal tbl As Table) As Boolean
    On Error Resume Next
    BBTableIsUniform = tbl.Uniform
    If Err.Number <> 0 Then
        Err.Clear
        BBTableIsUniform = False
    End If
    On Error GoTo 0
End Function

Private Function BBIsValidPageLabel(ByVal rawValue As String) As Boolean
    Dim value As String, i As Long, codePoint As Long
    value = Replace(Replace(rawValue, vbCr, ""), vbLf, "")
    value = Trim$(value)
    If Len(value) = 0 Then Exit Function
    For i = 1 To Len(value)
        codePoint = AscW(Mid$(value, i, 1))
        If Not ((codePoint >= 48 And codePoint <= 57) Or _
                (codePoint >= 65 And codePoint <= 90) Or _
                (codePoint >= 97 And codePoint <= 122) Or _
                codePoint = 45 Or codePoint = 46) Then Exit Function
    Next i
    BBIsValidPageLabel = True
End Function

Private Function BBCountPageFields(ByVal rng As Range) As Long
    Dim f As Field, fieldCode As String, firstToken As String
    For Each f In rng.Fields
        fieldCode = UCase$(Trim$(f.Code.Text))
        If InStr(1, fieldCode, " ", vbBinaryCompare) > 0 Then
            firstToken = Left$(fieldCode, InStr(1, fieldCode, " ", vbBinaryCompare) - 1)
        Else
            firstToken = fieldCode
        End If
        If firstToken = "PAGE" Then BBCountPageFields = BBCountPageFields + 1
    Next f
End Function


' Applies every BANA style exposed by the generated Ribbon galleries.
Public Sub BBApplyCatalogStyle(ByVal control As Object, ByVal selectedId As String, ByVal selectedIndex As Integer)
    Dim styleName As String
    If Left$(selectedId, 4) = "fam_" Then
        styleName = Mid$(selectedId, 5)
        styleName = Replace(styleName, "_", "-")
    ElseIf Left$(selectedId, 4) = "sem_" Then
        styleName = BBSemanticStyle(selectedIndex)
    End If
    If Len(styleName) = 0 Then
        MsgBox "Unknown BANA style selection: " & selectedId, vbExclamation, "BrailleBlaster"
        Exit Sub
    End If
    On Error GoTo MissingStyle
    Selection.Paragraphs(1).Style = ActiveDocument.Styles(styleName)
    Exit Sub
MissingStyle:
    MsgBox "The exact paragraph style '" & styleName & "' is missing. Add it to the template; do not rename it.", vbExclamation, "BrailleBlaster"
End Sub

Private Function BBSemanticStyle(ByVal selectedIndex As Integer) As String
    Select Case selectedIndex
        Case 0: BBSemanticStyle = "DEFAULT"
        Case 1: BBSemanticStyle = "Span"
        Case 2: BBSemanticStyle = "Sidebar"
        Case 3: BBSemanticStyle = "Base box"
        Case 4: BBSemanticStyle = "Heading"
        Case 5: BBSemanticStyle = "Dont Split"
        Case 6: BBSemanticStyle = "List Item"
        Case 7: BBSemanticStyle = "Base Glossary Term"
        Case 8: BBSemanticStyle = "Exercise Item"
        Case 9: BBSemanticStyle = "matrix"
        Case 10: BBSemanticStyle = "none"
        Case 11: BBSemanticStyle = "Table"
        Case 12: BBSemanticStyle = "Listed Table"
        Case 13: BBSemanticStyle = "Simple Table"
        Case 14: BBSemanticStyle = "Facing Table"
        Case 15: BBSemanticStyle = "Stairstep Table"
        Case 16: BBSemanticStyle = "Linear Table"
        Case 17: BBSemanticStyle = "Spatial Math"
        Case 18: BBSemanticStyle = "Spatial Math Line Break"
        Case 19: BBSemanticStyle = "Number Line"
        Case 20: BBSemanticStyle = "Matrix"
        Case 21: BBSemanticStyle = "Template"
        Case 22: BBSemanticStyle = "Spatial Grid"
        Case 23: BBSemanticStyle = "TableRow"
        Case 24: BBSemanticStyle = "TableCell"
        Case 25: BBSemanticStyle = "TopBox"
        Case 26: BBSemanticStyle = "TRNote"
        Case 27: BBSemanticStyle = "TPage"
        Case 28: BBSemanticStyle = "TPageElement"
        Case 29: BBSemanticStyle = "TPageElement 3-1"
        Case 30: BBSemanticStyle = "Transcriber Notes TPage Element"
        Case 31: BBSemanticStyle = "TPage Heading"
        Case 32: BBSemanticStyle = "Special Symbol Heading"
        Case 33: BBSemanticStyle = "lineBreak"
        Case 34: BBSemanticStyle = "defaultBook"
        Case 35: BBSemanticStyle = "Volume End"
        Case 36: BBSemanticStyle = "Volume"
        Case 37: BBSemanticStyle = "Base Play"
        Case 38: BBSemanticStyle = "Prose Play"
        Case 39: BBSemanticStyle = "Blocked Text"
        Case 40: BBSemanticStyle = "Blocked Text Skip"
        Case 41: BBSemanticStyle = "Body Text"
        Case 42: BBSemanticStyle = "Centered Text"
        Case 43: BBSemanticStyle = "Displayed 3-5"
        Case 44: BBSemanticStyle = "Displayed Blocked Text"
        Case 45: BBSemanticStyle = "Displayed Body Text"
        Case 46: BBSemanticStyle = "Caption"
        Case 47: BBSemanticStyle = "Description"
        Case 48: BBSemanticStyle = "Centered Heading"
        Case 49: BBSemanticStyle = "Cell 5 Heading"
        Case 50: BBSemanticStyle = "Cell 7 Heading"
        Case 51: BBSemanticStyle = "List Tag"
        Case 52: BBSemanticStyle = "Poetic Stanza"
        Case 53: BBSemanticStyle = "Directions"
        Case 54: BBSemanticStyle = "Directions 7-5"
        Case 55: BBSemanticStyle = "Incidental Note with Heading"
        Case 56: BBSemanticStyle = "Incidental Note without Heading"
        Case 57: BBSemanticStyle = "Footnote"
        Case 58: BBSemanticStyle = "Prose Play 1-3"
        Case 59: BBSemanticStyle = "Prose Play 5-3"
        Case 60: BBSemanticStyle = "Stage Directions 7-7"
        Case 61: BBSemanticStyle = "Stage Directions 9-7"
        Case 62: BBSemanticStyle = "Verse Play 1-5"
        Case 63: BBSemanticStyle = "Verse Play 3-5"
        Case 64: BBSemanticStyle = "TOC Centered Heading"
        Case 65: BBSemanticStyle = "TOC Centered Heading NB"
        Case 66: BBSemanticStyle = "TOC Cell 5 Heading"
        Case 67: BBSemanticStyle = "TOC Cell 7 Heading"
        Case 68: BBSemanticStyle = "TOC Page"
        Case 69: BBSemanticStyle = "Volume TOC"
        Case 70: BBSemanticStyle = "TOC Volume Split"
        Case 71: BBSemanticStyle = "TOC"
        Case 72: BBSemanticStyle = "Alphabetic Division"
        Case 73: BBSemanticStyle = "Attribution"
        Case 74: BBSemanticStyle = "Box"
        Case 75: BBSemanticStyle = "Color Box"
        Case 76: BBSemanticStyle = "Source Citation"
        Case 77: BBSemanticStyle = "Full Box"
        Case 78: BBSemanticStyle = "Color Full Box"
        Case 79: BBSemanticStyle = "Guide Word"
        Case 80: BBSemanticStyle = "Line Number"
        Case 81: BBSemanticStyle = "Note Separation Line"
        Case 82: BBSemanticStyle = "Note Separation Line No Blank"
        Case 83: BBSemanticStyle = "Prose"
        Case 84: BBSemanticStyle = "Math"
        Case 85: BBSemanticStyle = "Page"
        Case 86: BBSemanticStyle = "Line Break"
        Case 87: BBSemanticStyle = "Image Placeholder"
        Case 88: BBSemanticStyle = "Table TN Heading"
        Case 89: BBSemanticStyle = "Double Spaced"
    End Select
End Function
