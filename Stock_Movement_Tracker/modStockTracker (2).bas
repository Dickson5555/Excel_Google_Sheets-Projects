Attribute VB_Name = "modStockTracker"
Option Explicit
'==========================================================================
'  STOCK MOVEMENT TRACKER - macros
'  Sheets expected: Dashboard, Entry Form, Movement Log, Lists
'  Table expected : tblLog on 'Movement Log' (headers in row 5)
'==========================================================================
Private Const SH_DASH As String = "Dashboard"
Private Const SH_FORM As String = "Entry Form"
Private Const SH_LOG As String = "Movement Log"
Private Const SH_LISTS As String = "Lists"
Private Const TBL_NAME As String = "tblLog"

Private Const COL_ID As Long = 1
Private Const COL_NAME As Long = 2
Private Const COL_DEPT As Long = 3
Private Const COL_CAT As Long = 4
Private Const COL_ITEM As Long = 5
Private Const COL_QTY As Long = 6
Private Const COL_OUT As Long = 7
Private Const COL_COND_OUT As Long = 8
Private Const COL_RET As Long = 9
Private Const COL_COND_IN As Long = 10
Private Const COL_STATUS As Long = 11
Private Const COL_DAYS As Long = 12
Private Const COL_CHANGE As Long = 13
Private Const COL_REMARKS As Long = 14

Private Const FMT_DT As String = "dd-mmm-yyyy hh:mm"

'--------------------------------------------------------------------------
'  1. ISSUE AN ITEM
'--------------------------------------------------------------------------
Public Sub SaveIssue()
    Dim wsF As Worksheet, wsL As Worksheet, lo As ListObject, lr As ListRow
    Dim nm As String, dept As String, cat As String, itm As String
    Dim cond As String, remarks As String, missing As String, newID As String
    Dim dt As Date, r As Long

    Set wsF = ThisWorkbook.Worksheets(SH_FORM)
    Set wsL = ThisWorkbook.Worksheets(SH_LOG)
    Set lo = wsL.ListObjects(TBL_NAME)

    nm = Trim$(CStr(wsF.Range("C6").Value))
    dept = Trim$(CStr(wsF.Range("C7").Value))
    cat = Trim$(CStr(wsF.Range("C8").Value))
    itm = Trim$(CStr(wsF.Range("C9").Value))
    cond = Trim$(CStr(wsF.Range("C12").Value))
    remarks = Trim$(CStr(wsF.Range("C13").Value))

    If nm = "" Then missing = missing & vbLf & "  - Name"
    If dept = "" Then missing = missing & vbLf & "  - Department"
    If cat = "" Then missing = missing & vbLf & "  - Category"
    If itm = "" Then missing = missing & vbLf & "  - Item"
    If cond = "" Then missing = missing & vbLf & "  - Condition Out"
    If Len(missing) > 0 Then
        MsgBox "Please complete the following:" & missing, vbExclamation, "Missing information"
        Exit Sub
    End If

    If Not QtyValid(wsF.Range("C10").Value) Then
        MsgBox "Quantity must be a whole number greater than zero.", vbExclamation, "Invalid quantity"
        wsF.Range("C10").Select
        Exit Sub
    End If

    If IsEmpty(wsF.Range("C11").Value) Then
        dt = Now
    ElseIf IsDate(wsF.Range("C11").Value) Then
        dt = CDate(wsF.Range("C11").Value)
    Else
        MsgBox "Date/Time Issued is not a valid date.", vbExclamation, "Invalid date"
        wsF.Range("C11").Select
        Exit Sub
    End If

    Application.ScreenUpdating = False
    newID = NextTxnID(lo)
    Set lr = GetNextRow(lo)
    r = lr.Range.Row

    With wsL
        .Cells(r, COL_ID).Value = newID
        .Cells(r, COL_NAME).Value = nm
        .Cells(r, COL_DEPT).Value = dept
        .Cells(r, COL_CAT).Value = cat
        .Cells(r, COL_ITEM).Value = itm
        .Cells(r, COL_QTY).Value = CLng(wsF.Range("C10").Value)
        .Cells(r, COL_OUT).Value = dt
        .Cells(r, COL_OUT).NumberFormat = FMT_DT
        .Cells(r, COL_COND_OUT).Value = cond
        .Cells(r, COL_REMARKS).Value = remarks
        .Cells(r, COL_RET).NumberFormat = FMT_DT
    End With
    WriteFormulas wsL, r
    Application.Calculate

    ClearIssueForm
    wsF.Activate
    wsF.Range("C6").Select
    Application.ScreenUpdating = True
    MsgBox "Issue recorded." & vbLf & vbLf & "Transaction ID: " & newID & vbLf & _
           itm & "  x " & wsL.Cells(r, COL_QTY).Value & "  >  " & nm, vbInformation, "Saved"
End Sub

'--------------------------------------------------------------------------
'  2. RETURN AN ITEM
'--------------------------------------------------------------------------
Public Sub ProcessReturn()
    Dim wsF As Worksheet, wsL As Worksheet, lo As ListObject, found As Range
    Dim id As String, cond As String, retNote As String, existing As String, chg As String
    Dim dt As Date, r As Long

    Set wsF = ThisWorkbook.Worksheets(SH_FORM)
    Set wsL = ThisWorkbook.Worksheets(SH_LOG)
    Set lo = wsL.ListObjects(TBL_NAME)

    id = Trim$(CStr(wsF.Range("F6").Value))
    If id = "" Then
        MsgBox "Select a Transaction ID first.", vbExclamation, "Missing information"
        wsF.Range("F6").Select
        Exit Sub
    End If
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Set found = lo.ListColumns(COL_ID).DataBodyRange.Find(What:=id, LookIn:=xlValues, _
                                                         LookAt:=xlWhole, MatchCase:=False)
    If found Is Nothing Then
        MsgBox "Transaction " & id & " was not found in the log.", vbExclamation, "Not found"
        Exit Sub
    End If
    r = found.Row

    If Len(CStr(wsL.Cells(r, COL_RET).Value)) > 0 Then
        MsgBox id & " was already returned on " & Format$(wsL.Cells(r, COL_RET).Value, FMT_DT) & ".", _
               vbExclamation, "Already returned"
        Exit Sub
    End If

    cond = Trim$(CStr(wsF.Range("F16").Value))
    If cond = "" Then
        MsgBox "Please select the Condition Returned.", vbExclamation, "Missing information"
        wsF.Range("F16").Select
        Exit Sub
    End If

    If IsEmpty(wsF.Range("F15").Value) Then
        dt = Now
    ElseIf IsDate(wsF.Range("F15").Value) Then
        dt = CDate(wsF.Range("F15").Value)
    Else
        MsgBox "Date/Time Returned is not a valid date.", vbExclamation, "Invalid date"
        wsF.Range("F15").Select
        Exit Sub
    End If

    If dt < CDate(wsL.Cells(r, COL_OUT).Value) Then
        MsgBox "The return date cannot be earlier than the issue date (" & _
               Format$(wsL.Cells(r, COL_OUT).Value, FMT_DT) & ").", vbExclamation, "Check date"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    wsL.Cells(r, COL_RET).Value = dt
    wsL.Cells(r, COL_RET).NumberFormat = FMT_DT
    wsL.Cells(r, COL_COND_IN).Value = cond

    retNote = Trim$(CStr(wsF.Range("F17").Value))
    If retNote <> "" Then
        existing = CStr(wsL.Cells(r, COL_REMARKS).Value)
        If existing <> "" Then existing = existing & " | "
        wsL.Cells(r, COL_REMARKS).Value = existing & "Return: " & retNote
    End If

    Application.Calculate
    chg = CStr(wsL.Cells(r, COL_CHANGE).Value)
    ClearReturnForm
    Application.ScreenUpdating = True

    If chg = "Deteriorated" Then
        MsgBox id & " returned - CONDITION DETERIORATED" & vbLf & _
               "(" & wsL.Cells(r, COL_COND_OUT).Value & "  >  " & cond & ")", vbExclamation, "Return recorded"
    Else
        MsgBox id & " returned successfully." & vbLf & "Condition: " & cond & _
               IIf(chg <> "", "  (" & chg & ")", ""), vbInformation, "Return recorded"
    End If
End Sub

'--------------------------------------------------------------------------
'  FORM HELPERS
'--------------------------------------------------------------------------
Public Sub ClearIssueForm()
    ThisWorkbook.Worksheets(SH_FORM).Range("C6:C13").ClearContents
End Sub

Public Sub ClearReturnForm()
    With ThisWorkbook.Worksheets(SH_FORM)
        .Range("F5:F6").ClearContents
        .Range("F15:F17").ClearContents
    End With
End Sub

Private Function QtyValid(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then Exit Function
    If Not IsNumeric(v) Then Exit Function
    If CDbl(v) <= 0 Then Exit Function
    If CDbl(v) <> Int(CDbl(v)) Then Exit Function
    QtyValid = True
End Function

Private Function NextTxnID(lo As ListObject) As String
    Dim c As Range, n As Long, mx As Long
    If Not lo.DataBodyRange Is Nothing Then
        For Each c In lo.ListColumns(COL_ID).DataBodyRange.Cells
            If Left$(CStr(c.Value), 4) = "TXN-" Then
                n = Val(Mid$(CStr(c.Value), 5))
                If n > mx Then mx = n
            End If
        Next c
    End If
    NextTxnID = "TXN-" & Format$(mx + 1, "0000")
End Function

'Re-use the single empty row left after ResetLog, otherwise add a new row
Private Function GetNextRow(lo As ListObject) As ListRow
    If lo.ListRows.Count = 1 Then
        If Len(CStr(lo.ListRows(1).Range.Cells(1, COL_ID).Value)) = 0 Then
            Set GetNextRow = lo.ListRows(1)
            Exit Function
        End If
    End If
    Set GetNextRow = lo.ListRows.Add
End Function

Private Sub WriteFormulas(ws As Worksheet, ByVal r As Long)
    ws.Cells(r, COL_STATUS).Formula = "=IF(B" & r & "="""","""",IF(I" & r & "<>"""",""Returned"",IF(TODAY()-G" & r & ">OverdueDays,""Overdue"",""Issued"")))"
    ws.Cells(r, COL_DAYS).Formula = "=IF(B" & r & "="""","""",IF(I" & r & "<>"""",INT(I" & r & "-G" & r & "),INT(TODAY()-G" & r & ")))"
    ws.Cells(r, COL_CHANGE).Formula = "=IF(OR(B" & r & "="""",I" & r & "=""""),"""",IFERROR(IF(OR(H" & r & "=""N/A"",J" & r & "=""N/A""),""N/A""," & _
        "IF(MATCH(J" & r & ",list_Conds,0)>MATCH(H" & r & ",list_Conds,0),""Deteriorated""," & _
        "IF(MATCH(J" & r & ",list_Conds,0)<MATCH(H" & r & ",list_Conds,0),""Improved"",""Same""))),""Check""))"
End Sub

'--------------------------------------------------------------------------
'  LOG TOOLS
'--------------------------------------------------------------------------
Public Sub ShowAllRecords()
    GoToLog
    On Error Resume Next
    ThisWorkbook.Worksheets(SH_LOG).ListObjects(TBL_NAME).AutoFilter.ShowAllData
    On Error GoTo 0
End Sub

Public Sub ShowOutstanding()
    GoToLog
    ThisWorkbook.Worksheets(SH_LOG).ListObjects(TBL_NAME).Range.AutoFilter _
        Field:=COL_STATUS, Criteria1:=Array("Issued", "Overdue"), Operator:=xlFilterValues
End Sub

Public Sub ShowOverdue()
    GoToLog
    ThisWorkbook.Worksheets(SH_LOG).ListObjects(TBL_NAME).Range.AutoFilter _
        Field:=COL_STATUS, Criteria1:="Overdue"
End Sub

Public Sub SaveBackup()
    Dim f As String
    If ThisWorkbook.Path = "" Then
        MsgBox "Please save the workbook first.", vbExclamation
        Exit Sub
    End If
    f = ThisWorkbook.Path & Application.PathSeparator & "Backup_" & _
        Format$(Now, "yyyymmdd_hhnn") & "_" & ThisWorkbook.Name
    ThisWorkbook.SaveCopyAs f
    MsgBox "Backup saved:" & vbLf & f, vbInformation, "Backup"
End Sub

Public Sub ResetLog()
    Dim lo As ListObject, n As Long
    If MsgBox("This will DELETE ALL records in the Movement Log." & vbLf & _
              "Tip: run SaveBackup first." & vbLf & vbLf & "Continue?", _
              vbYesNo + vbExclamation + vbDefaultButton2, "Reset log") <> vbYes Then Exit Sub
    If MsgBox("Are you absolutely sure? This cannot be undone.", _
              vbYesNo + vbCritical + vbDefaultButton2, "Final confirmation") <> vbYes Then Exit Sub

    Set lo = ThisWorkbook.Worksheets(SH_LOG).ListObjects(TBL_NAME)
    Application.ScreenUpdating = False
    On Error Resume Next
    lo.AutoFilter.ShowAllData
    On Error GoTo 0
    n = lo.ListRows.Count
    If n > 1 Then lo.DataBodyRange.Offset(1, 0).Resize(n - 1).Delete xlShiftUp
    With lo.DataBodyRange.Rows(1)
        .Cells(1, COL_ID).Resize(1, COL_COND_IN).ClearContents
        .Cells(1, COL_REMARKS).ClearContents
    End With
    Application.ScreenUpdating = True
    MsgBox "Log cleared.", vbInformation
End Sub

'--------------------------------------------------------------------------
'  LISTS
'--------------------------------------------------------------------------
Public Sub AddCategory()
    Dim ws As Worksheet, nm As String, nextRow As Long, nextCol As Long, colL As String
    Set ws = ThisWorkbook.Worksheets(SH_LISTS)
    nm = Trim$(InputBox("Name of the new category:", "Add category"))
    If nm = "" Then Exit Sub
    If Not IsError(Application.Match(nm, ws.Range("F5:F44"), 0)) Then
        MsgBox "That category already exists.", vbExclamation
        Exit Sub
    End If
    nextRow = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row + 1
    nextCol = ws.Cells(4, ws.Columns.Count).End(xlToLeft).Column + 1
    ws.Cells(nextRow, "F").Value = nm
    ws.Cells(nextRow, "F").Font.Color = RGB(0, 0, 255)
    ws.Cells(4, nextCol - 1).Copy
    ws.Cells(4, nextCol).PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
    ws.Columns(nextCol).ColumnWidth = 22
    ws.Cells(4, nextCol).Value = nm
    colL = Split(ws.Cells(1, nextCol).Address(True, False), "$")(0)
    MsgBox "Category added. Now type its items under the new header in column " & colL & _
           " on the Lists sheet.", vbInformation
End Sub

'--------------------------------------------------------------------------
'  ONE-TIME: ADD THE SEARCH BOX TO AN EXISTING COPY  (run once)
'  New copies of the workbook already include it.
'--------------------------------------------------------------------------
Public Sub Setup_Search()
    Dim wsF As Worksheet, wsL As Worksheet
    Dim a As String, b As String, c As String, e As String, k As String, cond As String

    Set wsF = ThisWorkbook.Worksheets(SH_FORM)
    Set wsL = ThisWorkbook.Worksheets(SH_LISTS)
    Application.ScreenUpdating = False

    ' --- search row on the Entry Form (row 5)
    wsF.Rows(5).RowHeight = 28
    wsF.Range("E6:F6").Copy
    wsF.Range("E5:F5").PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
    wsF.Range("E5").Value = "Search ID / name / item"
    wsF.Range("E5").Font.Size = 9
    wsF.Range("E5").Font.Color = RGB(42, 157, 143)
    wsF.Range("F5").ClearContents
    wsF.Range("F5").NumberFormat = "General"

    ' --- helper list on the Lists sheet (open transactions matching the search)
    a = "'Movement Log'!$A$6:$A$2000"
    b = "'Movement Log'!$B$6:$B$2000"
    c = "'Movement Log'!$C$6:$C$2000"
    e = "'Movement Log'!$E$6:$E$2000"
    k = "'Movement Log'!$K$6:$K$2000"
    cond = "((" & a & "<>"""")*(" & k & "<>""Returned"")*(('Entry Form'!$F$5="""")" & _
           "+ISNUMBER(SEARCH('Entry Form'!$F$5," & a & "&"" ""&" & b & "&"" ""&" & c & "&"" ""&" & e & "))>0))"

    wsL.Range("AB3").Value = "Open transactions matching the search box (automatic - do not edit)"
    wsL.Range("AC3").Value = "row index (helper)"
    wsL.Range("AB3:AC3").Font.Size = 8
    wsL.Range("AC5:AC204").Formula = "=SUMPRODUCT(LARGE(" & cond & "*(ROW(" & a & ")-5),ROWS($AC$5:AC5)))"
    wsL.Range("AB5:AB204").Formula = "=IF(AC5=0,"""",INDEX(" & a & ",AC5))"
    wsL.Range("AB5:AB204").Font.Size = 8
    wsL.Columns("AB").ColumnWidth = 16
    wsL.Columns("AC").Hidden = True

    ' --- name + dropdown
    ThisWorkbook.Names.Add Name:="list_TxnOpen", _
        RefersTo:="=OFFSET(Lists!$AB$5,0,0,MAX(1,COUNTIF(Lists!$AB$5:$AB$204,""?*"")),1)"
    With wsF.Range("F6").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=list_TxnOpen"
        .IgnoreBlank = True
        .InCellDropdown = True
        .ErrorTitle = "Transaction ID"
        .ErrorMessage = "Pick an OPEN transaction from the list (type in the Search box above to narrow it down)."
    End With

    Application.ScreenUpdating = True
    MsgBox "Search is ready." & vbLf & "Type part of an ID, name or item in the Search box, " & _
           "then open the Transaction ID dropdown.", vbInformation
End Sub

'--------------------------------------------------------------------------
'  AFTER PASTING YOUR OWN RECORDS INTO THE LOG (columns A-J and N only)
'  Assigns missing Txn IDs, fills Status / Days Out / Condition Change,
'  and reports values that do not match the Lists sheet.
'--------------------------------------------------------------------------
Public Sub PrepareImportedRows()
    Dim ws As Worksheet, wl As Worksheet, lo As ListObject, c As Range, r As Long
    Dim nextN As Long, nRows As Long, nIds As Long
    Dim badDept As Long, badCat As Long, badCondO As Long, badCondI As Long, badDate As Long
    Dim msg As String

    Set ws = ThisWorkbook.Worksheets(SH_LOG)
    Set wl = ThisWorkbook.Worksheets(SH_LISTS)
    Set lo = ws.ListObjects(TBL_NAME)
    If lo.DataBodyRange Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    nextN = Val(Mid$(NextTxnID(lo), 5))

    For Each c In lo.ListColumns(COL_ID).DataBodyRange.Cells
        r = c.Row
        If Len(Trim$(CStr(ws.Cells(r, COL_NAME).Value))) > 0 Then
            If Len(CStr(c.Value)) = 0 Then
                c.Value = "TXN-" & Format$(nextN, "0000")
                nextN = nextN + 1
                nIds = nIds + 1
            End If
            WriteFormulas ws, r
            ws.Cells(r, COL_OUT).NumberFormat = FMT_DT
            ws.Cells(r, COL_RET).NumberFormat = FMT_DT
            nRows = nRows + 1

            If IsError(Application.Match(CStr(ws.Cells(r, COL_DEPT).Value), wl.Range("D5:D44"), 0)) Then badDept = badDept + 1
            If IsError(Application.Match(CStr(ws.Cells(r, COL_CAT).Value), wl.Range("F5:F44"), 0)) Then badCat = badCat + 1
            If IsError(Application.Match(CStr(ws.Cells(r, COL_COND_OUT).Value), wl.Range("H5:H24"), 0)) Then badCondO = badCondO + 1
            If Len(CStr(ws.Cells(r, COL_COND_IN).Value)) > 0 Then
                If IsError(Application.Match(CStr(ws.Cells(r, COL_COND_IN).Value), wl.Range("H5:H24"), 0)) Then badCondI = badCondI + 1
            End If
            If Not IsRealDate(ws.Cells(r, COL_OUT).Value) Then badDate = badDate + 1
            If Len(CStr(ws.Cells(r, COL_RET).Value)) > 0 Then
                If Not IsRealDate(ws.Cells(r, COL_RET).Value) Then badDate = badDate + 1
            End If
        End If
    Next c

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    msg = nRows & " rows prepared (" & nIds & " new Txn IDs assigned)."
    If badDept + badCat + badCondO + badCondI + badDate > 0 Then
        msg = msg & vbLf & vbLf & "Please check - these values do not match the Lists sheet / are not real dates:"
        If badDept > 0 Then msg = msg & vbLf & "  - Department: " & badDept & " row(s)"
        If badCat > 0 Then msg = msg & vbLf & "  - Category: " & badCat & " row(s)"
        If badCondO > 0 Then msg = msg & vbLf & "  - Condition Out: " & badCondO & " row(s)"
        If badCondI > 0 Then msg = msg & vbLf & "  - Condition Returned: " & badCondI & " row(s)"
        If badDate > 0 Then msg = msg & vbLf & "  - Dates stored as text: " & badDate & " cell(s)"
        msg = msg & vbLf & vbLf & "Fix the spelling (or add the value to the Lists sheet) so the Dashboard counts them."
        MsgBox msg, vbExclamation, "Import check"
    Else
        MsgBox msg & vbLf & "Everything matches the Lists sheet.", vbInformation, "Import check"
    End If
End Sub

Private Function IsRealDate(ByVal v As Variant) As Boolean
    IsRealDate = (VarType(v) = vbDate) Or (VarType(v) = vbDouble)
End Function

'--------------------------------------------------------------------------
'  NAVIGATION
'--------------------------------------------------------------------------
Public Sub GoToDashboard()
    ThisWorkbook.Worksheets(SH_DASH).Activate
End Sub
Public Sub GoToForm()
    ThisWorkbook.Worksheets(SH_FORM).Activate
End Sub
Public Sub GoToLog()
    ThisWorkbook.Worksheets(SH_LOG).Activate
End Sub

'--------------------------------------------------------------------------
'  ONE-TIME: CREATE STYLED BUTTONS  (run once after importing)
'--------------------------------------------------------------------------
Public Sub Setup_Buttons()
    Dim navy As Long, teal As Long, grey As Long
    navy = RGB(31, 58, 95): teal = RGB(42, 157, 143): grey = RGB(107, 123, 140)

    With ThisWorkbook.Worksheets(SH_FORM)
        RemoveButtons .Parent.Worksheets(SH_FORM)
        AddBtn .Parent.Worksheets(SH_FORM), .Range("B19:B20"), "SAVE ISSUE", "SaveIssue", teal
        AddBtn .Parent.Worksheets(SH_FORM), .Range("C19:C20"), "Clear", "ClearIssueForm", grey
        AddBtn .Parent.Worksheets(SH_FORM), .Range("E19:E20"), "PROCESS RETURN", "ProcessReturn", navy
        AddBtn .Parent.Worksheets(SH_FORM), .Range("F19:F20"), "Clear", "ClearReturnForm", grey
        AddBtn .Parent.Worksheets(SH_FORM), .Range("B3"), "Dashboard", "GoToDashboard", grey
        AddBtn .Parent.Worksheets(SH_FORM), .Range("C3"), "Movement Log", "GoToLog", grey
    End With

    With ThisWorkbook.Worksheets(SH_DASH)
        RemoveButtons .Parent.Worksheets(SH_DASH)
        AddBtn .Parent.Worksheets(SH_DASH), .Range("B3:C3"), "+ New Entry", "GoToForm", teal
        AddBtn .Parent.Worksheets(SH_DASH), .Range("D3:E3"), "View Log", "GoToLog", navy
        AddBtn .Parent.Worksheets(SH_DASH), .Range("F3:G3"), "Outstanding", "ShowOutstanding", navy
        AddBtn .Parent.Worksheets(SH_DASH), .Range("H3:I3"), "Backup", "SaveBackup", grey
    End With

    With ThisWorkbook.Worksheets(SH_LOG)
        RemoveButtons .Parent.Worksheets(SH_LOG)
        AddBtn .Parent.Worksheets(SH_LOG), .Range("A3:B3"), "Show All", "ShowAllRecords", grey
        AddBtn .Parent.Worksheets(SH_LOG), .Range("C3:D3"), "Outstanding", "ShowOutstanding", navy
        AddBtn .Parent.Worksheets(SH_LOG), .Range("E3"), "Overdue Only", "ShowOverdue", RGB(231, 111, 81)
        AddBtn .Parent.Worksheets(SH_LOG), .Range("G3:H3"), "Dashboard", "GoToDashboard", teal
        AddBtn .Parent.Worksheets(SH_LOG), .Range("I3:J3"), "Backup", "SaveBackup", grey
    End With

    GoToDashboard
    MsgBox "Buttons created.", vbInformation
End Sub

Private Sub RemoveButtons(ws As Worksheet)
    Dim i As Long
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, 4) = "btn_" Then ws.Shapes(i).Delete
    Next i
End Sub

Private Sub AddBtn(ws As Worksheet, anchor As Range, caption As String, macroName As String, clr As Long)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, anchor.Left + 2, anchor.Top + 2, _
                                 anchor.Width - 4, anchor.Height - 4)
    With shp
        .Name = "btn_" & ws.Name & "_" & macroName & "_" & anchor.Address(False, False)
        .Fill.ForeColor.RGB = clr
        .Line.Visible = msoFalse
        .Placement = xlMove
        .OnAction = macroName
        With .TextFrame2
            .VerticalAnchor = msoAnchorMiddle
            .TextRange.Text = caption
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .TextRange.Font.Size = 10
            .TextRange.Font.Bold = msoTrue
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        End With
    End With
End Sub
