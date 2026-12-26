Attribute VB_Name = "modMerge"
Option Explicit

' Merges every monthly tab into "Merged" and lists the rows that don't fit on "Check".
' The monthly tabs are only read, never changed. Running it again rebuilds both lists.
' Works in 32-bit and 64-bit Excel: it calls nothing outside Excel.

Private Const START_TAB As String = "Start"
Private Const MERGED_TAB As String = "Merged"
Private Const CHECK_TAB As String = "Check"

' The columns to collect, found by name. Other names for the same column go after a "|".
Private Const COLUMN_NAMES As String = _
    "Order no|Order number;Date|Order date;Customer;Product;Qty|Quantity;Unit price|Price;Amount|Total"
Private Const COLUMN_COUNT As Long = 7
Private Const HEADER_SEARCH_ROWS As Long = 10

Private Const COL_ORDER As Long = 1
Private Const COL_DATE As Long = 2
Private Const COL_CUSTOMER As Long = 3
Private Const COL_PRODUCT As Long = 4
Private Const COL_QTY As Long = 5
Private Const COL_PRICE As Long = 6
Private Const COL_AMOUNT As Long = 7

' Where the results start on each tab.
Private Const RESULT_CELL As String = "B4"
Private Const SUMMARY_ROW As Long = 9
Private Const SUMMARY_COL As Long = 2
Private Const LIST_ROW As Long = 2

Private merged() As Variant
Private mergedCount As Long
Private checks() As Variant
Private checkCount As Long
Private seenOrders As Collection


' ---------------------------------------------------------------- The button

Public Sub MergeMonths()
    Dim sources As Collection, ws As Worksheet, summary() As Variant
    Dim rowTotal As Long, i As Long, skippedTabs As Long, problem As String

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    If Not TabExists(START_TAB) Then Err.Raise vbObjectError + 3, , "the tab """ & START_TAB & """ is missing."
    Set sources = SourceTabs()
    If sources.Count = 0 Then Err.Raise vbObjectError + 1, , "there are no monthly tabs to merge."

    For i = 1 To sources.Count
        rowTotal = rowTotal + LastUsedRow(sources(i))
    Next i
    ReDim merged(1 To rowTotal + 1, 1 To COLUMN_COUNT + 1)
    ReDim checks(1 To rowTotal + 1, 1 To COLUMN_COUNT + 3)
    ReDim summary(1 To sources.Count, 1 To 5)
    mergedCount = 0
    checkCount = 0
    Set seenOrders = New Collection

    For i = 1 To sources.Count
        Set ws = sources(i)
        If Not ReadTab(ws, summary, i) Then skippedTabs = skippedTabs + 1
    Next i

    WriteMerged
    WriteChecks
    WriteSummary summary, sources.Count, skippedTabs
    GoTo Finish

Failed:
    problem = Err.Description
    Resume Finish

Finish:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If problem <> "" Then
        MsgBox "The merge stopped: " & problem & vbNewLine & vbNewLine & _
               "Your monthly tabs have not been changed.", vbExclamation, "Merge the months"
    End If
End Sub


' ---------------------------------------------------------------- Reading a tab

' Every visible tab except the three that belong to this macro.
Private Function SourceTabs() As Collection
    Dim found As New Collection, ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        Select Case ws.Name
            Case START_TAB, MERGED_TAB, CHECK_TAB
            Case Else
                If ws.Visible = xlSheetVisible Then found.Add ws
        End Select
    Next ws
    Set SourceTabs = found
End Function

' Sorts each row of one tab into the merged list or the check list.
' Returns False if the tab doesn't have the needed columns.
Private Function ReadTab(ws As Worksheet, summary() As Variant, position As Long) As Boolean
    Dim cols(1 To COLUMN_COUNT) As Long, headerRow As Long, missing As String
    Dim lastRow As Long, lastCol As Long, data As Variant, r As Long, c As Long
    Dim fields(1 To COLUMN_COUNT) As Variant, reason As String, amountSum As Double
    Dim rowsRead As Long, mergedBefore As Long, checksBefore As Long

    summary(position, 1) = ws.Name
    mergedBefore = mergedCount
    checksBefore = checkCount

    headerRow = FindHeader(ws, cols, missing)
    If headerRow = 0 Then
        summary(position, 2) = "Not merged: no column named " & missing
        ReadTab = False
        Exit Function
    End If

    lastRow = LastUsedRow(ws)
    If lastRow > headerRow Then
        lastCol = LastUsedColumn(ws)
        ' One read for the whole tab instead of one per cell.
        data = ws.Range(ws.Cells(headerRow + 1, 1), ws.Cells(lastRow, lastCol)).Value
        For r = 1 To UBound(data, 1)
            For c = 1 To COLUMN_COUNT
                fields(c) = data(r, cols(c))
            Next c
            If Not IsBlankRow(fields) Then
                rowsRead = rowsRead + 1
                reason = CheckRow(fields, ws.Name)
                If reason = "" Then
                    AddMerged ws.Name, headerRow + r, fields
                    amountSum = amountSum + fields(COL_AMOUNT)
                Else
                    AddCheck ws.Name, headerRow + r, reason, fields
                End If
            End If
        Next r
    End If

    summary(position, 2) = rowsRead
    summary(position, 3) = mergedCount - mergedBefore
    summary(position, 4) = checkCount - checksBefore
    summary(position, 5) = Round(amountSum, 2)
    ReadTab = True
End Function

' Looks for the row that holds all the column names, so a title above the table or
' an extra column in the middle doesn't matter. Returns 0 if a column is missing.
Private Function FindHeader(ws As Worksheet, cols() As Long, missing As String) As Long
    Dim names() As String, r As Long, i As Long, hits As Long, bestHits As Long
    Dim lastCol As Long, found As Long, absent As String, tryCols(1 To COLUMN_COUNT) As Long

    names = Split(COLUMN_NAMES, ";")
    lastCol = LastUsedColumn(ws)
    bestHits = -1
    For r = 1 To HEADER_SEARCH_ROWS
        hits = 0
        absent = ""
        For i = 1 To COLUMN_COUNT
            found = FindColumn(ws, r, lastCol, names(i - 1))
            tryCols(i) = found
            If found > 0 Then
                hits = hits + 1
            Else
                If absent <> "" Then absent = absent & " or "
                absent = absent & """" & Split(names(i - 1), "|")(0) & """"
            End If
        Next i
        If hits > bestHits Then
            bestHits = hits
            missing = absent
        End If
        If hits = COLUMN_COUNT Then
            For i = 1 To COLUMN_COUNT
                cols(i) = tryCols(i)
            Next i
            FindHeader = r
            Exit Function
        End If
    Next r
    FindHeader = 0
End Function

Private Function FindColumn(ws As Worksheet, r As Long, lastCol As Long, names As String) As Long
    Dim c As Long, text As String, options() As String, i As Long
    options = Split(names, "|")
    For c = 1 To lastCol
        text = LCase$(CellText(ws.Cells(r, c).Value))
        For i = 0 To UBound(options)
            If text = LCase$(options(i)) Then
                FindColumn = c
                Exit Function
            End If
        Next i
    Next c
End Function

Private Function LastUsedRow(ws As Worksheet) As Long
    LastUsedRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
End Function

Private Function LastUsedColumn(ws As Worksheet) As Long
    LastUsedColumn = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
End Function


' ---------------------------------------------------------------- Checking a row

' Returns every reason why the row doesn't fit, or "" if it does. Numbers and dates that
' can only be read one way are converted in place.
Private Function CheckRow(fields() As Variant, tabName As String) As String
    Dim reason As String, firstSeen As String
    Dim qtyOk As Boolean, priceOk As Boolean, amountOk As Boolean

    If CellText(fields(COL_ORDER)) = "" Then
        AddReason reason, "Order number is missing"
    Else
        firstSeen = FindOrder(CellText(fields(COL_ORDER)))
        If firstSeen <> "" Then AddReason reason, "Order number is already on " & firstSeen
    End If

    CheckDate fields(COL_DATE), tabName, reason
    If CellText(fields(COL_CUSTOMER)) = "" Then AddReason reason, "Customer is missing"
    If CellText(fields(COL_PRODUCT)) = "" Then AddReason reason, "Product is missing"

    qtyOk = ReadNumber(fields(COL_QTY), "Qty", reason)
    priceOk = ReadNumber(fields(COL_PRICE), "Unit price", reason)
    amountOk = ReadNumber(fields(COL_AMOUNT), "Amount", reason)
    If qtyOk Then
        If fields(COL_QTY) <= 0 Then AddReason reason, "Qty is zero or negative"
    End If
    If qtyOk And priceOk And amountOk Then
        If Abs(fields(COL_QTY) * fields(COL_PRICE) - fields(COL_AMOUNT)) > 0.0051 Then
            AddReason reason, "Amount should be " & _
                Format$(fields(COL_QTY) * fields(COL_PRICE), "#,##0.00") & " (qty x unit price)"
        End If
    End If
    CheckRow = reason
End Function

Private Sub AddReason(reason As String, text As String)
    If reason <> "" Then reason = reason & "; "
    reason = reason & text
End Sub

' Accepts a real date, or text written as 2026-03-14. Any other text could be read as
' day first or month first, so it is listed instead of guessed.
Private Sub CheckDate(value As Variant, tabName As String, reason As String)
    Dim text As String, monthNumber As Long
    If VarType(value) = vbString Then
        text = Trim$(value)
        If text Like "####-##-##" Then
            value = DateSerial(CLng(Left$(text, 4)), CLng(Mid$(text, 6, 2)), CLng(Right$(text, 2)))
            If Format$(value, "yyyy-mm-dd") <> text Then
                value = text
                AddReason reason, "Date """ & text & """ doesn't exist"
                Exit Sub
            End If
        ElseIf text = "" Then
            AddReason reason, "Date is missing"
            Exit Sub
        Else
            AddReason reason, "Date """ & text & """ is text, not a date"
            Exit Sub
        End If
    ElseIf IsEmpty(value) Then
        AddReason reason, "Date is missing"
        Exit Sub
    ElseIf IsError(value) Then
        AddReason reason, "Date shows an error"
        Exit Sub
    ElseIf VarType(value) <> vbDate And (value < 1 Or value > 2958465) Then
        AddReason reason, "Date """ & CellText(value) & """ is a number, not a date"
        Exit Sub
    Else
        value = CDate(value)
    End If

    monthNumber = MonthFromName(tabName)
    If monthNumber > 0 Then
        If Month(value) <> monthNumber Then
            AddReason reason, "Date " & Format$(value, "yyyy-mm-dd") & " is not in " & tabName
        End If
    End If
End Sub

' "Sept", "September" and "Sep 2026" all give 9. Other names give 0 and skip the month check.
Private Function MonthFromName(tabName As String) As Long
    Dim position As Long
    position = InStr(1, "janfebmaraprmayjunjulaugsepoctnovdec", LCase$(Left$(Trim$(tabName), 3)))
    If Len(Trim$(tabName)) >= 3 And position > 0 Then
        If (position - 1) Mod 3 = 0 Then MonthFromName = (position + 2) \ 3
    End If
End Function

' Turns "1,250.00" or "$84.00" stored as text into a number. Anything unclear is a reason.
Private Function ReadNumber(value As Variant, label As String, reason As String) As Boolean
    Dim text As String
    If IsError(value) Then
        AddReason reason, label & " shows an error"
        Exit Function
    End If
    If VarType(value) <> vbString Then
        If IsEmpty(value) Then
            AddReason reason, label & " is missing"
        Else
            value = CDbl(value)
            ReadNumber = True
        End If
        Exit Function
    End If

    text = Trim$(value)
    If text = "" Then
        AddReason reason, label & " is missing"
    ElseIf IsPlainNumber(text) Then
        text = Replace(Replace(text, "$", ""), ",", "")
        value = Val(text)
        ReadNumber = True
    Else
        AddReason reason, label & " """ & text & """ is not a number"
    End If
End Function

' Digits with an optional $ in front, commas only between groups of three, and one point.
Private Function IsPlainNumber(ByVal text As String) As Boolean
    Dim whole As String, parts() As String, i As Long
    If Left$(text, 1) = "-" Then text = Mid$(text, 2)
    If Left$(text, 1) = "$" Then text = Mid$(text, 2)
    If text = "" Then Exit Function
    parts = Split(text, ".")
    If UBound(parts) > 1 Then Exit Function
    If UBound(parts) = 1 Then
        If Not IsDigits(parts(1)) Then Exit Function
    End If
    whole = parts(0)
    parts = Split(whole, ",")
    For i = 0 To UBound(parts)
        If Not IsDigits(parts(i)) Then Exit Function
        If i > 0 And Len(parts(i)) <> 3 Then Exit Function
        If i = 0 And UBound(parts) > 0 And Len(parts(i)) > 3 Then Exit Function
    Next i
    IsPlainNumber = True
End Function

Private Function IsDigits(text As String) As Boolean
    Dim i As Long
    If text = "" Then Exit Function
    For i = 1 To Len(text)
        If Mid$(text, i, 1) < "0" Or Mid$(text, i, 1) > "9" Then Exit Function
    Next i
    IsDigits = True
End Function

Private Function IsBlankRow(fields() As Variant) As Boolean
    Dim c As Long
    For c = 1 To COLUMN_COUNT
        If CellText(fields(c)) <> "" Then Exit Function
    Next c
    IsBlankRow = True
End Function

Private Function CellText(value As Variant) As String
    If IsError(value) Then
        CellText = "(error)"
    ElseIf Not IsEmpty(value) Then
        CellText = Trim$(CStr(value))
    End If
End Function

' Where an order number was merged from, such as "Mar row 44". "" if it's new.
Private Function FindOrder(orderNo As String) As String
    On Error Resume Next
    FindOrder = seenOrders.Item("#" & LCase$(orderNo))
    On Error GoTo 0
End Function


' ---------------------------------------------------------------- Writing the results

Private Sub AddMerged(tabName As String, sourceRow As Long, fields() As Variant)
    Dim c As Long
    mergedCount = mergedCount + 1
    merged(mergedCount, 1) = tabName
    For c = 1 To COLUMN_COUNT
        merged(mergedCount, c + 1) = fields(c)
    Next c
    seenOrders.Add tabName & " row " & sourceRow, "#" & LCase$(CellText(fields(COL_ORDER)))
End Sub

Private Sub AddCheck(tabName As String, sourceRow As Long, reason As String, fields() As Variant)
    Dim c As Long
    checkCount = checkCount + 1
    checks(checkCount, 1) = tabName
    checks(checkCount, 2) = sourceRow
    checks(checkCount, 3) = reason
    For c = 1 To COLUMN_COUNT
        checks(checkCount, c + 3) = fields(c)
    Next c
    If VarType(fields(COL_DATE)) <> vbString And CellText(fields(COL_DATE)) <> "" Then
        If Not IsError(fields(COL_DATE)) Then
            checks(checkCount, COL_DATE + 3) = Format$(fields(COL_DATE), "yyyy-mm-dd")
        End If
    End If
End Sub

Private Sub WriteMerged()
    Dim ws As Worksheet
    Set ws = OutputTab(MERGED_TAB, "Tab;Order no;Date;Customer;Product;Qty;Unit price;Amount")
    If mergedCount = 0 Then Exit Sub
    ' Text columns are set to text first, so "00123" keeps its zeros and "=..." can't run.
    ws.Range("A:B").NumberFormat = "@"
    ws.Range("D:E").NumberFormat = "@"
    ws.Range("C:C").NumberFormat = "yyyy-mm-dd"
    ws.Range("F:F").NumberFormat = "#,##0"
    ws.Range("G:H").NumberFormat = "#,##0.00"
    ws.Cells(LIST_ROW, 1).Resize(mergedCount, COLUMN_COUNT + 1).Value = merged
End Sub

Private Sub WriteChecks()
    Dim ws As Worksheet, r As Long, place As String
    Set ws = OutputTab(CHECK_TAB, "Tab;Row;Reason;Order no;Date;Customer;Product;Qty;Unit price;Amount")
    If checkCount = 0 Then
        ws.Cells(LIST_ROW, 1).Value = "No rows to check."
        Exit Sub
    End If
    ws.Range("A:A").NumberFormat = "@"
    ws.Range("B:B").NumberFormat = "0"
    ws.Range("C:G").NumberFormat = "@"
    ws.Range("H:H").NumberFormat = "#,##0"
    ws.Range("I:J").NumberFormat = "#,##0.00"
    ws.Range("C:C").IndentLevel = 1
    ws.Cells(LIST_ROW, 1).Resize(checkCount, COLUMN_COUNT + 3).Value = checks
    ' A click on the row number jumps to that row on its monthly tab.
    For r = 1 To checkCount
        place = "#'" & Replace(checks(r, 1), "'", "''") & "'!A" & checks(r, 2)
        ws.Cells(LIST_ROW + r - 1, 2).Formula = _
            "=HYPERLINK(""" & Replace(place, """", """""") & """," & checks(r, 2) & ")"
    Next r
    With ws.Cells(LIST_ROW, 2).Resize(checkCount, 1).Font
        .Color = RGB(0, 96, 138)
        .Underline = xlUnderlineStyleSingle
    End With
End Sub

Private Sub WriteSummary(summary() As Variant, tabCount As Long, skippedTabs As Long)
    Dim ws As Worksheet, i As Long, target As Range, text As String
    Dim rowsRead As Long, amountSum As Double
    Set ws = ThisWorkbook.Worksheets(START_TAB)

    With ws.Range(ws.Cells(SUMMARY_ROW + 1, SUMMARY_COL), ws.Cells(SUMMARY_ROW + 60, SUMMARY_COL + 4))
        .ClearContents
        .Font.Bold = False
    End With
    ws.Cells(SUMMARY_ROW + 1, SUMMARY_COL).Resize(tabCount, 5).Value = summary
    For i = 1 To tabCount
        If VarType(summary(i, 2)) <> vbString Then
            rowsRead = rowsRead + summary(i, 2)
            amountSum = amountSum + summary(i, 5)
        End If
    Next i
    Set target = ws.Cells(SUMMARY_ROW + tabCount + 1, SUMMARY_COL)
    target.Value = "Total"
    target.Offset(0, 1).Value = rowsRead
    target.Offset(0, 2).Value = mergedCount
    target.Offset(0, 3).Value = checkCount
    target.Offset(0, 4).Value = Round(amountSum, 2)
    target.Resize(1, 5).Font.Bold = True

    If rowsRead <> mergedCount + checkCount Then
        Err.Raise vbObjectError + 2, , "the row counts don't add up."
    End If
    text = Format$(mergedCount, "#,##0") & " of " & Format$(rowsRead, "#,##0") & " rows merged. "
    Select Case checkCount
        Case 0: text = text & "None need a check."
        Case 1: text = text & "1 row needs a check."
        Case Else: text = text & checkCount & " rows need a check."
    End Select
    If skippedTabs = 1 Then text = text & " 1 tab was not merged."
    If skippedTabs > 1 Then text = text & " " & skippedTabs & " tabs were not merged."
    ws.Range(RESULT_CELL).Value = text
End Sub

Private Function TabExists(tabName As String) As Boolean
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If LCase$(ws.Name) = LCase$(tabName) Then TabExists = True
    Next ws
End Function

' Empties an output tab, or adds it if someone deleted it.
Private Function OutputTab(tabName As String, headers As String) As Worksheet
    Dim ws As Worksheet, names() As String
    names = Split(headers, ";")
    If TabExists(tabName) Then
        Set ws = ThisWorkbook.Worksheets(tabName)
        If ws.AutoFilterMode Then ws.AutoFilterMode = False
    Else
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(START_TAB))
        ws.Name = tabName
        ws.Cells(1, 1).Resize(1, UBound(names) + 1).Font.Bold = True
    End If
    ws.Range(ws.Cells(LIST_ROW, 1), ws.Cells(LastUsedRow(ws) + 1, UBound(names) + 1)).Clear
    ws.Cells(1, 1).Resize(1, UBound(names) + 1).Value = names
    Set OutputTab = ws
End Function
