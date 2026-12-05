Option Explicit

Private Const SOURCE_WORKBOOK As String = "En - Holiday Foodbank Campaign.xlsx"
Private Const SOURCE_SHEET As String = "Prioritization"
Private Const SUMMARY_SHEET As String = "Cashier Donation Summary"
' Count qualifying transaction lines once; do not multiply counts by quantity.
Private Const DONATION_TEXT As String = "Holiday Food Bank Donation"

Public Sub UpdateCashierDonationCounts()
    Dim sourceBook As Workbook
    Dim sourceSheet As Worksheet
    Dim summary As Worksheet
    Dim dashboard As Worksheet
    Dim openBook As Workbook
    Dim matches As Long
    Dim cashierColumn As Long
    Dim descriptionColumn As Long
    Dim amountColumn As Long
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim outputLastRow As Long
    Dim grandTotalRow As Long
    Dim reviewTitleRow As Long
    Dim reviewHeaderRow As Long
    Dim reviewFirstRow As Long
    Dim rowIndex As Long
    Dim sourceRow As Long
    Dim cashier As String
    Dim description As String
    Dim amountValue As Variant
    Dim donationAmount As Currency
    Dim totalDonations As Long
    Dim totalDollars As Currency
    Dim reviewCount As Long
    Dim reviewRows() As Long
    Dim reviewCashiers() As String
    Dim reviewDescriptions() As String
    Dim reviewAmounts() As String
    Dim reviewReasons() As String
    Dim reviewCapacity As Long
    Dim reviewIndex As Long
    Dim blockCount As Long
    Dim reviewOutput As Variant
    Dim cashierCount As Long
    Dim key As Variant
    Dim counts As Object
    Dim dollars As Object
    Dim keys As Variant
    Dim descriptions As Variant
    Dim cashiers As Variant
    Dim amounts As Variant
    Dim output As Variant
    Dim reviewOutput As Variant
    Dim reviewReason As String
    Dim previousScreenUpdating As Boolean
    Dim previousEnableEvents As Boolean
    Dim previousCalculation As XlCalculation
    Dim errorText As String

    previousScreenUpdating = Application.ScreenUpdating
    previousEnableEvents = Application.EnableEvents
    previousCalculation = Application.Calculation

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set dashboard = ThisWorkbook.Worksheets("Dashboard")
    On Error GoTo Failed

    For Each openBook In Application.Workbooks
        If StrComp(openBook.Name, SOURCE_WORKBOOK, vbTextCompare) = 0 Then
            matches = matches + 1
            Set sourceBook = openBook
        End If
    Next openBook

    If matches = 0 Then
        Err.Raise vbObjectError + 1000, "UpdateCashierDonationCounts", _
                  "The campaign workbook is not open. Open '" & SOURCE_WORKBOOK & "' first."
    End If
    If matches > 1 Then
        Err.Raise vbObjectError + 1001, "UpdateCashierDonationCounts", _
                  "More than one workbook named '" & SOURCE_WORKBOOK & "' is open. Close the duplicate and try again."
    End If
    If sourceBook Is ThisWorkbook Then
        Err.Raise vbObjectError + 1002, "UpdateCashierDonationCounts", _
                  "The macro workbook cannot be used as the campaign workbook."
    End If
    If sourceBook.ReadOnly Then
        Err.Raise vbObjectError + 1003, "UpdateCashierDonationCounts", _
                  "The campaign workbook is read-only. Remove read-only protection or save an editable copy, then try again."
    End If

    On Error Resume Next
    Set sourceSheet = sourceBook.Worksheets(SOURCE_SHEET)
    On Error GoTo Failed
    If sourceSheet Is Nothing Then
        Err.Raise vbObjectError + 1004, "UpdateCashierDonationCounts", _
                  "Required worksheet '" & SOURCE_SHEET & "' was not found in '" & SOURCE_WORKBOOK & "'."
    End If

    lastRow = LastUsedRow(sourceSheet)
    lastColumn = LastUsedColumn(sourceSheet)
    cashierColumn = FindHeaderColumn(sourceSheet, lastColumn, "Cashier")
    descriptionColumn = FindHeaderColumn(sourceSheet, lastColumn, "Item Description")
    amountColumn = FindHeaderColumn(sourceSheet, lastColumn, "Subtotal of Transactions $")
    If cashierColumn = 0 Or descriptionColumn = 0 Or amountColumn = 0 Then
        Err.Raise vbObjectError + 1005, "UpdateCashierDonationCounts", _
                  "Required source headings are missing or duplicated: Cashier, Item Description, Subtotal of Transactions $. No changes were made."
    End If
    If lastRow < 2 Then
        Err.Raise vbObjectError + 1006, "UpdateCashierDonationCounts", _
                  "The source worksheet has no transaction rows. No changes were made."
    End If

    descriptions = sourceSheet.Range(sourceSheet.Cells(2, descriptionColumn), _
                                     sourceSheet.Cells(lastRow, descriptionColumn)).Value2
    cashiers = sourceSheet.Range(sourceSheet.Cells(2, cashierColumn), _
                                 sourceSheet.Cells(lastRow, cashierColumn)).Value2
    amounts = sourceSheet.Range(sourceSheet.Cells(2, amountColumn), _
                                sourceSheet.Cells(lastRow, amountColumn)).Value2

    Set counts = CreateObject("Scripting.Dictionary")
    counts.CompareMode = vbTextCompare
    Set dollars = CreateObject("Scripting.Dictionary")
    dollars.CompareMode = vbTextCompare

    For rowIndex = 1 To UBound(descriptions, 1)
        sourceRow = rowIndex + 1
        description = NormalizeText(descriptions(rowIndex, 1))
        cashier = NormalizeText(cashiers(rowIndex, 1))
        amountValue = amounts(rowIndex, 1)

        If InStr(1, description, DONATION_TEXT, vbTextCompare) = 1 Then
            reviewReason = vbNullString
            If Len(cashier) = 0 Then reviewReason = "Cashier is missing."

            If IsError(amountValue) Or Not IsNumeric(amountValue) Then
                If Len(reviewReason) > 0 Then reviewReason = reviewReason & " "
                reviewReason = reviewReason & "Donation amount is missing or invalid."
            Else
                On Error Resume Next
                donationAmount = CCur(amountValue)
                If Err.Number <> 0 Then
                    On Error GoTo Failed
                    If Len(reviewReason) > 0 Then reviewReason = reviewReason & " "
                    reviewReason = reviewReason & "Donation amount is not valid currency."
                End If
                On Error GoTo Failed
            End If

            If Len(reviewReason) > 0 Then
                AddReview reviewRows, reviewCashiers, reviewDescriptions, reviewAmounts, _
                          reviewReasons, reviewCapacity, reviewCount, sourceRow, _
                          cashier, description, DisplayCellValue(amountValue), reviewReason
            Else
                If Not counts.Exists(cashier) Then
                    counts.Add cashier, CLng(0)
                    dollars.Add cashier, CCur(0)
                End If
                counts(cashier) = CLng(counts(cashier)) + 1
                dollars(cashier) = CCur(dollars(cashier)) + donationAmount
                totalDonations = totalDonations + 1
                totalDollars = totalDollars + donationAmount
            End If
        End If
    Next rowIndex

    cashierCount = counts.Count
    keys = counts.Keys
    If cashierCount > 1 Then QuickSortStrings keys, LBound(keys), UBound(keys)

    If sourceBook.ProtectStructure And Not WorksheetExists(sourceBook, SUMMARY_SHEET) Then
        Err.Raise vbObjectError + 1007, "UpdateCashierDonationCounts", _
                  "The campaign workbook structure is protected. The summary worksheet could not be added."
    End If

    If WorksheetExists(sourceBook, SUMMARY_SHEET) Then
        Set summary = sourceBook.Worksheets(SUMMARY_SHEET)
        If summary.ProtectContents Then
            Err.Raise vbObjectError + 1008, "UpdateCashierDonationCounts", _
                      "The '" & SUMMARY_SHEET & "' worksheet is protected. Unprotect it and try again."
        End If
    Else
        Set summary = sourceBook.Worksheets.Add(After:=sourceBook.Worksheets(sourceBook.Worksheets.Count))
        summary.Name = SUMMARY_SHEET
    End If

    lastRow = LastUsedRow(summary)
    summary.Range("A1:E" & lastRow).ClearContents
    summary.Range("A1:E" & lastRow).ClearFormats
    summary.Range("A1:E" & lastRow).FormatConditions.Delete

    summary.Cells(1, 1).Value = "Cashier"
    summary.Cells(1, 2).Value = "Number of Donations"
    summary.Cells(1, 3).Value = "Total Donations ($)"

    If cashierCount > 0 Then
        ReDim output(1 To cashierCount, 1 To 3)
        For rowIndex = 0 To cashierCount - 1
            key = keys(rowIndex)
            output(rowIndex + 1, 1) = key
            output(rowIndex + 1, 2) = counts(key)
            output(rowIndex + 1, 3) = dollars(key)
        Next rowIndex
        summary.Cells(2, 1).Resize(cashierCount, 3).Value = output
        summary.Range("C2:C" & cashierCount + 1).NumberFormat = "$#,##0.00"
    End If

    grandTotalRow = cashierCount + 2
    summary.Cells(grandTotalRow, 1).Value = "Grand Total"
    summary.Cells(grandTotalRow, 2).Value = totalDonations
    summary.Cells(grandTotalRow, 3).Value = totalDollars
    summary.Cells(grandTotalRow, 3).NumberFormat = "$#,##0.00"

    reviewTitleRow = grandTotalRow + 2
    reviewHeaderRow = reviewTitleRow + 1
    reviewFirstRow = reviewHeaderRow + 1
    summary.Cells(reviewTitleRow, 1).Value = "Records Requiring Review"
    summary.Cells(reviewHeaderRow, 1).Value = "Source Row"
    summary.Cells(reviewHeaderRow, 2).Value = "Cashier"
    summary.Cells(reviewHeaderRow, 3).Value = "Item Description"
    summary.Cells(reviewHeaderRow, 4).Value = "Subtotal"
    summary.Cells(reviewHeaderRow, 5).Value = "Review Reason"

    If reviewCount = 0 Then
        summary.Cells(reviewFirstRow, 1).Value = "No records require review."
        outputLastRow = reviewFirstRow
    Else
        ReDim reviewOutput(1 To reviewCount, 1 To 5)
        For reviewIndex = 1 To reviewCount
            reviewOutput(reviewIndex, 1) = reviewRows(reviewIndex)
            reviewOutput(reviewIndex, 2) = reviewCashiers(reviewIndex)
            reviewOutput(reviewIndex, 3) = reviewDescriptions(reviewIndex)
            reviewOutput(reviewIndex, 4) = reviewAmounts(reviewIndex)
            reviewOutput(reviewIndex, 5) = reviewReasons(reviewIndex)
        Next reviewIndex
        summary.Cells(reviewFirstRow, 1).Resize(reviewCount, 5).Value = reviewOutput
        outputLastRow = reviewFirstRow + reviewCount - 1
    End If

    With summary.Range("A1:C1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(44, 101, 90)
        .HorizontalAlignment = xlCenter
    End With
    With summary.Range("A" & grandTotalRow & ":C" & grandTotalRow)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(24, 61, 54)
    End With
    With summary.Range("A" & reviewTitleRow & ":E" & reviewTitleRow)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(44, 101, 90)
    End With
    With summary.Range("A" & reviewHeaderRow & ":E" & reviewHeaderRow)
        .Font.Bold = True
        .Interior.Color = RGB(226, 239, 218)
    End With
    If cashierCount > 0 Then
        With summary.Range("A2:B" & cashierCount + 1).FormatConditions.Add( _
            Type:=xlExpression, Formula1:="=$B2=MAX($B$2:$B$" & cashierCount + 1 & ")")
            .Interior.Color = RGB(226, 239, 218)
            .Font.Bold = True
        End With
    End If

    summary.Columns("A").ColumnWidth = 18
    summary.Columns("B").ColumnWidth = 22
    summary.Columns("C").ColumnWidth = 22
    summary.Columns("D").ColumnWidth = 16
    summary.Columns("E").ColumnWidth = 48
    summary.Range("A1:E" & outputLastRow).Borders.LineStyle = xlContinuous
    summary.Range("A1:E" & outputLastRow).Borders.Color = RGB(217, 226, 243)
    summary.PageSetup.PrintArea = "$A$1:$E$" & outputLastRow
    summary.PageSetup.Orientation = xlLandscape
    summary.PageSetup.FitToPagesWide = 1
    summary.PageSetup.FitToPagesTall = False
    summary.Activate
    summary.Range("A1").Select

    If Not dashboard Is Nothing Then
        dashboard.Range("C12").Value = Format$(Now, "yyyy-mm-dd hh:mm")
        dashboard.Range("C12").Font.Color = RGB(39, 78, 19)
    End If

    Application.ScreenUpdating = previousScreenUpdating
    Application.EnableEvents = previousEnableEvents
    Application.Calculation = previousCalculation

    MsgBox "Donation summary refreshed in '" & SOURCE_WORKBOOK & "'." & vbCrLf & _
           "Donations counted: " & Format$(totalDonations, "#,##0") & vbCrLf & _
           "Cashiers included: " & Format$(cashierCount, "#,##0") & vbCrLf & _
           "Donation dollars: " & FormatCurrency(totalDollars, 2) & vbCrLf & _
           "Records requiring review: " & Format$(reviewCount, "#,##0"), _
           vbInformation, "Update complete"
    Exit Sub

Failed:
    errorText = Err.Description
    On Error Resume Next
    Application.ScreenUpdating = previousScreenUpdating
    Application.EnableEvents = previousEnableEvents
    Application.Calculation = previousCalculation
    If Not dashboard Is Nothing Then
        dashboard.Range("C12").Value = "ERROR: " & errorText
        dashboard.Range("C12").Font.Color = RGB(156, 0, 6)
    End If
    On Error GoTo 0
    MsgBox errorText, vbExclamation, "Donation counts not updated"
End Sub

Private Function NormalizeText(ByVal value As Variant) As String
    Dim textValue As String
    If IsError(value) Then Exit Function
    textValue = Replace(CStr(value), ChrW(160), " ")
    textValue = Replace(textValue, vbTab, " ")
    textValue = Trim$(textValue)
    Do While InStr(1, textValue, "  ", vbBinaryCompare) > 0
        textValue = Replace(textValue, "  ", " ")
    Loop
    NormalizeText = textValue
End Function

Private Function DisplayCellValue(ByVal value As Variant) As String
    If IsError(value) Then
        DisplayCellValue = "(cell error)"
    Else
        DisplayCellValue = NormalizeText(value)
    End If
End Function

Private Sub AddReview(ByRef sourceRows() As Long, ByRef cashiers() As String, _
                      ByRef descriptions() As String, ByRef amounts() As String, _
                      ByRef reasons() As String, ByRef capacity As Long, _
                      ByRef count As Long, ByVal sourceRow As Long, _
                      ByVal cashier As String, ByVal description As String, _
                      ByVal amount As String, ByVal reason As String)
    If count = capacity Then
        If capacity = 0 Then
            capacity = 64
            ReDim sourceRows(1 To capacity)
            ReDim cashiers(1 To capacity)
            ReDim descriptions(1 To capacity)
            ReDim amounts(1 To capacity)
            ReDim reasons(1 To capacity)
        Else
            capacity = capacity * 2
            ReDim Preserve sourceRows(1 To capacity)
            ReDim Preserve cashiers(1 To capacity)
            ReDim Preserve descriptions(1 To capacity)
            ReDim Preserve amounts(1 To capacity)
            ReDim Preserve reasons(1 To capacity)
        End If
    End If
    count = count + 1
    sourceRows(count) = sourceRow
    cashiers(count) = cashier
    descriptions(count) = description
    amounts(count) = amount
    reasons(count) = reason
End Sub

Private Function LastUsedRow(ByVal ws As Worksheet) As Long
    Dim found As Range
    Set found = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                              LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, _
                              MatchCase:=False)
    If found Is Nothing Then
        LastUsedRow = 1
    Else
        LastUsedRow = found.Row
    End If
End Function

Private Function LastUsedColumn(ByVal ws As Worksheet) As Long
    Dim found As Range
    Set found = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                              LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious, _
                              MatchCase:=False)
    If found Is Nothing Then
        LastUsedColumn = 1
    Else
        LastUsedColumn = found.Column
    End If
End Function

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal lastColumn As Long, _
                                  ByVal headerText As String) As Long
    Dim columnNumber As Long
    Dim foundColumn As Long
    For columnNumber = 1 To lastColumn
        If Not IsError(ws.Cells(1, columnNumber).Value2) Then
            If StrComp(NormalizeText(ws.Cells(1, columnNumber).Value2), _
                       headerText, vbTextCompare) = 0 Then
                If foundColumn <> 0 Then
                    FindHeaderColumn = 0
                    Exit Function
                End If
                foundColumn = columnNumber
            End If
        End If
    Next columnNumber
    FindHeaderColumn = foundColumn
End Function

Private Function WorksheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    WorksheetExists = Not ws Is Nothing
End Function

Private Sub QuickSortStrings(ByRef values As Variant, ByVal first As Long, ByVal last As Long)
    Dim low As Long
    Dim high As Long
    Dim pivot As String
    Dim swapValue As Variant
    low = first
    high = last
    pivot = CStr(values((first + last) \ 2))
    Do While low <= high
        Do While StrComp(CStr(values(low)), pivot, vbTextCompare) < 0
            low = low + 1
        Loop
        Do While StrComp(CStr(values(high)), pivot, vbTextCompare) > 0
            high = high - 1
        Loop
        If low <= high Then
            swapValue = values(low)
            values(low) = values(high)
            values(high) = swapValue
            low = low + 1
            high = high - 1
        End If
    Loop
    If first < high Then QuickSortStrings values, first, high
    If low < last Then QuickSortStrings values, low, last
End Sub
