Option Explicit

Private Const SOURCE_WORKBOOK As String = "En - Holiday Foodbank Campaign.xlsx"
Private Const SOURCE_SHEET As String = "Prioritization"
Private Const SUMMARY_SHEET As String = "Cashier Donation Summary"
Private Const DONATION_TEXT As String = "Holiday Food Bank Donation"
Private Const TEST_CASHIER As String = "ZZZ_TEST_COUNTER"

Public Sub RunDonationCounterIntegrationTests()
    Dim sourceBook As Workbook
    Dim sourceSheet As Worksheet
    Dim dashboard As Worksheet
    Dim expectedCounts As Object
    Dim expectedAmounts As Object
    Dim originalValues As Variant
    Dim originalFormulas As Variant
    Dim originalNumberFormats As Variant
    Dim originalLastRow As Long
    Dim originalLastColumn As Long
    Dim cashierColumn As Long
    Dim descriptionColumn As Long
    Dim amountColumn As Long
    Dim quantityColumn As Long
    Dim sourceRow As Long
    Dim targetCashier As String
    Dim keys As Variant
    Dim expectedDonations As Long
    Dim expectedReviews As Long
    Dim expectedSheetCount As Long
    Dim expectedDollars As Currency
    Dim syntheticFirstRow As Long
    Dim summaryExisted As Boolean
    Dim failureMessage As String
    Dim expectedReason As String
    Dim originalSheetNames() As String
    Dim sheetIndex As Long
    Dim snapshotRow As Long
    Dim snapshotColumn As Long

    On Error GoTo Failed
    Set dashboard = ThisWorkbook.Worksheets("Dashboard")
    dashboard.Range("C14").ClearContents

    Set sourceBook = Application.Workbooks.Open( _
        Filename:=ThisWorkbook.Path & Application.PathSeparator & SOURCE_WORKBOOK, _
        UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    Set sourceSheet = sourceBook.Worksheets(SOURCE_SHEET)

    originalLastRow = LastUsedRow(sourceSheet)
    originalLastColumn = LastUsedColumn(sourceSheet)
    originalValues = sourceSheet.Range(sourceSheet.Cells(1, 1), _
                                       sourceSheet.Cells(originalLastRow, originalLastColumn)).Value2
    originalFormulas = sourceSheet.Range(sourceSheet.Cells(1, 1), _
                                         sourceSheet.Cells(originalLastRow, originalLastColumn)).Formula
    ReDim originalNumberFormats(1 To originalLastRow, 1 To originalLastColumn)
    For snapshotRow = 1 To originalLastRow
        For snapshotColumn = 1 To originalLastColumn
            originalNumberFormats(snapshotRow, snapshotColumn) = _
                sourceSheet.Cells(snapshotRow, snapshotColumn).NumberFormat
        Next snapshotColumn
    Next snapshotRow
    cashierColumn = FindHeaderColumn(sourceSheet, originalLastColumn, "Cashier")
    descriptionColumn = FindHeaderColumn(sourceSheet, originalLastColumn, "Item Description")
    amountColumn = FindHeaderColumn(sourceSheet, originalLastColumn, "Subtotal of Transactions $")
    quantityColumn = FindHeaderColumn(sourceSheet, originalLastColumn, "Items Quantity")
    If cashierColumn = 0 Or descriptionColumn = 0 Or amountColumn = 0 Then
        Err.Raise vbObjectError + 2000, "RunDonationCounterIntegrationTests", _
                  "The campaign worksheet is missing a required source heading."
    End If

    summaryExisted = WorksheetExists(sourceBook, SUMMARY_SHEET)
    expectedSheetCount = sourceBook.Worksheets.Count
    If Not summaryExisted Then expectedSheetCount = expectedSheetCount + 1
    ReDim originalSheetNames(1 To expectedSheetCount)
    For sheetIndex = 1 To sourceBook.Worksheets.Count
        originalSheetNames(sheetIndex) = sourceBook.Worksheets(sheetIndex).Name
    Next sheetIndex
    If Not summaryExisted Then originalSheetNames(expectedSheetCount) = SUMMARY_SHEET

    Set expectedCounts = CreateObject("Scripting.Dictionary")
    expectedCounts.CompareMode = vbTextCompare
    Set expectedAmounts = CreateObject("Scripting.Dictionary")
    expectedAmounts.CompareMode = vbTextCompare
    BuildExpected sourceSheet, cashierColumn, descriptionColumn, amountColumn, _
                  expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews

    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, 0, expectedSheetCount
    TestProtectedSummaryFailure sourceBook, dashboard

    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, 0, expectedSheetCount

    sourceRow = originalLastRow + 3
    sourceSheet.Cells(sourceRow, cashierColumn).Value2 = TEST_CASHIER
    sourceSheet.Cells(sourceRow, descriptionColumn).Value2 = DONATION_TEXT & " $2"
    sourceSheet.Cells(sourceRow, amountColumn).Value2 = 2
    If quantityColumn > 0 Then sourceSheet.Cells(sourceRow, quantityColumn).Value2 = 2
    AddExpected expectedCounts, expectedAmounts, TEST_CASHIER, CCur(2), _
                expectedDonations, expectedDollars

    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, 0, expectedSheetCount

    keys = expectedCounts.Keys
    If expectedCounts.Count = 0 Then
        Err.Raise vbObjectError + 2001, "RunDonationCounterIntegrationTests", _
                  "The source contains no cashier to use for reassignment testing."
    End If
    targetCashier = CStr(keys(LBound(keys)))
    sourceSheet.Cells(sourceRow, cashierColumn).Value2 = targetCashier
    expectedCounts.Remove TEST_CASHIER
    expectedAmounts.Remove TEST_CASHIER
    AddExpected expectedCounts, expectedAmounts, targetCashier, CCur(2), _
                expectedDonations, expectedDollars

    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, 0, expectedSheetCount
    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, 0, expectedSheetCount

    sourceRow = sourceRow + 3
    sourceSheet.Cells(sourceRow, cashierColumn).Value2 = "TEST_INVALID"
    sourceSheet.Cells(sourceRow, descriptionColumn).Value2 = DONATION_TEXT & " $5"
    sourceSheet.Cells(sourceRow, amountColumn).Value2 = "not-a-number"
    expectedReviews = expectedReviews + 1
    expectedReason = "Donation amount text is not a supported decimal amount."

    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, sourceRow, expectedSheetCount, expectedReason

    sourceRow = sourceRow + 1
    sourceSheet.Cells(sourceRow, cashierColumn).ClearContents
    sourceSheet.Cells(sourceRow, descriptionColumn).Value2 = DONATION_TEXT & " $0"
    sourceSheet.Cells(sourceRow, amountColumn).Value2 = 0
    expectedReviews = expectedReviews + 1
    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, sourceRow, expectedSheetCount, _
                  "Cashier identifier is blank"
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, sourceRow, expectedSheetCount, _
                  "Donation amount must be greater than zero"

    sourceSheet.Cells(sourceRow, cashierColumn).Value2 = "TEST_ZERO"
    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, sourceRow, expectedSheetCount, _
                  "Donation amount must be greater than zero"

    sourceSheet.Cells(sourceRow + 1, cashierColumn).Value2 = "TEST_NEGATIVE"
    sourceSheet.Cells(sourceRow + 1, descriptionColumn).Value2 = DONATION_TEXT & " -$1"
    sourceSheet.Cells(sourceRow + 1, amountColumn).Value2 = -1
    expectedReviews = expectedReviews + 1
    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, sourceRow + 1, expectedSheetCount, _
                  "Donation amount must be greater than zero"

    sourceSheet.Cells(sourceRow - 1, amountColumn).Value2 = 5.25
    expectedReviews = expectedReviews - 1
    AddExpected expectedCounts, expectedAmounts, "TEST_INVALID", CCur(5.25), _
                expectedDonations, expectedDollars
    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, sourceRow, expectedSheetCount, _
                  "Donation amount must be greater than zero"

    sourceSheet.Cells(sourceRow, amountColumn).Value2 = 1.5
    expectedReviews = expectedReviews - 1
    AddExpected expectedCounts, expectedAmounts, "TEST_ZERO", CCur(1.5), _
                expectedDonations, expectedDollars
    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, sourceRow + 1, expectedSheetCount, _
                  "Donation amount must be greater than zero"

    sourceSheet.Cells(sourceRow + 1, amountColumn).Value2 = 2.25
    expectedReviews = expectedReviews - 1
    AddExpected expectedCounts, expectedAmounts, "TEST_NEGATIVE", CCur(2.25), _
                expectedDonations, expectedDollars
    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, 0, expectedSheetCount

    sourceSheet.Cells(sourceRow + 2, cashierColumn).Value2 = "TEST_MISSING_AMOUNT"
    sourceSheet.Cells(sourceRow + 2, descriptionColumn).Value2 = DONATION_TEXT
    sourceSheet.Cells(sourceRow + 2, amountColumn).ClearContents
    expectedReviews = expectedReviews + 1
    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, sourceRow + 2, expectedSheetCount, _
                  "Donation amount is blank"

    sourceSheet.Cells(sourceRow + 2, amountColumn).Value2 = 3.1
    expectedReviews = expectedReviews - 1
    AddExpected expectedCounts, expectedAmounts, "TEST_MISSING_AMOUNT", CCur(3.1), _
                expectedDonations, expectedDollars
    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, 0, expectedSheetCount

    syntheticFirstRow = sourceRow + 5
    AddSyntheticRecords sourceSheet, syntheticFirstRow, 10000, cashierColumn, _
                        descriptionColumn, amountColumn, quantityColumn, _
                        expectedCounts, expectedAmounts, expectedDonations, expectedDollars
    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, sourceRow, expectedSheetCount
    AssertOriginalData sourceSheet, originalValues, originalFormulas, _
                       originalNumberFormats, originalLastRow, originalLastColumn
    AssertWorksheetOrder sourceBook, originalSheetNames

    TestSingleAndEmptyDataset sourceBook, sourceSheet, dashboard, cashierColumn, _
                              descriptionColumn, amountColumn, quantityColumn, _
                              expectedSheetCount

    sourceBook.Close SaveChanges:=False
    Set sourceBook = Nothing
    dashboard.Range("C14").Value2 = "PASS"
    Exit Sub

Failed:
    failureMessage = Err.Description
    On Error Resume Next
    dashboard.Range("C14").Value2 = "FAIL: " & failureMessage
    If Not sourceBook Is Nothing Then sourceBook.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise vbObjectError + 2099, "RunDonationCounterIntegrationTests", failureMessage
End Sub

Private Sub AddSyntheticRecords(ByVal ws As Worksheet, ByVal firstRow As Long, _
                                ByVal recordCount As Long, ByVal cashierColumn As Long, _
                                ByVal descriptionColumn As Long, ByVal amountColumn As Long, _
                                ByVal quantityColumn As Long, ByRef counts As Object, _
                                ByRef amounts As Object, ByRef totalDonations As Long, _
                                ByRef totalDollars As Currency)
    Dim cashierValues() As Variant
    Dim descriptionValues() As Variant
    Dim amountValues() As Variant
    Dim quantityValues() As Variant
    Dim rowIndex As Long
    Dim cashier As String
    Dim donationAmount As Currency

    ReDim cashierValues(1 To recordCount, 1 To 1)
    ReDim descriptionValues(1 To recordCount, 1 To 1)
    ReDim amountValues(1 To recordCount, 1 To 1)
    If quantityColumn > 0 Then ReDim quantityValues(1 To recordCount, 1 To 1)

    For rowIndex = 1 To recordCount
        cashier = "LOAD_" & Format$(((rowIndex - 1) Mod 100) + 1, "000")
        donationAmount = CCur(((rowIndex - 1) Mod 5) + 1)
        cashierValues(rowIndex, 1) = cashier
        descriptionValues(rowIndex, 1) = DONATION_TEXT & " $" & CStr(donationAmount)
        amountValues(rowIndex, 1) = donationAmount
        If quantityColumn > 0 Then quantityValues(rowIndex, 1) = 2
        AddExpected counts, amounts, cashier, donationAmount, totalDonations, totalDollars
    Next rowIndex

    ws.Cells(firstRow, cashierColumn).Resize(recordCount, 1).Value2 = cashierValues
    ws.Cells(firstRow, descriptionColumn).Resize(recordCount, 1).Value2 = descriptionValues
    ws.Cells(firstRow, amountColumn).Resize(recordCount, 1).Value2 = amountValues
    If quantityColumn > 0 Then
        ws.Cells(firstRow, quantityColumn).Resize(recordCount, 1).Value2 = quantityValues
    End If
End Sub

Private Sub RunAssignedButton(ByVal dashboard As Worksheet)
    Dim updateButton As Object
    Dim actionName As String
    Dim statusText As String
    Dim screenUpdating As Boolean
    Dim enableEvents As Boolean
    Dim calculation As XlCalculation
    Dim displayAlerts As Boolean

    If dashboard.Buttons.Count <> 1 Then
        Err.Raise vbObjectError + 2010, "RunAssignedButton", _
                  "Expected exactly one dashboard update button."
    End If
    Set updateButton = dashboard.Buttons(1)
    actionName = CStr(updateButton.OnAction)
    If InStr(1, actionName, "UpdateCashierDonationCounts", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2011, "RunAssignedButton", _
                  "The dashboard button is not assigned to UpdateCashierDonationCounts."
    End If

    screenUpdating = Application.ScreenUpdating
    enableEvents = Application.EnableEvents
    calculation = Application.Calculation
    displayAlerts = Application.DisplayAlerts
    Application.Run actionName
    If Application.ScreenUpdating <> screenUpdating Or _
       Application.EnableEvents <> enableEvents Or _
       Application.Calculation <> calculation Or _
       Application.DisplayAlerts <> displayAlerts Then
        Err.Raise vbObjectError + 2013, "RunAssignedButton", _
                  "The update left one or more Excel application settings changed."
    End If
    statusText = CStr(dashboard.Range("C12").Value2)
    If Len(statusText) = 0 Or _
       InStr(1, statusText, "Last successful update:", vbTextCompare) > 0 Then
        Err.Raise vbObjectError + 2012, "RunAssignedButton", _
                  "The dashboard status is empty or duplicates its label: " & statusText
    End If
End Sub

Private Sub BuildExpected(ByVal ws As Worksheet, ByVal cashierColumn As Long, _
                          ByVal descriptionColumn As Long, ByVal amountColumn As Long, _
                          ByRef counts As Object, ByRef amounts As Object, _
                          ByRef totalDonations As Long, ByRef totalDollars As Currency, _
                          ByRef reviewCount As Long)
    Dim rowNumber As Long
    Dim lastRow As Long
    Dim cashier As String
    Dim description As String
    Dim donationAmount As Currency
    Dim amountIsValid As Boolean
    Dim hasCashier As Boolean
    Dim hasAmount As Boolean

    lastRow = LastUsedRow(ws)
    For rowNumber = 2 To lastRow
        cashier = NormalizeText(ws.Cells(rowNumber, cashierColumn).Value2)
        description = NormalizeText(ws.Cells(rowNumber, descriptionColumn).Value2)
        hasCashier = HasCellValue(ws.Cells(rowNumber, cashierColumn).Value2)
        hasAmount = HasCellValue(ws.Cells(rowNumber, amountColumn).Value2)

        If InStr(1, description, DONATION_TEXT, vbTextCompare) = 1 Then
            amountIsValid = TryCurrency(ws.Cells(rowNumber, amountColumn).Value2, donationAmount)
            If Len(cashier) = 0 Or Not amountIsValid Then
                reviewCount = reviewCount + 1
            Else
                AddExpected counts, amounts, cashier, donationAmount, _
                            totalDonations, totalDollars
            End If
        ElseIf Len(description) = 0 And (hasCashier Or hasAmount) Then
            reviewCount = reviewCount + 1
        End If
    Next rowNumber
End Sub

Private Sub AddExpected(ByRef counts As Object, ByRef amounts As Object, _
                        ByVal cashier As String, ByVal amount As Currency, _
                        ByRef totalDonations As Long, ByRef totalDollars As Currency)
    If Not counts.Exists(cashier) Then
        counts.Add cashier, CLng(0)
        amounts.Add cashier, CCur(0)
    End If
    counts(cashier) = CLng(counts(cashier)) + 1
    amounts(cashier) = CCur(amounts(cashier)) + amount
    totalDonations = totalDonations + 1
    totalDollars = totalDollars + amount
End Sub

Private Sub AssertSummary(ByVal sourceBook As Workbook, ByVal expectedCounts As Object, _
                          ByVal expectedAmounts As Object, ByVal expectedDonations As Long, _
                          ByVal expectedDollars As Currency, ByVal expectedReviews As Long, _
                          ByVal expectedReviewRow As Long, ByVal expectedSheetCount As Long, _
                          Optional ByVal expectedReason As String = "")
    Dim summary As Worksheet
    Dim seen As Object
    Dim cashier As String
    Dim rowNumber As Long
    Dim grandTotalRow As Long
    Dim reviewTitleRow As Long
    Dim reviewStartRow As Long
    Dim lastRow As Long
    Dim actualReviews As Long
    Dim foundReviewRow As Boolean
    Dim previousCashier As String
    Dim key As Variant

    Set summary = sourceBook.Worksheets(SUMMARY_SHEET)
    If StrComp(CStr(summary.Cells(1, 1).Value2), "Cashier", vbTextCompare) <> 0 Or _
       StrComp(CStr(summary.Cells(1, 2).Value2), "Number of Donations", vbTextCompare) <> 0 Or _
       StrComp(CStr(summary.Cells(1, 3).Value2), "Total Donations ($)", vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 2020, "AssertSummary", "Summary headers do not match."
    End If

    grandTotalRow = FindLabel(summary, "Grand Total")
    If grandTotalRow = 0 Then
        Err.Raise vbObjectError + 2021, "AssertSummary", "Grand Total row is missing."
    End If
    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    For rowNumber = 2 To grandTotalRow - 1
        cashier = NormalizeText(summary.Cells(rowNumber, 1).Value2)
        If Len(cashier) > 0 Then
            If Not expectedCounts.Exists(cashier) Then
                Err.Raise vbObjectError + 2022, "AssertSummary", _
                          "Unexpected cashier in summary: " & cashier
            End If
            If seen.Exists(cashier) Then
                Err.Raise vbObjectError + 2023, "AssertSummary", _
                          "Duplicate cashier in summary: " & cashier
            End If
            If Len(previousCashier) > 0 And _
               StrComp(previousCashier, cashier, vbTextCompare) > 0 Then
                Err.Raise vbObjectError + 2036, "AssertSummary", _
                          "Cashiers are not sorted consistently."
            End If
            previousCashier = cashier
            seen.Add cashier, True
            If CLng(summary.Cells(rowNumber, 2).Value2) <> CLng(expectedCounts(cashier)) Then
                Err.Raise vbObjectError + 2024, "AssertSummary", _
                          "Donation count mismatch for cashier " & cashier
            End If
            If CCur(summary.Cells(rowNumber, 3).Value2) <> CCur(expectedAmounts(cashier)) Then
                Err.Raise vbObjectError + 2025, "AssertSummary", _
                          "Donation dollars mismatch for cashier " & cashier
            End If
        End If
    Next rowNumber
    If seen.Count <> expectedCounts.Count Then
        Err.Raise vbObjectError + 2026, "AssertSummary", _
                  "The summary is missing one or more cashiers."
    End If
    For Each key In expectedCounts.Keys
        If Not seen.Exists(CStr(key)) Then
            Err.Raise vbObjectError + 2027, "AssertSummary", _
                      "Cashier missing from summary: " & CStr(key)
        End If
    Next key

    If CLng(summary.Cells(grandTotalRow, 2).Value2) <> expectedDonations Then
        Err.Raise vbObjectError + 2028, "AssertSummary", "Grand donation count mismatch."
    End If
    If CCur(summary.Cells(grandTotalRow, 3).Value2) <> expectedDollars Then
        Err.Raise vbObjectError + 2029, "AssertSummary", "Grand donation dollars mismatch."
    End If
    If CLng(summary.Cells(2, 6).Value2) <> expectedDonations Or _
       CCur(summary.Cells(3, 6).Value2) <> expectedDollars Or _
       CLng(summary.Cells(4, 6).Value2) <> expectedCounts.Count Or _
       CLng(summary.Cells(5, 6).Value2) <> expectedReviews Then
        Err.Raise vbObjectError + 2035, "AssertSummary", _
                  "Campaign dashboard KPI values do not match the transaction totals."
    End If

    reviewTitleRow = FindLabel(summary, "Records Requiring Review")
    If reviewTitleRow = 0 Then
        Err.Raise vbObjectError + 2030, "AssertSummary", "Review section is missing."
    End If
    reviewStartRow = reviewTitleRow + 2
    lastRow = LastUsedRow(summary)
    If StrComp(CStr(summary.Cells(reviewStartRow, 1).Value2), _
               "No records require review.", vbTextCompare) = 0 Then
        actualReviews = 0
    Else
        For rowNumber = reviewStartRow To lastRow
            If IsNumeric(summary.Cells(rowNumber, 2).Value2) Then
                actualReviews = actualReviews + 1
                If StrComp(CStr(summary.Cells(rowNumber, 1).Value2), SOURCE_SHEET, vbBinaryCompare) <> 0 Or _
                   StrComp(CStr(summary.Cells(rowNumber, 7).Value2), "REVIEW REQUIRED", vbBinaryCompare) <> 0 Then
                    Err.Raise vbObjectError + 2037, "AssertSummary", _
                              "A review row has an incorrect source worksheet or status."
                End If
                If CLng(summary.Cells(rowNumber, 2).Value2) = expectedReviewRow Then
                    foundReviewRow = True
                    If Len(expectedReason) > 0 And _
                       InStr(1, CStr(summary.Cells(rowNumber, 6).Value2), _
                             expectedReason, vbTextCompare) = 0 Then
                        Err.Raise vbObjectError + 2031, "AssertSummary", _
                                  "The expected specific review reason was not stored."
                    End If
                End If
            End If
        Next rowNumber
    End If
    If actualReviews <> expectedReviews Then
        Err.Raise vbObjectError + 2032, "AssertSummary", "Review row count mismatch."
    End If
    If expectedReviewRow > 0 And Not foundReviewRow Then
        Err.Raise vbObjectError + 2033, "AssertSummary", _
                  "The invalid source row is not listed for review."
    End If
    If sourceBook.Worksheets.Count <> expectedSheetCount Then
        Err.Raise vbObjectError + 2034, "AssertSummary", _
                  "The macro unexpectedly added or removed a worksheet."
    End If
End Sub

Private Sub TestSingleAndEmptyDataset(ByVal sourceBook As Workbook, _
                                      ByVal sourceSheet As Worksheet, _
                                      ByVal dashboard As Worksheet, _
                                      ByVal cashierColumn As Long, _
                                      ByVal descriptionColumn As Long, _
                                      ByVal amountColumn As Long, _
                                      ByVal quantityColumn As Long, _
                                      ByVal expectedSheetCount As Long)
    Dim expectedCounts As Object
    Dim expectedAmounts As Object
    Dim expectedDonations As Long
    Dim expectedReviews As Long
    Dim expectedDollars As Currency
    Dim lastRow As Long
    lastRow = LastUsedRow(sourceSheet)
    If lastRow > 2 Then sourceSheet.Rows("3:" & lastRow).Delete
    sourceSheet.Cells(2, cashierColumn).Value2 = "ONE_LINE"
    sourceSheet.Cells(2, descriptionColumn).Value2 = DONATION_TEXT & " $2.50"
    sourceSheet.Cells(2, amountColumn).Value2 = 2.5
    If quantityColumn > 0 Then sourceSheet.Cells(2, quantityColumn).Value2 = 5

    Set expectedCounts = CreateObject("Scripting.Dictionary")
    expectedCounts.CompareMode = vbTextCompare
    Set expectedAmounts = CreateObject("Scripting.Dictionary")
    expectedAmounts.CompareMode = vbTextCompare
    AddExpected expectedCounts, expectedAmounts, "ONE_LINE", CCur(2.5), _
                expectedDonations, expectedDollars
    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, 0, 0, expectedSheetCount

    sourceSheet.Rows(2).ClearContents
    Set expectedCounts = CreateObject("Scripting.Dictionary")
    expectedCounts.CompareMode = vbTextCompare
    Set expectedAmounts = CreateObject("Scripting.Dictionary")
    expectedAmounts.CompareMode = vbTextCompare
    expectedDonations = 0
    expectedDollars = 0
    expectedReviews = 0
    RunAssignedButton dashboard
    AssertSummary sourceBook, expectedCounts, expectedAmounts, expectedDonations, _
                  expectedDollars, expectedReviews, 0, expectedSheetCount
End Sub

Private Sub TestProtectedSummaryFailure(ByVal sourceBook As Workbook, _
                                        ByVal dashboard As Worksheet)
    Dim summary As Worksheet
    Dim beforeValues As Variant
    Dim lastRow As Long
    Dim screenUpdating As Boolean
    Dim enableEvents As Boolean
    Dim calculation As XlCalculation
    Dim displayAlerts As Boolean
    Dim actionName As String

    Set summary = sourceBook.Worksheets(SUMMARY_SHEET)
    lastRow = LastUsedRow(summary)
    beforeValues = summary.Range(summary.Cells(1, 1), summary.Cells(lastRow, 7)).Value2
    screenUpdating = Application.ScreenUpdating
    enableEvents = Application.EnableEvents
    calculation = Application.Calculation
    displayAlerts = Application.DisplayAlerts
    actionName = CStr(dashboard.Buttons(1).OnAction)
    summary.Protect
    Application.Run actionName
    summary.Unprotect

    If InStr(1, CStr(dashboard.Range("C12").Value2), "ERROR:", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2050, "TestProtectedSummaryFailure", _
                  "A protected summary did not produce an actionable error status."
    End If
    If Application.ScreenUpdating <> screenUpdating Or _
       Application.EnableEvents <> enableEvents Or _
       Application.Calculation <> calculation Or _
       Application.DisplayAlerts <> displayAlerts Then
        Err.Raise vbObjectError + 2051, "TestProtectedSummaryFailure", _
                  "Excel application settings were not restored after an output failure."
    End If
    If WorksheetExists(sourceBook, "_DonationSummaryBackup") Then
        Err.Raise vbObjectError + 2052, "TestProtectedSummaryFailure", _
                  "A temporary backup worksheet remained after the failure."
    End If
    AssertRangeValues summary, beforeValues, lastRow, 7
End Sub

Private Sub AssertRangeValues(ByVal ws As Worksheet, ByVal expected As Variant, _
                              ByVal rowCount As Long, ByVal columnCount As Long)
    Dim rowNumber As Long
    Dim columnNumber As Long
    For rowNumber = 1 To rowCount
        For columnNumber = 1 To columnCount
            If Not SameValue(expected(rowNumber, columnNumber), _
                             ws.Cells(rowNumber, columnNumber).Value2) Then
                Err.Raise vbObjectError + 2053, "AssertRangeValues", _
                          "A failed refresh changed summary output at " & _
                          ws.Cells(rowNumber, columnNumber).Address(False, False)
            End If
        Next columnNumber
    Next rowNumber
End Sub

Private Sub AssertOriginalData(ByVal ws As Worksheet, ByVal originalValues As Variant, _
                               ByVal originalFormulas As Variant, _
                               ByVal originalNumberFormats As Variant, _
                               ByVal lastRow As Long, ByVal lastColumn As Long)
    Dim rowNumber As Long
    Dim columnNumber As Long
    Dim currentValue As Variant
    Dim currentFormula As Variant
    Dim currentNumberFormat As Variant

    For rowNumber = 1 To lastRow
        For columnNumber = 1 To lastColumn
            currentValue = ws.Cells(rowNumber, columnNumber).Value2
            currentFormula = ws.Cells(rowNumber, columnNumber).Formula
            currentNumberFormat = ws.Cells(rowNumber, columnNumber).NumberFormat
            If Not SameValue(originalValues(rowNumber, columnNumber), currentValue) Or _
               Not SameValue(originalFormulas(rowNumber, columnNumber), currentFormula) Or _
               Not SameValue(originalNumberFormats(rowNumber, columnNumber), currentNumberFormat) Then
                Err.Raise vbObjectError + 2040, "AssertOriginalData", _
                          "Original campaign data, formulas, or number formats changed at " & _
                          ws.Cells(rowNumber, columnNumber).Address(False, False)
            End If
        Next columnNumber
    Next rowNumber
End Sub

Private Sub AssertWorksheetOrder(ByVal wb As Workbook, ByRef expectedNames() As String)
    Dim sheetIndex As Long
    If wb.Worksheets.Count <> UBound(expectedNames) Then
        Err.Raise vbObjectError + 2041, "AssertWorksheetOrder", _
                  "The workbook worksheet count changed."
    End If
    For sheetIndex = LBound(expectedNames) To UBound(expectedNames)
        If StrComp(wb.Worksheets(sheetIndex).Name, expectedNames(sheetIndex), vbBinaryCompare) <> 0 Then
            Err.Raise vbObjectError + 2042, "AssertWorksheetOrder", _
                      "Worksheet order or a worksheet name changed."
        End If
    Next sheetIndex
End Sub

Private Function SameValue(ByVal expected As Variant, ByVal actual As Variant) As Boolean
    If IsError(expected) Or IsError(actual) Then
        SameValue = IsError(expected) And IsError(actual)
    ElseIf IsEmpty(expected) Or IsEmpty(actual) Then
        SameValue = IsEmpty(expected) And IsEmpty(actual)
    Else
        SameValue = (CStr(expected) = CStr(actual))
    End If
End Function

Private Function TryCurrency(ByVal value As Variant, ByRef result As Currency) As Boolean
    Dim decimalValue As Variant

    If IsError(value) Then Exit Function
    If Not IsNumeric(value) Then Exit Function
    On Error GoTo ConversionFailed
    Err.Clear
    decimalValue = CDec(value)
    If decimalValue <= 0 Or decimalValue * CDec(100) <> Fix(decimalValue * CDec(100)) Then Exit Function
    result = CCur(decimalValue)
    TryCurrency = True
    Exit Function

ConversionFailed:
    Err.Clear
    On Error GoTo 0
End Function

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

Private Function HasCellValue(ByVal value As Variant) As Boolean
    If IsError(value) Then
        HasCellValue = True
    Else
        HasCellValue = (Len(NormalizeText(value)) > 0)
    End If
End Function

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal lastColumn As Long, _
                                  ByVal headerText As String) As Long
    Dim columnNumber As Long
    For columnNumber = 1 To lastColumn
        If Not IsError(ws.Cells(1, columnNumber).Value2) Then
            If StrComp(NormalizeText(ws.Cells(1, columnNumber).Value2), _
                       headerText, vbTextCompare) = 0 Then
                If FindHeaderColumn <> 0 Then
                    FindHeaderColumn = 0
                    Exit Function
                End If
                FindHeaderColumn = columnNumber
            End If
        End If
    Next columnNumber
End Function

Private Function FindLabel(ByVal ws As Worksheet, ByVal label As String) As Long
    Dim rowNumber As Long
    For rowNumber = 1 To LastUsedRow(ws)
        If StrComp(CStr(ws.Cells(rowNumber, 1).Value2), label, vbTextCompare) = 0 Then
            FindLabel = rowNumber
            Exit Function
        End If
    Next rowNumber
End Function

Private Function WorksheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    WorksheetExists = Not ws Is Nothing
End Function

Private Function LastUsedRow(ByVal ws As Worksheet) As Long
    Dim found As Range
    Set found = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlValues, _
                              LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, _
                              MatchCase:=False, SearchFormat:=False)
    If found Is Nothing Then
        LastUsedRow = 1
    Else
        LastUsedRow = found.Row
    End If
End Function

Private Function LastUsedColumn(ByVal ws As Worksheet) As Long
    Dim found As Range
    Set found = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlValues, _
                              LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious, _
                              MatchCase:=False, SearchFormat:=False)
    If found Is Nothing Then
        LastUsedColumn = 1
    Else
        LastUsedColumn = found.Column
    End If
End Function
