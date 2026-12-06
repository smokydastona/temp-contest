Option Explicit

Private Const SOURCE_WORKBOOK As String = "En - Holiday Foodbank Campaign.xlsx"
Private Const NUMBERED_WORKBOOK As String = "En - Holiday Foodbank Campaign(1).xlsx"
Private Const SOURCE_SHEET As String = "Prioritization"
Private Const SUMMARY_SHEET As String = "Cashier Donation Summary"
Private Const RECOVERY_SHEET As String = "_DCCRecovery"
Private Const WORKING_SHEET As String = "_DCCWorking"
Private Const DONATION_DESCRIPTION As String = "Holiday Food Bank Donation"
Private Const TEST_STAGE_CELL As String = "J14"
Private Const TEST_CONFIRM_CELL As String = "J15"
Private Const TEST_ROLLBACK_CELL As String = "J16"

Public Sub RunDonationCounterIntegrationTests()
    Dim sourceBook As Workbook
    Dim sourceSheet As Worksheet
    Dim dashboard As Worksheet
    Dim counts As Object
    Dim originalValues As Variant
    Dim originalFormulas As Variant
    Dim originalFormats() As Variant
    Dim originalNames() As String
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim originalLastRow As Long
    Dim originalLastColumn As Long
    Dim cashierColumn As Long
    Dim descriptionColumn As Long
    Dim amountColumn As Long
    Dim quantityColumn As Long
    Dim testRow As Long
    Dim summarySnapshot As Variant
    Dim duplicateBook As Workbook
    Dim duplicateFolder As String
    Dim duplicatePath As String
    Dim hiddenSheet As Worksheet
    Dim expectedReviews As Long
    Dim expectedLines As Long
    Dim expectedMissingCashier As Long
    Dim originalReviewCount As Long
    Dim stage As Variant
    Dim stages As Variant
    Dim failureText As String
    Dim sheetIndex As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldDisplayAlerts As Boolean
    Dim oldCalculation As XlCalculation
    Dim stateCaptured As Boolean

    On Error GoTo Failed
    Set dashboard = ThisWorkbook.Worksheets("Dashboard")
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldDisplayAlerts = Application.DisplayAlerts
    oldCalculation = Application.Calculation
    stateCaptured = True
    dashboard.Columns("J:J").Hidden = True
    dashboard.Range("C14").ClearContents
    dashboard.Range("J14:J17").ClearContents
    dashboard.Range(TEST_CONFIRM_CELL).Value2 = "TEST_CONFIRM"

    Set sourceBook = Application.Workbooks.Open( _
        Filename:=ThisWorkbook.Path & Application.PathSeparator & "En - Holiday Foodbank Campaign (backup).xlsx", _
        UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    RunUpdate dashboard, "ERROR:"
    If InStr(1, CStr(dashboard.Range("C12").Value2), _
             "Open the campaign workbook", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2005, "RunDonationCounterIntegrationTests", _
                  "A non-numbered campaign filename was accepted."
    End If
    sourceBook.Close SaveChanges:=False
    Set sourceBook = Nothing

    For Each stage In Array(NUMBERED_WORKBOOK, "En - Holiday Foodbank Campaign (12).xlsx")
        Set sourceBook = Application.Workbooks.Open( _
            Filename:=ThisWorkbook.Path & Application.PathSeparator & CStr(stage), _
            UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
        RunUpdate dashboard, "Updated"
        If Not WorksheetExists(sourceBook, SUMMARY_SHEET) Then
            Err.Raise vbObjectError + 2002, "RunDonationCounterIntegrationTests", _
                      "The numbered campaign workbook was not updated."
        End If
        If CStr(sourceBook.Worksheets(SUMMARY_SHEET).Cells(1, 1).Value2) <> "Cashier ID" Then
            Err.Raise vbObjectError + 2002, "RunDonationCounterIntegrationTests", _
                      "The numbered campaign workbook did not receive the count summary."
        End If
        sourceBook.Close SaveChanges:=False
        Set sourceBook = Nothing
    Next stage

    Set sourceBook = Application.Workbooks.Open( _
        Filename:=ThisWorkbook.Path & Application.PathSeparator & SOURCE_WORKBOOK, _
        UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    Set sourceSheet = sourceBook.Worksheets(SOURCE_SHEET)
    lastRow = LastUsedRow(sourceSheet)
    lastColumn = LastUsedColumn(sourceSheet)
    originalLastRow = lastRow
    originalLastColumn = lastColumn
    cashierColumn = FindHeaderColumn(sourceSheet, lastColumn, "Cashier")
    descriptionColumn = FindHeaderColumn(sourceSheet, lastColumn, "Item Description")
    amountColumn = FindHeaderColumn(sourceSheet, lastColumn, "Subtotal of Transactions $")
    quantityColumn = FindHeaderColumn(sourceSheet, lastColumn, "Items Quantity")
    If cashierColumn = 0 Or descriptionColumn = 0 Or amountColumn = 0 Then
        Err.Raise vbObjectError + 2000, "RunDonationCounterIntegrationTests", _
                  "The disposable source workbook is missing a required header."
    End If

    ReDim originalNames(1 To sourceBook.Worksheets.Count + 1)
    For sheetIndex = 1 To sourceBook.Worksheets.Count
        originalNames(sheetIndex) = sourceBook.Worksheets(sheetIndex).Name
    Next sheetIndex
    Set hiddenSheet = sourceBook.Worksheets.Add(After:=sourceBook.Worksheets(sourceBook.Worksheets.Count))
    hiddenSheet.Name = "Unrelated Test Sheet"
    hiddenSheet.Range("A1").Value2 = "preserve this"
    hiddenSheet.Range("A2").Formula = "=1+1"
    hiddenSheet.Visible = xlSheetVeryHidden
    originalNames(UBound(originalNames)) = hiddenSheet.Name

    CalculateExpected sourceSheet, cashierColumn, descriptionColumn, amountColumn, _
                      counts, expectedReviews, expectedLines, expectedMissingCashier
    RunUpdate dashboard, "Updated"
    AssertSummary sourceBook, counts, expectedReviews, expectedLines, _
                  expectedMissingCashier
    AssertWorksheetOrder sourceBook, originalNames
    AssertUnrelatedSheet sourceBook

    TestWrongHeaders sourceSheet, cashierColumn, dashboard
    TestReorderedCashierColumn sourceSheet, dashboard, counts, expectedReviews, _
                               expectedLines, expectedMissingCashier
    TestRestoreFailureWarning sourceSheet, cashierColumn, dashboard
    TestDuplicateCandidate sourceBook, dashboard, duplicateFolder, duplicatePath, duplicateBook
    TestTransactionGrouping sourceSheet, dashboard, cashierColumn, descriptionColumn, _
                            amountColumn, quantityColumn

    testRow = LastUsedRow(sourceSheet) + 4
    AddTransaction sourceSheet, testRow, cashierColumn, descriptionColumn, _
                    amountColumn, quantityColumn, " 00123  ", DONATION_DESCRIPTION, 2, 2
    AddTransaction sourceSheet, testRow + 1, cashierColumn, descriptionColumn, _
                    amountColumn, quantityColumn, "case-id", DONATION_DESCRIPTION, 1, 1
    AddTransaction sourceSheet, testRow + 2, cashierColumn, descriptionColumn, _
                    amountColumn, quantityColumn, "CASE-ID", DONATION_DESCRIPTION, 1, 1
    AddTransaction sourceSheet, testRow + 3, cashierColumn, descriptionColumn, _
                    amountColumn, quantityColumn, "SIMILAR", "Holiday Food Bank Donation Drive", 3, 1
    AddTransaction sourceSheet, testRow + 4, cashierColumn, descriptionColumn, _
                    amountColumn, quantityColumn, vbNullString, DONATION_DESCRIPTION, 1, 1
    AddTransaction sourceSheet, testRow + 5, cashierColumn, descriptionColumn, _
                    amountColumn, quantityColumn, "BAD-AMOUNT", DONATION_DESCRIPTION, 0, 1
    sourceSheet.Cells(testRow + 5, amountColumn).Value2 = "not-a-number"
    AddTransaction sourceSheet, testRow + 6, cashierColumn, descriptionColumn, _
                    amountColumn, quantityColumn, "BLANK-DESCRIPTION", vbNullString, 2, 1
    sourceSheet.Cells(testRow + 7, cashierColumn).Value = CVErr(xlErrNA)
    sourceSheet.Cells(testRow + 7, descriptionColumn).Value2 = DONATION_DESCRIPTION
    sourceSheet.Cells(testRow + 7, amountColumn).Value2 = 1
    sourceSheet.Cells(testRow + 8, cashierColumn).Value2 = "BAD-DESCRIPTION"
    sourceSheet.Cells(testRow + 8, descriptionColumn).Value = CVErr(xlErrNA)
    sourceSheet.Cells(testRow + 8, amountColumn).Value2 = 1
    sourceSheet.Cells(testRow + 9, cashierColumn).Value2 = "ZERO-AMOUNT"
    sourceSheet.Cells(testRow + 9, descriptionColumn).Value2 = DONATION_DESCRIPTION
    sourceSheet.Cells(testRow + 9, amountColumn).Value2 = 0
    sourceSheet.Cells(testRow + 10, cashierColumn).Value2 = "NEGATIVE-AMOUNT"
    sourceSheet.Cells(testRow + 10, descriptionColumn).Value2 = DONATION_DESCRIPTION
    sourceSheet.Cells(testRow + 10, amountColumn).Value2 = -1
    AddTransaction sourceSheet, testRow + 11, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "TWO   SPACES", _
                   "  Holiday Food Bank Donation  ", 1.5, 1
    AddTransaction sourceSheet, testRow + 12, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "CASE-VARIATION", _
                   "holiday food bank donation", 1, 1
    AddTransaction sourceSheet, testRow + 13, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "NUMERIC-DESCRIPTION", 123, 1, 1
    AddTransaction sourceSheet, testRow + 14, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "BOOLEAN-AMOUNT", DONATION_DESCRIPTION, True, 1
    AddTransaction sourceSheet, testRow + 15, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, ChrW(&HE9) & ChrW(&H8D27), _
                   DONATION_DESCRIPTION, 1, 1
    AddTransaction sourceSheet, testRow + 16, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, String$(256, "Z"), DONATION_DESCRIPTION, 1, 1
    AddTransaction sourceSheet, testRow + 17, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "FRACTIONAL-CENT", DONATION_DESCRIPTION, 1.005, 1
    sourceSheet.Cells(testRow + 18, cashierColumn).Value2 = "MISSING-AMOUNT"
    sourceSheet.Cells(testRow + 18, descriptionColumn).Value2 = DONATION_DESCRIPTION
    sourceSheet.Cells(testRow + 19, cashierColumn).Value2 = "ERROR-AMOUNT"
    sourceSheet.Cells(testRow + 19, descriptionColumn).Value2 = DONATION_DESCRIPTION
    sourceSheet.Cells(testRow + 19, amountColumn).Value = CVErr(xlErrDiv0)
    AddTransaction sourceSheet, testRow + 21, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "DOLLAR-VARIANTS", DONATION_DESCRIPTION & " $2", 2, 1
    AddTransaction sourceSheet, testRow + 22, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "DOLLAR-VARIANTS", DONATION_DESCRIPTION & " $5", 5, 1
    AddTransaction sourceSheet, testRow + 23, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "DOLLAR-VARIANTS", DONATION_DESCRIPTION & " $10", 10, 1
    AddTransaction sourceSheet, testRow + 24, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "DOLLAR-VARIANTS", "holiday food bank donation $0.25", 0.25, 1
    AddTransaction sourceSheet, testRow + 25, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "DOLLAR-VARIANTS", DONATION_DESCRIPTION & " $0.01", 0.01, 1
    AddTransaction sourceSheet, testRow + 26, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "BAD-SUFFIX", DONATION_DESCRIPTION & " $2 extra", 2, 1
    AddTransaction sourceSheet, testRow + 27, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "BAD-SUFFIX", DONATION_DESCRIPTION & " $1.234", 2, 1
    AddTransaction sourceSheet, testRow + 28, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "BAD-SUFFIX", DONATION_DESCRIPTION & " $", 2, 1
    AddTransaction sourceSheet, testRow + 29, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "DOLLAR-VARIANTS", DONATION_DESCRIPTION & " $0", 0.25, 1
    AddTransaction sourceSheet, testRow + 30, cashierColumn, descriptionColumn, _
                   amountColumn, quantityColumn, "DOLLAR-INVALID", DONATION_DESCRIPTION & " $5", 0, 1

    CalculateExpected sourceSheet, cashierColumn, descriptionColumn, amountColumn, _
                      counts, expectedReviews, expectedLines, expectedMissingCashier
    If Not counts.Exists("DOLLAR-VARIANTS") Then
        Err.Raise vbObjectError + 2003, "RunDonationCounterIntegrationTests", _
                  "Dollar-suffixed donation descriptions were not expected."
    End If
    If CLng(counts("DOLLAR-VARIANTS")) <> 6 Or counts.Exists("BAD-SUFFIX") Or _
       counts.Exists("DOLLAR-INVALID") Then
        Err.Raise vbObjectError + 2004, "RunDonationCounterIntegrationTests", _
                  "Dollar-suffixed test expectations are incorrect."
    End If
    RunUpdate dashboard, "Updated"
    AssertSummary sourceBook, counts, expectedReviews, expectedLines, _
                  expectedMissingCashier
    AssertReviewReason sourceBook.Worksheets(SUMMARY_SHEET), "Cashier identifier is blank"
    AssertReviewReason sourceBook.Worksheets(SUMMARY_SHEET), "malformed"
    AssertReviewReason sourceBook.Worksheets(SUMMARY_SHEET), "must be greater than zero"
    AssertReviewReason sourceBook.Worksheets(SUMMARY_SHEET), "fractions of a cent"
    AssertReviewReason sourceBook.Worksheets(SUMMARY_SHEET), "Donation amount is blank"
    AssertReviewReason sourceBook.Worksheets(SUMMARY_SHEET), "Excel error"

    AddTransaction sourceSheet, testRow + 20, cashierColumn, descriptionColumn, _
                    amountColumn, quantityColumn, "LATE-APPEND", DONATION_DESCRIPTION, 4, 2
    CalculateExpected sourceSheet, cashierColumn, descriptionColumn, amountColumn, _
                      counts, expectedReviews, expectedLines, expectedMissingCashier
    RunUpdate dashboard, "Updated"
    AssertSummary sourceBook, counts, expectedReviews, expectedLines, _
                  expectedMissingCashier

    sourceSheet.Cells(testRow, cashierColumn).Value2 = "MOVED-ID"
    sourceSheet.Cells(testRow + 4, cashierColumn).Value2 = "FIXED-MISSING"
    sourceSheet.Cells(testRow + 5, amountColumn).Value2 = 2.25
    sourceSheet.Cells(testRow + 7, cashierColumn).Value2 = "FIXED-ERROR-ID"
    sourceSheet.Cells(testRow + 8, descriptionColumn).Value2 = DONATION_DESCRIPTION
    sourceSheet.Cells(testRow + 9, amountColumn).Value2 = 0.5
    sourceSheet.Cells(testRow + 10, amountColumn).Value2 = 1.25
    sourceSheet.Cells(testRow + 17, amountColumn).Value2 = 1.01
    sourceSheet.Cells(testRow + 18, amountColumn).Value2 = 3.75
    sourceSheet.Cells(testRow + 19, amountColumn).Value2 = 2.5
    CalculateExpected sourceSheet, cashierColumn, descriptionColumn, amountColumn, _
                      counts, expectedReviews, expectedLines, expectedMissingCashier
    RunUpdate dashboard, "Updated"
    AssertSummary sourceBook, counts, expectedReviews, expectedLines, _
                  expectedMissingCashier
    TestLegacyMigration sourceBook, dashboard, counts, expectedReviews, _
                        expectedLines, expectedMissingCashier
    summarySnapshot = SnapshotSummary(sourceBook.Worksheets(SUMMARY_SHEET))
    RunUpdate dashboard, "Updated"
    AssertSummary sourceBook, counts, expectedReviews, expectedLines, _
                  expectedMissingCashier
    AssertSnapshot sourceBook.Worksheets(SUMMARY_SHEET), summarySnapshot

    TestUnsafeSummaryCollisions sourceBook, dashboard, summarySnapshot
    TestFailureRecovery sourceBook, dashboard, summarySnapshot
    TestRollbackFailureRecovery sourceBook, dashboard

    dashboard.Range(TEST_STAGE_CELL).Value2 = "TEST_CANCEL"
    RunUpdate dashboard, "Cancelled"
    AssertSnapshot sourceBook.Worksheets(SUMMARY_SHEET), summarySnapshot
    dashboard.Range(TEST_STAGE_CELL).ClearContents

    duplicateFolder = vbNullString
    duplicatePath = vbNullString
    Set duplicateBook = Nothing
    lastRow = LastUsedRow(sourceSheet)
    lastColumn = LastUsedColumn(sourceSheet)
    originalValues = sourceSheet.Range(sourceSheet.Cells(1, 1), _
                                       sourceSheet.Cells(originalLastRow, originalLastColumn)).Value2
    originalFormulas = sourceSheet.Range(sourceSheet.Cells(1, 1), _
                                         sourceSheet.Cells(originalLastRow, originalLastColumn)).Formula
    ReDim originalFormats(1 To originalLastRow, 1 To originalLastColumn)
    For rowIndex = 1 To originalLastRow
        For columnIndex = 1 To originalLastColumn
            originalFormats(rowIndex, columnIndex) = _
                sourceSheet.Cells(rowIndex, columnIndex).NumberFormat
        Next columnIndex
    Next rowIndex
    TestLargeLoads sourceSheet, cashierColumn, descriptionColumn, amountColumn, _
                   quantityColumn, dashboard
    AssertOriginalSource sourceSheet, originalValues, originalFormulas, originalFormats, _
                        originalLastRow, originalLastColumn
    AssertWorksheetOrder sourceBook, originalNames
    AssertUnrelatedSheet sourceBook
    TestSingleAndEmptyDataset sourceBook, sourceSheet, dashboard, cashierColumn, _
                              descriptionColumn, amountColumn, quantityColumn

    If Application.ScreenUpdating <> oldScreenUpdating Or _
       Application.EnableEvents <> oldEnableEvents Or _
       Application.DisplayAlerts <> oldDisplayAlerts Or _
       Application.Calculation <> oldCalculation Then
        Err.Raise vbObjectError + 2001, "RunDonationCounterIntegrationTests", _
                  "The final Excel application settings differ from their captured values."
    End If

    sourceBook.Close SaveChanges:=False
    Set sourceBook = Nothing
    dashboard.Range("C14").Value2 = "PASS"
    Exit Sub

Failed:
    failureText = Err.Description
    On Error Resume Next
    If stateCaptured Then
        Application.ScreenUpdating = oldScreenUpdating
        Application.EnableEvents = oldEnableEvents
        Application.Calculation = oldCalculation
        Application.DisplayAlerts = oldDisplayAlerts
    End If
    dashboard.Range("C14").Value2 = "FAIL: " & failureText
    If Not duplicateBook Is Nothing Then duplicateBook.Close SaveChanges:=False
    If Not sourceBook Is Nothing Then sourceBook.Close SaveChanges:=False
    If Len(duplicatePath) > 0 And Len(Dir$(duplicatePath)) > 0 Then Kill duplicatePath
    If Len(duplicateFolder) > 0 And Len(Dir$(duplicateFolder, vbDirectory)) > 0 Then RmDir duplicateFolder
    On Error GoTo 0
    Err.Raise vbObjectError + 2099, "RunDonationCounterIntegrationTests", failureText
End Sub

Private Sub TestTransactionGrouping(ByVal ws As Worksheet, ByVal dashboard As Worksheet, _
                                    ByVal cashierColumn As Long, ByVal descriptionColumn As Long, _
                                    ByVal amountColumn As Long, ByVal quantityColumn As Long)
    Dim firstRow As Long
    Dim idColumn As Long
    Dim totalRow As Long
    Dim summary As Worksheet
    Dim rowNumber As Long
    Dim found As Boolean
    Dim extraColumn As Long

    idColumn = FindHeaderColumn(ws, LastUsedColumn(ws), "Transaction ID")
    If idColumn = 0 Then Err.Raise vbObjectError + 2090, "TestTransactionGrouping", "Transaction ID header missing."
    firstRow = LastUsedRow(ws) + 4
    AddTransaction ws, firstRow, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "GROUP-TEST", DONATION_DESCRIPTION, 2, 1
    AddTransaction ws, firstRow + 1, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "GROUP-TEST", DONATION_DESCRIPTION & " $5", 3.25, 1
    ws.Cells(firstRow + 1, amountColumn).NumberFormat = "@"
    ws.Cells(firstRow + 1, amountColumn).Value2 = "3.25"
    ws.Cells(firstRow, idColumn).Value2 = "TEST-GROUP"
    ws.Cells(firstRow + 1, idColumn).Value2 = "TEST-GROUP"
    AddTransaction ws, firstRow + 2, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "GROUP-TEST", DONATION_DESCRIPTION, 0.25, 1
    AddTransaction ws, firstRow + 3, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "GROUP-TEST", DONATION_DESCRIPTION, 0.5, 1
    AddTransaction ws, firstRow + 4, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "BAD-GROUP-A", DONATION_DESCRIPTION, 1, 1
    AddTransaction ws, firstRow + 5, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "BAD-GROUP-B", DONATION_DESCRIPTION, 1, 1
    ws.Cells(firstRow + 4, idColumn).Value2 = "TEST-CONFLICT"
    ws.Cells(firstRow + 5, idColumn).Value2 = "TEST-CONFLICT"
    AddTransaction ws, firstRow + 6, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "BAD-GROUP-AMOUNT", DONATION_DESCRIPTION, 1, 1
    AddTransaction ws, firstRow + 7, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "BAD-GROUP-AMOUNT", DONATION_DESCRIPTION, 0, 1
    ws.Cells(firstRow + 6, idColumn).Value2 = "TEST-BAD-AMOUNT"
    ws.Cells(firstRow + 7, idColumn).Value2 = "TEST-BAD-AMOUNT"
    AddTransaction ws, firstRow + 8, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "BAD-GROUP-OTHER", DONATION_DESCRIPTION, 1, 1
    AddTransaction ws, firstRow + 9, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "OTHER-CASHIER", "Other item", 1, 1
    ws.Cells(firstRow + 8, idColumn).Value2 = "TEST-OTHER-CONFLICT"
    ws.Cells(firstRow + 9, idColumn).Value2 = "TEST-OTHER-CONFLICT"
    AddTransaction ws, firstRow + 10, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "BAD-GROUP-DESC", DONATION_DESCRIPTION, 1, 1
    AddTransaction ws, firstRow + 11, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "BAD-GROUP-DESC", "Holiday Food Bank Donation Drive", 1, 1
    ws.Cells(firstRow + 10, idColumn).Value2 = "TEST-BAD-DESC"
    ws.Cells(firstRow + 11, idColumn).Value2 = "TEST-BAD-DESC"
    AddTransaction ws, firstRow + 12, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "BAD-GROUP-DUP", DONATION_DESCRIPTION, 5, 1
    ws.Cells(firstRow + 12, idColumn).Value2 = "TEST-DUPLICATE"
    ws.Cells(firstRow + 13, 1).Resize(1, LastUsedColumn(ws)).Value2 = _
        ws.Cells(firstRow + 12, 1).Resize(1, LastUsedColumn(ws)).Value2
    AddTransaction ws, firstRow + 14, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "BAD-GROUP-DUP", DONATION_DESCRIPTION, 2, 1
    ws.Cells(firstRow + 14, idColumn).Value2 = "TEST-DUPLICATE"
    AddTransaction ws, firstRow + 15, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "BLANK-ID-DUP", DONATION_DESCRIPTION, 5, 1
    AddTransaction ws, firstRow + 16, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "BLANK-ID-DUP", DONATION_DESCRIPTION, 5, 1
    AddTransaction ws, firstRow + 17, cashierColumn, descriptionColumn, amountColumn, quantityColumn, _
                   "ERROR-DUP", DONATION_DESCRIPTION, 4, 1
    ws.Cells(firstRow + 17, idColumn).Value2 = "TEST-ERROR-DUPLICATE"
    extraColumn = LastUsedColumn(ws) + 1
    ws.Cells(firstRow + 17, extraColumn).Value = CVErr(xlErrNA)
    ws.Cells(firstRow + 18, 1).Resize(1, extraColumn).Value2 = _
        ws.Cells(firstRow + 17, 1).Resize(1, extraColumn).Value2

    RunUpdate dashboard, "Updated"
    Set summary = ws.Parent.Worksheets(SUMMARY_SHEET)
    totalRow = FindLabel(summary, "Grand Total")
    For rowNumber = 2 To totalRow - 1
        If CStr(summary.Cells(rowNumber, 1).Value2) = "GROUP-TEST" Then
            found = True
            If CLng(summary.Cells(rowNumber, 2).Value2) <> 3 Or _
               CDec(summary.Cells(rowNumber, 3).Value2) <> CDec(6) Then
                Err.Raise vbObjectError + 2091, "TestTransactionGrouping", "Grouped count or dollar total is wrong."
            End If
        End If
        If Left$(CStr(summary.Cells(rowNumber, 1).Value2), 9) = "BAD-GROUP" Then
            Err.Raise vbObjectError + 2092, "TestTransactionGrouping", "Invalid transaction was counted."
        End If
    Next rowNumber
    If Not found Then Err.Raise vbObjectError + 2093, "TestTransactionGrouping", "Grouped cashier missing."
    AssertReviewReason summary, "Transaction has invalid donation lines or conflicting cashiers"
    AssertReviewReason summary, "Duplicate source rows share the transaction ID"
    If Not FindCashierTotals(summary, "BLANK-ID-DUP", 2, CDec(10)) Then
        Err.Raise vbObjectError + 2096, "TestTransactionGrouping", _
                  "Identical rows with blank transaction IDs were not counted per line."
    End If
    If FindCashierRow(summary, "BAD-GROUP-DUP") > 0 Then
        Err.Raise vbObjectError + 2097, "TestTransactionGrouping", _
                  "The duplicate transaction group was included in cashier totals."
    End If
    If FindCashierRow(summary, "ERROR-DUP") > 0 Then
        Err.Raise vbObjectError + 2098, "TestTransactionGrouping", _
                  "Rows containing identical Excel error values were not rejected."
    End If
    RunUpdate dashboard, "Updated"
    Set summary = ws.Parent.Worksheets(SUMMARY_SHEET)
    totalRow = FindLabel(summary, "Grand Total")
    found = False
    For rowNumber = 2 To totalRow - 1
        If CStr(summary.Cells(rowNumber, 1).Value2) = "GROUP-TEST" Then
            found = True
            If CLng(summary.Cells(rowNumber, 2).Value2) <> 3 Or _
               CDec(summary.Cells(rowNumber, 3).Value2) <> CDec(6) Then
                Err.Raise vbObjectError + 2091, "TestTransactionGrouping", "Repeated grouped update changed totals."
            End If
        End If
    Next rowNumber
    If Not found Then Err.Raise vbObjectError + 2093, "TestTransactionGrouping", "Grouped cashier missing on repeat."
    ws.Rows(firstRow + 13).ClearContents
    RunUpdate dashboard, "Updated"
    Set summary = ws.Parent.Worksheets(SUMMARY_SHEET)
    totalRow = FindLabel(summary, "Grand Total")
    found = False
    For rowNumber = 2 To totalRow - 1
        If CStr(summary.Cells(rowNumber, 1).Value2) = "BAD-GROUP-DUP" Then
            found = True
            If CLng(summary.Cells(rowNumber, 2).Value2) <> 1 Or _
               CDec(summary.Cells(rowNumber, 3).Value2) <> CDec(7) Then
                Err.Raise vbObjectError + 2094, "TestTransactionGrouping", "Corrected duplicate group has wrong totals."
            End If
        End If
    Next rowNumber
    If Not found Then Err.Raise vbObjectError + 2095, "TestTransactionGrouping", "Corrected duplicate group missing."
    ws.Rows(firstRow & ":" & firstRow + 18).ClearContents
    RunUpdate dashboard, "Updated"
End Sub

Private Sub TestLegacyMigration(ByVal sourceBook As Workbook, _
                                ByVal dashboard As Worksheet, _
                                ByVal counts As Object, _
                                ByVal expectedReviews As Long, _
                                ByVal expectedLines As Long, _
                                ByVal expectedMissingCashier As Long)
    Dim summary As Worksheet

    Set summary = sourceBook.Worksheets(SUMMARY_SHEET)
    summary.Cells.ClearContents
    summary.PageSetup.PrintArea = vbNullString
    summary.PageSetup.PrintTitleRows = vbNullString
    summary.Cells(1, 1).Value2 = "Cashier"
    summary.Cells(1, 2).Value2 = "Number of Donations"
    summary.Cells(1, 3).Value2 = "Total Donations ($)"
    summary.Cells(2, 1).Value2 = "LEGACY"
    summary.Cells(2, 2).Value2 = 1
    summary.Cells(2, 3).Value2 = 10
    summary.Cells(3, 1).Value2 = "Grand Total"
    summary.Cells(3, 2).Value2 = 1
    summary.Cells(3, 3).Value2 = 10
    RunUpdate dashboard, "Updated"
    AssertSummary sourceBook, counts, expectedReviews, expectedLines, _
                  expectedMissingCashier
End Sub

Private Sub TestWrongHeaders(ByVal sourceSheet As Worksheet, ByVal cashierColumn As Long, _
                             ByVal dashboard As Worksheet)
    Dim duplicateColumn As Long

    sourceSheet.Cells(1, cashierColumn).Value2 = "Incorrect Cashier"
    RunUpdate dashboard, "ERROR:"
    If InStr(1, CStr(dashboard.Range("C12").Value2), _
             "not a valid campaign source", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2010, "TestWrongHeaders", _
                  "A same-name workbook with incorrect headers was accepted."
    End If
    sourceSheet.Cells(1, cashierColumn).Value2 = "Cashier"

    sourceSheet.Cells(1, cashierColumn).ClearContents
    RunUpdate dashboard, "ERROR:"
    If InStr(1, CStr(dashboard.Range("C12").Value2), _
             "header 'Cashier' is missing", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2013, "TestWrongHeaders", _
                  "A source workbook without the Cashier header was accepted."
    End If
    sourceSheet.Cells(1, cashierColumn).Value2 = "Cashier"

    duplicateColumn = LastUsedColumn(sourceSheet) + 1
    sourceSheet.Cells(1, duplicateColumn).Value2 = "Cashier"
    RunUpdate dashboard, "ERROR:"
    If InStr(1, CStr(dashboard.Range("C12").Value2), _
             "header 'Cashier' is missing or duplicated", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2014, "TestWrongHeaders", _
                  "A duplicated Cashier header was accepted."
    End If
    sourceSheet.Cells(1, duplicateColumn).ClearContents
End Sub

Private Sub TestReorderedCashierColumn(ByVal sourceSheet As Worksheet, _
                                       ByVal dashboard As Worksheet, _
                                       ByVal counts As Object, _
                                       ByVal expectedReviews As Long, _
                                       ByVal expectedLines As Long, _
                                       ByVal expectedMissingCashier As Long)
    Dim cashierColumn As Long
    Dim movedColumn As Long

    cashierColumn = FindHeaderColumn(sourceSheet, LastUsedColumn(sourceSheet), "Cashier")
    If cashierColumn = 0 Then
        Err.Raise vbObjectError + 2015, "TestReorderedCashierColumn", _
                  "The Cashier column was not found before reordering."
    End If
    movedColumn = LastUsedColumn(sourceSheet) + 1
    sourceSheet.Columns(cashierColumn).Cut Destination:=sourceSheet.Columns(movedColumn)
    RunUpdate dashboard, "Updated"
    AssertSummary sourceSheet.Parent, counts, expectedReviews, expectedLines, _
                  expectedMissingCashier
    sourceSheet.Columns(movedColumn).Cut Destination:=sourceSheet.Columns(cashierColumn)
End Sub

Private Sub TestRestoreFailureWarning(ByVal sourceSheet As Worksheet, _
                                      ByVal cashierColumn As Long, ByVal dashboard As Worksheet)
    dashboard.Range("J17").Value2 = "FAIL_RESTORE"
    sourceSheet.Cells(1, cashierColumn).Value2 = "Incorrect Cashier"
    RunUpdate dashboard, "ERROR:"
    If InStr(1, CStr(dashboard.Range("C12").Value2), "not a valid campaign source", vbTextCompare) = 0 Or _
       InStr(1, CStr(dashboard.Range("C12").Value2), "ScreenUpdating could not be restored", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2012, "TestRestoreFailureWarning", _
                  "The original error and restoration failure were not both reported."
    End If
    sourceSheet.Cells(1, cashierColumn).Value2 = "Cashier"
    dashboard.Range("J17").ClearContents
End Sub

Private Sub TestDuplicateCandidate(ByVal sourceBook As Workbook, _
                                   ByVal dashboard As Worksheet, _
                                   ByRef duplicateFolder As String, _
                                   ByRef duplicatePath As String, _
                                   ByRef duplicateBook As Workbook)
    duplicateFolder = Environ$("TEMP") & Application.PathSeparator & _
                      "foodbank-duplicate-" & Format$(Now, "yyyymmddhhnnss") & _
                      CStr(Int(Timer * 100))
    MkDir duplicateFolder
    duplicatePath = duplicateFolder & Application.PathSeparator & NUMBERED_WORKBOOK
    sourceBook.SaveCopyAs duplicatePath
    Set duplicateBook = Application.Workbooks.Open( _
        Filename:=duplicatePath, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    RunUpdate dashboard, "ERROR:"
    If InStr(1, CStr(dashboard.Range("C12").Value2), _
             "More than one open workbook", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2011, "TestDuplicateCandidate", _
                  "An original and a numbered campaign workbook were not rejected as ambiguous."
    End If
    duplicateBook.Close SaveChanges:=False
    Set duplicateBook = Nothing
    Kill duplicatePath
    RmDir duplicateFolder
    duplicatePath = vbNullString
    duplicateFolder = vbNullString
End Sub

Private Sub TestUnsafeSummaryCollisions(ByVal sourceBook As Workbook, _
                                        ByVal dashboard As Worksheet, _
                                        ByVal snapshot As Variant)
    Dim summary As Worksheet
    Dim testShape As Shape
    Dim testTable As ListObject
    Dim testChart As ChartObject
    Dim testComment As Object
    Dim threadedComments As Object
    Dim testCache As PivotCache
    Dim testPivot As PivotTable
    Dim testQuery As QueryTable
    Dim collisionSheet As Worksheet
    Dim savedAlerts As Boolean

    Set summary = sourceBook.Worksheets(SUMMARY_SHEET)
    summary.Range("A1:C1").ClearContents
    summary.Range("D1").Value2 = "preserve D1"
    RunUpdate dashboard, "ERROR:"
    If CStr(summary.Range("D1").Value2) <> "preserve D1" Then
        Err.Raise vbObjectError + 2020, "TestUnsafeSummaryCollisions", _
                  "Unrelated D1 content was overwritten."
    End If
    RestoreSummaryValues summary, snapshot

    summary.Range("A10").Value2 = "preserve A10"
    RunUpdate dashboard, "ERROR:"
    If CStr(summary.Range("A10").Value2) <> "preserve A10" Then
        Err.Raise vbObjectError + 2021, "TestUnsafeSummaryCollisions", _
                  "Unrelated A10 content was overwritten."
    End If
    RestoreSummaryValues summary, snapshot

    summary.Range("G50").Value2 = "preserve G50"
    RunUpdate dashboard, "ERROR:"
    If CStr(summary.Range("G50").Value2) <> "preserve G50" Then
        Err.Raise vbObjectError + 2022, "TestUnsafeSummaryCollisions", _
                  "Unrelated G50 content was overwritten."
    End If
    RestoreSummaryValues summary, snapshot

    summary.Range("G50").Formula = "=1+1"
    RunUpdate dashboard, "ERROR:"
    summary.Range("G50").ClearContents
    RestoreSummaryValues summary, snapshot

    summary.Range("G50:H50").Merge
    RunUpdate dashboard, "ERROR:"
    summary.Range("G50:H50").UnMerge
    RestoreSummaryValues summary, snapshot

    summary.Cells(50, 4).Value2 = "Test"
    summary.Cells(50, 5).Value2 = "Value"
    summary.Cells(51, 4).Value2 = "A"
    summary.Cells(51, 5).Value2 = 1
    Set testTable = summary.ListObjects.Add(xlSrcRange, summary.Range("D50:E51"), , xlYes)
    RunUpdate dashboard, "ERROR:"
    testTable.Delete
    summary.Range("D50:E51").ClearContents
    RestoreSummaryValues summary, snapshot

    summary.Range("G50").AddComment "preserve comment"
    RunUpdate dashboard, "ERROR:"
    summary.Range("G50").Comment.Delete
    RestoreSummaryValues summary, snapshot

    Set testComment = CallByName(summary.Range("G50"), "AddCommentThreaded", VbMethod, "preserve threaded comment")
    RunUpdate dashboard, "ERROR:"
    AssertCollisionReason dashboard, "threaded comments"
    Set threadedComments = CallByName(summary, "CommentsThreaded", VbGet)
    If threadedComments.Count <> 1 Then
        Err.Raise vbObjectError + 2029, "TestUnsafeSummaryCollisions", "Threaded comment was lost."
    End If
    testComment.Delete

    summary.Hyperlinks.Add Anchor:=summary.Range("G50"), Address:="https://example.invalid/", _
                           TextToDisplay:="preserve hyperlink"
    RunUpdate dashboard, "ERROR:"
    AssertCollisionReason dashboard, "hyperlinks"
    If summary.Hyperlinks.Count <> 1 Then
        Err.Raise vbObjectError + 2025, "TestUnsafeSummaryCollisions", "Hyperlink was lost."
    End If
    summary.Hyperlinks(1).Delete
    summary.Range("G50").ClearContents
    RestoreSummaryValues summary, snapshot

    summary.Range("G50").Validation.Add Type:=xlValidateList, Formula1:="one,two"
    RunUpdate dashboard, "ERROR:"
    AssertCollisionReason dashboard, "data validation"
    If summary.Range("G50").Validation.Type <> xlValidateList Then
        Err.Raise vbObjectError + 2026, "TestUnsafeSummaryCollisions", "Data validation was lost."
    End If
    summary.Range("G50").Validation.Delete

    summary.Range("G50").FormatConditions.Add Type:=xlCellValue, Operator:=xlGreater, Formula1:="1"
    RunUpdate dashboard, "ERROR:"
    AssertCollisionReason dashboard, "conditional formatting"
    If summary.Range("G50").FormatConditions.Count <> 1 Then
        Err.Raise vbObjectError + 2027, "TestUnsafeSummaryCollisions", "Conditional formatting was lost."
    End If
    summary.Range("G50").FormatConditions.Delete

    summary.Names.Add Name:="PreserveTestName", RefersTo:=summary.Range("G50")
    RunUpdate dashboard, "ERROR:"
    AssertCollisionReason dashboard, "sheet-level named range"
    If summary.Names("PreserveTestName") Is Nothing Then
        Err.Raise vbObjectError + 2028, "TestUnsafeSummaryCollisions", "Sheet-level name was lost."
    End If
    summary.Names("PreserveTestName").Delete

    Set testCache = sourceBook.PivotCaches.Create( _
        SourceType:=xlDatabase, SourceData:=sourceBook.Worksheets(SOURCE_SHEET).Range("A1").CurrentRegion)
    Set testPivot = testCache.CreatePivotTable(TableDestination:=summary.Range("K50"), _
                                               TableName:="PreserveTestPivot")
    RunUpdate dashboard, "ERROR:"
    AssertCollisionReason dashboard, "pivot tables"
    If summary.PivotTables.Count <> 1 Then
        Err.Raise vbObjectError + 2029, "TestUnsafeSummaryCollisions", "Pivot table was lost."
    End If
    testPivot.TableRange2.Clear

    Set testQuery = summary.QueryTables.Add( _
        Connection:="TEXT;C:\nonexistent-foodbank-test.txt", Destination:=summary.Range("K50"))
    RunUpdate dashboard, "ERROR:"
    AssertCollisionReason dashboard, "external data"
    If summary.QueryTables.Count <> 1 Then
        Err.Raise vbObjectError + 2029, "TestUnsafeSummaryCollisions", "External data object was lost."
    End If
    testQuery.Delete

    Set testShape = summary.Shapes.AddShape(msoShapeRectangle, 20, 20, 30, 20)
    RunUpdate dashboard, "ERROR:"
    testShape.Delete
    RestoreSummaryValues summary, snapshot

    Set testChart = summary.ChartObjects.Add(10, 10, 100, 60)
    RunUpdate dashboard, "ERROR:"
    testChart.Delete
    RestoreSummaryValues summary, snapshot

    summary.Visible = xlSheetHidden
    RunUpdate dashboard, "ERROR:"
    summary.Visible = xlSheetVisible
    RestoreSummaryValues summary, snapshot

    savedAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    Set collisionSheet = sourceBook.Worksheets.Add(After:=sourceBook.Worksheets(sourceBook.Worksheets.Count))
    collisionSheet.Name = RECOVERY_SHEET
    collisionSheet.Range("A1").Value2 = "preserve recovery collision"
    RunUpdate dashboard, "ERROR:"
    If CStr(collisionSheet.Range("A1").Value2) <> _
       "preserve recovery collision" Then
        Err.Raise vbObjectError + 2023, "TestUnsafeSummaryCollisions", _
                  "An existing recovery sheet was overwritten."
    End If
    collisionSheet.Delete

    Set collisionSheet = sourceBook.Worksheets.Add(After:=sourceBook.Worksheets(sourceBook.Worksheets.Count))
    collisionSheet.Name = WORKING_SHEET
    collisionSheet.Range("A1").Value2 = "preserve working collision"
    RunUpdate dashboard, "ERROR:"
    If CStr(collisionSheet.Range("A1").Value2) <> _
       "preserve working collision" Then
        Err.Raise vbObjectError + 2024, "TestUnsafeSummaryCollisions", _
                  "An existing temporary output sheet was overwritten."
    End If
    collisionSheet.Delete
    Application.DisplayAlerts = savedAlerts

    savedAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    summary.Protect
    RunUpdate dashboard, "ERROR:"
    summary.Unprotect
    Application.DisplayAlerts = savedAlerts
    RestoreSummaryValues summary, snapshot
End Sub

Private Sub AssertCollisionReason(ByVal dashboard As Worksheet, ByVal expected As String)
    If InStr(1, CStr(dashboard.Range("C12").Value2), expected, vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2029, "AssertCollisionReason", _
                  "The collision was not rejected for the expected reason: " & expected
    End If
End Sub

Private Sub TestFailureRecovery(ByVal sourceBook As Workbook, _
                                ByVal dashboard As Worksheet, _
                                ByVal snapshot As Variant)
    Dim stages As Variant
    Dim stage As Variant

    stages = Array("AfterWorkingSheet", "AfterOutputWrite", "DuringFormatting", _
                   "AfterFormatting", "AfterValidation", "AfterBackupRename", _
                   "AfterSummaryPublish", "BeforeBackupCleanup", "DuringBackupDelete")
    For Each stage In stages
        dashboard.Range(TEST_STAGE_CELL).Value2 = "FAIL_AT:" & CStr(stage)
        RunUpdate dashboard, "ERROR:"
        If WorksheetExists(sourceBook, RECOVERY_SHEET) Or _
           WorksheetExists(sourceBook, WORKING_SHEET) Then
            Err.Raise vbObjectError + 2030, "TestFailureRecovery", _
                      "A temporary recovery/output sheet remained after " & CStr(stage)
        End If
        AssertSnapshot sourceBook.Worksheets(SUMMARY_SHEET), snapshot
    Next stage
    dashboard.Range(TEST_STAGE_CELL).ClearContents
End Sub

Private Sub TestRollbackFailureRecovery(ByVal sourceBook As Workbook, _
                                        ByVal dashboard As Worksheet)
    Dim savedAlerts As Boolean

    dashboard.Range(TEST_STAGE_CELL).Value2 = "FAIL_AT:AfterSummaryPublish"
    dashboard.Range(TEST_ROLLBACK_CELL).Value2 = "FAIL_ROLLBACK"
    RunUpdate dashboard, "Update not confirmed:"
    If Not WorksheetExists(sourceBook, RECOVERY_SHEET) Then
        Err.Raise vbObjectError + 2040, "TestRollbackFailureRecovery", _
                  "The previous summary was not retained after injected rollback failure."
    End If

    savedAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    sourceBook.Worksheets(SUMMARY_SHEET).Name = WORKING_SHEET
    sourceBook.Worksheets(RECOVERY_SHEET).Name = SUMMARY_SHEET
    sourceBook.Worksheets(WORKING_SHEET).Delete
    Application.DisplayAlerts = savedAlerts
    dashboard.Range("C14").ClearContents
    dashboard.Range("J14:J16").ClearContents
    dashboard.Range(TEST_CONFIRM_CELL).Value2 = "TEST_CONFIRM"
End Sub

Private Sub TestLargeLoads(ByVal ws As Worksheet, ByVal cashierColumn As Long, _
                           ByVal descriptionColumn As Long, ByVal amountColumn As Long, _
                           ByVal quantityColumn As Long, ByVal dashboard As Worksheet)
    Dim originalLastRow As Long
    Dim originalLastColumn As Long
    Dim currentLastRow As Long
    Dim currentLastColumn As Long
    Dim originalData As Variant
    Dim workloadSize As Variant
    Dim elapsedStart As Single
    Dim memoryBefore As Long
    Dim memoryAfter As Long
    Dim elapsedSeconds As Double
    Dim counts As Object
    Dim reviewCount As Long
    Dim donationLines As Long
    Dim missingCashierCount As Long

    originalLastRow = LastUsedRow(ws)
    originalLastColumn = LastUsedColumn(ws)
    If originalLastRow > 1 Then
        originalData = ws.Range(ws.Cells(2, 1), _
                                ws.Cells(originalLastRow, originalLastColumn)).Formula
    End If

    For Each workloadSize In Array(162, 5000, 10000, 25000, 50000)
        currentLastRow = LastUsedRow(ws)
        currentLastColumn = LastUsedColumn(ws)
        If currentLastRow > 1 Then
            ws.Range(ws.Cells(2, 1), _
                     ws.Cells(currentLastRow, currentLastColumn)).ClearContents
        End If
        AddSyntheticRecords ws, 2, CLng(workloadSize), cashierColumn, _
                            descriptionColumn, amountColumn, quantityColumn
        CalculateExpected ws, cashierColumn, descriptionColumn, amountColumn, _
                          counts, reviewCount, donationLines, missingCashierCount
        memoryBefore = Application.MemoryUsed
        elapsedStart = Timer
        RunUpdate dashboard, "Updated"
        elapsedSeconds = Timer - elapsedStart
        If elapsedSeconds < 0 Then elapsedSeconds = elapsedSeconds + 86400
        AssertSummary ws.Parent, counts, reviewCount, donationLines, missingCashierCount
        memoryAfter = Application.MemoryUsed
        Debug.Print "LOAD rows=" & CStr(workloadSize) & _
                    " seconds=" & Format$(elapsedSeconds, "0.00") & _
                    " excel_memory_before=" & CStr(memoryBefore) & _
                    " excel_memory_after=" & CStr(memoryAfter)
    Next workloadSize

    currentLastRow = LastUsedRow(ws)
    currentLastColumn = LastUsedColumn(ws)
    If currentLastRow > 1 Then
        ws.Range(ws.Cells(2, 1), _
                 ws.Cells(currentLastRow, currentLastColumn)).ClearContents
    End If
    If originalLastRow > 1 Then
        ws.Range(ws.Cells(2, 1), _
                 ws.Cells(originalLastRow, originalLastColumn)).Formula = originalData
    End If
End Sub

Private Sub TestSingleAndEmptyDataset(ByVal sourceBook As Workbook, _
                                      ByVal sourceSheet As Worksheet, _
                                      ByVal dashboard As Worksheet, _
                                      ByVal cashierColumn As Long, _
                                      ByVal descriptionColumn As Long, _
                                      ByVal amountColumn As Long, _
                                      ByVal quantityColumn As Long)
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim counts As Object
    Dim reviews As Long
    Dim lines As Long
    Dim missingCashier As Long

    lastRow = LastUsedRow(sourceSheet)
    lastColumn = LastUsedColumn(sourceSheet)
    If lastRow > 2 Then sourceSheet.Rows("3:" & lastRow).ClearContents
    sourceSheet.Cells(2, cashierColumn).Value2 = "ONE-LINE"
    sourceSheet.Cells(2, descriptionColumn).Value2 = DONATION_DESCRIPTION
    sourceSheet.Cells(2, amountColumn).Value2 = 2.5
    If quantityColumn > 0 Then sourceSheet.Cells(2, quantityColumn).Value2 = 5
    CalculateExpected sourceSheet, cashierColumn, descriptionColumn, amountColumn, _
                      counts, reviews, lines, missingCashier
    RunUpdate dashboard, "Updated"
    AssertSummary sourceBook, counts, reviews, lines, missingCashier

    sourceSheet.Range(sourceSheet.Cells(2, 1), sourceSheet.Cells(2, lastColumn)).ClearContents
    CalculateExpected sourceSheet, cashierColumn, descriptionColumn, amountColumn, _
                      counts, reviews, lines, missingCashier
    RunUpdate dashboard, "Updated"
    AssertSummary sourceBook, counts, reviews, lines, missingCashier
End Sub

Private Sub AddSyntheticRecords(ByVal ws As Worksheet, ByVal firstRow As Long, _
                                ByVal count As Long, ByVal cashierColumn As Long, _
                                ByVal descriptionColumn As Long, ByVal amountColumn As Long, _
                                ByVal quantityColumn As Long)
    Dim cashiers() As Variant
    Dim descriptions() As Variant
    Dim amounts() As Variant
    Dim quantities() As Variant
    Dim index As Long

    ReDim cashiers(1 To count, 1 To 1)
    ReDim descriptions(1 To count, 1 To 1)
    ReDim amounts(1 To count, 1 To 1)
    If quantityColumn > 0 Then ReDim quantities(1 To count, 1 To 1)
    For index = 1 To count
        cashiers(index, 1) = "LOAD-" & Format$(((index - 1) Mod 100) + 1, "000")
        descriptions(index, 1) = DONATION_DESCRIPTION
        amounts(index, 1) = 1
        If quantityColumn > 0 Then quantities(index, 1) = 2
    Next index
    ws.Cells(firstRow, cashierColumn).Resize(count, 1).Value2 = cashiers
    ws.Cells(firstRow, descriptionColumn).Resize(count, 1).Value2 = descriptions
    ws.Cells(firstRow, amountColumn).Resize(count, 1).Value2 = amounts
    If quantityColumn > 0 Then
        ws.Cells(firstRow, quantityColumn).Resize(count, 1).Value2 = quantities
    End If
End Sub

Private Sub AddTransaction(ByVal ws As Worksheet, ByVal rowNumber As Long, _
                           ByVal cashierColumn As Long, ByVal descriptionColumn As Long, _
                           ByVal amountColumn As Long, ByVal quantityColumn As Long, _
                           ByVal cashier As Variant, ByVal description As Variant, _
                           ByVal amount As Variant, ByVal quantity As Long)
    ws.Cells(rowNumber, cashierColumn).Value = cashier
    ws.Cells(rowNumber, descriptionColumn).Value = description
    ws.Cells(rowNumber, amountColumn).Value = amount
    If quantityColumn > 0 Then ws.Cells(rowNumber, quantityColumn).Value = quantity
End Sub

Private Sub CalculateExpected(ByVal ws As Worksheet, ByVal cashierColumn As Long, _
                              ByVal descriptionColumn As Long, ByVal amountColumn As Long, _
                              ByRef counts As Object, ByRef reviewCount As Long, _
                              ByRef donationLines As Long, _
                              ByRef missingCashierCount As Long)
    Dim rowNumber As Long
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim cashier As String
    Dim description As String
    Dim descriptionValue As Variant
    Dim amountValue As Variant
    Dim validCashier As Boolean
    Dim malformedDescription As Boolean
    Dim hasData As Boolean
    Dim key As Variant
    Dim donationPattern As Object

    Set counts = CreateObject("Scripting.Dictionary")
    counts.CompareMode = vbBinaryCompare
    Set donationPattern = CreateObject("VBScript.RegExp")
    donationPattern.IgnoreCase = True
    donationPattern.Pattern = "^holiday food bank donation( *\$([0-9]+(\.[0-9]{1,2})?|\.[0-9]{1,2}))?$"
    reviewCount = 0
    donationLines = 0
    missingCashierCount = 0
    lastRow = LastUsedRow(ws)
    lastColumn = LastUsedColumn(ws)
    For rowNumber = 2 To lastRow
        descriptionValue = ws.Cells(rowNumber, descriptionColumn).Value2
        amountValue = ws.Cells(rowNumber, amountColumn).Value2
        description = NormalizeForTest(descriptionValue)
        cashier = NormalizeForTest(ws.Cells(rowNumber, cashierColumn).Value2)
        validCashier = (Len(cashier) > 0 And Not IsError(ws.Cells(rowNumber, cashierColumn).Value2) And _
                        VarType(ws.Cells(rowNumber, cashierColumn).Value2) <> vbBoolean And _
                        VarType(ws.Cells(rowNumber, cashierColumn).Value2) <> vbDate)
        malformedDescription = IsError(descriptionValue) Or _
            (Not IsEmpty(descriptionValue) And Not IsNull(descriptionValue) And _
             VarType(descriptionValue) <> vbString)

        If donationPattern.Test(description) Then
            donationLines = donationLines + 1
            If Not validCashier Then missingCashierCount = missingCashierCount + 1
            If Not validCashier Or Not ValidTestAmount(amountValue) Then
                reviewCount = reviewCount + 1
            Else
                If counts.Exists(cashier) Then
                    counts(cashier) = CLng(counts(cashier)) + 1
                Else
                    counts.Add cashier, CLng(1)
                End If
            End If
        ElseIf malformedDescription Or Len(description) = 0 Or _
               InStr(1, description, "Holiday Food Bank", vbTextCompare) > 0 Then
            hasData = False
            For key = 1 To lastColumn
                If HasValueForTest(ws.Cells(rowNumber, CLng(key)).Value2) Then
                    hasData = True
                    Exit For
                End If
            Next key
            If hasData Then reviewCount = reviewCount + 1
        End If
    Next rowNumber
End Sub

Private Function ValidTestAmount(ByVal value As Variant) As Boolean
    Dim number As Variant
    Dim pattern As Object
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then Exit Function
    If VarType(value) = vbBoolean Or VarType(value) = vbDate Then Exit Function
    On Error GoTo InvalidAmount
    If VarType(value) = vbString Then
        Set pattern = CreateObject("VBScript.RegExp")
        pattern.Pattern = "^\+?([0-9]+(\.[0-9]{1,2})?|\.[0-9]{1,2})$"
        If Not pattern.Test(Trim$(CStr(value))) Then Exit Function
        number = CDec(Val(Trim$(CStr(value))))
    Else
        If Not IsNumeric(value) Then Exit Function
        number = CDec(value)
    End If
    If number <= 0 Then Exit Function
    If number * CDec(100) <> Fix(number * CDec(100)) Then Exit Function
    ValidTestAmount = True
    Exit Function
InvalidAmount:
    Err.Clear
End Function

Private Sub AssertSummary(ByVal sourceBook As Workbook, ByVal counts As Object, _
                          ByVal expectedReviews As Long, ByVal expectedLines As Long, _
                          ByVal expectedMissingCashier As Long)
    Dim summary As Worksheet
    Dim rowNumber As Long
    Dim grandTotalRow As Long
    Dim reviewTitleRow As Long
    Dim cashier As String
    Dim previousCashier As String
    Dim counted As Long
    Dim reviews As Long
    Dim value As Variant
    Dim key As Variant
    Dim expectedAmounts As Object
    Dim totalAmount As Variant

    Set summary = sourceBook.Worksheets(SUMMARY_SHEET)
    Set expectedAmounts = ExpectedAmounts(sourceBook.Worksheets(SOURCE_SHEET))
    totalAmount = CDec(0)
    If CStr(summary.Cells(1, 1).Value2) <> "Cashier ID" Or _
       CStr(summary.Cells(1, 2).Value2) <> "Number of Donations" Or _
       CStr(summary.Cells(1, 3).Value2) <> "Total Donations ($)" Then
        Err.Raise vbObjectError + 2050, "AssertSummary", "Donation summary headings are wrong."
    End If
    grandTotalRow = FindLabel(summary, "Grand Total")
    If grandTotalRow < 2 Then
        Err.Raise vbObjectError + 2052, "AssertSummary", "Grand Total count row is missing."
    End If
    For rowNumber = 2 To grandTotalRow - 1
        cashier = CStr(summary.Cells(rowNumber, 1).Value2)
        If Len(cashier) > 0 Then
            If Not counts.Exists(cashier) Then
                Err.Raise vbObjectError + 2053, "AssertSummary", "Unexpected cashier ID: " & cashier
            End If
            If CLng(summary.Cells(rowNumber, 2).Value2) <> CLng(counts(cashier)) Then
                Err.Raise vbObjectError + 2054, "AssertSummary", "Cashier count mismatch: " & cashier
            End If
            If Not expectedAmounts.Exists(cashier) Then
                Err.Raise vbObjectError + 2051, "AssertSummary", "Cashier amount is missing: " & cashier
            End If
            If CDec(summary.Cells(rowNumber, 3).Value2) <> CDec(expectedAmounts(cashier)) Then
                Err.Raise vbObjectError + 2051, "AssertSummary", "Cashier dollar total mismatch: " & cashier
            End If
            totalAmount = totalAmount + CDec(expectedAmounts(cashier))
            If Len(previousCashier) > 0 And StrComp(previousCashier, cashier, vbBinaryCompare) > 0 Then
                Err.Raise vbObjectError + 2055, "AssertSummary", "Cashier IDs are not in binary order."
            End If
            previousCashier = cashier
            counted = counted + CLng(summary.Cells(rowNumber, 2).Value2)
        End If
    Next rowNumber
    If counted <> CLng(summary.Cells(grandTotalRow, 2).Value2) Or counted <> SumCounts(counts) Then
        Err.Raise vbObjectError + 2056, "AssertSummary", "Cashier counts do not reconcile."
    End If
    If CDec(summary.Cells(grandTotalRow, 3).Value2) <> totalAmount Then
        Err.Raise vbObjectError + 2056, "AssertSummary", "Donation dollar totals do not reconcile."
    End If
    If counts.Count <> grandTotalRow - 2 Then
        Err.Raise vbObjectError + 2057, "AssertSummary", "The summary contains missing or extra cashier rows."
    End If
    For Each key In counts.Keys
        If Not CashierExistsInSummary(summary, grandTotalRow, CStr(key)) Then
            Err.Raise vbObjectError + 2058, "AssertSummary", "Cashier missing from summary: " & CStr(key)
        End If
    Next key

    reviewTitleRow = FindLabel(summary, "Records Requiring Review")
    If reviewTitleRow = 0 Then
        Err.Raise vbObjectError + 2059, "AssertSummary", "Review section is missing."
    End If
    If CLng(summary.Cells(3, 5).Value2) <> expectedLines Or _
       CLng(summary.Cells(4, 5).Value2) <> counted Or _
       CLng(summary.Cells(6, 5).Value2) <> expectedReviews Or _
       CLng(summary.Cells(7, 5).Value2) <> expectedMissingCashier Or _
       CLng(summary.Cells(8, 5).Value2) <> counted Then
        Err.Raise vbObjectError + 2060, "AssertSummary", "Nonfinancial reconciliation counts do not match."
    End If
    If StrComp(CStr(summary.Cells(reviewTitleRow + 1, 1).Value2), _
               "Source Worksheet", vbBinaryCompare) <> 0 Or _
       StrComp(CStr(summary.Cells(reviewTitleRow + 1, 6).Value2), _
               "Review Reason", vbBinaryCompare) <> 0 Then
        Err.Raise vbObjectError + 2061, "AssertSummary", "Review report columns are incorrect."
    End If
    For rowNumber = reviewTitleRow + 2 To LastUsedRow(summary)
        If IsNumeric(summary.Cells(rowNumber, 2).Value2) Then reviews = reviews + 1
    Next rowNumber
    If reviews <> expectedReviews Then
        If StrComp(CStr(summary.Cells(reviewTitleRow + 2, 1).Value2), _
                   "No records require review.", vbBinaryCompare) <> 0 Or expectedReviews <> 0 Then
            Err.Raise vbObjectError + 2062, "AssertSummary", "Review row count is incorrect."
        End If
    End If
End Sub

Private Function ExpectedAmounts(ByVal ws As Worksheet) As Object
    Dim amounts As Object
    Dim pattern As Object
    Dim data As Variant
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim cashierColumn As Long
    Dim descriptionColumn As Long
    Dim amountColumn As Long
    Dim cashier As String
    Dim rowNumber As Long
    Dim cashierValue As Variant
    Dim amountValue As Variant

    Set amounts = CreateObject("Scripting.Dictionary")
    amounts.CompareMode = vbBinaryCompare
    Set pattern = CreateObject("VBScript.RegExp")
    pattern.IgnoreCase = True
    pattern.Pattern = "^holiday food bank donation( *\$([0-9]+(\.[0-9]{1,2})?|\.[0-9]{1,2}))?$"
    lastRow = LastUsedRow(ws)
    lastColumn = LastUsedColumn(ws)
    cashierColumn = FindHeaderColumn(ws, lastColumn, "Cashier")
    descriptionColumn = FindHeaderColumn(ws, lastColumn, "Item Description")
    amountColumn = FindHeaderColumn(ws, lastColumn, "Subtotal of Transactions $")
    If lastRow > 1 Then
        data = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastColumn)).Value2
        For rowNumber = 1 To UBound(data, 1)
            cashierValue = data(rowNumber, cashierColumn)
            amountValue = data(rowNumber, amountColumn)
            cashier = NormalizeForTest(cashierValue)
            If Not IsError(cashierValue) And VarType(cashierValue) <> vbBoolean And Len(cashier) > 0 Then
                If pattern.Test(NormalizeForTest(data(rowNumber, descriptionColumn))) And _
                   ValidTestAmount(amountValue) Then
                    If Not amounts.Exists(cashier) Then amounts.Add cashier, CDec(0)
                    If VarType(amountValue) = vbString Then
                        amounts(cashier) = CDec(amounts(cashier)) + CDec(Val(Trim$(CStr(amountValue))))
                    Else
                        amounts(cashier) = CDec(amounts(cashier)) + CDec(amountValue)
                    End If
                End If
            End If
        Next rowNumber
    End If
    Set ExpectedAmounts = amounts
End Function

Private Sub AssertReviewReason(ByVal summary As Worksheet, ByVal reasonPart As String)
    Dim reviewTitleRow As Long
    Dim rowNumber As Long
    reviewTitleRow = FindLabel(summary, "Records Requiring Review")
    For rowNumber = reviewTitleRow + 2 To LastUsedRow(summary)
        If InStr(1, CStr(summary.Cells(rowNumber, 6).Value2), reasonPart, vbTextCompare) > 0 Then Exit Sub
    Next rowNumber
    Err.Raise vbObjectError + 2070, "AssertReviewReason", _
              "Review reason was not found: " & reasonPart
End Sub

Private Function SumCounts(ByVal counts As Object) As Long
    Dim key As Variant
    For Each key In counts.Keys
        SumCounts = SumCounts + CLng(counts(key))
    Next key
End Function

Private Function CashierExistsInSummary(ByVal summary As Worksheet, _
                                        ByVal grandTotalRow As Long, _
                                        ByVal cashier As String) As Boolean
    Dim rowNumber As Long
    For rowNumber = 2 To grandTotalRow - 1
        If StrComp(CStr(summary.Cells(rowNumber, 1).Value2), cashier, vbBinaryCompare) = 0 Then
            CashierExistsInSummary = True
            Exit Function
        End If
    Next rowNumber
End Function

Private Sub RunUpdate(ByVal dashboard As Worksheet, ByVal expectedStatus As String)
    Dim screenUpdating As Boolean
    Dim enableEvents As Boolean
    Dim alerts As Boolean
    Dim calculation As XlCalculation
    Dim actionName As String
    Dim statusText As String

    If dashboard.Buttons.Count <> 1 Then
        Err.Raise vbObjectError + 2080, "RunUpdate", "Expected one assigned dashboard button."
    End If
    actionName = CStr(dashboard.Buttons(1).OnAction)
    If InStr(1, actionName, "UpdateCashierDonationCounts", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2081, "RunUpdate", "The button is not assigned to the production update macro."
    End If
    screenUpdating = Application.ScreenUpdating
    enableEvents = Application.EnableEvents
    alerts = Application.DisplayAlerts
    calculation = Application.Calculation
    Application.Run actionName
    statusText = CStr(dashboard.Range("C12").Value2)
    If InStr(1, statusText, expectedStatus, vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2082, "RunUpdate", _
                  "Unexpected update status; expected '" & expectedStatus & "': " & statusText
    End If
    If Application.ScreenUpdating <> screenUpdating Or _
       Application.EnableEvents <> enableEvents Or _
       Application.DisplayAlerts <> alerts Or _
       Application.Calculation <> calculation Then
        Err.Raise vbObjectError + 2083, "RunUpdate", _
                  "The update failed to restore captured Excel application settings."
    End If
End Sub

Private Function SnapshotSummary(ByVal summary As Worksheet) As Variant
    SnapshotSummary = summary.Range("A1:J100").Value2
End Function

Private Sub RestoreSummaryValues(ByVal summary As Worksheet, ByVal values As Variant)
    summary.Range("A1:J100").Value2 = values
End Sub

Private Sub AssertSnapshot(ByVal summary As Worksheet, ByVal expected As Variant)
    Dim rowNumber As Long
    Dim columnNumber As Long
    For rowNumber = 1 To 100
        For columnNumber = 1 To 10
            If Not SameValue(expected(rowNumber, columnNumber), _
                             summary.Cells(rowNumber, columnNumber).Value2) Then
                Err.Raise vbObjectError + 2090, "AssertSnapshot", _
                          "The pre-update summary changed at " & _
                          summary.Cells(rowNumber, columnNumber).Address(False, False)
            End If
        Next columnNumber
    Next rowNumber
End Sub

Private Sub AssertOriginalSource(ByVal ws As Worksheet, ByVal values As Variant, _
                                 ByVal formulas As Variant, ByRef formats() As Variant, _
                                 ByVal rowCount As Long, ByVal columnCount As Long)
    Dim rowNumber As Long
    Dim columnNumber As Long
    For rowNumber = 1 To rowCount
        For columnNumber = 1 To columnCount
            If Not SameValue(values(rowNumber, columnNumber), _
                             ws.Cells(rowNumber, columnNumber).Value2) Or _
               Not SameValue(formulas(rowNumber, columnNumber), _
                             ws.Cells(rowNumber, columnNumber).Formula) Or _
               Not SameValue(formats(rowNumber, columnNumber), _
                             ws.Cells(rowNumber, columnNumber).NumberFormat) Then
                Err.Raise vbObjectError + 2091, "AssertOriginalSource", _
                          "Original transaction data, formula, or format changed at " & _
                          ws.Cells(rowNumber, columnNumber).Address(False, False)
            End If
        Next columnNumber
    Next rowNumber
End Sub

Private Sub AssertWorksheetOrder(ByVal wb As Workbook, ByRef expectedNames() As String)
    Dim index As Long
    If wb.Worksheets.Count <> UBound(expectedNames) Then
        Err.Raise vbObjectError + 2092, "AssertWorksheetOrder", "The worksheet count changed."
    End If
    For index = LBound(expectedNames) To UBound(expectedNames)
        If StrComp(wb.Worksheets(index).Name, expectedNames(index), vbBinaryCompare) <> 0 Then
            Err.Raise vbObjectError + 2093, "AssertWorksheetOrder", "Worksheet names or order changed."
        End If
    Next index
End Sub

Private Sub AssertUnrelatedSheet(ByVal wb As Workbook)
    If CStr(wb.Worksheets("Unrelated Test Sheet").Range("A1").Value2) <> "preserve this" Or _
       CStr(wb.Worksheets("Unrelated Test Sheet").Range("A2").Formula) <> "=1+1" Or _
       wb.Worksheets("Unrelated Test Sheet").Visible <> xlSheetVeryHidden Then
        Err.Raise vbObjectError + 2094, "AssertUnrelatedSheet", _
                  "An unrelated hidden worksheet was changed."
    End If
End Sub

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal lastColumn As Long, _
                                  ByVal headerText As String) As Long
    Dim columnNumber As Long
    For columnNumber = 1 To lastColumn
        If Not IsError(ws.Cells(1, columnNumber).Value2) Then
            If StrComp(NormalizeForTest(ws.Cells(1, columnNumber).Value2), _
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
        If Not IsError(ws.Cells(rowNumber, 1).Value2) Then
            If StrComp(NormalizeForTest(ws.Cells(rowNumber, 1).Value2), _
                       label, vbTextCompare) = 0 Then
                FindLabel = rowNumber
                Exit Function
            End If
        End If
    Next rowNumber
End Function

Private Function FindCashierTotals(ByVal ws As Worksheet, ByVal cashier As String, _
                                   ByVal expectedCount As Long, _
                                   ByVal expectedAmount As Variant) As Boolean
    Dim rowNumber As Long
    Dim totalRow As Long

    totalRow = FindLabel(ws, "Grand Total")
    For rowNumber = 2 To totalRow - 1
        If StrComp(CStr(ws.Cells(rowNumber, 1).Value2), cashier, vbBinaryCompare) = 0 Then
            FindCashierTotals = (CLng(ws.Cells(rowNumber, 2).Value2) = expectedCount And _
                                 CDec(ws.Cells(rowNumber, 3).Value2) = CDec(expectedAmount))
            Exit Function
        End If
    Next rowNumber
End Function

Private Function FindCashierRow(ByVal ws As Worksheet, ByVal cashier As String) As Long
    Dim rowNumber As Long
    Dim totalRow As Long

    totalRow = FindLabel(ws, "Grand Total")
    For rowNumber = 2 To totalRow - 1
        If StrComp(CStr(ws.Cells(rowNumber, 1).Value2), cashier, vbBinaryCompare) = 0 Then
            FindCashierRow = rowNumber
            Exit Function
        End If
    Next rowNumber
End Function

Private Function LastUsedRow(ByVal ws As Worksheet) As Long
    Dim found As Range
    Set found = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlValues, _
                              LookAt:=xlPart, SearchOrder:=xlByRows, _
                              SearchDirection:=xlPrevious, MatchCase:=False, SearchFormat:=False)
    If Not found Is Nothing Then LastUsedRow = found.Row
End Function

Private Function LastUsedColumn(ByVal ws As Worksheet) As Long
    Dim found As Range
    Set found = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlValues, _
                              LookAt:=xlPart, SearchOrder:=xlByColumns, _
                              SearchDirection:=xlPrevious, MatchCase:=False, SearchFormat:=False)
    If Not found Is Nothing Then LastUsedColumn = found.Column
End Function

Private Function NormalizeForTest(ByVal value As Variant) As String
    Dim result As String
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then Exit Function
    result = Replace(CStr(value), ChrW(160), " ")
    result = Replace(result, vbTab, " ")
    result = Trim$(result)
    Do While InStr(1, result, "  ", vbBinaryCompare) > 0
        result = Replace(result, "  ", " ")
    Loop
    NormalizeForTest = result
End Function

Private Function HasValueForTest(ByVal value As Variant) As Boolean
    If IsError(value) Then
        HasValueForTest = True
    ElseIf IsNull(value) Or IsEmpty(value) Then
        HasValueForTest = False
    Else
        HasValueForTest = (Len(NormalizeForTest(value)) > 0)
    End If
End Function

Private Function SameValue(ByVal expected As Variant, ByVal actual As Variant) As Boolean
    If IsError(expected) Or IsError(actual) Then
        SameValue = IsError(expected) And IsError(actual)
    ElseIf IsNull(expected) Or IsNull(actual) Then
        SameValue = IsNull(expected) And IsNull(actual)
    ElseIf IsEmpty(expected) Or IsEmpty(actual) Then
        SameValue = IsEmpty(expected) And IsEmpty(actual)
    Else
        SameValue = (CStr(expected) = CStr(actual))
    End If
End Function

Private Function WorksheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    WorksheetExists = Not ws Is Nothing
End Function
