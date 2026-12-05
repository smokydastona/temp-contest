Option Explicit

Private Const SOURCE_WORKBOOK As String = "En - Holiday Foodbank Campaign.xlsx"
Private Const SOURCE_SHEET As String = "Prioritization"
Private Const SUMMARY_SHEET As String = "Cashier Donation Summary"
Private Const SUMMARY_BACKUP_SHEET As String = "_DonationSummaryBackup"
Private Const DASHBOARD_SHEET As String = "Dashboard"
Private Const DONATION_PREFIX As String = "Holiday Food Bank Donation"
Private Const SUMMARY_COLUMN_COUNT As Long = 7

Public Sub UpdateCashierDonationCounts()
    Dim sourceBook As Workbook
    Dim dashboard As Worksheet
    Dim previousScreenUpdating As Boolean
    Dim previousEnableEvents As Boolean
    Dim previousCalculation As XlCalculation
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorText As String
    Dim restoreError As String
    Dim refreshWarning As String

    previousScreenUpdating = Application.ScreenUpdating
    previousEnableEvents = Application.EnableEvents
    previousCalculation = Application.Calculation

    On Error GoTo Failed
    Set dashboard = ThisWorkbook.Worksheets(DASHBOARD_SHEET)
    dashboard.Range("C12").Value = "Updating..."
    dashboard.Range("C12").Font.Color = RGB(89, 89, 89)

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set sourceBook = FindCampaignWorkbook()
    RefreshCampaignSummary sourceBook, refreshWarning

    restoreError = RestoreApplicationState(previousScreenUpdating, previousEnableEvents, previousCalculation)
    If Len(refreshWarning) > 0 Then AppendReason restoreError, refreshWarning
    If Len(restoreError) > 0 Then
        dashboard.Range("C12").Value = "UPDATED WITH WARNING: Excel settings need attention."
        dashboard.Range("C12").Font.Color = RGB(156, 101, 0)
        MsgBox "The summary was refreshed, but Excel could not restore all application settings:" & _
               vbCrLf & restoreError & vbCrLf & _
               "Check the reported setting before continuing. Save the campaign workbook yourself.", _
               vbExclamation, "Summary updated with a warning"
        Exit Sub
    End If
    dashboard.Range("C12").Value = Format$(Now, "yyyy-mm-dd hh:mm")
    dashboard.Range("C12").Font.Color = RGB(39, 78, 19)
    MsgBox "The cashier summary was refreshed in '" & SOURCE_WORKBOOK & "'." & vbCrLf & _
           "The campaign workbook has not been saved. Save it normally when you are ready.", _
           vbInformation, "Donation counts updated"
    Exit Sub

Failed:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorText = Err.Description
    restoreError = RestoreApplicationState(previousScreenUpdating, previousEnableEvents, previousCalculation)
    If Len(restoreError) > 0 Then errorText = errorText & vbCrLf & restoreError
    On Error Resume Next
    If Not dashboard Is Nothing Then
        dashboard.Range("C12").Value = "ERROR: " & errorText
        dashboard.Range("C12").Font.Color = RGB(156, 0, 6)
    End If
    On Error GoTo 0
    MsgBox "Error " & CStr(errorNumber) & " in " & errorSource & ":" & vbCrLf & _
           errorText, vbExclamation, "Donation counts not updated"
End Sub

Private Function FindCampaignWorkbook() As Workbook
    Dim candidate As Workbook
    Dim match As Workbook
    Dim matchCount As Long

    For Each candidate In Application.Workbooks
        If StrComp(candidate.Name, SOURCE_WORKBOOK, vbTextCompare) = 0 Then
            matchCount = matchCount + 1
            Set match = candidate
        End If
    Next candidate

    If matchCount = 0 Then
        Err.Raise vbObjectError + 1000, "FindCampaignWorkbook", _
                  "Open '" & SOURCE_WORKBOOK & "' in this Excel session first."
    End If
    If matchCount > 1 Then
        Err.Raise vbObjectError + 1001, "FindCampaignWorkbook", _
                  "More than one workbook is named '" & SOURCE_WORKBOOK & "'. Close the duplicate and try again."
    End If
    If match Is ThisWorkbook Then
        Err.Raise vbObjectError + 1002, "FindCampaignWorkbook", _
                  "The counter workbook cannot be used as the campaign workbook."
    End If
    If match.FileFormat <> xlOpenXMLWorkbook Then
        Err.Raise vbObjectError + 1003, "FindCampaignWorkbook", _
                  "'" & SOURCE_WORKBOOK & "' must be the original .xlsx campaign workbook."
    End If
    If match.ReadOnly Then
        Err.Raise vbObjectError + 1004, "FindCampaignWorkbook", _
                  "The campaign workbook is read-only. Reopen an editable copy before updating its summary."
    End If

    Set FindCampaignWorkbook = match
End Function

Private Sub RefreshCampaignSummary(ByVal sourceBook As Workbook, ByRef refreshWarning As String)
    Dim sourceSheet As Worksheet
    Dim summary As Worksheet
    Dim cashierColumn As Long
    Dim descriptionColumn As Long
    Dim amountColumn As Long
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim cashierValues As Variant
    Dim descriptionValues As Variant
    Dim amountValues As Variant
    Dim cashierCounts As Object
    Dim cashierAmounts As Object
    Dim cashierKeys As Variant
    Dim reviewRows() As Long
    Dim reviewCashiers() As String
    Dim reviewDescriptions() As String
    Dim reviewAmounts() As String
    Dim reviewReasons() As String
    Dim reviewCapacity As Long
    Dim reviewCount As Long
    Dim rowIndex As Long
    Dim sourceRow As Long
    Dim cashier As String
    Dim description As String
    Dim reviewReason As String
    Dim originalAmount As String
    Dim donationAmount As Currency
    Dim totalDonations As Long
    Dim totalDollars As Currency
    Dim cashierCount As Long
    Dim outputLastRow As Long
    Dim grandTotalRow As Long
    Dim reviewTitleRow As Long
    Dim reviewHeaderRow As Long
    Dim reviewFirstRow As Long
    Dim clearToRow As Long
    Dim reconciliationCount As Long
    Dim reconciliationDollars As Currency
    Dim key As Variant
    Dim cashierOutput As Variant
    Dim reviewOutput As Variant
    Dim summaryCreated As Boolean
    Dim backupCreated As Boolean
    Dim outputStarted As Boolean
    Dim backupSheet As Worksheet
    Dim originalErrorNumber As Long
    Dim originalErrorSource As String
    Dim originalErrorDescription As String
    Dim cleanupError As String
    Dim previousDisplayAlerts As Boolean
    Dim displayAlertsCaptured As Boolean

    On Error GoTo Failed
    previousDisplayAlerts = Application.DisplayAlerts
    displayAlertsCaptured = True
    Set sourceSheet = GetSourceWorksheet(sourceBook)

    lastRow = LastUsedRow(sourceSheet)
    lastColumn = LastUsedColumn(sourceSheet)
    cashierColumn = FindHeaderColumn(sourceSheet, lastColumn, "Cashier")
    descriptionColumn = FindHeaderColumn(sourceSheet, lastColumn, "Item Description")
    amountColumn = FindHeaderColumn(sourceSheet, lastColumn, "Subtotal of Transactions $")
    RequireHeader cashierColumn, "Cashier"
    RequireHeader descriptionColumn, "Item Description"
    RequireHeader amountColumn, "Subtotal of Transactions $"

    Set cashierCounts = CreateObject("Scripting.Dictionary")
    cashierCounts.CompareMode = vbTextCompare
    Set cashierAmounts = CreateObject("Scripting.Dictionary")
    cashierAmounts.CompareMode = vbTextCompare

    If lastRow >= 2 Then
        descriptionValues = RangeTo2D(sourceSheet.Range( _
            sourceSheet.Cells(2, descriptionColumn), sourceSheet.Cells(lastRow, descriptionColumn)))
        cashierValues = RangeTo2D(sourceSheet.Range( _
            sourceSheet.Cells(2, cashierColumn), sourceSheet.Cells(lastRow, cashierColumn)))
        amountValues = RangeTo2D(sourceSheet.Range( _
            sourceSheet.Cells(2, amountColumn), sourceSheet.Cells(lastRow, amountColumn)))

        For rowIndex = LBound(descriptionValues, 1) To UBound(descriptionValues, 1)
            sourceRow = rowIndex + 1
            description = NormalizeText(descriptionValues(rowIndex, 1))
            cashier = NormalizeText(cashierValues(rowIndex, 1))

            If IsDonationLine(description) Then
                reviewReason = vbNullString
                ValidateCashier cashierValues(rowIndex, 1), cashier, reviewReason
                Call TryDonationAmount(amountValues(rowIndex, 1), donationAmount, reviewReason)

                If Len(reviewReason) > 0 Then
                    originalAmount = DisplayOriginalValue(amountValues(rowIndex, 1))
                    AddReview reviewRows, reviewCashiers, reviewDescriptions, reviewAmounts, _
                              reviewReasons, reviewCapacity, reviewCount, sourceRow, _
                              cashier, description, originalAmount, reviewReason
                Else
                    AddDonation cashierCounts, cashierAmounts, cashier, donationAmount, _
                                totalDonations, totalDollars
                End If
            ElseIf Len(description) = 0 And _
                   (HasSourceValue(cashierValues(rowIndex, 1)) Or _
                    HasSourceValue(amountValues(rowIndex, 1))) Then
                reviewReason = "Item Description is blank; donation status cannot be confirmed. " & _
                               "This row was not included in donation totals."
                AddReview reviewRows, reviewCashiers, reviewDescriptions, reviewAmounts, _
                          reviewReasons, reviewCapacity, reviewCount, sourceRow, cashier, _
                          description, DisplayOriginalValue(amountValues(rowIndex, 1)), reviewReason
            ElseIf InStr(1, description, DONATION_PREFIX, vbTextCompare) > 0 Then
                reviewReason = "Item Description contains the campaign donation name but does not " & _
                               "start with the expected prefix. Verify the source description."
                AddReview reviewRows, reviewCashiers, reviewDescriptions, reviewAmounts, _
                          reviewReasons, reviewCapacity, reviewCount, sourceRow, cashier, _
                          description, DisplayOriginalValue(amountValues(rowIndex, 1)), reviewReason
            End If
        Next rowIndex
    End If

    cashierCount = cashierCounts.Count
    cashierKeys = cashierCounts.Keys
    If cashierCount > 1 Then
        QuickSortStrings cashierKeys, LBound(cashierKeys), UBound(cashierKeys)
    End If

    For Each key In cashierKeys
        reconciliationCount = reconciliationCount + CLng(cashierCounts(key))
        reconciliationDollars = reconciliationDollars + CCur(cashierAmounts(key))
    Next key
    If reconciliationCount <> totalDonations Or reconciliationDollars <> totalDollars Then
        Err.Raise vbObjectError + 1010, "RefreshCampaignSummary", _
                  "Internal reconciliation failed. No summary changes were made."
    End If

    grandTotalRow = cashierCount + 2
    reviewTitleRow = grandTotalRow + 2
    reviewHeaderRow = reviewTitleRow + 1
    reviewFirstRow = reviewHeaderRow + 1
    outputLastRow = reviewFirstRow + reviewCount - 1
    If reviewCount = 0 Then outputLastRow = reviewFirstRow
    If outputLastRow > sourceSheet.Rows.Count Then
        Err.Raise vbObjectError + 1011, "RefreshCampaignSummary", _
                  "Summary and review output would exceed Excel's worksheet row limit. No changes were made."
    End If

    If WorksheetExists(sourceBook, SUMMARY_SHEET) Then
        Set summary = sourceBook.Worksheets(SUMMARY_SHEET)
        If sourceBook.ProtectStructure Then
            Err.Raise vbObjectError + 1012, "RefreshCampaignSummary", _
                      "The campaign workbook structure is protected, so its summary cannot be safely refreshed."
        End If
        If summary.ProtectContents Then
            Err.Raise vbObjectError + 1013, "RefreshCampaignSummary", _
                      "The '" & SUMMARY_SHEET & "' sheet is protected. Unprotect it and try again."
        End If
        If WorksheetExists(sourceBook, SUMMARY_BACKUP_SHEET) Then
            Err.Raise vbObjectError + 1014, "RefreshCampaignSummary", _
                      "A reserved summary backup sheet already exists. Rename it before updating."
        End If
        ValidateSummarySheet summary
        clearToRow = LastUsedRow(summary)
        If clearToRow < outputLastRow Then clearToRow = outputLastRow
        summary.Copy After:=summary
        Set backupSheet = sourceBook.Worksheets(summary.Index + 1)
        backupCreated = True
        backupSheet.Name = SUMMARY_BACKUP_SHEET
    Else
        If sourceBook.ProtectStructure Then
            Err.Raise vbObjectError + 1012, "RefreshCampaignSummary", _
                      "The campaign workbook structure is protected, so the summary sheet cannot be created."
        End If
        Set summary = sourceBook.Worksheets.Add(After:=sourceBook.Worksheets(sourceBook.Worksheets.Count))
        summaryCreated = True
        summary.Name = SUMMARY_SHEET
        clearToRow = outputLastRow
    End If

    If clearToRow < 1 Then clearToRow = 1
    outputStarted = True
    summary.Range(summary.Cells(1, 1), summary.Cells(clearToRow, SUMMARY_COLUMN_COUNT)).Clear

    summary.Cells(1, 1).Value = "Cashier"
    summary.Cells(1, 2).Value = "Number of Donations"
    summary.Cells(1, 3).Value = "Total Donations ($)"
    summary.Cells(1, 5).Value = "Campaign at a glance"
    summary.Cells(2, 5).Value = "Number of Donations"
    summary.Cells(2, 6).Value = totalDonations
    summary.Cells(3, 5).Value = "Total Donation Dollars"
    summary.Cells(3, 6).Value = totalDollars
    summary.Cells(4, 5).Value = "Cashiers"
    summary.Cells(4, 6).Value = cashierCount
    summary.Cells(5, 5).Value = "Records Requiring Review"
    summary.Cells(5, 6).Value = reviewCount

    If cashierCount > 0 Then
        ReDim cashierOutput(1 To cashierCount, 1 To 3)
        For rowIndex = 0 To cashierCount - 1
            key = cashierKeys(rowIndex)
            cashierOutput(rowIndex + 1, 1) = key
            cashierOutput(rowIndex + 1, 2) = cashierCounts(key)
            cashierOutput(rowIndex + 1, 3) = cashierAmounts(key)
        Next rowIndex
        summary.Cells(2, 1).Resize(cashierCount, 3).Value = cashierOutput
    End If

    summary.Cells(grandTotalRow, 1).Value = "Grand Total"
    summary.Cells(grandTotalRow, 2).Value = totalDonations
    summary.Cells(grandTotalRow, 3).Value = totalDollars
    summary.Cells(reviewTitleRow, 1).Value = "Records Requiring Review"
    summary.Cells(reviewHeaderRow, 1).Value = "Source Worksheet"
    summary.Cells(reviewHeaderRow, 2).Value = "Source Row"
    summary.Cells(reviewHeaderRow, 3).Value = "Cashier"
    summary.Cells(reviewHeaderRow, 4).Value = "Item Description"
    summary.Cells(reviewHeaderRow, 5).Value = "Original Amount"
    summary.Cells(reviewHeaderRow, 6).Value = "Review Reason"
    summary.Cells(reviewHeaderRow, 7).Value = "Status"

    If reviewCount = 0 Then
        summary.Cells(reviewFirstRow, 1).Value = "No records require review."
    Else
        ReDim reviewOutput(1 To reviewCount, 1 To SUMMARY_COLUMN_COUNT)
        For rowIndex = 1 To reviewCount
            reviewOutput(rowIndex, 1) = SOURCE_SHEET
            reviewOutput(rowIndex, 2) = reviewRows(rowIndex)
            reviewOutput(rowIndex, 3) = reviewCashiers(rowIndex)
            reviewOutput(rowIndex, 4) = reviewDescriptions(rowIndex)
            reviewOutput(rowIndex, 5) = reviewAmounts(rowIndex)
            reviewOutput(rowIndex, 6) = reviewReasons(rowIndex)
            reviewOutput(rowIndex, 7) = "REVIEW REQUIRED"
        Next rowIndex
        summary.Cells(reviewFirstRow, 1).Resize(reviewCount, SUMMARY_COLUMN_COUNT).Value = reviewOutput
    End If

    FormatSummary summary, cashierCount, grandTotalRow, reviewTitleRow, _
                  reviewHeaderRow, outputLastRow
    If backupCreated Then
        Application.DisplayAlerts = False
        backupSheet.Delete
        backupCreated = False
        On Error Resume Next
        Err.Clear
        Application.DisplayAlerts = previousDisplayAlerts
        If Err.Number <> 0 Then refreshWarning = _
            "DisplayAlerts could not be restored after removing the temporary summary backup: " & Err.Description
        Err.Clear
        On Error GoTo Failed
    End If
    summary.Activate
    summary.Range("A1").Select
    Exit Sub

Failed:
    originalErrorNumber = Err.Number
    originalErrorSource = Err.Source
    originalErrorDescription = Err.Description
    If backupCreated Then
        On Error Resume Next
        Application.DisplayAlerts = False
        If Err.Number <> 0 Then cleanupError = "Could not disable alerts for cleanup: " & Err.Description
        Err.Clear
        If outputStarted Then
            summary.Delete
            If Err.Number <> 0 Then cleanupError = cleanupError & " Could not remove the incomplete summary sheet: " & Err.Description
            Err.Clear
            backupSheet.Name = SUMMARY_SHEET
            If Err.Number <> 0 Then cleanupError = cleanupError & " Could not restore the previous summary sheet: " & Err.Description
            Err.Clear
        Else
            backupSheet.Delete
            If Err.Number <> 0 Then cleanupError = cleanupError & " Could not remove the temporary backup sheet: " & Err.Description
            Err.Clear
        End If
        If displayAlertsCaptured Then Application.DisplayAlerts = previousDisplayAlerts
        If Err.Number <> 0 Then cleanupError = cleanupError & " Could not restore DisplayAlerts: " & Err.Description
        Err.Clear
        On Error GoTo 0
    ElseIf summaryCreated Then
        On Error Resume Next
        Application.DisplayAlerts = False
        summary.Delete
        If Err.Number <> 0 Then cleanupError = "Could not remove the incomplete summary sheet: " & Err.Description
        Err.Clear
        If displayAlertsCaptured Then Application.DisplayAlerts = previousDisplayAlerts
        If Err.Number <> 0 Then cleanupError = cleanupError & " Could not restore DisplayAlerts: " & Err.Description
        Err.Clear
        On Error GoTo 0
    End If
    If Len(cleanupError) > 0 Then originalErrorDescription = originalErrorDescription & " Cleanup warning: " & cleanupError
    Err.Raise originalErrorNumber, originalErrorSource, originalErrorDescription
End Sub

Private Function GetSourceWorksheet(ByVal sourceBook As Workbook) As Worksheet
    Dim sourceSheet As Worksheet

    On Error Resume Next
    Set sourceSheet = sourceBook.Worksheets(SOURCE_SHEET)
    On Error GoTo 0

    If sourceSheet Is Nothing Then
        Err.Raise vbObjectError + 1020, "GetSourceWorksheet", _
                  "Required worksheet '" & SOURCE_SHEET & "' was not found in '" & SOURCE_WORKBOOK & "'."
    End If
    Set GetSourceWorksheet = sourceSheet
End Function

Private Sub RequireHeader(ByVal columnNumber As Long, ByVal headerName As String)
    If columnNumber = 0 Then
        Err.Raise vbObjectError + 1021, "RequireHeader", _
                  "Required header '" & headerName & "' is missing or duplicated in row 1 of '" & SOURCE_SHEET & "'."
    End If
End Sub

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

Private Function RangeTo2D(ByVal sourceRange As Range) As Variant
    Dim rawValue As Variant
    Dim normalized(1 To 1, 1 To 1) As Variant

    If sourceRange Is Nothing Then
        normalized(1, 1) = Empty
        RangeTo2D = normalized
        Exit Function
    End If

    rawValue = sourceRange.Value2
    If IsArray(rawValue) Then
        RangeTo2D = rawValue
    Else
        normalized(1, 1) = rawValue
        RangeTo2D = normalized
    End If
End Function

Private Function IsDonationLine(ByVal description As String) As Boolean
    IsDonationLine = (InStr(1, description, DONATION_PREFIX, vbTextCompare) = 1)
End Function

Private Function TryDonationAmount(ByVal value As Variant, ByRef amount As Currency, _
                                   ByRef reviewReason As String) As Boolean
    Dim valueType As VbVarType
    Dim decimalValue As Variant
    Dim textValue As String

    If IsError(value) Then
        AppendReason reviewReason, "Donation amount contains an Excel error; correct the source amount."
        Exit Function
    End If
    If IsNull(value) Or IsEmpty(value) Then
        AppendReason reviewReason, "Donation amount is blank; enter the transaction amount."
        Exit Function
    End If

    valueType = VarType(value)
    If valueType = vbString Then
        textValue = Trim$(CStr(value))
        If Len(textValue) = 0 Then
            AppendReason reviewReason, "Donation amount is blank; enter the transaction amount."
            Exit Function
        End If
        If Not TryInvariantAmountText(textValue, amount) Then
            AppendReason reviewReason, _
                "Donation amount text is not a supported decimal amount. Use digits and an optional dot with at most two decimal places."
            Exit Function
        End If
        If amount <= 0 Then
            AppendReason reviewReason, "Donation amount must be greater than zero; this record was excluded from totals."
            Exit Function
        End If
        TryDonationAmount = True
        Exit Function
    End If

    If valueType = vbBoolean Or valueType = vbDate Or Not IsNumeric(value) Then
        AppendReason reviewReason, "Donation amount uses an unsupported value type; enter a numeric amount."
        Exit Function
    End If

    On Error GoTo NumericConversionFailed
    Err.Clear
    decimalValue = CDec(value)
    If decimalValue * CDec(100) <> Fix(decimalValue * CDec(100)) Then
        AppendReason reviewReason, "Donation amount has fractions of a cent; enter an amount to two decimal places."
        Exit Function
    End If
    If decimalValue <= 0 Then
        AppendReason reviewReason, "Donation amount must be greater than zero; this record was excluded from totals."
        Exit Function
    End If
    amount = CCur(value)
    TryDonationAmount = True
    Exit Function

NumericConversionFailed:
    AppendReason reviewReason, "Donation amount is outside the supported currency range."
    Err.Clear
    On Error GoTo 0
End Function

Private Sub ValidateCashier(ByVal value As Variant, ByRef cashier As String, _
                            ByRef reviewReason As String)
    If IsError(value) Then
        AppendReason reviewReason, "Cashier cell contains an Excel error; enter a valid cashier identifier."
    ElseIf IsNull(value) Or IsEmpty(value) Or Len(NormalizeText(value)) = 0 Then
        AppendReason reviewReason, "Cashier identifier is blank; enter the cashier identifier for this donation."
    ElseIf VarType(value) = vbBoolean Or VarType(value) = vbDate Then
        AppendReason reviewReason, "Cashier identifier uses an unsupported value type; enter a text or numeric identifier."
    Else
        cashier = NormalizeText(value)
    End If
End Sub

Private Function TryInvariantAmountText(ByVal textValue As String, _
                                        ByRef amount As Currency) As Boolean
    Dim wholeText As String
    Dim fractionText As String
    Dim decimalPosition As Long
    Dim characterIndex As Long
    Dim isNegative As Boolean
    Dim wholeAmount As Currency
    Dim fractionAmount As Currency

    textValue = Trim$(textValue)
    If Len(textValue) = 0 Then Exit Function

    If Left$(textValue, 1) = "-" Or Left$(textValue, 1) = "+" Then
        isNegative = (Left$(textValue, 1) = "-")
        textValue = Mid$(textValue, 2)
    End If
    If Len(textValue) = 0 Then Exit Function

    decimalPosition = InStr(1, textValue, ".", vbBinaryCompare)
    If decimalPosition > 0 Then
        If InStr(decimalPosition + 1, textValue, ".", vbBinaryCompare) > 0 Then Exit Function
        wholeText = Left$(textValue, decimalPosition - 1)
        fractionText = Mid$(textValue, decimalPosition + 1)
        If Len(fractionText) = 0 Or Len(fractionText) > 2 Then Exit Function
    Else
        wholeText = textValue
        fractionText = vbNullString
    End If

    If Len(wholeText) = 0 Then wholeText = "0"
    For characterIndex = 1 To Len(wholeText)
        If Mid$(wholeText, characterIndex, 1) < "0" Or _
           Mid$(wholeText, characterIndex, 1) > "9" Then Exit Function
    Next characterIndex
    For characterIndex = 1 To Len(fractionText)
        If Mid$(fractionText, characterIndex, 1) < "0" Or _
           Mid$(fractionText, characterIndex, 1) > "9" Then Exit Function
    Next characterIndex

    If Len(fractionText) = 1 Then fractionText = fractionText & "0"

    On Error GoTo ConversionFailed
    Err.Clear
    wholeAmount = CCur(wholeText)
    If Len(fractionText) > 0 Then fractionAmount = CCur(fractionText) / CCur(100)
    amount = wholeAmount + fractionAmount
    If isNegative Then amount = -amount
    TryInvariantAmountText = True
    Exit Function

ConversionFailed:
    amount = 0
    Err.Clear
    On Error GoTo 0
End Function

Private Sub AddDonation(ByVal counts As Object, ByVal amounts As Object, _
                        ByVal cashier As String, ByVal donationAmount As Currency, _
                        ByRef totalDonations As Long, ByRef totalDollars As Currency)
    If Not counts.Exists(cashier) Then
        counts.Add cashier, CLng(0)
        amounts.Add cashier, CCur(0)
    End If
    counts(cashier) = CLng(counts(cashier)) + 1
    amounts(cashier) = CCur(amounts(cashier)) + donationAmount
    totalDonations = totalDonations + 1
    totalDollars = totalDollars + donationAmount
End Sub

Private Sub AddReview(ByRef sourceRows() As Long, ByRef cashiers() As String, _
                      ByRef descriptions() As String, ByRef originalAmounts() As String, _
                      ByRef reasons() As String, ByRef capacity As Long, _
                      ByRef recordCount As Long, ByVal sourceRow As Long, _
                      ByVal cashier As String, ByVal description As String, _
                      ByVal originalAmount As String, ByVal reason As String)
    If recordCount = capacity Then
        If capacity = 0 Then
            capacity = 64
            ReDim sourceRows(1 To capacity)
            ReDim cashiers(1 To capacity)
            ReDim descriptions(1 To capacity)
            ReDim originalAmounts(1 To capacity)
            ReDim reasons(1 To capacity)
        Else
            capacity = capacity * 2
            ReDim Preserve sourceRows(1 To capacity)
            ReDim Preserve cashiers(1 To capacity)
            ReDim Preserve descriptions(1 To capacity)
            ReDim Preserve originalAmounts(1 To capacity)
            ReDim Preserve reasons(1 To capacity)
        End If
    End If

    recordCount = recordCount + 1
    sourceRows(recordCount) = sourceRow
    cashiers(recordCount) = cashier
    descriptions(recordCount) = description
    originalAmounts(recordCount) = originalAmount
    reasons(recordCount) = reason
End Sub

Private Sub AppendReason(ByRef reasonText As String, ByVal reason As String)
    If Len(reasonText) > 0 Then reasonText = reasonText & " "
    reasonText = reasonText & reason
End Sub

Private Function NormalizeText(ByVal value As Variant) As String
    Dim textValue As String

    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then Exit Function
    textValue = Replace(CStr(value), ChrW(160), " ")
    textValue = Replace(textValue, vbTab, " ")
    textValue = Trim$(textValue)
    Do While InStr(1, textValue, "  ", vbBinaryCompare) > 0
        textValue = Replace(textValue, "  ", " ")
    Loop
    NormalizeText = textValue
End Function

Private Function DisplayOriginalValue(ByVal value As Variant) As String
    If IsError(value) Then
        DisplayOriginalValue = "(Excel error)"
    ElseIf IsNull(value) Or IsEmpty(value) Then
        DisplayOriginalValue = "(blank)"
    Else
        DisplayOriginalValue = CStr(value)
    End If
End Function

Private Function HasSourceValue(ByVal value As Variant) As Boolean
    If IsError(value) Then
        HasSourceValue = True
    ElseIf IsNull(value) Or IsEmpty(value) Then
        HasSourceValue = False
    Else
        HasSourceValue = (Len(NormalizeText(value)) > 0)
    End If
End Function

Private Sub ValidateSummarySheet(ByVal summary As Worksheet)
    If Application.CountA(summary.Range("A1:C1")) = 0 Then Exit Sub
    If StrComp(CStr(summary.Cells(1, 1).Value2), "Cashier", vbTextCompare) <> 0 Or _
       StrComp(CStr(summary.Cells(1, 2).Value2), "Number of Donations", vbTextCompare) <> 0 Or _
       StrComp(CStr(summary.Cells(1, 3).Value2), "Total Donations ($)", vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 1030, "ValidateSummarySheet", _
                  "The existing '" & SUMMARY_SHEET & "' sheet has unexpected content in its summary headings. No content was changed."
    End If
End Sub

Private Sub FormatSummary(ByVal summary As Worksheet, ByVal cashierCount As Long, _
                          ByVal grandTotalRow As Long, ByVal reviewTitleRow As Long, _
                          ByVal reviewHeaderRow As Long, ByVal outputLastRow As Long)
    Dim highlight As FormatCondition

    With summary.Range("A1:C1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(44, 101, 90)
        .HorizontalAlignment = xlCenter
        .WrapText = True
    End With
    With summary.Range("E1:F1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(44, 101, 90)
        .HorizontalAlignment = xlCenter
    End With
    summary.Range("E2:E5").Font.Bold = True
    summary.Range("F2:F5").HorizontalAlignment = xlRight
    With summary.Range("A" & grandTotalRow & ":C" & grandTotalRow)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(24, 61, 54)
    End With
    With summary.Range("A" & reviewTitleRow & ":G" & reviewTitleRow)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(44, 101, 90)
    End With
    With summary.Range("A" & reviewHeaderRow & ":G" & reviewHeaderRow)
        .Font.Bold = True
        .Interior.Color = RGB(226, 239, 218)
        .WrapText = True
    End With
    With summary.Range("A" & reviewHeaderRow & ":G" & outputLastRow)
        .WrapText = True
        .VerticalAlignment = xlCenter
    End With

    If cashierCount > 0 Then
        summary.Range("B2:B" & cashierCount + 1).NumberFormat = "0"
        summary.Range("C2:C" & cashierCount + 1).NumberFormat = "$#,##0.00;[Red]-$#,##0.00"
        Set highlight = summary.Range("A2:B" & cashierCount + 1).FormatConditions.Add( _
            Type:=xlExpression, _
            Formula1:="=$B2=MAX($B$2:$B$" & cashierCount + 1 & ")")
        highlight.Interior.Color = RGB(226, 239, 218)
        highlight.Font.Color = RGB(39, 78, 19)
        highlight.Font.Bold = True
    End If

    summary.Cells(grandTotalRow, 2).NumberFormat = "0"
    summary.Cells(grandTotalRow, 3).NumberFormat = "$#,##0.00;[Red]-$#,##0.00"
    summary.Range("F2").NumberFormat = "0"
    summary.Range("F3").NumberFormat = "$#,##0.00;[Red]-$#,##0.00"
    summary.Range("F4:F5").NumberFormat = "0"
    summary.Columns("A").ColumnWidth = 23
    summary.Columns("B").ColumnWidth = 12
    summary.Columns("C").ColumnWidth = 16
    summary.Columns("D").ColumnWidth = 36
    summary.Columns("E").ColumnWidth = 18
    summary.Columns("F").ColumnWidth = 48
    summary.Columns("G").ColumnWidth = 18
    summary.Range("A1:G" & outputLastRow).Borders.LineStyle = xlContinuous
    summary.Range("A1:G" & outputLastRow).Borders.Color = RGB(217, 226, 243)
    summary.Range("A1:G" & outputLastRow).VerticalAlignment = xlCenter
    summary.Rows(1).RowHeight = 30
    summary.Rows(reviewTitleRow).RowHeight = 24
    summary.Rows(reviewHeaderRow).RowHeight = 30
    summary.Rows(reviewFirstRow & ":" & outputLastRow).AutoFit
    With summary.PageSetup
        .PrintArea = "$A$1:$G$" & outputLastRow
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .PrintTitleRows = "$1:$1"
    End With
End Sub

Private Function RestoreApplicationState(ByVal screenUpdating As Boolean, _
                                         ByVal enableEvents As Boolean, _
                                         ByVal calculation As XlCalculation) As String
    Dim failures As String

    On Error Resume Next
    Err.Clear
    Application.ScreenUpdating = screenUpdating
    If Err.Number <> 0 Then AppendReason failures, "ScreenUpdating could not be restored: " & Err.Description
    Err.Clear
    Application.EnableEvents = enableEvents
    If Err.Number <> 0 Then AppendReason failures, "EnableEvents could not be restored: " & Err.Description
    Err.Clear
    Application.Calculation = calculation
    If Err.Number <> 0 Then AppendReason failures, "Calculation mode could not be restored: " & Err.Description
    Err.Clear
    On Error GoTo 0
    RestoreApplicationState = failures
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
