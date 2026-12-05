Option Explicit

Private Const SOURCE_WORKBOOK As String = "En - Holiday Foodbank Campaign.xlsx"
Private Const SOURCE_SHEET As String = "Prioritization"
Private Const SUMMARY_SHEET As String = "Cashier Donation Summary"
Private Const WORKING_SHEET As String = "_DCCWorking"
Private Const BACKUP_SHEET As String = "_DCCRecovery"
Private Const DASHBOARD_SHEET As String = "Dashboard"
Private Const DONATION_DESCRIPTION As String = "Holiday Food Bank Donation"
Private Const OWNER_MARKER As String = "Foodbank Donation Counter Output"
Private Const OWNER_VERSION As String = "3"
Private Const PREVIOUS_OWNER_VERSION As String = "2"
Private Const OWNER_COLUMN As Long = 10
Private Const OUTPUT_COLUMN_COUNT As Long = 7

Private mUpdateInProgress As Boolean

Public Sub UpdateCashierDonationCounts()
    Dim sourceBook As Workbook
    Dim sourceSheet As Worksheet
    Dim existingSummary As Worksheet
    Dim dashboard As Worksheet
    Dim cashierColumn As Long
    Dim descriptionColumn As Long
    Dim amountColumn As Long
    Dim transactionIdColumn As Long
    Dim cashierCounts As Object
    Dim cashierKeys As Variant
    Dim reviewRows() As Long
    Dim reviewIds() As String
    Dim reviewCashiers() As String
    Dim reviewDescriptions() As String
    Dim reviewReasons() As String
    Dim reviewActions() As String
    Dim reviewData As Variant
    Dim cashierData As Variant
    Dim legacySummary As Boolean
    Dim sourceRowsScanned As Long
    Dim donationLines As Long
    Dim donationsCounted As Long
    Dim countedDonationLines As Long
    Dim missingCashierCount As Long
    Dim reviewCount As Long
    Dim reviewCapacity As Long
    Dim rejectedDonationLines As Long
    Dim previousScreenUpdating As Boolean
    Dim previousEnableEvents As Boolean
    Dim previousDisplayAlerts As Boolean
    Dim previousCalculation As XlCalculation
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorText As String
    Dim restoreError As String
    Dim confirmed As VbMsgBoxResult
    Dim confirmationText As String
    Dim updateWarning As String
    Dim key As Variant
    Dim reconciliationCount As Long
    Dim index As Long
    Dim dashboardStatus As String

    If mUpdateInProgress Then
        MsgBox "A donation-count update is already in progress.", vbInformation, _
               "Donation counts"
        Exit Sub
    End If
    mUpdateInProgress = True

    previousScreenUpdating = Application.ScreenUpdating
    previousEnableEvents = Application.EnableEvents
    previousDisplayAlerts = Application.DisplayAlerts
    previousCalculation = Application.Calculation

    On Error GoTo Failed
    Set dashboard = ThisWorkbook.Worksheets(DASHBOARD_SHEET)
    dashboard.Range("C12").Value = "Checking the open campaign workbook..."
    dashboard.Range("C12").Font.Color = RGB(89, 89, 89)
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set sourceBook = FindCampaignWorkbook(sourceSheet, cashierColumn, _
                                          descriptionColumn, amountColumn, _
                                          transactionIdColumn)
    Set existingSummary = InspectSummaryTarget(sourceBook, legacySummary)
    ProcessCampaign sourceSheet, cashierColumn, descriptionColumn, amountColumn, _
                    transactionIdColumn, cashierCounts, cashierKeys, cashierData, _
                    reviewRows, reviewIds, reviewCashiers, reviewDescriptions, _
                    reviewReasons, reviewActions, reviewData, sourceRowsScanned, _
                    donationLines, donationsCounted, countedDonationLines, rejectedDonationLines, _
                    missingCashierCount, reviewCount, reviewCapacity

    For Each key In cashierCounts.Keys
        reconciliationCount = reconciliationCount + CLng(cashierCounts(key))
    Next key
    If reconciliationCount <> donationsCounted Then
        Err.Raise vbObjectError + 1100, "UpdateCashierDonationCounts", _
                  "Internal count reconciliation failed. No workbook output was changed."
    End If
    If donationLines <> countedDonationLines + rejectedDonationLines Then
        Err.Raise vbObjectError + 1101, "UpdateCashierDonationCounts", _
                  "Donation-line reconciliation failed. No workbook output was changed."
    End If

    dashboard.Range("C12").Value = "Awaiting confirmation for " & sourceBook.Name
    confirmationText = "Update the donation-count summary in this workbook?" & vbCrLf & vbCrLf & _
                       "Workbook: " & sourceBook.Name & vbCrLf & _
                       "Full path: " & sourceBook.FullName & vbCrLf & _
                       "Workbook already has unsaved changes: " & YesNoText(Not sourceBook.Saved) & vbCrLf & vbCrLf & _
                       "Donation lines identified: " & Format$(donationLines, "0") & vbCrLf & _
                       "Donations that will be counted: " & Format$(donationsCounted, "0") & vbCrLf & _
                       "Records requiring review: " & Format$(reviewCount, "0") & vbCrLf & vbCrLf & _
                       "Only the application-owned count summary will be replaced. " & _
                       "Transaction data will not be changed or saved."
    If legacySummary Then
        confirmationText = confirmationText & vbCrLf & vbCrLf & _
                           "The recognized legacy summary will be replaced by the current count and dollar totals."
    End If

    confirmed = MsgBox(confirmationText, vbYesNo Or vbQuestion Or vbDefaultButton2, _
                       "Confirm donation-count update")
    If confirmed <> vbYes Then
        dashboard.Range("C12").Value = "Cancelled; no campaign workbook changes made."
        dashboard.Range("C12").Font.Color = RGB(89, 89, 89)
        GoTo Finished
    End If

    CommitSummary sourceBook, existingSummary, cashierData, cashierCounts.Count, _
                  donationsCounted, reviewData, reviewCount, sourceRowsScanned, _
                  donationLines, missingCashierCount, reconciliationCount, updateWarning

    If Len(updateWarning) > 0 Then
        dashboardStatus = "Update not confirmed: " & updateWarning
        dashboard.Range("C12").Value = dashboardStatus
        dashboard.Range("C12").Font.Color = RGB(156, 0, 6)
        MsgBox updateWarning & vbCrLf & vbCrLf & _
               "Do not save the campaign workbook until the summary and recovery sheet have been reviewed.", _
               vbExclamation, "Donation-count update requires recovery"
        GoTo Finished
    End If

    restoreError = RestoreApplicationState(previousScreenUpdating, previousEnableEvents, _
                                           previousCalculation, previousDisplayAlerts)
    If Len(restoreError) > 0 Then
        dashboard.Range("C12").Value = "Update output is present, but Excel settings need attention."
        dashboard.Range("C12").Font.Color = RGB(156, 101, 0)
        MsgBox "The count summary was written, but Excel could not restore all application settings:" & _
               vbCrLf & restoreError & vbCrLf & _
               "Check the reported setting. The campaign workbook has unsaved changes; save it manually only after review.", _
               vbExclamation, "Update completed with a warning"
        mUpdateInProgress = False
        Exit Sub
    End If

    dashboard.Range("C12").Value = "Updated " & Format$(donationsCounted, "0") & _
                                   " donations; " & Format$(reviewCount, "0") & " need review. Save campaign workbook."
    dashboard.Range("C12").Font.Color = RGB(39, 78, 19)
    MsgBox "The donation summary was updated in:" & vbCrLf & sourceBook.FullName & vbCrLf & vbCrLf & _
           "Donations counted: " & Format$(donationsCounted, "0") & vbCrLf & _
           "Records requiring review: " & Format$(reviewCount, "0") & vbCrLf & _
           "Source rows scanned: " & Format$(sourceRowsScanned, "0") & vbCrLf & vbCrLf & _
           "The campaign workbook has not been saved. Save it yourself after reviewing the results.", _
           vbInformation, "Donation counts updated"
    mUpdateInProgress = False
    Exit Sub

Failed:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorText = Err.Description
    restoreError = RestoreApplicationState(previousScreenUpdating, previousEnableEvents, _
                                           previousCalculation, previousDisplayAlerts)
    If Len(restoreError) > 0 Then AppendReason errorText, restoreError
    On Error Resume Next
    If Not dashboard Is Nothing Then
        dashboard.Range("C12").Value = "ERROR: " & errorText
        dashboard.Range("C12").Font.Color = RGB(156, 0, 6)
    End If
    On Error GoTo 0
    mUpdateInProgress = False
    MsgBox "Error " & CStr(errorNumber) & " in " & errorSource & ":" & vbCrLf & _
           errorText, vbExclamation, "Donation counts not updated"
    Exit Sub

Finished:
    restoreError = RestoreApplicationState(previousScreenUpdating, previousEnableEvents, _
                                           previousCalculation, previousDisplayAlerts)
    If Len(restoreError) > 0 Then
        dashboard.Range("C12").Value = "Cancelled, but Excel settings need attention: " & restoreError
        dashboard.Range("C12").Font.Color = RGB(156, 101, 0)
        MsgBox "The update was cancelled, but Excel could not restore all application settings:" & _
               vbCrLf & restoreError, vbExclamation, "Excel settings need attention"
    End If
    mUpdateInProgress = False
End Sub

Private Function FindCampaignWorkbook(ByRef sourceSheet As Worksheet, _
                                      ByRef cashierColumn As Long, _
                                      ByRef descriptionColumn As Long, _
                                      ByRef amountColumn As Long, _
                                      ByRef transactionIdColumn As Long) As Workbook
    Dim candidate As Workbook
    Dim match As Workbook
    Dim matches As Long
    Dim candidateReason As String

    For Each candidate In Application.Workbooks
        If Not (candidate Is ThisWorkbook) Then
            If IsCampaignWorkbookName(candidate.Name) Then
                matches = matches + 1
                Set match = candidate
            End If
        End If
    Next candidate

    If matches = 0 Then
        Err.Raise vbObjectError + 1000, "FindCampaignWorkbook", _
                  "Open the campaign workbook '" & SOURCE_WORKBOOK & _
                  "' (or a numbered copy) in this Excel session. The counter workbook is never used as a source."
    End If
    If matches > 1 Then
        Err.Raise vbObjectError + 1001, "FindCampaignWorkbook", _
                  "More than one open workbook matches the campaign filename. Close the other candidates, then try again."
    End If
    If Len(match.Path) = 0 Then
        Err.Raise vbObjectError + 1002, "FindCampaignWorkbook", _
                  "The campaign workbook has no saved path. Save it to an expected .xlsx file before updating."
    End If
    If match.FileFormat <> xlOpenXMLWorkbook Then
        Err.Raise vbObjectError + 1003, "FindCampaignWorkbook", _
                  "The expected campaign workbook must remain an .xlsx file."
    End If
    If match.ReadOnly Then
        Err.Raise vbObjectError + 1004, "FindCampaignWorkbook", _
                  "The campaign workbook is read-only. Reopen an editable copy before updating."
    End If
    If Not ValidateSourceWorkbook(match, sourceSheet, cashierColumn, _
                                  descriptionColumn, amountColumn, _
                                  transactionIdColumn, candidateReason) Then
        Err.Raise vbObjectError + 1005, "FindCampaignWorkbook", _
                  "The workbook named '" & match.Name & "' is not a valid campaign source: " & _
                  candidateReason
    End If

    Set FindCampaignWorkbook = match
End Function

Private Function IsCampaignWorkbookName(ByVal workbookName As String) As Boolean
    Dim baseName As String
    Dim suffix As String
    Dim index As Long
    Dim digit As String

    baseName = Left$(SOURCE_WORKBOOK, Len(SOURCE_WORKBOOK) - Len(".xlsx"))
    If StrComp(workbookName, SOURCE_WORKBOOK, vbTextCompare) = 0 Then
        IsCampaignWorkbookName = True
        Exit Function
    End If
    If Len(workbookName) <= Len(baseName) + Len(".xlsx") Then Exit Function
    If StrComp(Left$(workbookName, Len(baseName)), baseName, vbTextCompare) <> 0 Then Exit Function
    If StrComp(Right$(workbookName, Len(".xlsx")), ".xlsx", vbTextCompare) <> 0 Then Exit Function
    suffix = Trim$(Mid$(workbookName, Len(baseName) + 1, _
                        Len(workbookName) - Len(baseName) - Len(".xlsx")))
    If Len(suffix) < 3 Then Exit Function
    If Left$(suffix, 1) <> "(" Or Right$(suffix, 1) <> ")" Then Exit Function
    For index = 2 To Len(suffix) - 1
        digit = Mid$(suffix, index, 1)
        If digit < "0" Or digit > "9" Then Exit Function
    Next index
    IsCampaignWorkbookName = True
End Function

Private Function ValidateSourceWorkbook(ByVal sourceBook As Workbook, _
                                        ByRef sourceSheet As Worksheet, _
                                        ByRef cashierColumn As Long, _
                                        ByRef descriptionColumn As Long, _
                                        ByRef amountColumn As Long, _
                                        ByRef transactionIdColumn As Long, _
                                        ByRef failureReason As String) As Boolean
    Dim lastColumn As Long

    Set sourceSheet = GetWorksheet(sourceBook, SOURCE_SHEET)
    If sourceSheet Is Nothing Then
        failureReason = "Required worksheet '" & SOURCE_SHEET & "' is missing."
        Exit Function
    End If
    lastColumn = LastUsedColumn(sourceSheet, xlValues)
    cashierColumn = FindHeaderColumn(sourceSheet, lastColumn, "Cashier", False)
    descriptionColumn = FindHeaderColumn(sourceSheet, lastColumn, "Item Description", False)
    amountColumn = FindHeaderColumn(sourceSheet, lastColumn, "Subtotal of Transactions $", False)
    transactionIdColumn = FindHeaderColumn(sourceSheet, lastColumn, "Transaction ID", True)

    If cashierColumn = 0 Then
        failureReason = "Required header 'Cashier' is missing or duplicated in row 1."
    ElseIf descriptionColumn = 0 Then
        failureReason = "Required header 'Item Description' is missing or duplicated in row 1."
    ElseIf amountColumn = 0 Then
        failureReason = "Required header 'Subtotal of Transactions $' is missing or duplicated in row 1."
    ElseIf transactionIdColumn = -1 Then
        failureReason = "Optional header 'Transaction ID' is duplicated in row 1."
    Else
        ValidateSourceWorkbook = True
    End If
End Function

Private Function ProcessCampaign(ByVal sourceSheet As Worksheet, _
                                 ByVal cashierColumn As Long, _
                                 ByVal descriptionColumn As Long, _
                                 ByVal amountColumn As Long, _
                                 ByVal transactionIdColumn As Long, _
                                 ByRef cashierCounts As Object, _
                                 ByRef cashierKeys As Variant, _
                                 ByRef cashierData As Variant, _
                                 ByRef reviewRows() As Long, _
                                 ByRef reviewIds() As String, _
                                 ByRef reviewCashiers() As String, _
                                 ByRef reviewDescriptions() As String, _
                                 ByRef reviewReasons() As String, _
                                 ByRef reviewActions() As String, _
                                 ByRef reviewData As Variant, _
                                 ByRef sourceRowsScanned As Long, _
                                 ByRef donationLines As Long, _
                                 ByRef donationsCounted As Long, _
                                 ByRef countedDonationLines As Long, _
                                 ByRef rejectedDonationLines As Long, _
                                 ByRef missingCashierCount As Long, _
                                 ByRef reviewCount As Long, _
                                 ByRef reviewCapacity As Long) As Boolean
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim sourceData As Variant
    Dim key As Variant
    Dim cashier As String
    Dim description As String
    Dim transactionId As String
    Dim reviewReason As String
    Dim correctiveAction As String
    Dim descriptionMalformed As Boolean
    Dim rowHasData As Boolean
    Dim cashierValid As Boolean
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim cashierIndex As Long
    Dim reconciliationCount As Long
    Dim cashierAmounts As Object
    Dim transactionCashiers As Object
    Dim invalidTransactions As Object
    Dim countedTransactions As Object
    Dim duplicateTransactions As Object
    Dim transactionSignatures As Object
    Dim groupSignatures As Object
    Dim rowSignature As String
    Dim amount As Variant
    Dim groupReason As String
    Dim groupAction As String
    Dim amountValid As Boolean
    Dim newDonation As Boolean

    lastRow = LastUsedRow(sourceSheet, xlValues)
    lastColumn = LastUsedColumn(sourceSheet, xlValues)
    If lastColumn < 1 Then lastColumn = 1
    If lastRow > 1 Then
        sourceRowsScanned = lastRow - 1
        sourceData = RangeTo2D(sourceSheet.Range(sourceSheet.Cells(2, 1), _
                                                  sourceSheet.Cells(lastRow, lastColumn)))
    End If

    Set cashierCounts = CreateObject("Scripting.Dictionary")
    cashierCounts.CompareMode = vbBinaryCompare
    Set cashierAmounts = CreateObject("Scripting.Dictionary")
    cashierAmounts.CompareMode = vbBinaryCompare
    Set transactionCashiers = CreateObject("Scripting.Dictionary")
    transactionCashiers.CompareMode = vbBinaryCompare
    Set invalidTransactions = CreateObject("Scripting.Dictionary")
    invalidTransactions.CompareMode = vbBinaryCompare
    Set duplicateTransactions = CreateObject("Scripting.Dictionary")
    duplicateTransactions.CompareMode = vbBinaryCompare
    Set transactionSignatures = CreateObject("Scripting.Dictionary")
    transactionSignatures.CompareMode = vbBinaryCompare
    Set countedTransactions = CreateObject("Scripting.Dictionary")
    countedTransactions.CompareMode = vbBinaryCompare

    If sourceRowsScanned > 0 And transactionIdColumn > 0 Then
        For rowIndex = LBound(sourceData, 1) To UBound(sourceData, 1)
            description = NormalizeText(sourceData(rowIndex, descriptionColumn))
            transactionId = NormalizeText(sourceData(rowIndex, transactionIdColumn))
            If Len(transactionId) > 0 Then
                If IsDonationLine(description) Then
                    rowSignature = BuildSourceRowSignature(sourceData, rowIndex, lastColumn)
                    If transactionSignatures.Exists(transactionId) Then
                        Set groupSignatures = transactionSignatures(transactionId)
                        If groupSignatures.Exists(rowSignature) Then
                            duplicateTransactions(transactionId) = True
                            invalidTransactions(transactionId) = True
                        Else
                            groupSignatures.Add rowSignature, True
                        End If
                    Else
                        Set groupSignatures = CreateObject("Scripting.Dictionary")
                        groupSignatures.CompareMode = vbBinaryCompare
                        groupSignatures.Add rowSignature, True
                        transactionSignatures.Add transactionId, groupSignatures
                    End If
                End If
                groupReason = vbNullString
                groupAction = vbNullString
                cashier = vbNullString
                cashierValid = ValidateCashier(sourceData(rowIndex, cashierColumn), _
                                               cashier, groupReason, groupAction)
                If Not cashierValid Then invalidTransactions(transactionId) = True
                If transactionCashiers.Exists(transactionId) Then
                    If StrComp(CStr(transactionCashiers(transactionId)), cashier, vbBinaryCompare) <> 0 Then
                        invalidTransactions(transactionId) = True
                    End If
                Else
                    transactionCashiers.Add transactionId, cashier
                End If
                If IsDonationLine(description) Then
                    amountValid = ValidateDonationAmount(sourceData(rowIndex, amountColumn), _
                                                         groupReason, groupAction)
                    If Not amountValid Then invalidTransactions(transactionId) = True
                ElseIf IsError(sourceData(rowIndex, descriptionColumn)) Or Len(description) = 0 Or _
                       InStr(1, description, "Holiday Food Bank", vbTextCompare) > 0 Then
                    invalidTransactions(transactionId) = True
                End If
            End If
        Next rowIndex
    End If

    If sourceRowsScanned > 0 Then
        For rowIndex = LBound(sourceData, 1) To UBound(sourceData, 1)
            rowHasData = False
            For columnIndex = 1 To lastColumn
                If HasSourceValue(sourceData(rowIndex, columnIndex)) Then
                    rowHasData = True
                    Exit For
                End If
            Next columnIndex
            If Not rowHasData Then GoTo ContinueRow

            reviewReason = vbNullString
            correctiveAction = vbNullString
            descriptionMalformed = False
            cashier = vbNullString
            description = vbNullString
            transactionId = vbNullString
            If transactionIdColumn > 0 Then
                transactionId = NormalizeText(sourceData(rowIndex, transactionIdColumn))
            End If
            description = NormalizeText(sourceData(rowIndex, descriptionColumn))
            cashierValid = ValidateCashier(sourceData(rowIndex, cashierColumn), _
                                            cashier, reviewReason, correctiveAction)

            If VarType(sourceData(rowIndex, descriptionColumn)) <> vbString And _
               Not IsError(sourceData(rowIndex, descriptionColumn)) And _
               Not IsEmpty(sourceData(rowIndex, descriptionColumn)) Then
                descriptionMalformed = True
                AppendReason reviewReason, "Item Description is not text."
                AppendReason correctiveAction, "Enter the transaction description as text."
            ElseIf IsError(sourceData(rowIndex, descriptionColumn)) Then
                descriptionMalformed = True
                AppendReason reviewReason, "Item Description contains an Excel error."
                AppendReason correctiveAction, "Correct the description cell."
            End If

            If IsDonationLine(description) Then
                donationLines = donationLines + 1
                If Not cashierValid Then missingCashierCount = missingCashierCount + 1
                Call ValidateDonationAmount(sourceData(rowIndex, amountColumn), _
                                            reviewReason, correctiveAction)
                If transactionIdColumn > 0 Then
                    If IsError(sourceData(rowIndex, transactionIdColumn)) Or _
                       VarType(sourceData(rowIndex, transactionIdColumn)) = vbBoolean Then
                        AppendReason reviewReason, "Transaction ID uses an unsupported value."
                        AppendReason correctiveAction, "Correct the transaction identifier."
                    End If
                End If
                If Len(transactionId) > 0 Then
                    If invalidTransactions.Exists(transactionId) Then
                        If duplicateTransactions.Exists(transactionId) Then
                            AppendReason reviewReason, "Duplicate source rows share the transaction ID."
                            AppendReason correctiveAction, "Remove or correct the duplicate transaction record."
                        Else
                            AppendReason reviewReason, "Transaction has invalid donation lines or conflicting cashiers."
                            AppendReason correctiveAction, "Correct all donation lines for this transaction."
                        End If
                    End If
                End If
                If Len(reviewReason) = 0 Then
                    amount = DonationAmountValue(sourceData(rowIndex, amountColumn))
                    newDonation = True
                    If Len(transactionId) > 0 Then
                        If countedTransactions.Exists(transactionId) Then
                            newDonation = False
                        Else
                            countedTransactions.Add transactionId, True
                        End If
                    End If
                    AddCashierDonation cashierCounts, cashierAmounts, cashier, amount, _
                                       newDonation, donationsCounted
                    countedDonationLines = countedDonationLines + 1
                Else
                    rejectedDonationLines = rejectedDonationLines + 1
                    AddReview reviewRows, reviewIds, reviewCashiers, reviewDescriptions, _
                              reviewReasons, reviewActions, reviewCount, reviewCapacity, rowIndex + 1, _
                              transactionId, cashier, description, reviewReason, correctiveAction
                End If
            ElseIf descriptionMalformed Then
                AddReview reviewRows, reviewIds, reviewCashiers, reviewDescriptions, _
                          reviewReasons, reviewActions, reviewCount, reviewCapacity, rowIndex + 1, _
                          transactionId, cashier, description, reviewReason, correctiveAction
            ElseIf Len(description) = 0 Then
                AppendReason reviewReason, "Item Description is blank; donation status cannot be confirmed."
                AppendReason correctiveAction, "Check the original row and enter the correct transaction description."
                AddReview reviewRows, reviewIds, reviewCashiers, reviewDescriptions, _
                          reviewReasons, reviewActions, reviewCount, reviewCapacity, rowIndex + 1, _
                          transactionId, cashier, description, reviewReason, correctiveAction
            ElseIf InStr(1, description, "Holiday Food Bank", vbTextCompare) > 0 Then
                AppendReason reviewReason, "Description resembles a campaign donation but does not match the required description."
                AppendReason correctiveAction, "Verify the original description; use the approved donation description if applicable."
                AddReview reviewRows, reviewIds, reviewCashiers, reviewDescriptions, _
                          reviewReasons, reviewActions, reviewCount, reviewCapacity, rowIndex + 1, _
                          transactionId, cashier, description, reviewReason, correctiveAction
            End If

ContinueRow:
        Next rowIndex
    End If

    cashierKeys = cashierCounts.Keys
    If cashierCounts.Count > 1 Then
        QuickSortStrings cashierKeys, LBound(cashierKeys), UBound(cashierKeys)
    End If
    If cashierCounts.Count > 0 Then
        ReDim cashierData(1 To cashierCounts.Count, 1 To 3)
        For cashierIndex = 0 To cashierCounts.Count - 1
            key = cashierKeys(cashierIndex)
            cashierData(cashierIndex + 1, 1) = CStr(key)
            cashierData(cashierIndex + 1, 2) = CLng(cashierCounts(key))
            cashierData(cashierIndex + 1, 3) = CDbl(cashierAmounts(key))
            reconciliationCount = reconciliationCount + CLng(cashierCounts(key))
        Next cashierIndex
    End If
    If reconciliationCount <> donationsCounted Then
        Err.Raise vbObjectError + 1110, "ProcessCampaign", _
                  "Cashier counts do not reconcile to the number of counted donations."
    End If
    If reviewCount > 0 Then
        ReDim reviewData(1 To reviewCount, 1 To OUTPUT_COLUMN_COUNT)
        For rowIndex = 1 To reviewCount
            reviewData(rowIndex, 1) = sourceSheet.Name
            reviewData(rowIndex, 2) = reviewRows(rowIndex)
            reviewData(rowIndex, 3) = reviewIds(rowIndex)
            reviewData(rowIndex, 4) = reviewCashiers(rowIndex)
            reviewData(rowIndex, 5) = reviewDescriptions(rowIndex)
            reviewData(rowIndex, 6) = reviewReasons(rowIndex)
            reviewData(rowIndex, 7) = reviewActions(rowIndex)
        Next rowIndex
    End If
    ProcessCampaign = True
End Function

Private Function InspectSummaryTarget(ByVal sourceBook As Workbook, _
                                      ByRef legacySummary As Boolean) As Worksheet
    Dim summary As Worksheet
    Dim failureReason As String

    Set summary = GetWorksheet(sourceBook, SUMMARY_SHEET)
    If summary Is Nothing Then
        If sourceBook.ProtectStructure Then
            Err.Raise vbObjectError + 1120, "InspectSummaryTarget", _
                      "The campaign workbook structure is protected; a summary sheet cannot be created."
        End If
        Exit Function
    End If
    If sourceBook.ProtectStructure Then
        Err.Raise vbObjectError + 1121, "InspectSummaryTarget", _
                  "The campaign workbook structure is protected; the summary cannot be safely replaced."
    End If
    If Not SheetHasSafeOutputSurface(summary, failureReason) Then
        Err.Raise vbObjectError + 1122, "InspectSummaryTarget", _
                  "The existing '" & SUMMARY_SHEET & "' sheet is not safe to replace: " & _
                  failureReason & " Rename or move the sheet's unrelated content, then retry."
    End If

    If StrComp(CStr(summary.Cells(1, OWNER_COLUMN).Value2), OWNER_MARKER, vbBinaryCompare) = 0 Then
        If StrComp(CStr(summary.Cells(2, OWNER_COLUMN).Value2), OWNER_VERSION, vbBinaryCompare) <> 0 And _
           StrComp(CStr(summary.Cells(2, OWNER_COLUMN).Value2), PREVIOUS_OWNER_VERSION, vbBinaryCompare) <> 0 Then
            Err.Raise vbObjectError + 1123, "InspectSummaryTarget", _
                      "The summary is owned by an unsupported application version. Preserve it and seek recovery guidance."
        End If
        If Not ValidateOwnedSummary(summary, failureReason) Then
            Err.Raise vbObjectError + 1124, "InspectSummaryTarget", _
                      "The application-owned summary has been changed or is inconsistent: " & failureReason & _
                      " Preserve a copy and review it before retrying."
        End If
    ElseIf IsRecognizedLegacySummary(summary) Then
        legacySummary = True
    ElseIf Not IsCompletelyEmptySheet(summary) Then
        Err.Raise vbObjectError + 1125, "InspectSummaryTarget", _
                  "The existing '" & SUMMARY_SHEET & "' sheet is not marked as application-owned and does not match the recognized legacy layout. No content was changed. Rename it or move its contents before retrying."
    End If
    Set InspectSummaryTarget = summary
End Function

Private Function SheetHasSafeOutputSurface(ByVal ws As Worksheet, _
                                           ByRef failureReason As String) As Boolean
    Dim mergeState As Variant
    Dim sheetName As Name
    Dim localName As String
    Dim owned As Boolean
    Dim validationCells As Range
    Dim validationError As Long
    Dim threadedComments As Object
    Dim outputLastRow As Long

    If ws.ProtectContents Then
        failureReason = "The sheet is protected."
        Exit Function
    End If
    If ws.Visible <> xlSheetVisible Then
        failureReason = "The sheet is hidden."
        Exit Function
    End If
    If ws.ListObjects.Count > 0 Then
        failureReason = "The sheet contains an Excel table."
        Exit Function
    End If
    If ws.Comments.Count > 0 Then
        failureReason = "The sheet contains cell comments."
        Exit Function
    End If
    On Error Resume Next
    Err.Clear
    Set threadedComments = CallByName(ws, "CommentsThreaded", VbGet)
    If Err.Number <> 0 Then
        failureReason = "Threaded comments could not be inspected: " & Err.Description
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0
    If threadedComments.Count > 0 Then
        failureReason = "The sheet contains threaded comments."
        Exit Function
    End If
    If ws.Hyperlinks.Count > 0 Or ws.PivotTables.Count > 0 Or ws.QueryTables.Count > 0 Then
        failureReason = "The sheet contains hyperlinks, pivot tables, or external data."
        Exit Function
    End If
    If ws.Cells.FormatConditions.Count > 0 Then
        failureReason = "The sheet contains conditional formatting."
        Exit Function
    End If
    On Error Resume Next
    Err.Clear
    Set validationCells = ws.Cells.SpecialCells(xlCellTypeAllValidation)
    validationError = Err.Number
    Err.Clear
    On Error GoTo 0
    If validationError <> 0 And validationError <> 1004 Then
        failureReason = "The sheet's data validation could not be inspected."
        Exit Function
    End If
    If Not validationCells Is Nothing Then
        failureReason = "The sheet contains data validation."
        Exit Function
    End If
    owned = (StrComp(CStr(ws.Cells(1, OWNER_COLUMN).Value2), OWNER_MARKER, vbBinaryCompare) = 0)
    If owned Then outputLastRow = CLng(Val(ws.Cells(4, OWNER_COLUMN).Value2))
    For Each sheetName In ws.Names
        localName = LCase$(Mid$(sheetName.Name, InStrRev(sheetName.Name, "!") + 1))
        If Not owned Or _
           (localName <> "print_area" And localName <> "print_titles" And _
            localName <> "_xlnm.print_area" And localName <> "_xlnm.print_titles") Then
            failureReason = "The sheet contains a sheet-level named range."
            Exit Function
        End If
    Next sheetName
    If owned Then
        If ws.PageSetup.PrintArea <> "$A$1:$G$" & CStr(outputLastRow) Or _
           ws.PageSetup.PrintTitleRows <> "$1:$1" Then
            failureReason = "The owned sheet's print settings have been changed."
            Exit Function
        End If
    End If
    If ws.Shapes.Count > 0 Or ws.ChartObjects.Count > 0 Then
        failureReason = "The sheet contains a shape, chart, or control."
        Exit Function
    End If
    mergeState = ws.UsedRange.MergeCells
    If IsNull(mergeState) Then
        failureReason = "The used range contains merged cells."
        Exit Function
    End If
    If CBool(mergeState) Then
        failureReason = "The used range contains merged cells."
        Exit Function
    End If
    SheetHasSafeOutputSurface = True
End Function

Private Function IsRecognizedLegacySummary(ByVal ws As Worksheet) As Boolean
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim totalRow As Long
    Dim rowNumber As Long
    Dim key As String
    Dim seen As Object
    Dim value As Variant

    If StrComp(NormalizeText(ws.Cells(1, 1).Value2), "Cashier", vbTextCompare) <> 0 Then Exit Function
    If StrComp(NormalizeText(ws.Cells(1, 2).Value2), "Number of Donations", vbTextCompare) <> 0 Then Exit Function
    If StrComp(NormalizeText(ws.Cells(1, 3).Value2), "Total Donations ($)", vbTextCompare) <> 0 Then Exit Function
    lastRow = LastUsedRow(ws, xlFormulas)
    lastColumn = LastUsedColumn(ws, xlFormulas)
    If lastRow < 2 Or lastColumn <> 3 Then Exit Function
    totalRow = lastRow
    If StrComp(NormalizeText(ws.Cells(totalRow, 1).Value2), "Grand Total", vbTextCompare) <> 0 Then Exit Function
    If Not IsNumeric(ws.Cells(totalRow, 2).Value2) Or _
       Not IsNumeric(ws.Cells(totalRow, 3).Value2) Then Exit Function

    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbBinaryCompare
    For rowNumber = 2 To totalRow - 1
        value = ws.Cells(rowNumber, 1).Value2
        If IsError(value) Or Len(NormalizeText(value)) = 0 Then Exit Function
        key = NormalizeText(value)
        If seen.Exists(key) Then Exit Function
        seen.Add key, True
        If Not IsNumeric(ws.Cells(rowNumber, 2).Value2) Or _
           Not IsNumeric(ws.Cells(rowNumber, 3).Value2) Then Exit Function
        If CDbl(ws.Cells(rowNumber, 2).Value2) < 0 Then Exit Function
    Next rowNumber
    IsRecognizedLegacySummary = True
End Function

Private Function IsCompletelyEmptySheet(ByVal ws As Worksheet) As Boolean
    Dim found As Range
    Set found = FindAnyContent(ws, xlFormulas)
    If Not found Is Nothing Then Exit Function
    If ws.ListObjects.Count > 0 Or ws.Shapes.Count > 0 Or ws.ChartObjects.Count > 0 Then Exit Function
    IsCompletelyEmptySheet = True
End Function

Private Function ValidateOwnedSummary(ByVal ws As Worksheet, _
                                      ByRef failureReason As String) As Boolean
    Dim outputLastRow As Long
    Dim found As Range
    Dim firstAddress As String
    Dim actualFingerprint As String
    Dim expectedFingerprint As String
    Dim grandTotalRow As Long
    Dim reviewTitleRow As Long
    Dim reviewHeaderRow As Long
    Dim rowNumber As Long
    Dim amountTotal As Variant
    Dim countTotal As Long
    Dim hasDollarTotals As Boolean

    outputLastRow = CLng(Val(ws.Cells(4, OWNER_COLUMN).Value2))
    If outputLastRow < 6 Or outputLastRow > ws.Rows.Count Then
        failureReason = "The ownership boundary is missing or invalid."
        Exit Function
    End If
    If StrComp(NormalizeText(ws.Cells(1, 1).Value2), "Cashier ID", vbBinaryCompare) <> 0 Or _
       StrComp(NormalizeText(ws.Cells(1, 2).Value2), "Number of Donations", vbBinaryCompare) <> 0 Then
        failureReason = "Cashier summary headings do not match."
        Exit Function
    End If
    hasDollarTotals = (StrComp(CStr(ws.Cells(2, OWNER_COLUMN).Value2), OWNER_VERSION, vbBinaryCompare) = 0)
    If hasDollarTotals Then
        If StrComp(NormalizeText(ws.Cells(1, 3).Value2), "Total Donations ($)", vbBinaryCompare) <> 0 Then
            failureReason = "Donation dollar heading does not match."
            Exit Function
        End If
    End If
    grandTotalRow = FindLabel(ws, "Grand Total")
    If grandTotalRow < 2 Then
        failureReason = "The grand-total row is missing."
        Exit Function
    End If
    reviewTitleRow = FindLabel(ws, "Records Requiring Review")
    If reviewTitleRow <= grandTotalRow Then
        failureReason = "The review section is missing or misplaced."
        Exit Function
    End If
    reviewHeaderRow = reviewTitleRow + 1
    If StrComp(NormalizeText(ws.Cells(reviewHeaderRow, 1).Value2), "Source Worksheet", vbBinaryCompare) <> 0 Or _
       StrComp(NormalizeText(ws.Cells(reviewHeaderRow, 2).Value2), "Source Row", vbBinaryCompare) <> 0 Or _
       StrComp(NormalizeText(ws.Cells(reviewHeaderRow, 6).Value2), "Review Reason", vbBinaryCompare) <> 0 Then
        failureReason = "Review headings do not match."
        Exit Function
    End If
    For rowNumber = 2 To grandTotalRow - 1
        If Len(NormalizeText(ws.Cells(rowNumber, 1).Value2)) = 0 Or _
           Not IsNumeric(ws.Cells(rowNumber, 2).Value2) Then
            failureReason = "A cashier row is incomplete."
            Exit Function
        End If
        If hasDollarTotals Then
            If Not IsNumeric(ws.Cells(rowNumber, 3).Value2) Then
                failureReason = "A cashier dollar total is missing or invalid."
                Exit Function
            End If
            amountTotal = CDec(amountTotal) + CDec(ws.Cells(rowNumber, 3).Value2)
            countTotal = countTotal + CLng(ws.Cells(rowNumber, 2).Value2)
        End If
    Next rowNumber
    If Not IsNumeric(ws.Cells(grandTotalRow, 2).Value2) Then
        failureReason = "The grand-total count is invalid."
        Exit Function
    End If
    If hasDollarTotals Then
        If Not IsNumeric(ws.Cells(grandTotalRow, 3).Value2) Then
            failureReason = "The grand-total dollar value is missing or invalid."
            Exit Function
        End If
        If countTotal <> CLng(ws.Cells(grandTotalRow, 2).Value2) Or _
           CDec(amountTotal) <> CDec(ws.Cells(grandTotalRow, 3).Value2) Then
            failureReason = "Cashier counts or dollar totals do not reconcile."
            Exit Function
        End If
    End If

    expectedFingerprint = CStr(ws.Cells(3, OWNER_COLUMN).Value2)
    actualFingerprint = OutputFingerprint(ws, outputLastRow)
    If StrComp(actualFingerprint, expectedFingerprint, vbBinaryCompare) <> 0 Then
        failureReason = "Output values do not match the stored ownership fingerprint."
        Exit Function
    End If

    Set found = FindAnyContent(ws, xlFormulas)
    If Not found Is Nothing Then
        firstAddress = found.Address
        Do
            If found.HasFormula Then
                failureReason = "The summary contains a formula and cannot be safely refreshed."
                Exit Function
            End If
            If Not IsAllowedOutputCell(found.Row, found.Column, outputLastRow) Then
                failureReason = "Content was added outside the application-owned output area at " & _
                                found.Address(False, False) & "."
                Exit Function
            End If
            Set found = FindNextContent(ws, found, xlFormulas)
        Loop While Not found Is Nothing And found.Address <> firstAddress
    End If
    ValidateOwnedSummary = True
End Function

Private Function IsAllowedOutputCell(ByVal rowNumber As Long, ByVal columnNumber As Long, _
                                     ByVal outputLastRow As Long) As Boolean
    IsAllowedOutputCell = (columnNumber >= 1 And columnNumber <= OUTPUT_COLUMN_COUNT And _
                           rowNumber >= 1 And rowNumber <= outputLastRow) Or _
                          (columnNumber = OWNER_COLUMN And rowNumber >= 1 And rowNumber <= 4)
End Function

Private Sub CommitSummary(ByVal sourceBook As Workbook, _
                          ByVal existingSummary As Worksheet, _
                          ByVal cashierData As Variant, ByVal cashierCount As Long, _
                          ByVal donationsCounted As Long, ByVal reviewData As Variant, _
                          ByVal reviewCount As Long, ByVal sourceRowsScanned As Long, _
                          ByVal donationLines As Long, ByVal missingCashierCount As Long, _
                          ByVal reconciliationCount As Long, ByRef recoveryWarning As String)
    Dim working As Worksheet
    Dim backup As Worksheet
    Dim hasBackup As Boolean
    Dim hasWorking As Boolean
    Dim published As Boolean
    Dim previousAlerts As Boolean
    Dim originalErrorNumber As Long
    Dim originalErrorSource As String
    Dim originalErrorDescription As String
    Dim rollbackError As String
    Dim displayAlertError As String
    Dim validationFailure As String

    If WorksheetExists(sourceBook, WORKING_SHEET) Then
        Err.Raise vbObjectError + 1140, "CommitSummary", _
                  "A previous temporary output sheet '" & WORKING_SHEET & "' exists. Preserve it and investigate before retrying."
    End If
    If WorksheetExists(sourceBook, BACKUP_SHEET) Then
        Err.Raise vbObjectError + 1141, "CommitSummary", _
                  "A recovery sheet '" & BACKUP_SHEET & "' already exists. Do not delete it; use the recovery instructions before retrying."
    End If

    On Error GoTo Failed
    previousAlerts = Application.DisplayAlerts
    If existingSummary Is Nothing Then
        Set working = sourceBook.Worksheets.Add(After:=sourceBook.Worksheets(sourceBook.Worksheets.Count))
    Else
        Set working = sourceBook.Worksheets.Add(After:=existingSummary)
    End If
    hasWorking = True
    working.Name = WORKING_SHEET
    WriteSummary working, cashierData, cashierCount, donationsCounted, reviewData, _
                 reviewCount, sourceRowsScanned, donationLines, missingCashierCount, _
                 reconciliationCount
    If Not ValidateOwnedSummary(working, validationFailure) Then
        Err.Raise vbObjectError + 1142, "CommitSummary", _
                  "Staged summary validation failed: " & validationFailure
    End If

    If existingSummary Is Nothing Then
        working.Name = SUMMARY_SHEET
        hasWorking = False
        published = True
        Exit Sub
    End If

    existingSummary.Name = BACKUP_SHEET
    hasBackup = True
    working.Name = SUMMARY_SHEET
    hasWorking = False
    published = True

    Application.DisplayAlerts = False
    Set backup = sourceBook.Worksheets(BACKUP_SHEET)
    backup.Delete
    hasBackup = False
    Err.Clear
    Application.DisplayAlerts = previousAlerts
    Exit Sub

Failed:
    originalErrorNumber = Err.Number
    originalErrorSource = Err.Source
    originalErrorDescription = Err.Description
    On Error Resume Next
    Err.Clear
    If hasBackup Then
        If published Then
            sourceBook.Worksheets(SUMMARY_SHEET).Name = WORKING_SHEET
            If Err.Number <> 0 Then
                AppendReason rollbackError, "Could not move the incomplete new summary aside: " & Err.Description
            Else
                hasWorking = True
                published = False
            End If
            Err.Clear
        End If
        If Not published And Len(rollbackError) = 0 Then
            sourceBook.Worksheets(BACKUP_SHEET).Name = SUMMARY_SHEET
            If Err.Number <> 0 Then
                AppendReason rollbackError, "Could not restore the previous summary. Recovery copy remains as '" & _
                                             BACKUP_SHEET & "': " & Err.Description
            Else
                hasBackup = False
                If hasWorking Then
                    Application.DisplayAlerts = False
                    sourceBook.Worksheets(WORKING_SHEET).Delete
                    If Err.Number <> 0 Then
                        AppendReason rollbackError, "Previous summary restored, but temporary output remains: " & Err.Description
                    Else
                        hasWorking = False
                    End If
                    Err.Clear
                End If
            End If
            Err.Clear
        End If
    ElseIf hasWorking Then
        Application.DisplayAlerts = False
        sourceBook.Worksheets(WORKING_SHEET).Delete
        If Err.Number <> 0 Then
            AppendReason rollbackError, "Could not remove temporary output '" & WORKING_SHEET & "': " & Err.Description
        Else
            hasWorking = False
        End If
        Err.Clear
    End If

    Err.Clear
    Application.DisplayAlerts = previousAlerts
    If Err.Number <> 0 Then
        displayAlertError = "Could not restore DisplayAlerts: " & Err.Description
        AppendReason rollbackError, displayAlertError
    End If
    Err.Clear
    On Error GoTo 0

    If Len(rollbackError) > 0 Then
        recoveryWarning = "Update failed (" & originalErrorDescription & "). Recovery was incomplete: " & _
                          rollbackError & " Preserve all sheets and use the recovery procedure in docs/USER_GUIDE.md."
    ElseIf published And Not hasBackup Then
        recoveryWarning = "The validated summary was published, but cleanup or Excel-state restoration failed: " & _
                          originalErrorDescription & ". Review the summary and Excel settings before saving."
    ElseIf existingSummary Is Nothing Then
        Err.Raise originalErrorNumber, originalErrorSource, _
                  originalErrorDescription & " No output was published."
    Else
        Err.Raise originalErrorNumber, originalErrorSource, _
                  originalErrorDescription & " The previous summary was restored; no update was published."
    End If
End Sub

Private Sub WriteSummary(ByVal ws As Worksheet, ByVal cashierData As Variant, _
                         ByVal cashierCount As Long, ByVal donationsCounted As Long, _
                         ByVal reviewData As Variant, ByVal reviewCount As Long, _
                         ByVal sourceRowsScanned As Long, ByVal donationLines As Long, _
                         ByVal missingCashierCount As Long, ByVal reconciliationCount As Long)
    Dim grandTotalRow As Long
    Dim reviewTitleRow As Long
    Dim reviewHeaderRow As Long
    Dim reviewFirstRow As Long
    Dim outputLastRow As Long
    Dim totalAmount As Variant
    Dim cashierIndex As Long

    grandTotalRow = cashierCount + 2
    reviewTitleRow = grandTotalRow + 2
    reviewHeaderRow = reviewTitleRow + 1
    reviewFirstRow = reviewHeaderRow + 1
    outputLastRow = reviewFirstRow + reviewCount - 1
    If reviewCount = 0 Then outputLastRow = reviewFirstRow
    If outputLastRow > ws.Rows.Count Then
        Err.Raise vbObjectError + 1150, "WriteSummary", _
                  "Summary output exceeds Excel's worksheet row limit."
    End If

    ws.Cells(1, 1).Value2 = "Cashier ID"
    ws.Cells(1, 2).Value2 = "Number of Donations"
    ws.Cells(1, 3).Value2 = "Total Donations ($)"
    If cashierCount > 0 Then ws.Cells(2, 1).Resize(cashierCount, 3).Value2 = cashierData
    ws.Cells(grandTotalRow, 1).Value2 = "Grand Total"
    ws.Cells(grandTotalRow, 2).Value2 = donationsCounted
    totalAmount = CDec(0)
    For cashierIndex = 1 To cashierCount
        totalAmount = totalAmount + CDec(cashierData(cashierIndex, 3))
    Next cashierIndex
    If totalAmount > CDec(9999999999999#) + CDec(99) / CDec(100) Then
        Err.Raise vbObjectError + 1151, "WriteSummary", "Donation total exceeds Excel's exact cent precision."
    End If
    ws.Cells(grandTotalRow, 3).Value2 = CDbl(totalAmount)

    ws.Cells(1, 4).Value2 = "Campaign Counts"
    ws.Cells(2, 4).Value2 = "Source rows scanned"
    ws.Cells(2, 5).Value2 = sourceRowsScanned
    ws.Cells(3, 4).Value2 = "Donation lines identified"
    ws.Cells(3, 5).Value2 = donationLines
    ws.Cells(4, 4).Value2 = "Donations counted"
    ws.Cells(4, 5).Value2 = donationsCounted
    ws.Cells(5, 4).Value2 = "Cashiers counted"
    ws.Cells(5, 5).Value2 = cashierCount
    ws.Cells(6, 4).Value2 = "Records requiring review"
    ws.Cells(6, 5).Value2 = reviewCount
    ws.Cells(7, 4).Value2 = "Qualifying lines missing cashier"
    ws.Cells(7, 5).Value2 = missingCashierCount
    ws.Cells(8, 4).Value2 = "Cashier count reconciliation"
    ws.Cells(8, 5).Value2 = reconciliationCount

    ws.Cells(reviewTitleRow, 1).Value2 = "Records Requiring Review"
    ws.Cells(reviewHeaderRow, 1).Value2 = "Source Worksheet"
    ws.Cells(reviewHeaderRow, 2).Value2 = "Source Row"
    ws.Cells(reviewHeaderRow, 3).Value2 = "Transaction ID"
    ws.Cells(reviewHeaderRow, 4).Value2 = "Cashier ID"
    ws.Cells(reviewHeaderRow, 5).Value2 = "Item Description"
    ws.Cells(reviewHeaderRow, 6).Value2 = "Review Reason"
    ws.Cells(reviewHeaderRow, 7).Value2 = "Corrective Action"
    If reviewCount = 0 Then
        ws.Cells(reviewFirstRow, 1).Value2 = "No records require review."
    Else
        ws.Cells(reviewFirstRow, 1).Resize(reviewCount, OUTPUT_COLUMN_COUNT).Value2 = reviewData
    End If

    ws.Cells(1, OWNER_COLUMN).Value2 = OWNER_MARKER
    ws.Cells(2, OWNER_COLUMN).Value2 = OWNER_VERSION
    ws.Cells(4, OWNER_COLUMN).Value2 = outputLastRow
    FormatSummary ws, cashierCount, grandTotalRow, reviewTitleRow, _
                  reviewHeaderRow, reviewFirstRow, outputLastRow
    ws.Cells(3, OWNER_COLUMN).Value2 = OutputFingerprint(ws, outputLastRow)
    ws.Columns(OWNER_COLUMN).Hidden = True
End Sub

Private Sub FormatSummary(ByVal ws As Worksheet, ByVal cashierCount As Long, _
                          ByVal grandTotalRow As Long, ByVal reviewTitleRow As Long, _
                          ByVal reviewHeaderRow As Long, ByVal reviewFirstRow As Long, _
                          ByVal outputLastRow As Long)
    With ws.Range("A1:C1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(44, 101, 90)
        .HorizontalAlignment = xlCenter
        .WrapText = True
    End With
    With ws.Range("D1:E1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(44, 101, 90)
        .HorizontalAlignment = xlCenter
    End With
    With ws.Range("A" & grandTotalRow & ":C" & grandTotalRow)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(24, 61, 54)
    End With
    With ws.Range("A" & reviewTitleRow & ":G" & reviewTitleRow)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(44, 101, 90)
    End With
    With ws.Range("A" & reviewHeaderRow & ":G" & reviewHeaderRow)
        .Font.Bold = True
        .Interior.Color = RGB(226, 239, 218)
        .WrapText = True
    End With
    ws.Range("D2:D8").Font.Bold = True
    ws.Range("E2:E8").NumberFormat = "0"
    ws.Range("B2:B" & grandTotalRow).NumberFormat = "0"
    ws.Range("C2:C" & grandTotalRow).NumberFormat = "$#,##0.00"
    ws.Range("A1:G" & outputLastRow).VerticalAlignment = xlCenter
    ws.Range("A1:G" & outputLastRow).Borders.LineStyle = xlContinuous
    ws.Range("A1:G" & outputLastRow).Borders.Color = RGB(217, 226, 243)
    ws.Range("A" & reviewHeaderRow & ":G" & outputLastRow).WrapText = True
    ws.Columns("A").ColumnWidth = 24
    ws.Columns("B").ColumnWidth = 19
    ws.Columns("C").ColumnWidth = 20
    ws.Columns("D").ColumnWidth = 28
    ws.Columns("E").ColumnWidth = 36
    ws.Columns("F").ColumnWidth = 52
    ws.Columns("G").ColumnWidth = 52
    ws.Rows(1).RowHeight = 30
    ws.Rows(reviewTitleRow).RowHeight = 24
    ws.Rows(reviewHeaderRow).RowHeight = 34
    ws.Rows(reviewFirstRow & ":" & outputLastRow).AutoFit
    With ws.PageSetup
        .PrintArea = "$A$1:$G$" & outputLastRow
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .PrintTitleRows = "$1:$1"
    End With
End Sub

Private Function ValidateCashier(ByVal value As Variant, ByRef cashier As String, _
                                 ByRef reason As String, _
                                 ByRef correctiveAction As String) As Boolean
    If IsError(value) Then
        AppendReason reason, "Cashier identifier contains an Excel error."
        AppendReason correctiveAction, "Correct the cashier identifier in the source row."
    ElseIf IsNull(value) Or IsEmpty(value) Or Len(NormalizeText(value)) = 0 Then
        AppendReason reason, "Cashier identifier is blank."
        AppendReason correctiveAction, "Enter the cashier identifier for this donation."
    ElseIf VarType(value) = vbBoolean Or VarType(value) = vbDate Then
        AppendReason reason, "Cashier identifier uses an unsupported value type."
        AppendReason correctiveAction, "Replace the value with the cashier's original identifier."
    Else
        cashier = NormalizeText(value)
        ValidateCashier = True
    End If
End Function

Private Function ValidateDonationAmount(ByVal value As Variant, _
                                        ByRef reason As String, _
                                        ByRef correctiveAction As String) As Boolean
    Dim valueType As VbVarType
    Dim decimalValue As Variant
    Dim textValue As String

    If IsError(value) Then
        AppendReason reason, "Donation amount contains an Excel error."
        AppendReason correctiveAction, "Correct the source amount cell."
        Exit Function
    End If
    If IsNull(value) Or IsEmpty(value) Then
        AppendReason reason, "Donation amount is blank."
        AppendReason correctiveAction, "Enter the recorded transaction amount."
        Exit Function
    End If

    valueType = VarType(value)
    If valueType = vbString Then
        textValue = Trim$(CStr(value))
        If Len(textValue) = 0 Then
            AppendReason reason, "Donation amount is blank."
            AppendReason correctiveAction, "Enter the recorded transaction amount."
            Exit Function
        End If
        If Not IsPositiveInvariantAmount(textValue) Then
            AppendReason reason, "Donation amount is malformed, not positive, or has fractions of a cent."
            AppendReason correctiveAction, "Enter a positive amount using digits and an optional decimal point with at most two decimal places."
            Exit Function
        End If
        On Error GoTo NumericConversionFailed
        decimalValue = DonationAmountValue(value)
        If decimalValue > CDec(9999999999999#) + CDec(99) / CDec(100) Then GoTo NumericConversionFailed
        ValidateDonationAmount = True
        Exit Function
    End If
    If valueType = vbBoolean Or valueType = vbDate Or Not IsNumeric(value) Then
        AppendReason reason, "Donation amount uses an unsupported value type."
        AppendReason correctiveAction, "Enter the recorded transaction amount as a number."
        Exit Function
    End If

    On Error GoTo NumericConversionFailed
    Err.Clear
    decimalValue = CDec(value)
    If decimalValue > CDec(9999999999999#) + CDec(99) / CDec(100) Then GoTo NumericConversionFailed
    If decimalValue <= 0 Then
        AppendReason reason, "Donation amount must be greater than zero."
        AppendReason correctiveAction, "Correct the source amount; zero and negative amounts are excluded."
        Exit Function
    End If
    If decimalValue * CDec(100) <> Fix(decimalValue * CDec(100)) Then
        AppendReason reason, "Donation amount has fractions of a cent."
        AppendReason correctiveAction, "Correct the source amount to no more than two decimal places."
        Exit Function
    End If
    ValidateDonationAmount = True
    Exit Function

NumericConversionFailed:
    AppendReason reason, "Donation amount is outside the supported numeric range."
    AppendReason correctiveAction, "Correct the source amount to a supported positive value."
    Err.Clear
    On Error GoTo 0
End Function

Private Function IsPositiveInvariantAmount(ByVal textValue As String) As Boolean
    Dim decimalPosition As Long
    Dim wholeText As String
    Dim fractionText As String
    Dim characterIndex As Long
    Dim hasNonZeroDigit As Boolean
    Dim isNegative As Boolean

    textValue = Trim$(textValue)
    If Len(textValue) = 0 Then Exit Function
    If Left$(textValue, 1) = "+" Or Left$(textValue, 1) = "-" Then
        isNegative = (Left$(textValue, 1) = "-")
        textValue = Mid$(textValue, 2)
    End If
    If isNegative Or Len(textValue) = 0 Then Exit Function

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
    If Len(wholeText) = 0 And Len(fractionText) = 0 Then Exit Function

    For characterIndex = 1 To Len(wholeText)
        If Mid$(wholeText, characterIndex, 1) < "0" Or _
           Mid$(wholeText, characterIndex, 1) > "9" Then Exit Function
        If Mid$(wholeText, characterIndex, 1) <> "0" Then hasNonZeroDigit = True
    Next characterIndex
    For characterIndex = 1 To Len(fractionText)
        If Mid$(fractionText, characterIndex, 1) < "0" Or _
           Mid$(fractionText, characterIndex, 1) > "9" Then Exit Function
        If Mid$(fractionText, characterIndex, 1) <> "0" Then hasNonZeroDigit = True
    Next characterIndex
    IsPositiveInvariantAmount = hasNonZeroDigit
End Function

Private Function DonationAmountValue(ByVal value As Variant) As Variant
    Dim textValue As String
    Dim result As Variant
    Dim fractionalDigits As Long
    Dim afterDecimal As Boolean
    Dim index As Long
    Dim character As String

    If VarType(value) <> vbString Then
        DonationAmountValue = CDec(value)
        Exit Function
    End If
    textValue = Trim$(CStr(value))
    If Left$(textValue, 1) = "+" Then textValue = Mid$(textValue, 2)
    result = CDec(0)
    For index = 1 To Len(textValue)
        character = Mid$(textValue, index, 1)
        If character = "." Then
            afterDecimal = True
        Else
            result = result * CDec(10) + CDec(AscW(character) - AscW("0"))
            If afterDecimal Then fractionalDigits = fractionalDigits + 1
        End If
    Next index
    If fractionalDigits = 1 Then result = result / CDec(10)
    If fractionalDigits = 2 Then result = result / CDec(100)
    DonationAmountValue = result
End Function

Private Sub AddCashierDonation(ByVal counts As Object, ByVal amounts As Object, _
                               ByVal cashier As String, ByVal amount As Variant, _
                               ByVal newDonation As Boolean, ByRef donationsCounted As Long)
    Dim total As Variant
    If Not counts.Exists(cashier) Then
        counts.Add cashier, CLng(0)
        amounts.Add cashier, CDec(0)
    End If
    total = CDec(amounts(cashier)) + CDec(amount)
    If total > CDec(9999999999999#) + CDec(99) / CDec(100) Then
        Err.Raise vbObjectError + 1111, "AddCashierDonation", _
                  "Cashier donation total exceeds Excel's exact cent precision."
    End If
    amounts(cashier) = total
    If newDonation Then
        counts(cashier) = CLng(counts(cashier)) + 1
        donationsCounted = donationsCounted + 1
    End If
End Sub

Private Sub AddReview(ByRef rows() As Long, ByRef ids() As String, _
                      ByRef cashiers() As String, ByRef descriptions() As String, _
                      ByRef reasons() As String, ByRef actions() As String, _
                      ByRef recordCount As Long, ByRef capacity As Long, _
                      ByVal sourceRow As Long, _
                      ByVal transactionId As String, ByVal cashier As String, _
                      ByVal description As String, ByVal reason As String, _
                      ByVal correctiveAction As String)
    Dim newCapacity As Long

    If recordCount = capacity Then
        If capacity = 0 Then
            newCapacity = 32
        Else
            newCapacity = capacity * 2
        End If
        ReDim Preserve rows(1 To newCapacity)
        ReDim Preserve ids(1 To newCapacity)
        ReDim Preserve cashiers(1 To newCapacity)
        ReDim Preserve descriptions(1 To newCapacity)
        ReDim Preserve reasons(1 To newCapacity)
        ReDim Preserve actions(1 To newCapacity)
        capacity = newCapacity
    End If
    recordCount = recordCount + 1
    rows(recordCount) = sourceRow
    ids(recordCount) = transactionId
    cashiers(recordCount) = cashier
    descriptions(recordCount) = description
    reasons(recordCount) = reason
    actions(recordCount) = correctiveAction
End Sub

Private Function BuildSourceRowSignature(ByVal sourceData As Variant, _
                                         ByVal rowIndex As Long, _
                                         ByVal lastColumn As Long) As String
    Dim columnIndex As Long
    Dim value As Variant
    Dim signature As String

    For columnIndex = 1 To lastColumn
        value = sourceData(rowIndex, columnIndex)
        If IsError(value) Then
            signature = signature & VarType(value) & ":error" & Chr$(31)
        Else
            signature = signature & VarType(value) & ":" & CStr(value) & Chr$(31)
        End If
    Next columnIndex
    BuildSourceRowSignature = signature
End Function

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal lastColumn As Long, _
                                  ByVal headerText As String, _
                                  ByVal optionalHeader As Boolean) As Long
    Dim columnNumber As Long
    Dim foundColumn As Long

    For columnNumber = 1 To lastColumn
        If Not IsError(ws.Cells(1, columnNumber).Value2) Then
            If StrComp(NormalizeText(ws.Cells(1, columnNumber).Value2), _
                       headerText, vbTextCompare) = 0 Then
                If foundColumn <> 0 Then
                    FindHeaderColumn = IIf(optionalHeader, -1, 0)
                    Exit Function
                End If
                foundColumn = columnNumber
            End If
        End If
    Next columnNumber
    FindHeaderColumn = foundColumn
End Function

Private Function IsDonationLine(ByVal description As String) As Boolean
    Dim suffix As String
    Dim character As String
    Dim index As Long
    Dim decimalPosition As Long
    Dim digitCount As Long

    If StrComp(description, DONATION_DESCRIPTION, vbTextCompare) = 0 Then
        IsDonationLine = True
        Exit Function
    End If
    If Len(description) <= Len(DONATION_DESCRIPTION) Then Exit Function
    If StrComp(Left$(description, Len(DONATION_DESCRIPTION)), _
               DONATION_DESCRIPTION, vbTextCompare) <> 0 Then Exit Function
    suffix = Trim$(Mid$(description, Len(DONATION_DESCRIPTION) + 1))
    If Left$(suffix, 1) <> "$" Then Exit Function
    suffix = Mid$(suffix, 2)
    For index = 1 To Len(suffix)
        character = Mid$(suffix, index, 1)
        If character = "." Then
            If decimalPosition > 0 Then Exit Function
            decimalPosition = index
        ElseIf character >= "0" And character <= "9" Then
            digitCount = digitCount + 1
        Else
            Exit Function
        End If
    Next index
    If digitCount = 0 Then Exit Function
    If decimalPosition > 0 Then
        If Len(suffix) - decimalPosition < 1 Or Len(suffix) - decimalPosition > 2 Then Exit Function
    End If
    IsDonationLine = True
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

Private Function HasSourceValue(ByVal value As Variant) As Boolean
    If IsError(value) Then
        HasSourceValue = True
    ElseIf IsNull(value) Or IsEmpty(value) Then
        HasSourceValue = False
    Else
        HasSourceValue = (Len(NormalizeText(value)) > 0)
    End If
End Function

Private Function FindLabel(ByVal ws As Worksheet, ByVal label As String) As Long
    Dim rowNumber As Long
    Dim lastRow As Long

    lastRow = LastUsedRow(ws, xlFormulas)
    For rowNumber = 1 To lastRow
        If StrComp(NormalizeText(ws.Cells(rowNumber, 1).Value2), label, vbTextCompare) = 0 Then
            FindLabel = rowNumber
            Exit Function
        End If
    Next rowNumber
End Function

Private Function GetWorksheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Err.Clear
    Set GetWorksheet = wb.Worksheets(sheetName)
    Err.Clear
    On Error GoTo 0
End Function

Private Function WorksheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    Set ws = GetWorksheet(wb, sheetName)
    WorksheetExists = Not ws Is Nothing
End Function

Private Function LastUsedRow(ByVal ws As Worksheet, ByVal lookInMode As XlFindLookIn) As Long
    Dim found As Range
    Set found = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=lookInMode, _
                              LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, _
                              MatchCase:=False, SearchFormat:=False)
    If found Is Nothing Then
        LastUsedRow = 0
    Else
        LastUsedRow = found.Row
    End If
End Function

Private Function LastUsedColumn(ByVal ws As Worksheet, ByVal lookInMode As XlFindLookIn) As Long
    Dim found As Range
    Set found = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=lookInMode, _
                              LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious, _
                              MatchCase:=False, SearchFormat:=False)
    If found Is Nothing Then
        LastUsedColumn = 0
    Else
        LastUsedColumn = found.Column
    End If
End Function

Private Function FindAnyContent(ByVal ws As Worksheet, ByVal lookInMode As XlFindLookIn) As Range
    Set FindAnyContent = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=lookInMode, _
                                       LookAt:=xlPart, SearchOrder:=xlByRows, _
                                       SearchDirection:=xlNext, MatchCase:=False, _
                                       SearchFormat:=False)
End Function

Private Function FindNextContent(ByVal ws As Worksheet, ByVal previous As Range, _
                                 ByVal lookInMode As XlFindLookIn) As Range
    Set FindNextContent = ws.Cells.FindNext(After:=previous)
End Function

Private Function OutputFingerprint(ByVal ws As Worksheet, ByVal lastRow As Long) As String
    Dim hashValue As Double
    Dim rowNumber As Long
    Dim columnNumber As Long
    Dim characterIndex As Long
    Dim currentValue As Variant
    Dim token As String
    Dim charCode As Long

    hashValue = 146959810#
    token = CStr(lastRow) & "|"
    For characterIndex = 1 To Len(token)
        charCode = AscW(Mid$(token, characterIndex, 1))
        If charCode < 0 Then charCode = charCode + 65536
        hashValue = (hashValue * 31# + charCode) Mod 2147483629#
    Next characterIndex
    For rowNumber = 1 To lastRow
        For columnNumber = 1 To OUTPUT_COLUMN_COUNT
            currentValue = ws.Cells(rowNumber, columnNumber).Value2
            If IsError(currentValue) Then
                token = "E:" & CStr(ws.Cells(rowNumber, columnNumber).Text) & "|"
            ElseIf IsEmpty(currentValue) Or IsNull(currentValue) Then
                token = "0|"
            Else
                token = CStr(VarType(currentValue)) & ":" & CStr(currentValue) & "|"
            End If
            For characterIndex = 1 To Len(token)
                charCode = AscW(Mid$(token, characterIndex, 1))
                If charCode < 0 Then charCode = charCode + 65536
                hashValue = (hashValue * 31# + charCode) Mod 2147483629#
            Next characterIndex
        Next columnNumber
    Next rowNumber
    OutputFingerprint = Format$(hashValue, "0")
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
        Do While StrComp(CStr(values(low)), pivot, vbBinaryCompare) < 0
            low = low + 1
        Loop
        Do While StrComp(CStr(values(high)), pivot, vbBinaryCompare) > 0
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

Private Function RestoreApplicationState(ByVal screenUpdating As Boolean, _
                                         ByVal enableEvents As Boolean, _
                                         ByVal calculation As XlCalculation, _
                                         ByVal displayAlerts As Boolean) As String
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
    Application.DisplayAlerts = displayAlerts
    If Err.Number <> 0 Then AppendReason failures, "DisplayAlerts could not be restored: " & Err.Description
    Err.Clear
    On Error GoTo 0
    RestoreApplicationState = failures
End Function

Private Function YesNoText(ByVal value As Boolean) As String
    If value Then
        YesNoText = "Yes"
    Else
        YesNoText = "No"
    End If
End Function

Private Sub AppendReason(ByRef reasonText As String, ByVal reason As String)
    If Len(reason) = 0 Then Exit Sub
    If Len(reasonText) > 0 Then reasonText = reasonText & " "
    reasonText = reasonText & reason
End Sub
