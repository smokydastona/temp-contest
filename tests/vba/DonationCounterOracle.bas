Option Explicit

Public Sub RunDonationOracleCase()
    Dim sourceBook As Workbook
    Dim dashboard As Worksheet
    Dim summary As Worksheet
    Dim actionName As String
    Dim fingerprint As String
    Dim iteration As Long
    Dim failureText As String

    On Error GoTo Failed
    Set dashboard = ThisWorkbook.Worksheets("Dashboard")
    dashboard.Range("C14").ClearContents
    dashboard.Range("J14:J17").ClearContents
    dashboard.Range("J15").Value2 = "TEST_CONFIRM"
    If dashboard.Buttons.Count <> 1 Then Err.Raise vbObjectError + 2200, , "Expected one dashboard button."
    actionName = CStr(dashboard.Buttons(1).OnAction)
    If InStr(1, actionName, "UpdateCashierDonationCounts", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2201, , "Unexpected dashboard button action."
    End If
    Set sourceBook = Application.Workbooks.Open( _
        Filename:=ThisWorkbook.Path & Application.PathSeparator & "En - Holiday Foodbank Campaign.xlsx", _
        UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)

    For iteration = 1 To 4
        Application.Run actionName
        If Left$(CStr(dashboard.Range("C12").Value2), 8) <> "Updated " Then
            Err.Raise vbObjectError + 2202, , "Update failed: " & CStr(dashboard.Range("C12").Value2)
        End If
        Set summary = sourceBook.Worksheets("Cashier Donation Summary")
        If iteration = 1 Then
            fingerprint = CStr(summary.Range("J3").Value2)
            If Len(fingerprint) = 0 Then Err.Raise vbObjectError + 2203, , "Missing fingerprint."
        ElseIf CStr(summary.Range("J3").Value2) <> fingerprint Then
            Err.Raise vbObjectError + 2204, , "Fingerprint changed during repeated update."
        End If
        If SheetExists(sourceBook, "_DCCWorking") Or SheetExists(sourceBook, "_DCCRecovery") Then
            Err.Raise vbObjectError + 2205, , "A working or recovery sheet remained after update."
        End If
    Next iteration
    sourceBook.SaveCopyAs ThisWorkbook.Path & Application.PathSeparator & "oracle-result.xlsx"
    sourceBook.Close SaveChanges:=False
    Set sourceBook = Nothing
    dashboard.Range("C14").Value2 = "PASS"
    Exit Sub

Failed:
    failureText = "Error " & CStr(Err.Number) & ": " & Err.Description
    On Error Resume Next
    If Not sourceBook Is Nothing Then sourceBook.Close SaveChanges:=False
    dashboard.Range("C14").Value2 = "FAIL: " & failureText
    On Error GoTo 0
    Err.Raise vbObjectError + 2206, "RunDonationOracleCase", failureText
End Sub

Private Function SheetExists(ByVal book As Workbook, ByVal name As String) As Boolean
    Dim sheet As Worksheet
    On Error Resume Next
    Set sheet = book.Worksheets(name)
    On Error GoTo 0
    SheetExists = Not sheet Is Nothing
End Function
