Private Function IsTestCancellationRequested() As Boolean
    IsTestCancellationRequested = (CStr(ThisWorkbook.Worksheets(DASHBOARD_SHEET).Range("J14").Value2) = "TEST_CANCEL")
End Function

Private Function IsTestConfirmationRequested() As Boolean
    IsTestConfirmationRequested = (CStr(ThisWorkbook.Worksheets(DASHBOARD_SHEET).Range("J15").Value2) = "TEST_CONFIRM")
End Function

Private Function IsTestFailureRequested(ByVal stage As String) As Boolean
    If stage = "Rollback" Then
        IsTestFailureRequested = (CStr(ThisWorkbook.Worksheets(DASHBOARD_SHEET).Range("J16").Value2) = "FAIL_ROLLBACK")
    Else
        IsTestFailureRequested = (CStr(ThisWorkbook.Worksheets(DASHBOARD_SHEET).Range("J14").Value2) = "FAIL_AT:" & stage)
    End If
End Function

Private Sub MaybeFailAtTestPoint(ByVal stage As String)
    If IsTestFailureRequested(stage) Then
        Err.Raise vbObjectError + 1190, "TestFailureInjection", _
                  "Injected test failure at stage '" & stage & "'."
    End If
End Sub
