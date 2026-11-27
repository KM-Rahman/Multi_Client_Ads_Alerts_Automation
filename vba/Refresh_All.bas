Attribute VB_Name = "Refresh_All"
Sub Refresh_All()
'
' Refresh_All Macro
'

    ActiveWorkbook.RefreshAll

    ' Wait until all asynchronous queries finish
    Application.CalculateUntilAsyncQueriesDone

    MsgBox "All queries have been refreshed successfully!", vbInformation, "Refresh Complete"

End Sub

