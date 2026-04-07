Option Explicit

Private Sub Workbook_Open()
    On Error Resume Next
    Application.ScreenUpdating = False
    modFreelanceFlow.LoadInvoicePrint
    modFreelanceFlow.LoadEstimatePrint
    modFreelanceFlow.RefreshDashboardTables
    Application.ScreenUpdating = True
End Sub
