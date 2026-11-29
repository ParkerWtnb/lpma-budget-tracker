Attribute VB_Name = "modReport"
Option Explicit
' ====          LPMA Budget Tracker         ===============+
' Author: Parker Watanabe
' Program title: modReport
' Description: Handles Report
'===========================================================+
Public Sub RefreshDashboard()

    Dim termCode As String
    Dim pt As PivotTable
    
    On Error GoTo ErrHandler
    
    termCode = Trim(CStr(ThisWorkbook.Names("ActiveTerm").RefersToRange.Value))
    LoadBudgetVsActual termCode
    For Each pt In ThisWorkbook.Worksheets("Dashboard").PivotTables
        pt.RefreshTable
    Next pt
    UpdateProjection
    
    Exit Sub
        
ErrHandler:
    MsgBox "Could not find Pivot Table" & Err.Description, vbExclamation, "PivotTable Error"
End Sub
