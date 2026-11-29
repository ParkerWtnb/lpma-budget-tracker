Attribute VB_Name = "modProjection"
Option Explicit
' ====          LPMA Budget Tracker         ===============+
' Author: Parker Watanabe
' Program title: modProjection
' Description: Handles projection.
'===========================================================+
Public Sub UpdateProjection()
    Dim termCode As String, openingCash As Currency, weeksElapsed As Double, _
        totalWeeks As Double, actualNet As Currency, committedNet As Currency, _
        actualExpense As Currency, weeklyBurnRate As Currency, projectedEndCash As Currency, _
        remainingWeeks As Double, statusCell As Range
    On Error GoTo ErrHandler
        
    termCode = Trim(CStr(ThisWorkbook.Names("ActiveTerm").RefersToRange.Value))
    openingCash = CCur(ThisWorkbook.Names("OpeningCash").RefersToRange.Value)
    weeksElapsed = CDbl(ThisWorkbook.Names("WeeksElapsed").RefersToRange.Value)
    totalWeeks = CDbl(ThisWorkbook.Names("TotalWeeks").RefersToRange.Value)
    
    actualNet = GetNetByStatus(termCode, "Actual")
    committedNet = GetNetByStatus(termCode, "Committed")
    actualExpense = GetActualExpense(termCode)
    
    If weeksElapsed <= 0 Then
        weeklyBurnRate = 0
    Else
        weeklyBurnRate = actualExpense / weeksElapsed
    End If
    
    remainingWeeks = totalWeeks - weeksElapsed
    If remainingWeeks < 0 Then remainingWeeks = 0
    
    projectedEndCash = openingCash + actualNet + committedNet - (weeklyBurnRate * remainingWeeks)
    
    With ThisWorkbook.Names("WeeklyBurnRate").RefersToRange
        .Value = weeklyBurnRate
        .NumberFormat = "$#,##0.00"
    End With
    With ThisWorkbook.Names("CommittedNet").RefersToRange
        .Value = committedNet
        .NumberFormat = "$#,##0.00"
    End With
    With ThisWorkbook.Names("ProjectedEndCash").RefersToRange
        .Value = projectedEndCash
        .NumberFormat = "$#,##0.00"
    End With
    
    Set statusCell = ThisWorkbook.Names("ProjectionStatus").RefersToRange
    statusCell.Font.Bold = True
    If projectedEndCash < 0 Then
        statusCell.Value = "SHORTFALL WARNING"
        statusCell.Interior.Color = RGB(225, 199, 206)
        statusCell.Font.Color = RGB(156, 0, 6)
    Else
        statusCell.Value = "ON TRACK"
        statusCell.Interior.Color = RGB(198, 239, 206)
        statusCell.Font.Color = RGB(0, 97, 0)
    End If
    statusCell.EntireColumn.AutoFit
    Exit Sub
    
ErrHandler:
    MsgBox "Projection Error: " & Err.Description, vbExclamation, "Database Error"
End Sub


