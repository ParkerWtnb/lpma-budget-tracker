Attribute VB_Name = "modRibbon"
Option Explicit
' ====          LPMA Budget Tracker         ===============+
' Author: Parker Watanabe
' Program title: modRibbon
' Description: Ribbon UI callbacks for LPMA Budget tab.
'===========================================================+

Public Sub OnLogTransaction(control As IRibbonControl)
    ShowTransactionForm
End Sub

Public Sub OnRefreshDashboard(control As IRibbonControl)
    RefreshDashboard
End Sub
