Attribute VB_Name = "modValidate"
Option Explicit
' ====          LPMA Budget Tracker         ===============+
' Author: Parker Watanabe
' Program title: modValidate
' Description: Handles term derivation and transaction validation
'===========================================================+

Public Function DeriveTerm(ByVal txnDate As Date) As String
    Dim monthNum As Integer
    monthNum = Month(txnDate)
    If monthNum >= 1 And monthNum <= 4 Then
        DeriveTerm = "W" & Year(txnDate)
    ElseIf monthNum >= 5 And monthNum <= 8 Then
        DeriveTerm = "S" & Year(txnDate)
    ElseIf monthNum >= 9 And monthNum <= 12 Then
        DeriveTerm = "F" & Year(txnDate)
    End If
End Function

' In the function declaration, passing errMsg by ref lets the function write the specific err mmsg into the callers variable so UserForm can display it.
Public Function ValidateTransaction(ByVal dateStr As String, ByVal catIndex As Long, _
    ByVal descText As String, ByVal amtStr As String, ByVal statusText As String, _
    ByVal enteredBy As String, ByRef errMsg As String) As Boolean
    
    If Trim(dateStr) = "" Or Not IsDate(dateStr) Then
        errMsg = "The Date string is empty or its format is not supported."
        Exit Function
    ElseIf catIndex < 0 Then
        errMsg = "No category is selected."
        Exit Function
    ElseIf Trim(descText) = "" Or Len(Trim(descText)) > 100 Then
        errMsg = "No description or oversized description."
        Exit Function
    ElseIf Trim(amtStr) = "" Or Not IsNumeric(amtStr) Then
        errMsg = "Invalid amount."
        Exit Function
    ElseIf CDbl(amtStr) <= 0 Then
        errMsg = "Invalid amount."
        Exit Function
    ElseIf InStr(Trim(amtStr), ".") > 0 And Len(Trim(amtStr)) - InStr(Trim(amtStr), ".") > 2 Then ' Checks decimal places AND prevents false rejections of amt >= 100
        errMsg = "Adjust amount with only two decimals."
        Exit Function
    ElseIf statusText <> "Actual" And statusText <> "Committed" Then ' VBA/SQL version of !=
        errMsg = "Invalid status."
        Exit Function
    ElseIf Trim(enteredBy) = "" Then
        errMsg = "Invalid user"
        Exit Function
    End If
    ValidateTransaction = True
    End Function

