VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmTransaction 
   Caption         =   "UserForm1"
   ClientHeight    =   3570
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5205
   OleObjectBlob   =   "frmTransaction.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmTransaction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Userform_Initialize()
    Me.txtDate = Format(Date, "yyyy-mm-dd")
    Me.optActual = True
    With Me.cboCategory
        .Clear
        .ColumnCount = 2
        .ColumnWidths = "0 pt;150 pt" ' Hides column 0, shows column 1
        .BoundColumn = 1 ' BoundColum = 1-based, so 1 points to index 0 - CategoryID
        .Style = fmStyleDropDownList
        Dim cats As Variant
        cats = GetCategories()
        Dim i As Integer
        If IsArray(cats) Then
            For i = LBound(cats, 2) To UBound(cats, 2)
                Me.cboCategory.AddItem cats(0, i) ' Adds a new row putting CategoryID in column 0
                Me.cboCategory.List(Me.cboCategory.ListCount - 1, 1) = cats(1, i) ' Puts CategoryName in column 1 of that same row
            Next i
        End If
    End With
End Sub

Private Sub cmdSubmit_Click()
    Dim statusText As String, errMsg As String, termCode As String
    Dim txnDate As Date
    
    If Me.optActual.Value = True Then
        statusText = "Actual"
    ElseIf Me.optCommitted.Value = True Then
        statusText = "Committed"
    End If
    
    If Not ValidateTransaction(Me.txtDate.Value, Me.cboCategory.ListIndex, _
        Me.txtDescription.Value, Me.txtAmount.Value, statusText, _
        Me.txtEnteredBy.Value, errMsg) Then
            MsgBox errMsg, vbExclamation
            Exit Sub
    End If
    
    txnDate = CDate(Me.txtDate.Value)
    termCode = DeriveTerm(txnDate)
    If InsertTransaction(txnDate, CLng(Me.cboCategory.Value), _
        Trim(Me.txtDescription.Value), CCur(Me.txtAmount.Value), _
        statusText, Trim(Me.txtEnteredBy.Value), termCode) = True Then
        MsgBox "Success!", vbInformation
        ClearForm
    End If
End Sub

Private Sub ClearForm()
    Me.txtDate = Format(Date, "yyyy-mm-dd")
    Me.cboCategory.ListIndex = -1
    Me.txtDescription = ""
    Me.txtAmount = ""
    Me.optActual = True
    Me.txtDescription.SetFocus ' So ppl can type next entry immediately
    ' Note! If you are entering multiple transasctions in a row, don't touch txtEnteredBy
End Sub

Private Sub cmdClear_Click()
    ClearForm
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub
