Attribute VB_Name = "modDB"
Option Explicit
' ====          LPMA Budget Tracker         ===============+
' Author: Parker Watanabe
' Program title: modDB
' Description: Handles opening/closing the Access connection.
'===========================================================+

Public Function GetDBPath() As String
    GetDBPath = Trim(CStr(ThisWorkbook.Names("DBPath").RefersToRange.Value)) ' Grabs file path
End Function

Public Function OpenDBConnection() As ADODB.Connection
    Dim conn As ADODB.Connection
    Dim dbPath As String
    
    dbPath = GetDBPath()
    If dbPath = "" Or LCase(Left(dbPath, 4)) = "http" Then
        dbPath = ResolveLocalPath(ThisWorkbook.Path, "LPMA_Budget.accdb")
    End If
    
    Set conn = New ADODB.Connection
    conn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & dbPath & ";" ' The connection string
    Set OpenDBConnection = conn
End Function

Public Function GetCategories() As Variant
    On Error GoTo ErrHandler
    ' Returns a 2D array (0 = CategoryID, 1 = CategoryName) for frmTransaction
    Dim conn As ADODB.Connection
    Dim rs As ADODB.Recordset ' In-memory table holding the rows returned by SELECT query
    Set conn = OpenDBConnection()
    Set rs = New ADODB.Recordset
    rs.Open "SELECT CategoryID, CategoryName FROM tblCategory ORDER BY CategoryName", conn, adOpenForwardOnly, adLockReadOnly ' Efficient SQL cursor for reading categories in order
    
    If Not rs.EOF Then 'EOF = end of file
        GetCategories = rs.GetRows() ' Puts Recordset into a 2D VBA array. * GetRows() transposes data; 1st dimension is columns (0 = CategoryID, ...), 2nd dimension is rows.
    End If
    
CleanExit:
    If Not rs Is Nothing Then
        If rs.State = adStateOpen Then rs.Close
        Set conn = Nothing
    End If
    Exit Function

ErrHandler:
    MsgBox "Could not load categories: " & Err.Description, vbExclamation, "Database Error"
    Resume CleanExit
End Function

Public Function InsertTransaction(ByVal txnDate As Date, ByVal categoryID As Long, ByVal descText As String, ByVal amount As Currency, _
    ByVal statusText As String, ByVal enteredBy As String, ByVal termCode As String) As Boolean
    ' Normally I would write SQL by concatenating strings - but if descText had an apostrophe, Access would throw a syntax error
    ' ADODB.Command sends SQL structure & raw data seperately
    
    Dim conn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim sql As String
    
    On Error GoTo ErrHandler
    Set conn = OpenDBConnection()
    Set cmd = New ADODB.Command
    
    sql = "INSERT INTO tblTransaction" & "(TxnDate, CategoryID, Description, Amount, Status, EnteredBy, Term) " & "VALUES (?, ?, ?, ?, ?, ?, ?)" ' ? = placeholder for raw data
    
    With cmd
        .ActiveConnection = conn ' Tells the Command which open database connection to use
        .CommandType = adCmdText ' Tells ADO that .CommandText is a raw SQL string (not a table name or procedure)
        .CommandText = sql ' Loads SQL template with ? placeholders
        
        ' Below creates a typed parameter (query placeholder with datatype declared) and puts it into next placeholder
        ' .Parameters.Append .CreateParameter(Name, Type, Direction, Size, Value)

        .Parameters.Append .CreateParameter("pDate", adDate, adParamInput, , txnDate)
        .Parameters.Append .CreateParameter("pCat", adInteger, adParamInput, , categoryID)
        .Parameters.Append .CreateParameter("pDesc", adVarWChar, adParamInput, 100, descText)
        .Parameters.Append .CreateParameter("pAmt", adCurrency, adParamInput, , amount)
        .Parameters.Append .CreateParameter("pStat", adVarWChar, adParamInput, 15, statusText)
        .Parameters.Append .CreateParameter("pBy", adVarWChar, adParamInput, 50, enteredBy)
        .Parameters.Append .CreateParameter("pTerm", adVarWChar, adParamInput, 10, termCode)
        .Execute
    End With
    
    InsertTransaction = True
    
' For CleanExit/ErrHandler - Every database function skips to ErrHandler if anything fails, shows a MsgBox, then runs Resume CleanExit
CleanExit:
    Set cmd = Nothing
    If Not conn Is Nothing Then ' If OpenDBConnection failed bc missing file, conn is Nothing. Calling .Close on Nothing would crash within ErrHandler :(
        If conn.State = adStateOpen Then conn.Close
        Set conn = Nothing
    End If
    Exit Function

ErrHandler:
    MsgBox "Insert failed: " & Err.Description, vbCritical, "Database Error"
    InsertTransaction = False
    Resume CleanExit
End Function

Public Sub ShowTransactionForm()
    Dim conn As ADODB.Connection
    On Error GoTo ErrHandler
    Set conn = OpenDBConnection()
    conn.Close
    Set conn = Nothing
    frmTransaction.Show
    Exit Sub
    
ErrHandler:
    MsgBox Err.Description, vbExclamation, "Database Error"
    If Not conn Is Nothing Then
        If conn.State = adStateOpen Then conn.Close
        Set conn = Nothing
    End If
End Sub

Public Sub LoadBudgetVsActual(ByVal termCode As String)
    Dim conn As ADODB.Connection
    Dim lo As ListObject
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim sql As String
    On Error GoTo ErrHandler
    Set conn = OpenDBConnection()
    Set cmd = New ADODB.Command
    sql = "SELECT c.CategoryName, c.CategoryType, b.BudgetAmount, " & _
      "IIf(a.Actual Is Null, 0, a.Actual) AS Actual, " & _
      "b.BudgetAmount - IIf(a.Actual Is Null, 0, a.Actual) AS Remaining " & _
      "FROM (tblBudget AS b INNER JOIN tblCategory AS c ON b.CategoryID = c.CategoryID) " & _
      "LEFT JOIN (SELECT CategoryID, SUM(Amount) AS Actual " & _
      "FROM tblTransaction WHERE Term = ? AND Status = 'Actual' " & _
      "GROUP BY CategoryID) AS a ON c.CategoryID = a.CategoryID " & _
      "WHERE b.Term = ? " & _
      "ORDER BY c.CategoryType, c.CategoryName"
      
    With cmd
        .ActiveConnection = conn
        .CommandType = adCmdText
        .CommandText = sql
        .Parameters.Append .CreateParameter("pTerm1", adVarWChar, adParamInput, 10, termCode)
        .Parameters.Append .CreateParameter("pTerm2", adVarWChar, adParamInput, 10, termCode)
        Set rs = .Execute
    End With
    Set lo = ThisWorkbook.Worksheets("Report_Data").ListObjects("tblBudgetVsActual")
    If Not lo.DataBodyRange Is Nothing Then
        lo.DataBodyRange.Delete
    End If
    If Not rs.EOF Then
        lo.HeaderRowRange.Cells(1, 1).Offset(1, 0).CopyFromRecordset rs
    End If
    ThisWorkbook.Worksheets("Report_data").Range("C:E").NumberFormat = "$#,##0.00"

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then
        If rs.State = adStateOpen Then rs.Close
        Set rs = Nothing
    End If
    Set cmd = Nothing
    If Not conn Is Nothing Then
        If conn.State = adStateOpen Then conn.Close
        Set conn = Nothing
    End If
    Exit Sub

ErrHandler:
    MsgBox "Load failed: " & Err.Description, vbCritical, "Database Error"
    Resume CleanExit
End Sub
Public Function GetNetByStatus(ByVal termCode As String, ByVal statusText As String) As Currency
    Dim conn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim sql As String
    Dim netTotal As Currency
    
    On Error GoTo ErrHandler
    Set conn = OpenDBConnection()
    Set cmd = New ADODB.Command
    
    sql = "SELECT c.CategoryType, SUM(t.Amount) AS TotalAmt " & _
          "FROM tblTransaction AS t " & _
          "INNER JOIN tblCategory AS c ON t.CategoryID = c.CategoryID " & _
          "WHERE t.Term = ? AND t.Status = ? " & _
          "GROUP BY c.CategoryType"
          
    With cmd
        .ActiveConnection = conn
        .CommandType = adCmdText
        .CommandText = sql
        .Parameters.Append .CreateParameter("pTerm", adVarWChar, adParamInput, 10, termCode)
        .Parameters.Append .CreateParameter("pStat", adVarWChar, adParamInput, 15, statusText)
        Set rs = .Execute
    End With
    
    Do While Not rs.EOF
        If rs.Fields("CategoryType").Value = "Income" Then
            netTotal = netTotal + CCur(rs.Fields("TotalAmt").Value)
        ElseIf rs.Fields("CategoryType").Value = "Expense" Then
            netTotal = netTotal - CCur(rs.Fields("TotalAmt").Value)
        End If
        rs.MoveNext
    Loop
    
    GetNetByStatus = netTotal

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then If rs.State = adStateOpen Then rs.Close
    If Not conn Is Nothing Then If conn.State = adStateOpen Then conn.Close
    Set rs = Nothing
    Set cmd = Nothing
    Set conn = Nothing
    Exit Function

ErrHandler:
    Dim errNum As Long, errSrc As String, errDesc As String
    errNum = Err.Number
    errSrc = Err.Source
    errDesc = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then If rs.State = adStateOpen Then rs.Close
    If Not conn Is Nothing Then If conn.State = adStateOpen Then conn.Close
    Set rs = Nothing
    Set cmd = Nothing
    Set conn = Nothing
    On Error GoTo 0
    Err.Raise errNum, errSrc, errDesc
End Function

Public Function GetActualExpense(ByVal termCode As String) As Currency
    Dim conn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim sql As String
    Dim rawTotal As Currency
    
    On Error GoTo ErrHandler
    Set conn = OpenDBConnection()
    Set cmd = New ADODB.Command
    
    sql = "SELECT c.CategoryType, SUM(t.Amount) AS TotalAmt " & _
          "FROM tblTransaction AS t " & _
          "INNER JOIN tblCategory AS c ON t.CategoryID = c.CategoryID " & _
          "WHERE t.Term = ? AND t.Status = 'Actual' " & _
          "GROUP BY c.CategoryType"
          
    With cmd
        .ActiveConnection = conn
        .CommandType = adCmdText
        .CommandText = sql
        .Parameters.Append .CreateParameter("pTerm", adVarWChar, adParamInput, 10, termCode)
        Set rs = .Execute
    End With
    
    Do While Not rs.EOF
        If rs.Fields("CategoryType").Value = "Expense" Then
            rawTotal = rawTotal + CCur(rs.Fields("TotalAmt").Value)
        End If
        rs.MoveNext
    Loop
    
    GetActualExpense = rawTotal

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then If rs.State = adStateOpen Then rs.Close
    If Not conn Is Nothing Then If conn.State = adStateOpen Then conn.Close
    Set rs = Nothing
    Set cmd = Nothing
    Set conn = Nothing
    Exit Function

ErrHandler:
    Dim errNum As Long, errSrc As String, errDesc As String
    errNum = Err.Number
    errSrc = Err.Source
    errDesc = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then If rs.State = adStateOpen Then rs.Close
    If Not conn Is Nothing Then If conn.State = adStateOpen Then conn.Close
    Set rs = Nothing
    Set cmd = Nothing
    Set conn = Nothing
    On Error GoTo 0
    Err.Raise errNum, errSrc, errDesc
End Function

Public Sub ClearActiveTermTransactions()
    Dim conn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim termCode As String
    Dim resp As VbMsgBoxResult
    Dim sql As String
    
    On Error GoTo ErrHandler
    
    termCode = Trim(CStr(ThisWorkbook.Names("ActiveTerm").RefersToRange.Value))
    
    ' Safety confirmation (defaults to No)
    resp = MsgBox("Permanently delete ALL transactions for term '" & termCode & "'?" & vbCrLf & _
                  "This cannot be undone.", vbYesNo + vbCritical + vbDefaultButton2, "Confirm Reset")
    If resp <> vbYes Then Exit Sub
    
    Set conn = OpenDBConnection()
    Set cmd = New ADODB.Command
    
    sql = "DELETE FROM tblTransaction WHERE Term = ?"
    
    With cmd
        .ActiveConnection = conn
        .CommandType = adCmdText
        .CommandText = sql
        .Parameters.Append .CreateParameter("pTerm", adVarWChar, adParamInput, 10, termCode)
        .Execute
    End With
    
    MsgBox "All transactions for '" & termCode & "' have been cleared.", vbInformation, "Reset Complete"
    
CleanExit:
    On Error Resume Next
    Set cmd = Nothing
    If Not conn Is Nothing Then
        If conn.State = adStateOpen Then conn.Close
        Set conn = Nothing
    End If
    RefreshDashboard
    Exit Sub

ErrHandler:
    MsgBox "Could not clear transactions: " & Err.Description, vbExclamation, "Database Error"
    Resume CleanExit
End Sub

Private Function ResolveLocalPath(ByVal wbPath As String, ByVal dbFileName As String) As String
    Dim parts() As String
    Dim i As Long
    Dim relPath As String
    Dim envNames As Variant
    Dim envName As Variant
    Dim baseDir As String
    Dim candidate As String
    
    ' Already a local path
    If LCase(Left(wbPath, 4)) <> "http" Then
        ResolveLocalPath = wbPath & "\" & dbFileName
        Exit Function
    End If
    
    ' Decode URL spaces and split
    wbPath = Replace(wbPath, "%20", " ")
    parts = Split(wbPath, "/")
    
    ' Match the folder tail against local OneDrive root folders
    envNames = Array("OneDriveCommercial", "OneDriveConsumer", "OneDrive")
    For Each envName In envNames
        baseDir = Environ(CStr(envName))
        If baseDir <> "" Then
            relPath = ""
            For i = UBound(parts) To 3 Step -1
                If relPath = "" Then
                    relPath = parts(i)
                Else
                    relPath = parts(i) & "\" & relPath
                End If
                candidate = baseDir & "\" & relPath & "\" & dbFileName
                If Dir(candidate) <> "" Then
                    ResolveLocalPath = candidate
                    Exit Function
                End If
            Next i
        End If
    Next envName
    
    ResolveLocalPath = ""
End Function

