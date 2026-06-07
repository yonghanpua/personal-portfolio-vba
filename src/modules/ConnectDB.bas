Attribute VB_Name = "ConnectDB"
Option Explicit

Public Function GetDBConnection() As ADODB.connection
    Dim conn As ADODB.connection
    Dim connString As String
    
    ' Define Connection String
    connString = "Provider=MSOLEDBSQL;Data Source=YH-PC;Initial Catalog=PortfolioTracker;Integrated Security=SSPI;"
    Set conn = New ADODB.connection
    
    
    On Error GoTo ConnError
    conn.Open connString
    
    Set GetDBConnection = conn
    Exit Function
ConnError:
    MsgBox "Critical: Failed to connect to the database." & vbCrLf & _
            "Error details: " & Err.Description, vbCritical, "Database Connnection Failure"
    Set GetDBConnection = Nothing
End Function

Sub RetrieveStockSplitData()

    '1. Declare ADO Objects
    Dim conn As ADODB.connection
    Dim rs As ADODB.Recordset
    Dim sqlQuery As String
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long
        
    ' Fetch connection string
    Set conn = GetDBConnection()
    If conn Is Nothing Then Exit Sub
    
    ' Define SQL Query
    sqlQuery = "SELECT id, ticker, date, numerator, denominator, (numerator/denominator) AS ratio FROM dbo.[splits]"
    
    Set ws = ThisWorkbook.Sheets("Stock Split")
    On Error Resume Next
    Set tbl = ws.ListObjects("StockSplitTable")
    On Error GoTo 0
    
    Set rs = New ADODB.Recordset
    
    
    
    rs.Open sqlQuery, conn, adOpenStatic, adLockReadOnly
    
    If rs.State = adStateOpen Then
        If Not (rs.BOF And rs.EOF) Then
            
            ' --- Table Management Start---
            If Not tbl Is Nothing Then
                ' Clear ONLY the data rows inside the table, leaving headers intact
                If Not tbl.DataBodyRange Is Nothing Then
                    tbl.DataBodyRange.Delete
                End If
            Else
                ' Fallback if no Excel Table exists: just clear the cells
                ws.Cells.ClearContents
                
                ' Dynamically write the c
                For i = 0 To rs.Fields.count - 1
                    ws.Cells(1, i + 1).Value = rs.Fields(i).Name
                Next i
                
                ' Bold the headers to make it look clean
                ws.Rows(1).Font.Bold = True
            End If
            ' --- Table Management End ---
            
            ' Output the data starting from cell A2 (right below headers)
            ws.Range("A2").CopyFromRecordset rs
            
            ' --- AUTO-RESIZE THE TABLE
            If Not tbl Is Nothing Then
                Set tbl = ws.ListObjects("StockSplitTable") ' Refresh reference
                tbl.Resize ws.Range("A1").CurrentRegion
            End If
            
            MsgBox "Stock Split Data Successfully imported!", vbInformation
        Else
            MsgBox "Connected Successfully, but the query returned 0 rows."
        End If
    End If
    
    ' Clean up and close connections
    rs.Close
    conn.Close
    Set rs = Nothing
    Set conn = Nothing
    
End Sub

Public Function InsertTransaction(ByVal transaction As String, _
                                    ByVal ticker As String, _
                                    ByVal transDate As String, _
                                    ByVal shares As Double, _
                                    ByVal price As Double, _
                                    ByVal currencyCode As String, _
                                    ByVal Platform As String) As Boolean

    Dim conn As ADODB.connection
    Dim cmd As ADODB.Command
    
    Set cmd = New ADODB.Command
    
    Set conn = GetDBConnection()
    If conn Is Nothing Then
        InsertTransaction = False
        Exit Function
    End If
    
    On Error GoTo ErrorHandler
    With cmd
        .ActiveConnection = conn
        .CommandType = adCmdText
        .CommandText = "INSERT INTO [PortfolioTracker].[dbo].[transactions] " & _
                    "([type], [ticker], [date], [shares], [price], [currency], [fees], [platform], [notes], [created_at]) " & _
                    "VALUES (?, ?, ?, ?, ?, ?, 0, ?, 'Form Submission', GETDATE())"
        
        ' Append parameters in the SAME ORDER as the ? placeholders
        .Parameters.Append .CreateParameter("transaction", adVarChar, adParamInput, 10, transaction)
        .Parameters.Append .CreateParameter("ticker", adVarChar, adParamInput, 20, ticker)
        .Parameters.Append .CreateParameter("transDate", adDate, adParamInput, 0, transDate)
        .Parameters.Append .CreateParameter("shares", adDouble, adParamInput, 0, shares)
        .Parameters.Append .CreateParameter("price", adDouble, adParamInput, 0, price)
        .Parameters.Append .CreateParameter("currencyCode", adVarChar, adParamInput, 3, currencyCode)
        .Parameters.Append .CreateParameter("platform", adVarChar, adParamInput, 50, Platform)
        
        .Execute
    End With
    
    conn.Close
    Set cmd = Nothing
    Set conn = Nothing
    
    InsertTransaction = True
    Exit Function

ErrorHandler:
        MsgBox "Database Error: " & Err.Description, vbCritical, "Execution Failed"
        If Not conn Is Nothing Then
            If conn.State = adStateOpen Then conn.Close
        End If
        Set conn = Nothing
        InsertTransaction = False
End Function




    

