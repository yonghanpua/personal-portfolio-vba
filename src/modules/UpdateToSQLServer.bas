Attribute VB_Name = "UpdateToSQLServer"
Global connection As ADODB.connection
Global rsSQL As ADODB.Recordset
Global sqlQuery As String

    Sub ConnectToSQLServer()
    
    Set connection = New ADODB.connection
    
    Dim server_name As String
    Dim database_name As String
    
    server_name = "YH-PC\SQLEXPRESS"
    database_name = "Finance"
    
    connection.ConnectionString = _
    "Provider=MSOLEDBSQL;" & _
    "Server=" & server_name & _
    ";database=" & database_name & _
    ";Integrated Security=SSPI;"
    
    connection.Open
    
    If connection.State = 1 Then
        Debug.Print "Connected!"
    End If
    
    Set rsSQL = New ADODB.Recordset
    
    rsSQL.ActiveConnection = connection
    rsSQL.CursorType = adOpenStatic
    rsSQL.LockType = adLockReadOnly

End Sub


Sub UpdateToSQLServer()

    Dim ws1 As Worksheet
    Set ws1 = Worksheets("Overview")
    
    ConnectToSQLServer
    
    ' Update CPF Information
    CPFOA = ws1.Range("X4").Value
    CPFSA = ws1.Range("X5").Value
    CPFMA = ws1.Range("X6").Value
    CPFRA = ws1.Range("X7").Value
    sqlQuery = "UPDATE [dbo].[CPF] SET [CPFOA] = " & CPFOA & _
      ",[CPFSA] = " & CPFSA & _
      ",[CPFMA] = " & CPFMA & _
      ",[CPFRA] = " & CPFRA
    
    
    rsSQL.Source = sqlQuery
    rsSQL.Open
       
    connection.Execute rsSQL.Source
    
    ' Update Networth Information
    CashOnHand = ws1.Range("T3").Value
    FixedDeposit = ws1.Range("T4").Value
    Investment = ws1.Range("T5").Value
    CPF = ws1.Range("T6").Value
    Household = ws1.Range("T7").Value
    
    sqlQuery = "UPDATE [dbo].[Networth] SET [CashOnHand] = " & CashOnHand & _
      ",[FixedDeposit] = " & FixedDeposit & _
      ",[Investment] = " & Investment & _
      ",[CPF] = " & CPF & _
      ",[Household] = " & Household
    
    rsSQL.Source = sqlQuery
    rsSQL.Open
    
    connection.Execute rsSQL.Source
    connection.Close

End Sub


