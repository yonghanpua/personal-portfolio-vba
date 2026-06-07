Attribute VB_Name = "UFMonitorStockTrade"
Option Base 1

Sub MonitorStockTrade()
    
    Dim rowCount, LongCount, ShortCount As Integer
    Dim i, x As Integer
    Dim col As New Collection
    Dim myArray() As Variant
    Dim ActiveTrade As String
    Dim rng As Range
    
    Worksheets("Stock Trading Entry").Activate
    
    'Count the total number of Open Stock Trades

    rowCount = ActiveSheet.Range("T1").End(xlDown).row
    
    LongCount = 0
    ShortCount = 0
    x = 1

    ReDim Preserve myArray(rowCount)

    'Count the total number of Long and Short Position

    For i = 2 To rowCount

        If ActiveSheet.Range("E" & i).Value = "Long" Then
            LongCount = LongCount + 1
        Else
            ShortCount = ShortCount + 1
        End If

        'Show the index of the Open Trades
        myArray(x) = ActiveSheet.Range("T" & i).Value
        x = x + 1
    Next
    
    With MonitorStockTradeForm
        
        .TotalCapital.Value = ActiveSheet.Range("R2").Value
        .CapitalUsed.Value = ActiveSheet.Range("R3").Value
        .CapitalLeft.Value = ActiveSheet.Range("R4").Value
        .ListBox1.RowSource = "T1:AH" & rowCount
        .NumOfActiveTrades = rowCount - 1
        .NumOfLongTrades = LongCount
        .NumOfShortTrades = ShortCount
        .CmbCloseTrade.List = myArray
    
    End With
     
    MonitorStockTradeForm.Width = 366
    MonitorStockTradeForm.Height = 277
    MonitorStockTradeForm.Show
    
End Sub

Sub CloseActiveTrade()

    Dim CloseTradeValue As Integer
    Dim rowCount As Integer
    Dim i As Integer
    
    If MonitorStockTradeForm.CmbCloseTrade.Value = "" Then
        
        MsgBox ("Please fill up the missing field")
        
    Else
        
        rowCount = Worksheets("Stock Trading Record").Range("A1").End(xlDown).row
        CloseTradeValue = MonitorStockTradeForm.CmbCloseTrade.Value
            
        For i = 1 To rowCount
            If Worksheets("Stock Trading Record").Range("A" & i).Value = CloseTradeValue Then
                Worksheets("Stock Trading Record").Range("O" & i).Value = "Close"
            End If
        Next
        
    End If
    
    Unload MonitorStockTradeForm
    MonitorStockTrade
End Sub

Sub ShowPastStockTradeForm()
    
    Dim rowCount As Integer
    Dim ColumnCount As Integer
    
    rowCount = Worksheets("Stock Trading Record").Range("A1").End(xlDown).row
    ColumnCount = Worksheets("Stock Trading Record").Range("A1").End(xlToRight).Column
    
    PastStockTradeForm.ListBox1.RowSource = "A1:O" & rowCount
    PastStockTradeForm.ListBox1.ColumnCount = ColumnCount

    PastStockTradeForm.Show
    
End Sub
