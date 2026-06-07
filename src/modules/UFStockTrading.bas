Attribute VB_Name = "UFStockTrading"


Sub CallStockTradingForm()
    
    Dim MyDay As Integer
    Dim MyMonth As Integer
    Dim MyYear As Integer
    Dim MyDate As Date
    
    'Initialize Stock Trading Userform
    MyDate = Now
    MyDay = Day(MyDate)
    MyMonth = Month(MyDate)
    MyYear = Year(MyDate)
    
    StockTradingForm.Year.Value = MyYear
    StockTradingForm.Month.Value = MyMonth
    StockTradingForm.Day.Value = MyDay
    
    With StockTradingForm.Quality
        .AddItem "3 Combos"
        .AddItem "4 Combos"
        .AddItem "Triangle"
    End With
    
    With StockTradingForm.Method
        .AddItem "Day Trade"
        .AddItem "Swing Trade"
        .AddItem "Position Trade"
        .AddItem "Long Term Investment"
    End With
    
    With StockTradingForm
        .Capital = ShOverview.Range("P7").Value
        .PTPerc1 = 40
        .PTPerc2 = 30
        .PTPerc3 = 30
        .RR1 = 1.5
        .RR2 = 2
        .RR3 = 2.5
        .Method = "Swing Trade"
        .Height = 550
        .Width = 281
        .Show
    End With
    
End Sub


Sub CallStockTradingExitForm()
    
    Dim MyDay As Integer
    Dim MyMonth As Integer
    Dim MyYear As Integer
    Dim MyDate As Date
    Dim StockID As Variant
    Dim lastRow As Integer
    
    'Initialize Stock Trading Userform
    MyDate = Now
    MyDay = Day(MyDate)
    MyMonth = Month(MyDate)
    MyYear = Year(MyDate)
    
    StockTradingExitForm.Year.Value = MyYear
    StockTradingExitForm.Month.Value = MyMonth
    StockTradingExitForm.Day.Value = MyDay
    
    Worksheets("Active Trade").Activate
    lastRow = GetRowCount("A")
    
    StockID = ActiveSheet.Range("A2:A" & lastRow)
    
    For i = 1 To UBound(StockID)
        StockTradingExitForm.ID.AddItem StockID(i, 1)
    Next i
    StockTradingExitForm.Height = 436
    StockTradingExitForm.Width = 290
    StockTradingExitForm.Show
    
End Sub


