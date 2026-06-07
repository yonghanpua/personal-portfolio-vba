Attribute VB_Name = "UFSellStock"
Option Explicit
Option Base 1

Private Sub PopulateCombox1()

Dim Names() As String, n As Integer, i As Integer
Worksheets("Overview (USD)").Select
n = WorksheetFunction.CountA(Columns("B:B"))
ReDim Names(n) As String
For i = 1 To n - 1
    Names(i) = Range("B2:B" & n).Cells(i, 1)
    SellStock.Company.AddItem Names(i)
Next i
SellStock.Company.Text = Names(1)

End Sub

Private Sub PopulateCombox2()

SellStock.Platform.AddItem "TDAmeritrade"
SellStock.Platform.AddItem "Tiger Broker"
SellStock.Platform.AddItem "Standard Chartered"
SellStock.Platform.AddItem "Interactive Broker"

SellStock.Platform.Text = "Interactive Broker"

End Sub

Private Sub PopulateDate()

Dim i As Integer
Dim MyDate As Date
Dim MyYear As Integer
Dim MyMonth As Integer
Dim MyDay As Integer

MyDate = Now
MyYear = Year(MyDate)
MyMonth = Month(MyDate)
MyDay = Day(MyDate)

SellStock.Year.Text = MyYear
SellStock.Month.Text = MyMonth
SellStock.Day.Text = MyDay

For i = 1 To 12
    SellStock.Month.AddItem i
Next i

For i = 1 To 31
    SellStock.Day.AddItem i
Next i

SellStock.Year.AddItem "2021"
SellStock.Year.AddItem "2022"
SellStock.Year.AddItem "2023"

End Sub

Sub CallSellStockForm()

Dim ActiveWS As Worksheet

Set ActiveWS = ActiveSheet
    SellStock.Height = 273
    SellStock.Width = 249
    PopulateCombox1
    PopulateCombox2
    PopulateDate
    ActiveWS.Select
    
    SellStock.Show
End Sub


