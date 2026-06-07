Attribute VB_Name = "UFPurchaseStock"
Option Explicit
Option Base 1

Public CompanyNames() As String
Public CompanyAmounts() As Double

Private Sub PopulateCombox1()

Dim Names() As String
Dim AmtToAdd() As Double
Dim n As Integer
Dim i As Integer

Worksheets("Overview (USD)").Select
n = WorksheetFunction.CountA(Columns("B:B"))

ReDim Names(n) As String
ReDim AmtToAdd(n) As Double

For i = 1 To n - 1
    Names(i) = Range("B2:B" & n).Cells(i, 1)
    AmtToAdd(i) = Range("AB2:AB" & n).Cells(i, 1)
    
    If Range("AB2:AB" & n).Cells(i, 1) > 0 Then
        PurchaseStock.Company.AddItem Names(i)
    End If
Next i

CompanyNames = Names
CompanyAmounts = AmtToAdd

End Sub

Private Sub PopulateCombox2()

Dim Brokers As Variant
Dim Broker As Variant

Brokers = Array("Interactive Broker", "Tiger Broker")

For Each Broker In Brokers
    PurchaseStock.Platform.AddItem Broker
Next Broker

PurchaseStock.Platform.Text = Brokers(1)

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

PurchaseStock.Year.Text = MyYear
PurchaseStock.Month.Text = MyMonth
PurchaseStock.Day.Text = MyDay

For i = 1 To 12
    PurchaseStock.Month.AddItem i
Next i

For i = 1 To 31
    PurchaseStock.Day.AddItem i
Next i

PurchaseStock.Year.AddItem "2021"
PurchaseStock.Year.AddItem "2022"
PurchaseStock.Year.AddItem "2023"

End Sub

Sub CallPurchaseStockForm()

Dim ActiveWS As Worksheet

Set ActiveWS = ActiveSheet
    PurchaseStock.Height = 273
    PurchaseStock.Width = 249
    PopulateCombox1
    PopulateCombox2
    PopulateDate
    ActiveWS.Select
    
    PurchaseStock.Show
End Sub

Sub UpdateInvestmentDashboard()

    Dim rowCount As Integer
    rowCount = GetLastRow(Worksheets("Investment Dashboard"), "B", 4)

End Sub
