Attribute VB_Name = "UFUIPStock"
Option Explicit
Option Base 1


Private Sub PopulateCategory()

Dim Categories As Variant
Dim Category As Variant

Categories = Array("Large Growth", "Predictable / Defensive", "Predictable / Moderate Cyclical", "Cyclical", "Deep Value", "Dividend", "ETF", "Speculative Growth", "Turnarounds")

For Each Category In Categories
    UIPStocks.StockCategory.AddItem Category
Next Category
UIPStocks.StockCategory.Text = Categories(1)

End Sub

Private Sub PopulateSector()

Dim Sectors As Variant
Dim Sector As Variant

'Define the sectors in an array
Sectors = Array("Communication Services", "Consumer Cyclical", "Consumer Defensive", "Consumer Discretionary", "Consumer Staples", _
                "Financials", "Healthcare", "Industrial", "REITs", "Technology")

'Add items to the combo box using a loop

For Each Sector In Sectors
    UIPStocks.StockSector.AddItem Sector
Next Sector
UIPStocks.StockSector.Text = Sectors(1)

End Sub

Private Sub PopulateIndustry()

Dim UniqueList As Variant
Dim MyArrayList As Variant
Dim ArrayListCount As Integer
Dim i As Integer
Dim Item


UniqueList = Array(Application.WorksheetFunction.Unique(ActiveSheet.Range("F2", Range("F2").End(xlDown))))

ArrayListCount = 1

For i = 1 To UBound(UniqueList(1))
    
    If Not (IsNumeric(Application.Match(UniqueList(1)(i, 1), MyArrayList, 0))) Then
        If ArrayListCount = 1 Then
            
            ReDim MyArrayList(ArrayListCount)
        
        Else
            
            ReDim Preserve MyArrayList(ArrayListCount)
            
        End If
        
        MyArrayList(ArrayListCount) = UniqueList(1)(i, 1)
        ArrayListCount = ArrayListCount + 1

    End If

Next

'Call function to sort the Array in Alphabetical Order
MyArrayList = SortArrayAToZ(MyArrayList)

'Add each array element into the User Form
For Each Item In MyArrayList
    UIPStocks.StockIndustry.AddItem Item
Next Item

UIPStocks.StockIndustry.Text = MyArrayList(1)
End Sub

Private Sub PopulateCountry()

Dim Countries As Variant
Dim Country As Variant

Countries = Array("US", "China", "Singapore", "Hong Kong")

For Each Country In Countries

    UIPStocks.StockCountry.AddItem Country
    
Next Country

UIPStocks.StockCountry.Text = Countries(1)

End Sub

Sub CallUIPUserForm()

Dim ActiveWS As Worksheet

Set ActiveWS = ActiveSheet
    
UIPStocks.Height = 270
UIPStocks.Width = 245
PopulateCategory
PopulateSector
PopulateIndustry
PopulateCountry

ActiveWS.Select

UIPStocks.Show

End Sub

Function SortArrayAToZ(myArray As Variant)

Dim x As Long, y As Long
Dim TempTxt1 As String
Dim TempTxt2 As String

For x = LBound(myArray) To UBound(myArray)
  For y = x To UBound(myArray)
    If UCase(myArray(y)) < UCase(myArray(x)) Then
      TempTxt1 = myArray(x)
      TempTxt2 = myArray(y)
      myArray(x) = TempTxt2
      myArray(y) = TempTxt1
    End If
   Next y
Next x

SortArrayAToZ = myArray

End Function

Sub sortUIPColumn()

    Dim ws As Worksheet
    Dim sortRange As Range
    Dim keyrange As Range
    Dim lastRow As Long
    Dim i As Integer
    
    Set ws = Worksheets("Overview (USD)")
    ws.Activate
    
    lastRow = GetRowCount("B")
    
    ' Sort the Column based on Key Range
    Set sortRange = ws.Range(Cells(1, "A"), Cells(lastRow, "AN"))
    Set keyrange = ws.Range("B1:B" & lastRow)

    With ws.Sort
        .SortFields.Clear
        .SortFields.Add Key:=keyrange, Order:=xlAscending
        .SetRange sortRange
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With

    'Rename the "No" column header to "1" through the last row
    ws.Cells(2, "A").Value = 1
    ws.Cells(2, "A").AutoFill Destination:=Range("A2:A" & lastRow), Type:=xlFillSeries
    
    'Update the formula for Average Purchase Price and Selling Price
    ws.Range("K2:K" & lastRow).Formula = "=IFERROR(SUMIFS('Purchases (USD)'!I:I,'Purchases (USD)'!C:C,'Overview (USD)'!C2)/SUMIFS('Purchases (USD)'!G:G,'Purchases (USD)'!C:C,'Overview (USD)'!C2),0)"
    ws.Range("L2:L" & lastRow).Formula = "=IFERROR(SUMIFS('Sell (USD)'!I:I,'Sell (USD)'!C:C,'Overview (USD)'!C2)/SUMIFS('Sell (USD)'!G:G,'Sell (USD)'!C:C,'Overview (USD)'!C2),0)"

End Sub

Sub AddMarketPrice(ticker)


    Dim rowCount As Integer
    Dim ws As Worksheet
    Dim targetCell As Range
    
    
    Set ws = Worksheets("Market Price")
    Set targetCell = ws.Range("A1").End(xlDown).Offset(1, 0)
    
    ' Enter the ticker symbol
    targetCell.Value = ticker

End Sub
