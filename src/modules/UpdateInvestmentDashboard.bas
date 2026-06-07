Attribute VB_Name = "UpdateInvestmentDashboard"
Sub UpdateInvestmentDashboard()
    
    Application.ScreenUpdating = False
    
    Dim rowCount, colCount, stockCount As Integer
    Dim i As Integer
    Dim rng, rng2 As Range
    
    Worksheets("Overview (USD)").Activate
    colCount = Range("A1").End(xlToRight).Column
    rowCount = Range("A1").End(xlDown).row
    
    For i = 1 To colCount
        If Cells(1, i).Value = "Remaining" Then
            stockCount = Application.WorksheetFunction.CountIf(Range(Cells(1, i), Cells(rowCount, i)), ">0")
            GoTo Step2
        End If
    Next i

Step2:

    Dim EmptySpace As Integer
    Dim PrevRow As Integer
    Dim NextRow As Integer
    Dim EmptySpaceRow As Integer
    
    Worksheets("Investment Dashboard").Activate
'    PrevRow = Range("B5").End(xlDown).row
'    NextRow = Range("B5").End(xlDown).End(xlDown).row
'    EmptySpace = NextRow - PrevRow - 1
'    If EmptySpace > 1 Then
'        For EmptySpaceRow = PrevRow + 1 To NextRow - 2
'            Rows(EmptySpaceRow).EntireRow.Delete
'        Next EmptySpaceRow
'    End If
    
'    If stockCount > 5 + NextRow Then
'
'    End If
    
    Dim rowCount2, colCount2 As Integer
    rowCount2 = Range("B5").End(xlDown).row
    colCount2 = Range("B5").End(xlToRight).Column
    Range("B5", Range("B5").End(xlToRight)).Select
    Selection.AutoFill Destination:=Range("B5", Cells(rowCount2, colCount2)), Type:=xlFillDefault
    
'    ActiveSheet.ChartObjects("Bargraph_Holdings_Breakdown").Activate
'    Set rng = Range("B5:B" & 5 + stockCount - 1 & ", E5:E" & 5 + stockCount - 1)
'    ActiveChart.SetSourceData Source:=rng
'
'    ActiveSheet.ChartObjects("Bargraph_Projected_Allocation").Activate
'    Set rng2 = Range("B5:B" & 5 + stockCount - 1 & ", P5:P" & 5 + stockCount - 1)
'    ActiveChart.SetSourceData Source:=rng2
    
    Application.ScreenUpdating = True
    
End Sub
