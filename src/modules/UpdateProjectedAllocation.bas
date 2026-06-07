Attribute VB_Name = "UpdateProjectedAllocation"
Sub UpdateProjectedAllocation()
    
    Application.ScreenUpdating = False
    
    Dim rowCount, colCount, stockCount As Integer
    Dim i As Integer
    Dim rng, rng2 As Range
    
    Worksheets("Overview (USD)").Activate
    colCount = Range("A1").End(xlToRight).Column
    rowCount = Range("A1").End(xlDown).row
    
    For i = 1 To colCount
        If Cells(1, i).Value = "Projected Allocation" Then
            stockCount = Application.WorksheetFunction.CountIf(Range(Cells(1, i), Cells(rowCount, i)), ">0")
            GoTo Step2
        End If
    Next i

Step2:
    
    Dim rowCount2, colCount2 As Integer
    Worksheets("Projected Allocation").Activate
    colCount2 = Range("B5").End(xlToRight).Column
    rowCount2 = Range("B5").End(xlDown).row
    Range("B5", Range("B5").End(xlToRight)).Select
    Selection.AutoFill Destination:=Range("B5", Cells(rowCount2, colCount2)), Type:=xlFillDefault

    Application.ScreenUpdating = True
    
End Sub
