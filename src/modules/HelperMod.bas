Attribute VB_Name = "HelperMod"
Function IsInArray(valueToFind As Variant, arr As Variant) As Boolean
    On Error Resume Next
        IsInArray = Not IsError(Application.Match(valueToFind, arr, 0))
    On Error GoTo 0
End Function

Function GetLastRow(ws As Worksheet, col As String, startRow As Integer) As Integer
    
    GetLastRow = ws.Range(col & startRow).End(xlDown).row
    
End Function

Function GetLastCol(ws As Worksheet, col As String, startRow As Integer) As Integer
    
    GetLastCol = ws.Range(col & startRow).End(xlToRight).Column

End Function


Function FindRowByString(searchString As String, searchRange As Range, Optional ws As Worksheet) As Long
    
    Dim cell As Range
    
    ' Loop through each cell in the range
    For Each cell In ws.Range(searchRange.Address)
        If cell.Value = searchString Then
            'Return the row number if the string is found
            FindRowByString = cell.row
            Exit Function
        End If
    Next cell

End Function

Function GetRowCount(col As String) As Long

    'Define Variables
    Dim ws As Worksheet
    Dim lastRow As Long
    
    'Set the worksheet(using the active sheet in this example)
    Set ws = ActiveSheet
    
    'Get the last non-empty row in the specified column
    lastRow = ws.Cells(ws.Rows.count, col).End(xlUp).row
    
    'Return the row count
    GetRowCount = lastRow

End Function



Sub Test()

    rowCount = GetLastRow(Worksheets("Investment Dashboard"), "B", 4)
    colCount = GetLastCol(Worksheets("Investment Dashboard"), "B", 4)
    strRow = FindRowByString("Meta", Range("B2:B" & rowCount), Worksheets("Overview (USD)"))
    Debug.Print (strRow)
    
End Sub


