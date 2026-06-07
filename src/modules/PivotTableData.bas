Attribute VB_Name = "PivotTableData"
Option Base 1
Option Explicit

Sub ImportToDatabase()

Dim ws1 As Worksheet
Dim ws2 As Worksheet
Dim RowIndex() As Variant
Dim RowEndIndex() As Variant
Dim startRow As Integer
Dim EndRow As Integer
Dim CatArr As Variant
Dim i As Integer
Dim Item As Variant
Dim MonthCol As Integer
Dim MonthArr As Variant

ReDim RowIndex(3)
ReDim RowEndIndex(3)

Set ws1 = Worksheets("Living Expenses 2022")
Set ws2 = Worksheets("Database")

CatArr = Array("Income", "Monthly Subscription", "Monthly Expenditure")
MonthArr = Application.Transpose(Application.Transpose(ws1.Range("B1:M1")))

For MonthCol = 2 To 13 'Column starts from 2 to 13
    i = 1
    For Each Item In CatArr
        ws1.Activate
        RowIndex(i) = Application.Match(Item, ActiveSheet.Range("A1:A100"), 0)
        RowEndIndex(i) = ActiveSheet.Range("A" & RowIndex(i)).End(xlDown).row
    
            If ws2.Range("D2") = "" Then 'To Change D2 to A2 in the future
                ws1.Range(Cells(RowIndex(i) + 1, 1), Cells(RowEndIndex(i) - 1, 1)).Copy ws2.Range("D2") 'Year
                ws1.Range(Cells(RowIndex(i) + 1, MonthCol), Cells(RowEndIndex(i) - 1, MonthCol)).Copy ws2.Range("D2").Offset(0, 1) 'Month
                
                ws2.Activate
                EndRow = ws2.Range("D2").End(xlDown).row
                ws2.Range(Cells(2, 1), Cells(EndRow, 1)).Value = "2022" 'Year
                ws2.Range(Cells(2, 2), Cells(EndRow, 2)).Value = MonthArr(MonthCol - 1) 'Month
                ws2.Range(Cells(2, 3), Cells(EndRow, 3)).Value = Item 'Categories
            
            Else
                startRow = ws2.Range("D2").End(xlDown).row
                ws1.Range(Cells(RowIndex(i) + 1, 1), Cells(RowEndIndex(i) - 1, 1)).Copy ws2.Range("D" & startRow).Offset(1, 0) 'Sub Categories
                ws1.Range(Cells(RowIndex(i) + 1, MonthCol), Cells(RowEndIndex(i) - 1, MonthCol)).Copy ws2.Range("D" & startRow).Offset(1, 1) 'Value
                
                ws2.Activate
                EndRow = ws2.Range("D2").End(xlDown).row
                ws2.Range(Cells(startRow + 1, 1), Cells(EndRow, 1)).Value = "2022" 'Year
                ws2.Range(Cells(startRow + 1, 2), Cells(EndRow, 2)).Value = MonthArr(MonthCol - 1) 'Month
                ws2.Range(Cells(startRow + 1, 3), Cells(EndRow, 3)).Value = Item 'Categories
            End If
        i = i + 1
    Next Item
Next MonthCol

''rowCount = ws2.Range("D2").End(xlDown).row
'ws2.Range("A2:A" & rowCount).Value = "2022"
'ws2.Range("B2:B" & rowCount).Value = "January"

End Sub

Sub RetrieveAllData()

Dim ws1, ws2 As Worksheet
Dim CatArr As Variant
Dim SubCatArr As Variant
Dim MonthArr As Variant
Dim YearArr As Variant
Dim CatRowIndex() As Variant
Dim CatRowEndIndex() As Variant
Dim MonthColIndex As Integer
Dim RowCountInBetween As Integer
Dim RowIndex As Integer
Dim DataArray() As Variant
Dim Category As Variant
Dim Month As Variant
Dim Year As Variant
Dim i, j, x As Integer
Dim FindLastRow As Integer
Dim SheetName As String

ReDim CatRowIndex(3)
ReDim CatRowEndIndex(3)

Application.ScreenUpdating = False
Set ws2 = Worksheets("Database")
CatArr = Array("Monthly Income", "Monthly Subscription", "Monthly Expenditure")
MonthArr = Array("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
YearArr = Array("2020", "2021", "2022", "2023")

For Each Year In YearArr
    SheetName = "Living Expenses " & Year
    Set ws1 = Worksheets(SheetName)
    For Each Month In MonthArr

        ws1.Activate
        MonthColIndex = Application.IfError(Application.Match(Month, ActiveSheet.Range("A1:M1"), 0), 0)
        i = 1
        If MonthColIndex <> 0 Then
        
            For Each Category In CatArr
                ws1.Activate
                CatRowIndex(i) = Application.Match(Category, ActiveSheet.Range("A1:A100"), 0)
                CatRowEndIndex(i) = ActiveSheet.Range("A" & CatRowIndex(i)).End(xlDown).row
                RowCountInBetween = CatRowEndIndex(i) - CatRowIndex(i) - 1
                
                ReDim DataArray(RowCountInBetween, 2)
                
                RowIndex = 1
                For j = CatRowIndex(i) + 1 To CatRowEndIndex(i) - 1
                    DataArray(RowIndex, 1) = ActiveSheet.Cells(j, 1).Value
                    DataArray(RowIndex, 2) = ActiveSheet.Cells(j, MonthColIndex).Value
                    RowIndex = RowIndex + 1
                Next j
                
                ws2.Activate
                FindLastRow = ActiveSheet.Cells(10000, 1).End(xlUp).row
                For x = LBound(DataArray, 1) To UBound(DataArray, 1)
                    ActiveSheet.Cells(FindLastRow + x, 1) = Year
                    ActiveSheet.Cells(FindLastRow + x, 2) = Month
                    ActiveSheet.Cells(FindLastRow + x, 3) = Category
                    ActiveSheet.Cells(FindLastRow + x, 4) = DataArray(x, 1) 'Sub-Category
                    ActiveSheet.Cells(FindLastRow + x, 5) = DataArray(x, 2) 'Value
                Next x
                i = i + 1
            Next Category
        End If
    Next Month
Next Year
Application.ScreenUpdating = True
End Sub

Sub AddNewLivingExpenseData()

Dim ws1, ws2 As Worksheet
Dim CatArr As Variant
Dim SubCatArr As Variant
Dim MonthArr As Variant
Dim YearArr As Variant
Dim CatRowIndex() As Variant
Dim CatRowEndIndex() As Variant
Dim MonthColIndex As Integer
Dim RowCountInBetween As Integer
Dim RowIndex As Integer
Dim DataArray() As Variant
Dim Category As Variant
Dim Month As Variant
Dim Year As Variant
Dim i, j, x As Integer
Dim FindLastRow As Integer
Dim SheetName As String

ReDim CatRowIndex(3)
ReDim CatRowEndIndex(3)

Application.ScreenUpdating = False
Set ws2 = Worksheets("Database")
CatArr = Array("Monthly Income", "Monthly Subscription", "Monthly Expenditure")
MonthArr = Array(Month1, Month2, Month3, Month4, Month5, Month6, Month7, Month8, Month9, Month10, Month11, Month12)
YearArr = Array("2020", "2021", "2022", "2023")

For Each Year In YearArr
    SheetName = "Living Expenses " & Year
    Set ws1 = Worksheets(SheetName)
    For Each Month In MonthArr

        ws1.Activate
        MonthColIndex = Application.IfError(Application.Match(Month, ActiveSheet.Range("A1:M1"), 0), 0)
        i = 1
        If MonthColIndex <> 0 Then
        
            For Each Category In CatArr
                ws1.Activate
                CatRowIndex(i) = Application.Match(Category, ActiveSheet.Range("A1:A100"), 0)
                CatRowEndIndex(i) = ActiveSheet.Range("A" & CatRowIndex(i)).End(xlDown).row
                RowCountInBetween = CatRowEndIndex(i) - CatRowIndex(i) - 1
                
                ReDim DataArray(RowCountInBetween, 2)
                
                RowIndex = 1
                For j = CatRowIndex(i) + 1 To CatRowEndIndex(i) - 1
                    DataArray(RowIndex, 1) = ActiveSheet.Cells(j, 1).Value
                    DataArray(RowIndex, 2) = ActiveSheet.Cells(j, MonthColIndex).Value
                    RowIndex = RowIndex + 1
                Next j
                
                ws2.Activate
                FindLastRow = ActiveSheet.Cells(10000, 1).End(xlUp).row
                For x = LBound(DataArray, 1) To UBound(DataArray, 1)
                    ActiveSheet.Cells(FindLastRow + x, 1) = Year
                    ActiveSheet.Cells(FindLastRow + x, 2) = Month
                    ActiveSheet.Cells(FindLastRow + x, 3) = Category
                    ActiveSheet.Cells(FindLastRow + x, 4) = DataArray(x, 1) 'Sub-Category
                    ActiveSheet.Cells(FindLastRow + x, 5) = DataArray(x, 2) 'Value
                Next x
                i = i + 1
            Next Category
        End If
    Next Month
Next Year
Application.ScreenUpdating = True
End Sub
Sub CallLivingExpenseForm()
    
    LivingExpenseForm.Height = 182
    LivingExpenseForm.Width = 180
    LivingExpenseForm.Show
    
End Sub

Sub CalculateRunTime_Minutes()
'PURPOSE: Determine how many minutes it took for code to completely run
'SOURCE: www.TheSpreadsheetGuru.com/the-code-vault

Dim StartTime As Double
Dim MinutesElapsed As String

'Remember time when macro starts
  StartTime = Timer

'*****************************
ImportData
'*****************************

'Determine how many seconds code took to run
  MinutesElapsed = Format((Timer - StartTime) / 86400, "hh:mm:ss")

'Notify user in seconds
  Debug.Print "This code ran successfully in " & MinutesElapsed & " minutes"

'This code ran successfully in 00:05:04 minutes (Original Code)
'This code ran successfully in 00:04:40 minutes (Without Screen Updating)

End Sub
