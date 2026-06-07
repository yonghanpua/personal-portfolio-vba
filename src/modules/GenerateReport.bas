Attribute VB_Name = "GenerateReport"
Option Base 1

Dim MyYear As Integer
Dim MyMonth As Integer
Dim MyDay As Integer
Dim MyDate As Date
Dim FullMonth As String

Sub GenerateReport()

MyYear = Year(Now())
MyMonth = Month(Now())
MyDay = Day(Now())
MyDate = DateSerial(MyYear, MyMonth, MyDay)
FullMonth = Application.WorksheetFunction.Text(MyDate, "mmmm")

GenerateIncome
'GenerateFixedExpenses
GenerateVariableExpenses
'GenerateInvestment

End Sub


Private Sub GenerateIncome()

Dim A(5) As Variant
Dim B(5) As Variant
Dim x As Integer
Dim MyCol As Integer

Worksheets("Living Expenses " & MyYear).Activate

ActiveSheet.Range("B1").Select

FullMonth = "August"

Do While ActiveCell.Value <> FullMonth
    
    ActiveCell.Offset(0, 1).Select

Loop

MyCol = ActiveCell.Column

For x = 1 To 5

A(x) = ActiveSheet.Cells(3 + x, 1).Value
B(x) = ActiveSheet.Cells(3 + x, MyCol).Value

Next

ShReports.Activate

'For x = 1 To 5
'
'ActiveSheet.Cells(0 + x, 1).Value = A(x)
'ActiveSheet.Cells(0 + x, 2).Value = B(x)
'
'Next

ActiveSheet.Cells(1, 1).Value = "For the month of " & FullMonth & " " & MyYear & ", the Total Income is $" & B(5) & "." & vbNewLine & _
                                "The breakdown for the Income: " & vbNewLine & _
                                "1. " & A(1) & ": $" & B(1) & vbNewLine & _
                                "2. " & A(2) & ": $" & B(2) & vbNewLine & _
                                "3. " & A(3) & ": $" & B(3) & vbNewLine & _
                                "4. " & A(4) & ": $" & B(4)
                                

End Sub

Private Sub GenerateVariableExpenses()

Dim A(10) As Variant
Dim B(10) As Variant
Dim x As Integer
Dim MyCol As Integer

Worksheets("Living Expenses " & MyYear).Activate

ActiveSheet.Range("B1").Select

FullMonth = "August"

Do While ActiveCell.Value <> FullMonth
    
    ActiveCell.Offset(0, 1).Select

Loop

MyCol = ActiveCell.Column

For x = 1 To 10

A(x) = ActiveSheet.Cells(24 + x, 1).Value
B(x) = ActiveSheet.Cells(24 + x, MyCol).Value

Next

ShReports.Activate

'For x = 1 To 5
'
'ActiveSheet.Cells(0 + x, 1).Value = A(x)
'ActiveSheet.Cells(0 + x, 2).Value = B(x)
'
'Next

ActiveSheet.Cells(2, 1).Value = "For the month of " & FullMonth & " " & MyYear & ", the Total Variable Expenses is $" & B(10) & "." & vbNewLine & _
                                "The breakdown for the Income: " & vbNewLine & _
                                "1. " & A(1) & ": $" & B(1) & vbNewLine & _
                                "2. " & A(2) & ": $" & B(2) & vbNewLine & _
                                "3. " & A(3) & ": $" & B(3) & vbNewLine & _
                                "4. " & A(4) & ": $" & B(4) & vbNewLine & _
                                "5. " & A(5) & ": $" & B(5) & vbNewLine & _
                                "6. " & A(6) & ": $" & B(6) & vbNewLine & _
                                "7. " & A(7) & ": $" & B(7) & vbNewLine & _
                                "8. " & A(8) & ": $" & B(8) & vbNewLine & _
                                "9. " & A(9) & ": $" & B(9)
                            
                                

End Sub


