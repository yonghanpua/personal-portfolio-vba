Attribute VB_Name = "UpdateData"
Option Base 1
Sub UpdateSheet()

TransferData
SumTotal
FindInitialValue

End Sub

Private Sub FindInitialValue()

Range("C22").GoalSeek Goal:=10367.75, ChangingCell:=Range("C10")

End Sub

Private Sub SumTotal()

'For x = 1 To 24
'ActiveSheet.Cells(1 + x, 7) = Application.WorksheetFunction.Sum(Range(Cells(1 + x, 3), Cells(1 + x, 6)))
'Next
'
'
Worksheets("Bank Statement").Range("D11").Select

Do While ActiveCell.Value <> ""
    ActiveCell.Offset(0, 4).Value = ActiveCell.Value - ActiveCell.Offset(0, 1).Value - ActiveCell.Offset(0, 2).Value - ActiveCell.Offset(0, 3).Value
    ActiveCell.Offset(1, 0).Select
Loop


End Sub

Private Sub TransferData()

Dim A(12) As Variant
Dim B(12) As Variant
Dim c(12) As Variant
Dim D(12) As Variant
Dim E(12) As Variant
Dim F(12) As Variant
Dim G(12) As Variant
Dim H(12) As Variant

Dim x As Integer

ThisWorkbook.Worksheets("Living Expenses 2020").Activate

For x = 1 To 12
A(x) = ActiveSheet.Cells(8, 1 + x).Value
B(x) = ActiveSheet.Cells(22, 1 + x).Value
c(x) = ActiveSheet.Cells(34, 1 + x).Value
D(x) = ActiveSheet.Cells(42, 1 + x).Value
Next


ThisWorkbook.Worksheets("Living Expenses 2021").Activate

For x = 1 To 12
E(x) = ActiveSheet.Cells(8, 1 + x).Value
F(x) = ActiveSheet.Cells(22, 1 + x).Value
G(x) = ActiveSheet.Cells(34, 1 + x).Value
H(x) = ActiveSheet.Cells(42, 1 + x).Value
Next

ThisWorkbook.Worksheets("Bank Statement").Activate

For x = 1 To 12
ActiveSheet.Cells(1 + x, 4).Value = A(x)
ActiveSheet.Cells(1 + x, 5).Value = B(x)
ActiveSheet.Cells(1 + x, 6).Value = c(x)
ActiveSheet.Cells(1 + x, 7).Value = D(x)
ActiveSheet.Cells(13 + x, 4).Value = E(x)
ActiveSheet.Cells(13 + x, 5).Value = F(x)
ActiveSheet.Cells(13 + x, 6).Value = G(x)
ActiveSheet.Cells(13 + x, 7).Value = H(x)
Next



End Sub
