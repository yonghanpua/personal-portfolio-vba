VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} SellStock 
   Caption         =   "Selling Details"
   ClientHeight    =   1.14184e5
   ClientLeft      =   3360
   ClientTop       =   14280
   ClientWidth     =   1.14499e5
   OleObjectBlob   =   "SellStock.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "SellStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Reset_Click()
    Unload SellStock
    CallUserForm
End Sub

Private Sub Save_Click()

    Dim count As Integer
    Dim Item, c As Variant
    
    count = ActiveSheet.Cells(Rows.count, 1).End(xlUp).row
    c = Array("C", "F", "H", "I", "J")
    
    If SellStock.PurchasePrice = "" Or SellStock.Units = "" Or SellStock.Day = "" Or SellStock.Month = "" Or SellStock.Year = "" Then
        
        MsgBox ("Please fill up all the field")
    
    Else
        ActiveSheet.Range("B10000").End(xlUp).Offset(1, 0).Select
        ActiveCell.Value = SellStock.Company.Value
        
        ActiveSheet.Range("D10000").End(xlUp).Offset(1, 0).Select
        ActiveCell.Value = SellStock.PurchasePrice.Value
        
        ActiveSheet.Range("E10000").End(xlUp).Offset(1, 0).Select
        If USD Then
        ActiveCell.Value = "USD"
        ElseIf HKD Then
        ActiveCell.Value = "HKD"
        Else
        ActiveCell.Value = "SGD"
        End If
        
        ActiveSheet.Range("G10000").End(xlUp).Offset(1, 0).Select
        ActiveCell.Value = SellStock.Units.Value
        
        ActiveSheet.Range("K10000").End(xlUp).Offset(1, 0).Select
        ActiveCell.Value = SellStock.Platform.Value
        
        ActiveSheet.Range("L10000").End(xlUp).Offset(1, 0).Select
        ActiveCell.Value = SellStock.Month.Value & "-" & SellStock.Day.Value & "-" & SellStock.Year.Value
        
        ActiveSheet.Range("A" & count + 1) = ActiveSheet.Range("A1").End(xlDown).Value + 1

        For Each Item In c
            ActiveSheet.Range(Item & count).Select
            Selection.AutoFill Destination:=Range(Item & count & ":" & Item & count + 1), Type:=xlFillDefault
        Next
        
    Unload SellStock
    CallSellStockForm
    End If
End Sub



