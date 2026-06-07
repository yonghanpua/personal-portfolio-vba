VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} PurchaseStock 
   Caption         =   "Purchase Details"
   ClientHeight    =   5033
   ClientLeft      =   3297
   ClientTop       =   14679
   ClientWidth     =   4893
   OleObjectBlob   =   "PurchaseStock.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "PurchaseStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Company_Change()
    Dim SelectedName As String
    Dim i As Integer
    Dim AmtToAdd As Double
    
    ' Get the selected name
    SelectedName = PurchaseStock.Company.Value
    
    ' Look for the selected name in the stored array
    For i = LBound(CompanyNames) To UBound(CompanyNames)
        If CompanyNames(i) = SelectedName Then
            AmtToAdd = CompanyAmounts(i)
            Exit For
        End If
    Next i
    
    PurchaseStock.AmtToAdd.Value = AmtToAdd
    
End Sub

Private Sub Reset_Click()
    Unload PurchaseStock
    CallUserForm
End Sub

Private Sub Save_Click()

    Dim count As Integer
    Dim col As Variant
    Dim curr As String
    Dim PurPrice As Double
    Dim PurUnits As Double
    Dim PurAmtToAdd As Double
    Dim TotalPurPrice As Double
    
    count = ActiveSheet.Cells(Rows.count, 1).End(xlUp).row
    col = Array("C", "F", "H", "I", "J")
    PurPrice = PurchaseStock.PurchasePrice
    PurUnits = PurchaseStock.Units
    TotalPurPrice = PurPrice * PurUnits
    
    PurAmtToAdd = PurchaseStock.AmtToAdd
    
    ' --- Validate ---
    If PurchaseStock.PurchasePrice.Value = "" Or PurchaseStock.Units.Value = "" Or PurchaseStock.Day.Value = "" Or PurchaseStock.Month.Value = "" Or PurchaseStock.Year.Value = "" Then

        MsgBox ("Please fill up all the field")
    
    ElseIf (PurchasePrice * Units) > PurAmtToAdd Then
        
        MsgBox ("The Total Purchase Price is more than the Allocated Amount")
     
    Else
    
        ActiveSheet.Range("A" & count + 1) = ActiveSheet.Range("A1").End(xlDown).Value + 1
        ActiveSheet.Range("B" & count + 1).Value = PurchaseStock.Company.Value
        ActiveSheet.Range("D" & count + 1).Value = PurchaseStock.PurchasePrice.Value
        ActiveSheet.Range("G" & count + 1).Value = PurchaseStock.Units.Value
        ActiveSheet.Range("K" & count + 1).Value = PurchaseStock.Platform.Value
        ActiveSheet.Range("L" & count + 1).Value = PurchaseStock.Month.Value & "-" & PurchaseStock.Day.Value & "-" & PurchaseStock.Year.Value

        ActiveSheet.Range("E10000").End(xlUp).Offset(1, 0).Select
        If USD Then
            curr = "USD"
        ElseIf HKD Then
            curr = "HKD"
        Else
            curr = "SGD"
        End If
        ActiveSheet.Range("E" & count + 1).Value = curr

        For Each c In col
            ActiveSheet.Range(c & count).Select
            Selection.AutoFill Destination:=Range(c & count & ":" & c & count + 1), Type:=xlFillDefault
        Next
    
    Dim SelectedName As String
    Dim strRow As Integer
    Dim rowCount As Integer
    
    ' Get the selected Name
    SelectedName = PurchaseStock.Company.Value
    rowCount = GetLastRow(Worksheets("Overview (USD)"), "B", 2)
    strRow = FindRowByString(SelectedName, Range("B2:B" & rowCount), Worksheets("Overview (USD)"))
    Worksheets("Overview (USD)").Range("AB" & strRow).Value = PurAmtToAdd - TotalPurPrice

    Unload PurchaseStock
    CallPurchaseStockForm
    End If
End Sub

