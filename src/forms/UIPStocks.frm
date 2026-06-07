VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UIPStocks 
   Caption         =   "Add UIP Stock"
   ClientHeight    =   4620
   ClientLeft      =   5369
   ClientTop       =   22890
   ClientWidth     =   4739
   OleObjectBlob   =   "UIPStocks.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UIPStocks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Reset_Click()
    Unload UIPStocks
    CallUIPUserForm
End Sub

Private Sub Save_Click()
    
    Dim count As Integer
    Dim nonfillcol As Variant
    Dim fillcol As Variant
    Dim data As Variant
    Dim curr As String
    
    count = ActiveSheet.Cells(Rows.count, 1).End(xlUp).row + 1
    
    ' Set up data to be written
    data = Array(UIPStocks.StockName.Value, UIPStocks.StockTicker.Value, UIPStocks.StockCategory.Value, UIPStocks.StockSector.Value, UIPStocks.StockIndustry.Value, UIPStocks.StockCountry.Value)
    
    If UIPStocks.StockName = "" Or UIPStocks.StockTicker = "" Or UIPStocks.StockCategory = "" Or UIPStocks.StockSector = "" Or UIPStocks.StockIndustry = "" Or UIPStocks.StockCountry = "" Then

        MsgBox ("Please fill up all the field")

    Else
        ActiveSheet.Range("B" & count & ":G" & count).Value = data
        
        If USD Then
            curr = "USD"
        ElseIf HKD Then
            curr = "HKD"
        Else
            curr = "SGD"
        End If
        
        ' Update the currency in column O
        ActiveSheet.Range("O" & count).Value = curr
        
        ' Update the row ID in column A
        ActiveSheet.Range("A" & count).Value = count - 1
    
        ' Autofill specified columns with data
        fillcol = Array("H", "I", "J", "K", "L", "M", "N", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z", "AA", "AB", "AC", "AD", "AE", "AF", "AG", "AH", "AM")
        nonfillcol = Array("AB", "AE", "AF")
        
        Dim col As Variant
        For Each col In fillcol
            With ActiveSheet.Range(col & count - 1)
                If IsInArray(col, nonfillcol) Then
                    .Offset(1, 0).Value = 0
                Else:
                    .AutoFill Destination:=.Resize(2), Type:=xlFillDefault

                End If
            End With
        Next

    Unload UIPStocks
    
    sortUIPColumn
    
    AddMarketPrice (UIPStocks.StockTicker)
    'Call the Userform in case the User wants to add another UIP Stock
    CallUIPUserForm
    End If
End Sub







