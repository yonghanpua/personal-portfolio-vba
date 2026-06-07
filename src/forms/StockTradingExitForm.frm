VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} StockTradingExitForm 
   Caption         =   "Trading Form"
   ClientHeight    =   8211.001
   ClientLeft      =   1295
   ClientTop       =   5579
   ClientWidth     =   5614
   OleObjectBlob   =   "StockTradingExitForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "StockTradingExitForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CommandButton1_Click()
        
    ' Get the selected ID from ComboBox
    searchId = Me.ID.Value
    
    ' Find the ID in the ID Column
    Set foundcell = shStockTradingEntry.Range("A:A").Find(what:=searchId, LookIn:=xlValues, lookat:=xlWhole)
    
    ' If ID is found, display the row details
    If Not foundcell Is Nothing Then
        Me.ticker.Value = foundcell.Offset(0, 1).Value
        Me.EntryPrice.Value = foundcell.Offset(0, 9).Value
        Me.StopLoss.Value = foundcell.Offset(0, 8).Value
        Me.AccRisk.Value = foundcell.Offset(0, 11).Value
        Me.Position.Value = foundcell.Offset(0, 5).Value
        Me.SharesRemaining.Value = foundcell.Offset(0, 16).Value
    Else
        MsgBox ("ID not found.")
    End If
'    StockTradingExitForm.Ticker =
        
End Sub

Private Sub CommandButton2_Click()

End Sub

Private Sub CommandButton3_Click()
    
    If Me.Position.Value = "Long" Then
        Me.PnL.Value = (Me.ExitPrice.Value - Me.EntryPrice.Value) * Me.NumOfShares.Value
    Else
        Me.PnL.Value = (Me.EntryPrice.Value - Me.ExitPrice.Value) * Me.NumOfShares.Value
    End If
    
    Me.RR.Value = Me.PnL.Value / Me.AccRisk.Value
    
End Sub



Private Sub Save_Click()

    Dim lastRow As Integer
    Dim CombinedDate As Date
    Worksheets("Stock Trading Exit").Activate
    
    CombinedDate = DateSerial(Me.Year.Value, Me.Month.Value, Me.Day.Value)
    
    lastRow = GetRowCount("A")
    ActiveSheet.Cells(lastRow + 1, 1) = Me.ID.Value
    ActiveSheet.Cells(lastRow + 1, 2) = Me.ticker.Value
    ActiveSheet.Cells(lastRow + 1, 3) = CombinedDate
    ActiveSheet.Cells(lastRow + 1, 4) = Me.Time.Value
    ActiveSheet.Cells(lastRow + 1, 5) = Me.Position.Value
    ActiveSheet.Cells(lastRow + 1, 6) = Me.StopLoss.Value
    ActiveSheet.Cells(lastRow + 1, 7) = Me.EntryPrice.Value
    ActiveSheet.Cells(lastRow + 1, 8) = Me.ExitPrice.Value
    ActiveSheet.Cells(lastRow + 1, 9) = Me.AccRisk.Value
    ActiveSheet.Cells(lastRow + 1, 10) = Me.NumOfShares.Value
    ActiveSheet.Cells(lastRow + 1, 11) = Me.PnL.Value
    ActiveSheet.Cells(lastRow + 1, 12) = Me.RR.Value
    
    
    
End Sub

Function GetColumnRowCount(ws As Worksheet, col As String) As Long
    
    Dim lastRow As Long
    
    ' Set the worksheet
    Set ws = ThisWorkbook.Sheets(ws)
    
    ' Get the last non-empty row in the specified column
    lastRow = ws.Cells(ws.Rows.count, col).End(xlUp).row
    
    MsgBox (lastRow)
    ' Return the row count
    GetColumnRowCount = lastRow
    
End Function
