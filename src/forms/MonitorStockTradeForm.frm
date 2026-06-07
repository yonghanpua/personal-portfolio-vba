VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} MonitorStockTradeForm 
   Caption         =   "Active Trade"
   ClientHeight    =   5047
   ClientLeft      =   1407
   ClientTop       =   5614
   ClientWidth     =   7140
   OleObjectBlob   =   "MonitorStockTradeForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "MonitorStockTradeForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CloseTrade_Click()
    
    CloseActiveTrade
    
End Sub

Private Sub GoPage_Click()
    
    Worksheets("Stock Trading Record").Activate
    
End Sub


Private Sub OpenTrade_Click()

    CallStockTradingForm

End Sub

Private Sub PastTrades_Click()
    
    ShowPastStockTradeForm
    
End Sub
