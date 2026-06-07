VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} StockTradingForm 
   Caption         =   "Trading Form"
   ClientHeight    =   10472
   ClientLeft      =   1253
   ClientTop       =   5376
   ClientWidth     =   5530
   OleObjectBlob   =   "StockTradingForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "StockTradingForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Risk As Double
Public RiskPerc As Double
Public RiskRatio1, RiskRatio2, RiskRatio3 As Double
Public NumOfSharesVal As Double
Public AccountRiskPercVal As Double
Public CapitalUsedVal As Double
Public EntryPriceVal As Double
Public AccountRiskVal As Double
Public PTPerc1Val, PTPerc2Val, PTPerc3Val As Double
Public IntersectionVal As Double
Public ATRVal As Double
Public StopLossVal As Double





Private Sub AccountRiskPerc_Change()
    AccountRiskPerc.BackStyle = IIf(Len(AccountRiskPerc.Text) = 0, fmBackStyleTransparent, fmBackStyleOpaque)
End Sub

Private Sub cmdProfitTarget_Click()

    PTPerc1Val = StockTradingForm.PTPerc1.Value
    PTPerc2Val = StockTradingForm.PTPerc2.Value
    StockTradingForm.PTPerc3.Value = 100 - PTPerc1Val - PTPerc2Val
    PTPerc3Val = StockTradingForm.PTPerc3.Value
    
    RiskRatio1 = StockTradingForm.RR1.Value
    RiskRatio2 = StockTradingForm.RR2.Value
    RiskRatio3 = StockTradingForm.RR3.Value
    
    If LongPos = True Then
        
        StockTradingForm.PT1.Value = EntryPriceVal + (Risk * RiskRatio1)
        StockTradingForm.PT2.Value = EntryPriceVal + (Risk * RiskRatio2)
        StockTradingForm.PT3.Value = EntryPriceVal + (Risk * RiskRatio3)
        StockTradingForm.PTShare1.Value = PTPerc1Val / 100 * NumOfSharesVal
        StockTradingForm.PTShare2.Value = PTPerc2Val / 100 * NumOfSharesVal
        StockTradingForm.PTShare3.Value = PTPerc3Val / 100 * NumOfSharesVal
        
    Else
    
        StockTradingForm.PT1.Value = EntryPriceVal - (Risk * RiskRatio1)
        StockTradingForm.PT2.Value = EntryPriceVal - (Risk * RiskRatio2)
        StockTradingForm.PT3.Value = EntryPriceVal - (Risk * RiskRatio3)
    
    End If
    
End Sub

Private Sub cmdStopLoss_Click()
    
    IntersectionVal = StockTradingForm.Intersection.Value
    ATRVal = StockTradingForm.ATR.Value
    
    If LongPos = True Then
    
        StockTradingForm.StopLoss.Value = IntersectionVal - ATRVal
    
    Else
        
        StockTradingForm.StopLoss.Value = IntersectionVal + ATRVal
        
    End If
    
    StopLossVal = StockTradingForm.StopLoss.Value
    
End Sub



Private Sub cmdRisk_Click()
    
    cmdStopLoss_Click
    
    ' Define all the Variables
    EntryPriceVal = StockTradingForm.EntryPrice.Value
    Capital = StockTradingForm.Capital.Value
    AccountRiskPercVal = StockTradingForm.AccountRiskPerc.Value / 100
    AccountRisk = Capital * AccountRiskPercVal
    
    If LongPos = True Then
        Risk = EntryPriceVal - StopLossVal
    Else
        Risk = StopLossVal - EntryPriceVal
    End If
    
    NumOfSharesVal = Round(AccountRisk / Risk, 0)
    CapitalUsedVal = EntryPriceVal * NumOfSharesVal
    RiskPerc = Risk / EntryPriceVal
    TradeRiskPerc = Round(Risk / EntryPriceVal * 100, 2)
    
    
    If LongPos = True Then
        
        StockTradingForm.TradeRisk.Value = Risk
        StockTradingForm.TradeRiskPerc.Value = TradeRiskPerc
        StockTradingForm.AccountRisk.Value = AccountRisk
        StockTradingForm.NumOfShares.Value = NumOfSharesVal
        StockTradingForm.CapitalUsed.Value = CapitalUsedVal
    
    Else
        
        StockTradingForm.TradeRisk.Value = Risk
        StockTradingForm.TradeRiskPerc.Value = TradeRiskPerc
        StockTradingForm.AccountRisk.Value = AccountRisk
        StockTradingForm.NumOfShares.Value = NumOfSharesVal
        StockTradingForm.CapitalUsed.Value = CapitalUsedVal
    
    End If
    
End Sub


Private Sub CommandButton1_Click()
    
    If StockTradingForm.Quality = "3 Combos" Then
    
        StockTradingForm.AccountRiskPerc.Value = 1
        
    ElseIf StockTradingForm.Quality = "4 Combos" Then
    
        StockTradingForm.AccountRiskPerc.Value = 1.5
        
    ElseIf StockTradingForm.Quality = "Triangle" Then
    
        StockTradingForm.AccountRiskPerc.Value = 2.5
        
    End If
    
End Sub



Private Sub Reset_Click()
    
    StockTradingForm.Capital.Value = ""
    StockTradingForm.EntryPrice.Value = ""
    StockTradingForm.StopLoss.Value = ""
    StockTradingForm.ProfitTarget.Value = ""
    StockTradingForm.Position.Value = ""
    StockTradingForm.RiskPerTrade.Value = ""
    StockTradingForm.NumOfShares.Value = ""
    
End Sub


Private Sub Save_Click()
    
    Dim rowCount As Integer
    Dim MyDate As Date
    Dim MyCurrency As String
    Dim HeaderArray As Variant
    Dim colIndex As Integer
    Dim Position As String
    
    If StockTradingForm.ticker.Value = "" Or StockTradingForm.Capital.Value = "" Or StockTradingForm.EntryPrice.Value = "" Or StockTradingForm.StopLoss.Value = "" Then
        
        MsgBox ("Please fill up the missing fields")
    
    Else
        
        If USD Then
        
            MyCurrency = "USD"
        
        ElseIf HKD Then
            
            MyCurrency = "HKD"
        
        ElseIf SGD Then
            
            MyCurrency = "SGD"
        
        End If
        
        If LongPos Then
            
            Position = "Long"
        
        Else
            Position = "Short"
            
        End If
        
        Worksheets("Stock Trading Entry").Activate
        rowCount = GetRowCount("A") 'Edited this to get rowcount
        MyDate = StockTradingForm.Day.Value & "-" & StockTradingForm.Month.Value & "-" & StockTradingForm.Year.Value
        
        HeaderArray = Array("ID", "Ticker", "Date", "Time", "Capital", "Position", "Intersection", "ATR", _
        "Stop Loss", "Entry Price", "Account Risk (%)", "Account Risk ($)", "Trade Risk (%)", "Trade Risk ($)", "No. of Shares", "Capital Used")
        
        colIndex = 1
        For Each Header In HeaderArray
            ActiveSheet.Cells(1, colIndex) = Header
            colIndex = colIndex + 1
        Next Header
        
        ActiveSheet.Cells(rowCount + 1, 1).Value = rowCount 'ID
        ActiveSheet.Cells(rowCount + 1, 2).Value = StockTradingForm.ticker.Value 'Ticker
        ActiveSheet.Cells(rowCount + 1, 3).Value = MyDate 'Date
        ActiveSheet.Cells(rowCount + 1, 4).Value = StockTradingForm.Time.Value 'Time
        ActiveSheet.Cells(rowCount + 1, 5).Value = StockTradingForm.Capital.Value 'Capital
        ActiveSheet.Cells(rowCount + 1, 6).Value = Position 'Position
        ActiveSheet.Cells(rowCount + 1, 7).Value = IntersectionVal 'Intersection
        ActiveSheet.Cells(rowCount + 1, 8).Value = ATRVal 'ATR
        ActiveSheet.Cells(rowCount + 1, 9).Value = StopLossVal 'Stop Loss
        ActiveSheet.Cells(rowCount + 1, 10).Value = EntryPriceVal 'Entry Price
        ActiveSheet.Cells(rowCount + 1, 11).Value = AccountRiskPercVal 'Account Risk (%)
        ActiveSheet.Cells(rowCount + 1, 12).Value = StockTradingForm.AccountRisk.Value 'Account Risk ($)
        ActiveSheet.Cells(rowCount + 1, 13).Value = TradeRiskPerc 'Trade Risk (%)
        ActiveSheet.Cells(rowCount + 1, 14).Value = TradeRisk 'Trade Risk ($)
        ActiveSheet.Cells(rowCount + 1, 15).Value = NumOfSharesVal 'No. Of Shares
        ActiveSheet.Cells(rowCount + 1, 16).Value = CapitalUsedVal 'Capital Used
        ActiveSheet.Range(Cells(rowCount + 1, 17), Cells(rowCount + 1, 20)).FillDown 'Added this to fill down the formula
        
        
        Worksheets("Stock Trading Profit Target").Activate
        rowCount = GetRowCount("A") 'Edit this to get rowcount
        ActiveSheet.Cells(rowCount + 1, 1).Value = rowCount 'ID
        ActiveSheet.Cells(rowCount + 1, 2).Value = StockTradingForm.ticker.Value 'Ticker
        ActiveSheet.Cells(rowCount + 1, 3).Value = MyDate 'Date
        ActiveSheet.Cells(rowCount + 1, 4).Value = Position
        ActiveSheet.Cells(rowCount + 1, 5).Value = PTPerc1Val
        ActiveSheet.Cells(rowCount + 1, 6).Value = RiskRatio1
        ActiveSheet.Cells(rowCount + 1, 7).Value = StockTradingForm.PT1.Value
        ActiveSheet.Cells(rowCount + 1, 8).Value = StockTradingForm.PTShare1.Value
        ActiveSheet.Cells(rowCount + 1, 9).Value = PTPerc2Val
        ActiveSheet.Cells(rowCount + 1, 10).Value = RiskRatio2
        ActiveSheet.Cells(rowCount + 1, 11).Value = StockTradingForm.PT2.Value
        ActiveSheet.Cells(rowCount + 1, 12).Value = StockTradingForm.PTShare2.Value
        ActiveSheet.Cells(rowCount + 1, 13).Value = PTPerc3Val
        ActiveSheet.Cells(rowCount + 1, 14).Value = RiskRatio3
        ActiveSheet.Cells(rowCount + 1, 15).Value = StockTradingForm.PT3.Value
        ActiveSheet.Cells(rowCount + 1, 16).Value = StockTradingForm.PTShare3.Value
        ActiveSheet.Cells(rowCount + 1, 17).Value.FillDown 'Added this to fill down the formula

    End If
    
End Sub

