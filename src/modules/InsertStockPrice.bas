Attribute VB_Name = "InsertStockPrice"
Option Explicit

Sub StockRetrieve()

Dim count As Integer
Dim i As Integer
Dim link, stockprice As Variant
Dim start As Integer
Dim bot As New WebDriver
Dim USXpath, CNXpath, SGXpath As Variant

USXpath = "//*[@id='quote-header-info']/div[3]/div[1]/div[1]/fin-streamer[1]"
CNXpath = "//*[@id='quote-header-info']/div[3]/div[1]/div/fin-streamer[1]"
SGXpath = "//*[@id='quote-header-info']/div[3]/div[1]/div/fin-streamer[1]"

bot.AddArgument "--headless"

Worksheets("Overview (USD)").Activate

On Error Resume Next
'Init New Chrome Instance
'    bot.start "chrome"
    bot.start "chrome"
    
    count = ActiveSheet.Cells(Rows.count, "A").End(xlUp).row
    
    i = 2
    
    OpenStatusBar
    
    Do While i <= count
        
        ActiveSheet.Range("C" & i).Select
        
        'Check condition based on stocks Remaining
        If ActiveCell.Offset(0, 7).Value <> 0 Then
            'Check condition based on stock country
            If ActiveCell.Offset(0, 4).Value = "US" Then
                'Link to Stock
                link = "https://sg.finance.yahoo.com/quote/" & ActiveCell.Value
    
                'Open Up a new Tab in Chrome (JavaScript)
                bot.ExecuteScript "window.open(arguments[0])", link
    
                'Switch to New Tab
                bot.SwitchToNextWindow
    
                'Store Stockprice in variable (same position for all stocks)
                'stockprice = bot.FindElementByXPath("//*[@id='quote-header-info']/div[3]/div[1]/div[1]/span[1]").Text
                stockprice = bot.FindElementByXPath(USXpath).Text
                
                'Write Stock price to worksheet
                ActiveCell.Offset(0, 18).Value = stockprice
        
            ElseIf ActiveCell.Offset(0, 4).Value = "China" Or ActiveCell.Offset(0, 4).Value = "Hong Kong" Then
                'Link to Stock
                link = "https://finance.yahoo.com/quote/" & ActiveCell.Value & ".HK?p=" & ActiveCell.Value & ".HK"
    
                'Open Up a new Tab in Chrome (JavaScript)
                bot.ExecuteScript "window.open(arguments[0])", link
    
                'Switch to New Tab
                bot.SwitchToNextWindow
    
                'Refresh Page
                bot.Navigate.Refresh
    
                'Store Stockprice in variable (same position for all stocks)
                'stockprice = bot.FindElementByXPath("//*[@id='quote-header-info']/div[3]/div[1]/div/span[1]").Text
                stockprice = bot.FindElementByXPath(CNXpath).Text
                
                'Write Stock price to worksheet
                ActiveCell.Offset(0, 18).Value = stockprice
            
            ElseIf ActiveCell.Offset(0, 4).Value = "Singapore" Then
                'Link to Stock
                link = "https://finance.yahoo.com/quote/" & ActiveCell.Value & ".SI?p=" & ActiveCell.Value & ".SI"
                        
                'Open Up a new Tab in Chrome (JavaScript)
                bot.ExecuteScript "window.open(arguments[0])", link
                
                'Switch to New Tab
                bot.SwitchToNextWindow
                
                'Refresh Page
                bot.Navigate.Refresh
            
                'Store Stockprice in variable (same position for all stocks)
                'stockprice = bot.FindElementByXPath("//*[@id='quote-header-info']/div[3]/div[1]/div/span[1]").Text
                stockprice = bot.FindElementByXPath(SGXpath).Text
                
                'Write Stock price to worksheet
                ActiveCell.Offset(0, 18).Value = stockprice
                
            End If
        End If
        DoEvents
        Call RunStatusBar(i, count)
        i = i + 1
        count = ActiveSheet.Cells(Rows.count, "A").End(xlUp).row
    Loop
    
Unload StatusBar

End Sub

Sub RunPythonCode()
            
    'Declare variables
    Dim objShell As Object
    Dim PythonExe, PythonScript As String
    Dim folder_path As String
    
    folder_path = "C:\Users\yongh\OneDrive\01 Personal\03 Finance\01 Personal Portfolio\20230306"
    ChDir folder_path
    
    'Create a new Shell Object
    Set objShell = VBA.CreateObject("Wscript.Shell")
    
    PythonExe = """C:\Users\yongh\AppData\Local\Programs\Python\Python311\python.exe"""
    PythonScript = """C:\Users\yongh\Downloads\01 Projects\01 Python\01 Web Scraping\Web Scraping.py"""
    
    
    objShell.Run PythonExe & PythonScript
    
    'End If

End Sub

Sub CallPythonFunction()
    

End Sub
