Attribute VB_Name = "CreatePowerPointBySearching"
Dim PPApp As Object
Dim PPPresentation As Object
Dim PPSlide As Object

Dim MyYear As Integer
Dim MyMonth As Integer
Dim MyDay As Integer
Dim MyDate As Date
Dim FullMonth As String

Dim x As Integer
Dim CM As Double

Sub CreatePowerPointSlide1()

CM = 28.346

On Error GoTo Cancelled

Line1:
    MyYear = InputBox("Searching for Year:")

If MyYear <> 2020 And MyYear <> 2021 Then
MsgBox ("Input 2020 or 2021 for Year")
GoTo Line1
End If

Line2:
    MyMonth = InputBox("Searching for Month:")

If MyMonth > 12 Then
    MsgBox ("Input Month in Serial Number Lesser than or Equal to 12")
GoTo Line2
End If

MyDay = Day(Now())
MyDate = DateSerial(MyYear, MyMonth, MyDay)
FullMonth = Application.WorksheetFunction.Text(MyDate, "mmmm")

PowerPointSlide
Slide2
Slide3
Slide4
Slide5

'Destroy object variables (in reverse order)
Set PPSlide = Nothing
Set PPPresentation = Nothing
Set PPApp = Nothing

Cancelled:

End Sub


Private Sub PowerPointSlide()

    'Create (open) PowerPoint application
    Set PPApp = CreateObject("PowerPoint.Application")

    'Add a new presentation
    Set PPPresentation = PPApp.Presentations.Add
    
    'Make PowerPoint Visible (NOT Active)
    PPApp.Visible = True

   'Slides
   
    'Add a new slide
    '  (Index refers to it's position in the presentation...1 1st, 2 second etc))
    '  (Layout refers to it's position the layout style)
    Set PPSlide = PPPresentation.slides.Add(Index:=1, Layout:=1)
    
    'Text
    
    'Adding text
    
    'Using the index number of the shape
    PPSlide.Shapes(1).TextFrame.TextRange.Text = "Portfolio Tracker " & MyYear
'    PPSlide.Shapes(1).TextFrame.TextRange.Text = Range("A1").Value
    PPSlide.Shapes(2).TextFrame.TextRange.Text = "Month of " & FullMonth & " " & MyYear
    
End Sub


Private Sub Slide2()

x = 2

Dim TotalCash As Single
Dim TotalFixedDeposit As Single
Dim TotalLoan As Single
Dim TotalInvestment As Single
Dim TotalCPF As Single

ShBankStatement.Activate

If MyYear = 2020 Then

    TotalCash = Application.WorksheetFunction.VLookup(FullMonth, Range("B2:N13"), 2, False)
    TotalFixedDeposit = Application.WorksheetFunction.VLookup(FullMonth, Range("B2:N13"), 2, False)
    TotalLoan = Application.WorksheetFunction.VLookup(FullMonth, Range("B2:N13"), 10, False)
    TotalInvestment = Application.WorksheetFunction.VLookup(FullMonth, Range("B2:N13"), 12, False)
    TotalCPF = Application.WorksheetFunction.VLookup(FullMonth, Range("B2:N13"), 9, False)

ElseIf MyYear = 2021 Then

    TotalCash = Application.WorksheetFunction.VLookup(FullMonth, Range("B14:N22"), 2, False)
    TotalFixedDeposit = Application.WorksheetFunction.VLookup(FullMonth, Range("B14:N22"), 2, False)
    TotalLoan = Application.WorksheetFunction.VLookup(FullMonth, Range("B14:N22"), 10, False)
    TotalInvestment = Application.WorksheetFunction.VLookup(FullMonth, Range("B14:N22"), 12, False)
    TotalCPF = Application.WorksheetFunction.VLookup(FullMonth, Range("B14:N22"), 9, False)

End If

Set PPSlide = PPPresentation.slides.Add(Index:=x, Layout:=2)

PPSlide.Shapes(1).TextFrame.TextRange.Text = "Portfolio Breakdown (" & FullMonth & " " & MyYear & ")"

PPSlide.Shapes(2).TextFrame.TextRange.Text = "Total Cash on Hand is $" & TotalCash & vbNewLine & _
                                             "Total Fixed Deposit is $" & TotalFixedDeposit & vbNewLine & _
                                             "Total Loan is $" & TotalLoan & vbNewLine & _
                                             "Total Investment is $" & TotalInvestment & vbNewLine & _
                                             "Total CPF is $" & TotalCPF


End Sub

Private Sub Slide3()

Dim TotalIncome As Single
Dim TotalFixedExpenses As Single
Dim TotalVariableExpenses As Single

x = 3

Set PPSlide = PPPresentation.slides.Add(Index:=x, Layout:=2)

ShBankStatement.Activate

If MyYear = 2020 Then

    TotalIncome = Application.WorksheetFunction.VLookup(FullMonth, Range("B2:N13"), 3, False)
    TotalFixedExpenses = Application.WorksheetFunction.VLookup(FullMonth, Range("B2:N13"), 4, False)
    TotalVariableExpenses = Application.WorksheetFunction.VLookup(FullMonth, Range("B2:N13"), 5, False)

ElseIf MyYear = 2021 Then

    TotalIncome = Application.WorksheetFunction.VLookup(FullMonth, Range("B14:N22"), 3, False)
    TotalFixedExpenses = Application.WorksheetFunction.VLookup(FullMonth, Range("B14:N22"), 4, False)
    TotalVariableExpenses = Application.WorksheetFunction.VLookup(FullMonth, Range("B14:N22"), 5, False)

End If

PPSlide.Shapes(1).TextFrame.TextRange.Text = "Monthly Statement (" & FullMonth & " " & MyYear & ")"

PPSlide.Shapes(2).TextFrame.TextRange.Text = "The Total Income is $" & TotalIncome & vbNewLine & _
                                             "The Total Fixed Expenses is $" & TotalFixedExpenses & vbNewLine & _
                                             "The Total Variable Expenses is $" & TotalVariableExpenses


End Sub

Private Sub Slide4()

x = 4

Set PPSlide = PPPresentation.slides.Add(Index:=x, Layout:=2)


PPSlide.Shapes(1).TextFrame.TextRange.Text = "Monthly Expenses Tracker " & MyYear

PPSlide.Shapes(2).Delete

'Paste chart as bitmap
ShOverview.ChartObjects("MonthlyExpenses" & MyYear).Chart.CopyPicture
PPSlide.Shapes.Paste '(pastes dead centre by default)

'Reshape
PPApp.ActiveWindow.Selection.ShapeRange.Height = 12.97 * CM
PPApp.ActiveWindow.Selection.ShapeRange.Width = 22.61 * CM

'Alighment
PPApp.ActiveWindow.Selection.ShapeRange.Align msoAlignCenters, True

End Sub

Private Sub Slide5()

x = 5

Set PPSlide = PPPresentation.slides.Add(Index:=x, Layout:=2)

Dim TotalProfit As Single
Dim CumulativeProfit As Single

ShForexTradingReport.Activate

' Look for VLookup Range using MyYear

    Range("A2").Select
    
    Do While ActiveCell.Value <> MyYear
    
        ActiveCell.Offset(1, 0).Select
    
    Loop
    
    A = ActiveCell.Offset(0, 1).Address
    
    Do While ActiveCell.Value = MyYear
    
        ActiveCell.Offset(1, 0).Select
        
    Loop
    
    B = ActiveCell.Offset(-1, 8).Address
    
    ActiveCell.Offset(-1, 1).Select
        
    
    Do While ActiveCell.Value <> FullMonth
    
        ActiveCell.Offset(-1, 0).Select
    
    Loop
    
    CumulativeProfit = ActiveCell.Offset(0, 6).Value

' Find Values using Vlookup
    
    TotalProfit = Application.WorksheetFunction.SumIfs(Range("G:G"), Range("B:B"), FullMonth, Range("A:A"), MyYear)
    
    PPSlide.Shapes(1).TextFrame.TextRange.Text = "Forex Trading Statement (" & FullMonth & " " & MyYear & ")"
    
    PPSlide.Shapes(2).TextFrame.TextRange.Text = "Total Profit is $" & TotalProfit & vbNewLine & _
                                                 "Total Cumulative Profit since November 2020 is $" & CumulativeProfit

End Sub

