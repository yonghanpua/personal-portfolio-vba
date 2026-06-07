Attribute VB_Name = "CreatePowerPointforCurrentMonth"
Dim PPApp As Object
Dim PPPresentation As Object
Dim PPSlide As Object

Dim CurrentYear As Integer
Dim CurrentMonth As Integer
Dim CurrentDay As Integer
Dim CurrentDate As Date
Dim FullMonth As String


Dim x As Integer
Dim CM As Double

Sub CreatePowerPointSlide()

CM = 28.346

CurrentDate = Now()
CurrentYear = Year(CurrentDate)
CurrentMonth = Month(CurrentDate)
CurrentDay = Day(CurrentDate)
FullMonth = Application.WorksheetFunction.Text(CurrentDate, "mmmm")
    

PowerPointSlide
Slide2
Slide3
Slide4
Slide5

'Destroy object variables (in reverse order)
Set PPSlide = Nothing
Set PPPresentation = Nothing
Set PPApp = Nothing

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
    
    CurrentMonth = Month(Now())
    
    'Using the index number of the shape
    PPSlide.Shapes(1).TextFrame.TextRange.Text = "Portfolio Tracker 2021"
'    PPSlide.Shapes(1).TextFrame.TextRange.Text = Range("A1").Value
    PPSlide.Shapes(2).TextFrame.TextRange.Text = "Month of " & FullMonth & " " & CurrentYear
    
End Sub

Private Sub Test()

Dim TotalCash As Single
Dim TotalFixedDeposit As Single
Dim TotalLoan As Single
Dim TotalInvestment As Single
Dim TotalCPF As Single

TotalCash = ShOverview.Range("J7").Value
TotalFixedDeposit = ShOverview.Range("K7").Value
TotalLoan = ShOverview.Range("L7").Value
TotalInvestment = ShOverview.Range("O6").Value
TotalCPF = ShOverview.Range("X7").Value


ActiveSheet.Range("o2").Value = "Total Cash on Hand is $" & TotalCash
ActiveSheet.Range("o3").Value = "Total Fixed Deposit is $" & TotalFixedDeposit
ActiveSheet.Range("o4").Value = "Total Loan is $" & TotalLoan
ActiveSheet.Range("o5").Value = "Total Investment is $" & TotalInvestment
ActiveSheet.Range("o6").Value = "Total CPF is $" & TotalCPF



End Sub

Private Sub Slide2()

x = 2

Dim TotalCash As Single
Dim TotalFixedDeposit As Single
Dim TotalLoan As Single
Dim TotalInvestment As Single
Dim TotalCPF As Single

TotalCash = ShOverview.Range("J7").Value
TotalFixedDeposit = ShOverview.Range("K7").Value
TotalLoan = ShOverview.Range("L7").Value
TotalInvestment = ShOverview.Range("O6").Value
TotalCPF = ShOverview.Range("X7").Value

Set PPSlide = PPPresentation.slides.Add(Index:=x, Layout:=2)

PPSlide.Shapes(1).TextFrame.TextRange.Text = "Portfolio Breakdown (" & FullMonth & " " & CurrentYear & ")"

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

TotalIncome = Application.WorksheetFunction.VLookup(FullMonth, Range("B11:F22"), 3, False)
TotalFixedExpenses = Application.WorksheetFunction.VLookup(FullMonth, Range("B11:F22"), 4, False)
TotalVariableExpenses = Application.WorksheetFunction.VLookup(FullMonth, Range("B11:F22"), 5, False)

PPSlide.Shapes(1).TextFrame.TextRange.Text = "Monthly Statement (" & FullMonth & " " & CurrentYear & ")"

PPSlide.Shapes(2).TextFrame.TextRange.Text = "The Total Income is $" & TotalIncome & vbNewLine & _
                                             "The Total Fixed Expenses is $" & TotalFixedExpenses & vbNewLine & _
                                             "The Total Variable Expenses is $" & TotalVariableExpenses


End Sub

Private Sub Slide4()

x = 4

Set PPSlide = PPPresentation.slides.Add(Index:=x, Layout:=2)


PPSlide.Shapes(1).TextFrame.TextRange.Text = "Monthly Expenses Tracker 2021"

PPSlide.Shapes(2).Delete

'Paste chart as bitmap
ShOverview.ChartObjects("MonthlyExpenses2021").Chart.CopyPicture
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
Dim TotalWithdrawal As Single

ShForexTradingReport.Activate

TotalProfit = Application.WorksheetFunction.SumIfs(Range("G:G"), Range("B:B"), FullMonth, Range("A:A"), CurrentYear)

PPSlide.Shapes(1).TextFrame.TextRange.Text = "Forex Trading Statement (" & FullMonth & " " & CurrentYear & ")"

PPSlide.Shapes(2).TextFrame.TextRange.Text = "Total Profit is $" & TotalProfit

End Sub

Private Sub PPBaseCode()

'Dim PPApp As Object
'Dim PPPresentation As Object
'Dim PPSlide As Object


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
    Set PPSlide = PPPresentation.slides.Add(Index:=1, Layout:=11)
    '  Layouts:
    '  Layout:=1    Title (top), subtitle (bottom)
    '  Layout:=2    Title (top), text (bottom)
    '  Layout:=3    Title (top), text (bottom left), text (bottom right)
    '  Layout:=4    Title (top), table (bottom)
    '  Layout:=5    Title (top), text (bottom left), chart (bottom right)
    '  Layout:=6    Title (top), chart (bottom left), text (bottom right)
    '  Layout:=7    Title (top), SmartArt graphic (bottom)
    '  Layout:=8    Title (top), chart (bottom)
    '  Layout:=9    Title (top), text (bottom left), online image (bottom right)
    '  Layout:=10   Title (top), online image (bottom left), text (bottom right)
    '  Layout:=11   Title Only
    '  Layout:=11+  Custom (so, 11 would give you a blank slide)

    
    'Text
    
    'Adding text
    
    'Using the name of the shape
    'PPSlide.Shapes.Title.TextFrame.TextRange.Text = "Hello there!"
    'PPSlide.Shapes.Title.TextFrame.TextRange.Text = Range("C1").Value
    
    'Using the index number of the shape
    'PPSlide.Shapes(1).TextFrame.TextRange.Text = "Hello there!"
    'PPSlide.Shapes(1).TextFrame.TextRange.Text = Range("A1").Value
    'PPSlide.Shapes(2).TextFrame.TextRange.Text = "Presented by Alan Jarvis"
    
    'To add a new bullet point (to a text box), use vbNewLine...
    'PPSlide.Shapes(2).TextFrame.TextRange.Text = "Presented by Alan Jarvis" _
        & vbNewLine & "Who is a very handsome man!"
        
       
    'Formatting text
    
    'Individual properties
    'PPSlide.Shapes(1).TextFrame.TextRange.Font.Name = "Times"
    'PPSlide.Shapes(1).TextFrame.TextRange.Font.Color = vbBlue
    'PPSlide.Shapes(1).TextFrame.TextRange.Font.Size = 12
    'PPSlide.Shapes(1).TextFrame.TextRange.Font.Italic = True
    
    'Using With...End With
    'With PPSlide.Shapes(1)
    '    .TextFrame.TextRange.Font.Name = "Times"
    '    .TextFrame.TextRange.Font.Color = vbBlue
    '    .TextFrame.TextRange.Font.Size = 24
    '    .TextFrame.TextRange.Font.Italic = True
    'End With
   

    'Aligning text
    
    'PPSlide.Shapes(1).TextFrame.TextRange.ParagraphFormat.Alignment = msoAlignRight
    'PPSlide.Shapes(1).TextFrame.TextRange.ParagraphFormat.Alignment = msoAlignLeft
    'PPSlide.Shapes(1).TextFrame.TextRange.ParagraphFormat.Alignment = msoAlignCenter


    'Adding a text box
    
    'Add a new text box (which is a "Shape")
    '   NB. Position and sizes are in "points" (1 inch = 72 points, 1 cm = 28.346 points)
    'PPApp.ActivePresentation.Slides(1).Shapes.AddTextbox _
        (1, Left:=100, Top:=100, Width:=100, Height:=50). _
            TextFrame.TextRange.Text = "My text here"
    ' .AddTextbox(1...  1 text is the right way up
    ' .AddTextbox(2...  2 text is rotated counter-clockwise
    ' .AddTextbox(3...  3 text is rotated clockwise
   
    
    'Delete a shape
    
    'Referred to by index number
    'PPSlide.Shapes(2).Delete
    
    
    
    
    
    'To find the name of a shape/object, select it (click on it), and run this code
    'Code found at https://social.msdn.microsoft.com/Forums/office/en-US/b39f0a0b-46a4-4973-be19-4bf4d22bb288/ppt-identify-active-shape?forum=officegeneral
    'RUN FROM A REGULAR MODULE IN POWERPOINT!!!
    'Sub GetSelectedShapeInfo()
    
    'Dim shp As Shape

    'If ActiveWindow.Selection.Type = ppSelectionNone Then
    '    MsgBox "Please select objects", vbExclamation, "Make Selection"
    'Else
    '    For Each shp In ActiveWindow.Selection.ShapeRange
    '        MsgBox shp.Name
    '    Next shp
    'End If

    'End Sub
    
    
    
    
    'Images
    
    'Adding images

    'Paste a range as bitmap
    'Range("A23:B30").CopyPicture Appearance:=xlScreen, Format:=xlPicture
    'PPSlide.Shapes.Paste '(pastes dead centre by default)
    
    'Paste chart as bitmap
    'Sheets("Sheet1").ChartObjects("PieChart").Chart.CopyPicture
    'PPSlide.Shapes.Paste '(pastes dead centre by default)
    

    'Paste chart (maintains link at paste...I NEVER USE!)
    'Sheets("Sheet1").ChartObjects("PieChart").Chart.ChartArea.Copy 'Picture Appearance:=xlScreen, Format:=xlPicture
    'PPSlide.Shapes.Paste '.Select '(pastes dead centre by default)
   
    'Adding a saved image (Change destination path to suit)
    '   NB. Position and sizes are in "points" (1 inch = 72 points, 1 cm = 28.346 points)
    'PPApp.ActivePresentation.Slides(1).Shapes.AddPicture _
        "C:\Users\Alan\Pictures\Logo.jpg", _
            LinkToFile:=msoFalse, _
                SaveWithDocument:=msoTrue, _
                    Left:=100, Top:=100, Width:=100, Height:=100


    'All 2013/2016 assume image has just been added (pasted), hence reference to "Selection"
    'Re-sizing images (2013/2016)

    'Rezise (maintains aspect ratio so you don't need height AND width
    '   NB. Sizes are in "points" (1 inch = 72 points, 1 cm = 28.346 points)
    'PPApp.ActiveWindow.Selection.ShapeRange.Height = 50
    'PPApp.ActiveWindow.Selection.ShapeRange.Width = 600

    '2010 needs the image referenced by name (use sub from Social.MSDN above to get name)
    'Re-sizing images (2010)

    'Rezising in 2010 does NOT maintain aspect ratio, so you must change height AND width
    '   NB. Sizes are in "points" (1 inch = 72 points, 1 cm = 28.346 points)
    'PPSlide.Shapes("Picture 2").Height = 11.65 * CM
    'PPSlide.Shapes("Picture 2").Width = 24.2 * CM
     
     
    'Positioning Images (2013/2016)

    'Align image using mso (MicroSoft Office constant)
    'PPApp.ActiveWindow.Selection.ShapeRange.Align msoAlignLefts, True
    'PPApp.ActiveWindow.Selection.ShapeRange.Align msoAlignRights, True
    'PPApp.ActiveWindow.Selection.ShapeRange.Align msoAlignMiddles, True
    'PPApp.ActiveWindow.Selection.ShapeRange.Align msoAlignCenters, True
    'PPApp.ActiveWindow.Selection.ShapeRange.Align msoAlignTops, True
    'PPApp.ActiveWindow.Selection.ShapeRange.Align msoAlignBottoms, True
        
    'Positioning Images (2010)
    
    'mso Alignment doesn't work in 2010, so .Left and .Top
    'Need to be added (easiest in a With...End With)
    'With PPSlide.Shapes("Picture 2")
    '    .Left = 0.6 * CM
    '    .Top = 5.33 * CM
    'End With
    
    
    
    
    
    'Align image using points
    '   NB. Position pasted image in "points" (1 inch = 72 points, 1 cm = 28.346 points)
    'PPApp.ActiveWindow.Selection.ShapeRange.Left = 144
    'PPApp.ActiveWindow.Selection.ShapeRange.Top = 288
   
     
    'Destroy object variables (in reverse order)
    'Set PPSlide = Nothing
    'Set PPPresentation = Nothing
    'Set PPApp = Nothing

End Sub


