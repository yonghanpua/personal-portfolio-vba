Attribute VB_Name = "SheetSizer"
Sub SheetSizer()
'Adds an index sheet and reports the file size of each sheet in the workbook.

Dim MyTempFile As String        'Holds the save path and file name
Dim x As Integer                        'A simple counter

'Turn off calcs and updating
Application.Calculation = xlCalculationManual
Application.ScreenUpdating = False

'Add new sheet & re-name it
Sheets.Add Before:=Worksheets(1)
ActiveSheet.Name = "My Jazzy Sheet Details"
'Add headings
Range("A1").Value = "Sheet Name"
Range("B1").Value = "Size (Bytes)"
Range("C1").Value = "Size (Kb)"
Range("D1").Value = "Size (Mb)"

On Error Resume Next
'Loop to go through each worksheet
For x = 1 To Worksheets.count

    'Copy worksheet based on its index number
    Worksheets(x).Copy
    
    'Create the file save path and name (from the sheet name)
    'Change as needed
    MyTempFile = "C:\Users\yongh\Downloads\Jazzy Details\" & ActiveSheet.Name & ".xlsx"
    
    'Save the file
    ActiveWorkbook.SaveAs MyTempFile
    ActiveWorkbook.Close savechanges:=False
    
    'Write data to the new sheet
    Sheets("My Jazzy Sheet Details").Range("A1000").End(xlUp).Offset(1, 0).Value = Worksheets(x).Name
    Sheets("My Jazzy Sheet Details").Range("B1000").End(xlUp).Offset(1, 0).Value = FileLen(MyTempFile) & " bytes"
    Sheets("My Jazzy Sheet Details").Range("C1000").End(xlUp).Offset(1, 0).Value = Round(FileLen(MyTempFile) / 1024, 1) & " Kb"
    Sheets("My Jazzy Sheet Details").Range("D1000").End(xlUp).Offset(1, 0).Value = Round(FileLen(MyTempFile) / 1048576, 1) & " Mb"
    
    'Delete the file we just created
    Kill MyTempFile
    
Next x

'Autofit
Columns("A:D").EntireColumn.AutoFit

'Turn on calcs and updating
Application.Calculation = xlCalculationAutomatic
Application.ScreenUpdating = True

End Sub

