Attribute VB_Name = "YHPortfolio"
Sub HideYHPortfolio()

Dim Item, c As Variant

Application.ScreenUpdating = False

c = Array("J3", "J4", "J5", "J6", "J7", "J10", "J11", "J14", "J15", "J16", "J17", "J18", "J19", "J21", "J22", "J23", _
"K23", _
"L3", "L4", "L5", "L6", "L7", _
"M3", "M4", "M5", "M6", "M7", _
"P3", "P4", "P5", "P6", "P7", "P8", _
"Q3", "Q4", "Q5", "Q6", "Q7", "Q8", _
"T3", "T4", "T5", "T6", "T7", "T9", "T10", "T11", _
"U3", "U4", "U5", "U6", "U7", "U9", "U10", _
"X4", "X5", "X6", "X7", "X8", "X9")

For Each Item In c
    Worksheets("Overview").Range(Item).Select
    Selection.Interior.ThemeColor = xlThemeColorLight1
Next

Worksheets("Overview").Range("A1").Select

Application.ScreenUpdating = True

End Sub

Sub UnhideYHPortfolio()

Application.ScreenUpdating = False

Dim Item, c As Variant

c = Array("J3", "J4", "J5", "J6", "J7", "J10", "J11", "J14", "J15", "J16", "J17", "J18", "J19", "J21", "J22", "J23", _
"K23", _
"L3", "L4", "L5", "L6", "L7", _
"M3", "M4", "M5", "M6", "M7", _
"P3", "P4", "P5", "P6", "P7", "P8", _
"Q3", "Q4", "Q5", "Q6", "Q7", "Q8", _
"T3", "T4", "T5", "T6", "T7", "T9", "T10", "T11", _
"U3", "U4", "U5", "U6", "U7", "U9", "U10", _
"X4", "X5", "X6", "X7", "X8", "X9")

For Each Item In c
    Worksheets("Overview").Range(Item).Select
    Selection.Interior.Pattern = xlNone
Next

Worksheets("Overview").Range("A1").Select

Application.ScreenUpdating = True

End Sub


