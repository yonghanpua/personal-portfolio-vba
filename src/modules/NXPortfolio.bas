Attribute VB_Name = "NXPortfolio"
Sub HideNXPortfolio()

Application.ScreenUpdating = False

Dim Item, c As Variant

c = Array("J9", "K3", "K4", "K5", "K6", "K7", "P4", "Y4", "Y5", "Y6", "Y7", "Y8", "Y9")

For Each Item In c
    Worksheets("Overview").Range(Item).Select
    Selection.Interior.ThemeColor = xlThemeColorLight1
Next

Worksheets("Overview").Range("A1").Select

Application.ScreenUpdating = True

End Sub

Sub UnhideNXPortfolio()

Application.ScreenUpdating = False

Dim Item, c As Variant

c = Array("J9", "K3", "K4", "K5", "K6", "K7", "P4", "Y4", "Y5", "Y6", "Y7", "Y8", "Y9")

For Each Item In c
    Worksheets("Overview").Range(Item).Select
    Selection.Interior.Pattern = xlNone
Next

Worksheets("Overview").Range("A1").Select

Application.ScreenUpdating = True

End Sub

