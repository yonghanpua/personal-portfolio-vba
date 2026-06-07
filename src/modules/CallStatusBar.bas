Attribute VB_Name = "CallStatusBar"
Sub OpenStatusBar()

With StatusBar
    .Width = 395
    .Height = 125
    .Bar.Width = 0
    .Frame.Caption = "0% Complete"
    .Show vbModeless

End With

End Sub

Sub RunStatusBar(row As Integer, total As Integer)

With StatusBar
    .Bar.Width = 348 * (row / total)
    .Frame.Caption = Round((row / total) * 100, 0) & "% Complete"
End With

End Sub

Sub CloseStatusBar()

    Unload StatusBar
    
End Sub

