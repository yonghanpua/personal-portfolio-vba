VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} SellStock 
   Caption         =   "Selling Details"
   ClientHeight    =   5215
   ClientLeft      =   3360
   ClientTop       =   14280
   ClientWidth     =   4886
   OleObjectBlob   =   "SellStock.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "SellStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Reset_Click()
    Unload SellStock
    CallUserForm
End Sub

Private Sub Save_Click()

    ' -- 1. VALIDATE ----------------------------------------------------------
    If SellStock.PurchasePrice.Value = "" Or SellStock.Units.Value = "" Or _
       SellStock.Day.Value = "" Or SellStock.Month.Value = "" Or _
       SellStock.Year.Value = "" Or SellStock.Company.Value = "" Or _
       SellStock.Platform.Value = "" Then
        MsgBox "Please fill up all fields", vbExclamation, "Missing Information"
        Exit Sub
    End If

    ' -- 2. PARSE & VALIDATE NUMERIC INPUTS -----------------------------------
    Dim SellPrice As Double
    Dim SellUnits As Double

    SellPrice = Val(SellStock.PurchasePrice.Value)
    SellUnits = Val(SellStock.Units.Value)

    If SellPrice <= 0 Or SellUnits <= 0 Then
        MsgBox "Price and Units must be greater than zero.", vbExclamation, "Invalid Input"
        Exit Sub
    End If

    ' -- 3. CURRENCY -----------------------------------------------------------
    Dim curr As String
    If USD Then
        curr = "USD"
    ElseIf HKD Then
        curr = "HKD"
    Else
        curr = "SGD"
    End If

    ' -- 4. BUILD ISO DATE (YYYY-MM-DD) ----------------------------------------
    Dim constructedDate As String
    constructedDate = SellStock.Year.Value & "-" & _
                      Format(CInt(SellStock.Month.Value), "00") & "-" & _
                      Format(CInt(SellStock.Day.Value), "00")

    If Not IsDate(constructedDate) Then
        MsgBox "The date " & constructedDate & " is not valid.", vbExclamation, "Invalid Date"
        Exit Sub
    End If

    ' -- 5. CONFIRM BEFORE SAVING ---------------------------------------------
    Dim confirm As Integer
    confirm = MsgBox("Confirm sale?" & vbCrLf & vbCrLf & _
                     "Stock:    " & SellStock.Company.Value & vbCrLf & _
                     "Units:    " & SellUnits & vbCrLf & _
                     "Price:    " & curr & " " & Format(SellPrice, "#,##0.00") & vbCrLf & _
                     "Total:    " & curr & " " & Format(SellPrice * SellUnits, "#,##0.00") & vbCrLf & _
                     "Date:     " & constructedDate, _
                     vbQuestion + vbYesNo, "Confirm Transaction")
    If confirm = vbNo Then Exit Sub

    ' -- 6. INSERT TO SQL ------------------------------------------------------
    Dim success As Boolean
    success = InsertTransaction("sell", _
                                SellStock.Company.Value, _
                                constructedDate, _
                                SellUnits, _
                                SellPrice, _
                                curr, _
                                SellStock.Platform.Value)

    ' -- 7. ON SUCCESS: WRITE TO SELL SHEET -----------------------------------
    If success Then

        Dim wsSell       As Worksheet
        Dim newRow       As Long
        Dim c            As Variant

        Set wsSell = Worksheets("Sell (USD)")           ' ? update to your sheet name
        newRow = wsSell.Range("B" & wsSell.Rows.count).End(xlUp).row + 1

        On Error GoTo WriteError

            Dim lastID As Long
            lastID = wsSell.Range("A" & wsSell.Rows.count).End(xlUp).Value
            wsSell.Range("A" & newRow).Value = lastID + 1
            wsSell.Range("B" & newRow).Value = SellStock.Company.Value
            wsSell.Range("D" & newRow).Value = SellPrice
            wsSell.Range("E" & newRow).Value = curr
            wsSell.Range("G" & newRow).Value = SellUnits
            wsSell.Range("K" & newRow).Value = SellStock.Platform.Value
            wsSell.Range("L" & newRow).Value = constructedDate

            Dim autoFillCols As Variant
            autoFillCols = Array("C", "F", "H", "I", "J", "M", "N", "O", "P")  ' ? adjust to your formula columns
            For Each c In autoFillCols
                If wsSell.Range(c & newRow - 1).Value <> "" Then
                    wsSell.Range(c & (newRow - 1)).AutoFill _
                        Destination:=wsSell.Range(c & (newRow - 1) & ":" & c & newRow), _
                        Type:=xlFillDefault
                End If
            Next c

        On Error GoTo 0

        MsgBox "Sell transaction recorded successfully!", vbInformation, "Success"
        Unload SellStock
        CallSellStockForm

    End If

    Exit Sub

WriteError:
    On Error Resume Next
    wsSell.Rows(newRow).ClearContents      ' roll back partial row
    On Error GoTo 0
    MsgBox "Failed to write to Sell sheet." & vbCrLf & _
           "Error: " & Err.Description, vbCritical, "Write Failed"

End Sub
'Private Sub Save_Click()
'
'    Dim count As Integer
'    Dim Item, c As Variant
'
'    count = ActiveSheet.Cells(Rows.count, 1).End(xlUp).row
'    c = Array("C", "F", "H", "I", "J")
'
'    If SellStock.PurchasePrice = "" Or SellStock.Units = "" Or SellStock.Day = "" Or SellStock.Month = "" Or SellStock.Year = "" Then
'
'        MsgBox ("Please fill up all the field")
'
'    Else
'        ActiveSheet.Range("B10000").End(xlUp).Offset(1, 0).Select
'        ActiveCell.Value = SellStock.Company.Value
'
'        ActiveSheet.Range("D10000").End(xlUp).Offset(1, 0).Select
'        ActiveCell.Value = SellStock.PurchasePrice.Value
'
'        ActiveSheet.Range("E10000").End(xlUp).Offset(1, 0).Select
'        If USD Then
'        ActiveCell.Value = "USD"
'        ElseIf HKD Then
'        ActiveCell.Value = "HKD"
'        Else
'        ActiveCell.Value = "SGD"
'        End If
'
'        ActiveSheet.Range("G10000").End(xlUp).Offset(1, 0).Select
'        ActiveCell.Value = SellStock.Units.Value
'
'        ActiveSheet.Range("K10000").End(xlUp).Offset(1, 0).Select
'        ActiveCell.Value = SellStock.Platform.Value
'
'        ActiveSheet.Range("L10000").End(xlUp).Offset(1, 0).Select
'        ActiveCell.Value = SellStock.Month.Value & "-" & SellStock.Day.Value & "-" & SellStock.Year.Value
'
'        ActiveSheet.Range("A" & count + 1) = ActiveSheet.Range("A1").End(xlDown).Value + 1
'
'        For Each Item In c
'            ActiveSheet.Range(Item & count).Select
'            Selection.AutoFill Destination:=Range(Item & count & ":" & Item & count + 1), Type:=xlFillDefault
'        Next
'
'    Unload SellStock
'    CallSellStockForm
'    End If
'End Sub



