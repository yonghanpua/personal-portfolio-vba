VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} PurchaseStock 
   Caption         =   "Purchase Details"
   ClientHeight    =   5033
   ClientLeft      =   3297
   ClientTop       =   14679
   ClientWidth     =   4893
   OleObjectBlob   =   "PurchaseStock.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "PurchaseStock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Company_Change()
    Dim SelectedName As String
    Dim i As Integer
    Dim AmtToAdd As Double
    
    ' Get the selected name
    SelectedName = PurchaseStock.Company.Value
    
    ' Look for the selected name in the stored array
    For i = LBound(CompanyNames) To UBound(CompanyNames)
        If CompanyNames(i) = SelectedName Then
            AmtToAdd = CompanyAmounts(i)
            Exit For
        End If
    Next i
    
    PurchaseStock.AmtToAdd.Value = AmtToAdd
    
End Sub

Private Sub Reset_Click()
    Unload PurchaseStock
    CallUserForm
End Sub

Private Sub Save_Click()

    ' --- VALIDATE ---
    If PurchaseStock.PurchasePrice.Value = "" Or PurchaseStock.Units.Value = "" Or _
        PurchaseStock.Day.Value = "" Or PurchaseStock.Month.Value = "" Or _
        PurchaseStock.Year.Value = "" Then
            MsgBox "Please fill up all the field", vbExclamation, "Missing Information"
            Exit Sub
    End If
    
    ' --- PARSE & VALIDATE NUMERIC INPUTS ---
    Dim PurPrice As Double
    Dim PurUnits As Double
    
    PurPrice = Val(PurchaseStock.PurchasePrice.Value)
    PurUnits = Val(PurchaseStock.Units.Value)
    
    If PurPrice <= 0 Or PurUnits <= 0 Then
        MsgBox "Price and Units must be greater than zero.", vbExclamation, "Invalid Input"
        Exit Sub
    End If
    
    Dim TotalPurPrice As Double
    Dim PurAmtToAdd As Double
    TotalPurPrice = PurPrice * PurUnits
    PurAmtToAdd = Val(PurchaseStock.AmtToAdd.Value)
    
    ' --- BUDGET CHECK ---
    If TotalPurPrice > PurAmtToAdd Then
        MsgBox "Total Purchase Price ($" & Format(TotalPurPrice, "#,##0.00") & ") " & _
               "exceeds Allocated Amount ($" & Format(PurAmtToAdd, "#,##0.00") & ").", _
               vbCritical, "Budget Exceeded"
               
        Exit Sub
    End If
    
    ' --- CURRENCY ---
    Dim curr As String
    If USD Then
        curr = "USD"
    ElseIf HKD Then
        curr = "HKD"
    Else
        curr = "SGD"
    End If
    
    ' --- BUILD ISO DATE (YYYY-MM-DD) ---
    Dim constructedDate As String
    constructedDate = PurchaseStock.Year.Value & "-" & _
                        Format(CInt(PurchaseStock.Month.Value), "00") & "-" & _
                        Format(CInt(PurchaseStock.Day.Value), "00")
                        
    ' Optional: validate date is actually real (e.g. not Feb 31)
    If Not IsDate(constructedDate) Then
        MsgBox "The date " & constructedDate & " is not valid.", vbExclamation, "Invalid Date"
        Exit Sub
    End If
    
    ' --- CONFIRM BEFORE SAVING ---
    Dim confirm As Integer
    confirm = MsgBox("Confirm purchase?" & vbCrLf & vbCrLf & _
                        "Stock: " & PurchaseStock.Company.Value & vbCrLf & _
                        "Units: " & PurUnits & vbCrLf & _
                        "Price: " & curr & " " & Format(PurPrice, "#,##0.00") & vbCrLf & _
                        "Total: " & curr & " " & Format(TotalPurPrice, "#,##0.00") & vbCrLf & _
                        "Date: " & constructedDate, _
                        vbQuestion + vbYesNo, "Confirm Transaction")
    If confirm = vbNo Then Exit Sub
    
    ' --- CALL InsertTransaction ---
    Dim success As Boolean
    success = InsertTransaction("buy", _
                                PurchaseStock.Company.Value, _
                                constructedDate, _
                                PurUnits, _
                                PurPrice, _
                                curr, _
                                PurchaseStock.Platform.Value)
    success = True
    ' --- ON SUCCESS: UPDATE EXCEL SHEET ---
    If success Then
        
        ' --- Write new row to Purchase (USD) first ---
        Dim wsPurchase As Worksheet
        Dim newRow As Long
        Dim writeSuccess As Boolean
        Dim c As Variant
        
        Set wsPurchase = Worksheets("Purchases (USD)")
        newRow = wsPurchase.Range("B" & wsPurchase.Rows.count).End(xlUp).row + 1 ' next empty row
        writeSuccess = False
        
        On Error GoTo WriteError
            ' Auto-increment ID from last value in column A
            Dim lastID As Long
            lastID = wsPurchase.Range("A" & wsPurchase.Rows.count).End(xlUp).Value
            wsPurchase.Range("A" & newRow).Value = lastID + 1
            
            ' Write form values
            wsPurchase.Range("B" & newRow).Value = PurchaseStock.Company.Value
            wsPurchase.Range("D" & newRow).Value = PurPrice
            wsPurchase.Range("E" & newRow).Value = curr
            wsPurchase.Range("G" & newRow).Value = PurUnits
            wsPurchase.Range("K" & newRow).Value = PurchaseStock.Platform.Value
            wsPurchase.Range("L" & newRow).Value = constructedDate ' ISO date YYYY-MM-DD
            
            ' Autofill formula columns from the row above
            Dim autoFillCols As Variant
            autoFillCols = Array("C", "F", "H", "I", "J", "M", "N", "O", "P")
            For Each c In autoFillCols
                If wsPurchase.Range(c & newRow - 1).Value <> "" Then
                    wsPurchase.Range(c & (newRow - 1)).AutoFill _
                        Destination:=wsPurchase.Range(c & (newRow - 1) & ":" & c & newRow), _
                        Type:=xlFillDefault
                End If
            Next c
            writeSuccess = True
            
        On Error GoTo 0
        
        ' --- ONLY update Overview (USD) if Purchase write succeeded - remaining budget ---
        If writeSuccess Then
            Dim wsOverview As Worksheet
            Dim rowCount As Integer
            Dim strRow As Integer
            
            Set wsOverview = Worksheets("Overview (USD)")
            rowCount = GetLastRow(wsOverview, "B", 2)
            strRow = FindRowByString(PurchaseStock.Company.Value, _
                                        wsOverview.Range("B2:B" & rowCount), wsOverview)
            
            If strRow > 0 Then
                wsOverview.Range("AB" & strRow).Value = PurAmtToAdd - TotalPurPrice
            Else
                MsgBox "Warning: '" & PurchaseStock.Company.Value & _
                        "' not found in Overview (USD).", vbExclamation, "Row Not Found"
            End If
            
    
            
            MsgBox "Transaction recorded successfully!", vbInformation, "Success"
    
            'Refresh form
            Unload PurchaseStock
            CallPurchaseStockForm
        End If
        Exit Sub
WriteError:
    ' Purchase (USD) write failed - roll back the partial row if any cells were ritten
    On Error Resume Next
    wsPurchase.Rows(newRow).ClearContents ' remove incomplete row
    On Error GoTo 0
    
    MsgBox "Failed to write to Purchase (USD)." & vbCrLf & _
            "Overview was NOT updated." & vbCrLf & _
            "Error:" & Err.Description, vbCritical, "Write Failed"
End If
End Sub

