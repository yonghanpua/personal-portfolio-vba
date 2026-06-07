Attribute VB_Name = "ExportAllModules"
' Exports all VBA Components to a Git-friendly folder

Option Explicit

' --- Configuration (change these only) ---
Private Const EXPORT_ROOT As String = "C:\Users\yongh\Downloads\02 Tutorial\vba\"
Private Const PATH_MODULES As String = "src\modules\"
Private Const PATH_CLASSES As String = "src\classes\"
Private Const PATH_FORMS As String = "src\forms\"

' MAIN: Exports all VBA components to organized subfolders
Sub ExportAllModules()

    Dim comp As VBIDE.VBComponent
    Dim targetFolder As String
    Dim fileExt As String
    Dim exported As Integer
    Dim skipped As Integer
    
    exported = 0
    skipped = 0
    
    For Each comp In ThisWorkbook.VBProject.VBComponents
        If GetExportInfo(comp, targetFolder, fileExt) Then
            EnsureFolderExists targetFolder
            comp.Export targetFolder & comp.Name & fileExt
            exported = exported + 1
        Else
            skipped = skipped + 1
        End If
    Next comp
    
    MsgBox "Export complete!" & vbCrLf & vbCrLf & _
            "Exported: " & exported & " files" & vbCrLf & _
            "Skipped: " & skipped & " (Sheet/Workbook modules)", _
            vbInformation, "Export Complete"
    
End Sub

' HELPER:   Returns folder + extension for a given component
'           Returns false if the component should be skipped

Private Function GetExportInfo(ByVal comp As VBIDE.VBComponent, _
                                ByRef outFolder As String, _
                                ByRef outExt As String) As Boolean

    Select Case comp.Type
        Case vbext_ct_StdModule
            outFolder = EXPORT_ROOT & PATH_MODULES
            outExt = ".bas"
        Case vbext_ct_ClassModule
            outFolder = EXPORT_ROOT & PATH_CLASSES
            outExt = ".cls"
        Case vbext_ct_MSForm
            outFolder = EXPORT_ROOT & PATH_FORMS
            outExt = ".frm"
        Case Else
            GetExportInfo = False
            Exit Function
    End Select
    GetExportInfo = True
    
End Function
                               
' HELPER: Creates nested folder structure if it doesn't exist

Private Sub EnsureFolderExists(ByVal folderPath As String)

    Dim parts() As String
    Dim currentPath As String
    Dim i As Long
    
    If Right(folderPath, 1) = "\" Then
        folderPath = Left(folderPath, Len(folderPath) - 1)
    End If
    
    parts = Split(folderPath, "\")
    currentPath = parts(0)
    
    For i = 1 To UBound(parts)
        currentPath = currentPath & "\" & parts(i)
        If Dir(currentPath, vbDirectory) = "" Then MkDir currentPath
    Next i
    
End Sub
