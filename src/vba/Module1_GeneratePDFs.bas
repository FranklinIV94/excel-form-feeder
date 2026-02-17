Attribute VB_Name = "Module1"
'==========================================================
' Excel Form Feeder - PDF Generation Module
' Generates individual PDFs for each document tab
' 
' Author: Franklin J Bryant IV / ALL LINES BUSINESS SOLUTIONS
' License: MIT
' GitHub: https://github.com/FranklinIV94/excel-form-feeder
'==========================================================

Sub GenerateAllPDFs()
    Dim wb As Workbook
    Dim wsAccount As Worksheet
    Dim clientName As String
    Dim outputBase As String
    Dim outputFolder As String
    Dim todayStr As String
    Dim failedTabs As String
    Dim i As Long
    Dim pdfPath As String
    Dim successCount As Long
    
    Set wb = ThisWorkbook
    Set wsAccount = wb.Sheets("Data Entry")  ' Change to your master data sheet name
    
    ' Pull Client/Account Name from your designated cell
    clientName = Trim(wsAccount.Range("C7").Value)
    
    If clientName = "" Then
        MsgBox "Please enter the Account Name on the Data Entry sheet.", _
               vbExclamation, "Missing Account Name"
        Exit Sub
    End If
    
    clientName = CleanFileName(clientName)
    todayStr = Format(Date, "YYYY-MM-DD")
    successCount = 0
    failedTabs = ""
    
    ' === CONFIGURE YOUR OUTPUT FOLDER ===
    outputBase = "C:\Generated Documents\"
    ' ====================================
    
    ' Create Base Folder if needed
    On Error Resume Next
    If Dir(outputBase, vbDirectory) = "" Then
        MkDir outputBase
        If Err.Number <> 0 Then
            MsgBox "Could not create folder at " & outputBase & ". Check permissions.", vbCritical
            Exit Sub
        End If
    End If
    On Error GoTo 0
    
    ' Create Client Subfolder
    outputFolder = outputBase & clientName & " - " & todayStr & "\"
    If Dir(outputFolder, vbDirectory) = "" Then MkDir outputFolder
    
    ' === CONFIGURE YOUR TAB NAMES ===
    Dim tabs As Variant
    tabs = Array("Data Entry", "Document 1", "Document 2", "Document 3")
    ' ================================
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    For i = LBound(tabs) To UBound(tabs)
        On Error Resume Next
        pdfPath = outputFolder & clientName & " - " & tabs(i) & " - " & todayStr & ".pdf"
        
        wb.Sheets(tabs(i)).ExportAsFixedFormat _
            Type:=xlTypePDF, _
            Filename:=pdfPath, _
            Quality:=xlQualityStandard, _
            IncludeDocProperties:=True, _
            IgnorePrintAreas:=False, _
            OpenAfterPublish:=False
            
        If Err.Number = 0 Then
            successCount = successCount + 1
        Else
            failedTabs = failedTabs & vbNewLine & " - " & tabs(i) & " (Error " & Err.Number & ")"
            Err.Clear
        End If
        On Error GoTo 0
    Next i
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    ' Results Message
    If failedTabs = "" Then
        MsgBox successCount & " PDFs generated successfully!" & vbNewLine & _
               "Saved to: " & outputFolder, vbInformation, "Export Complete"
    Else
        MsgBox "Generated: " & successCount & " PDFs." & vbNewLine & _
               "Failed:" & failedTabs, vbExclamation, "Export Partial"
    End If
    
    ' Open output folder
    Shell "explorer.exe """ & outputFolder & """", vbNormalFocus
End Sub

Function CleanFileName(s As String) As String
    Dim result As String
    Dim invalid As Variant
    Dim i As Long
    result = s
    invalid = Array("/", "\", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(invalid) To UBound(invalid)
        result = Replace(result, invalid(i), "")
    Next i
    CleanFileName = Trim(result)
End Function
