Attribute VB_Name = "Module2"
'==========================================================
' Excel Form Feeder - Clear Fields Module
' Resets all input fields for new data entry
' 
' Author: Franklin J Bryant IV / ALL LINES BUSINESS SOLUTIONS
' License: MIT
' GitHub: https://github.com/FranklinIV94/excel-form-feeder
'==========================================================

Sub ClearAllFields()
    Dim wsData As Worksheet
    Set wsData = ThisWorkbook.Sheets("Data Entry")  ' Change to your master sheet

    ' Safety confirmation
    If MsgBox("This will clear ALL data on the Data Entry sheet and reset the form." & _
              vbNewLine & vbNewLine & "Are you sure?", _
              vbYesNo + vbExclamation, "Clear All Fields") = vbNo Then
        Exit Sub
    End If

    Application.ScreenUpdating = False

    ' ===========================================
    ' CUSTOMIZE: Add your input field ranges here
    ' Use .MergeArea.ClearContents for merged cells
    ' ===========================================
    
    ' Example: Clear specific cells
    wsData.Range("C4").MergeArea.ClearContents
    wsData.Range("C7").MergeArea.ClearContents
    wsData.Range("C8").MergeArea.ClearContents
    
    ' Example: Clear a range
    wsData.Range("B10:L20").ClearContents
    
    ' Example: Reset a dropdown to default
    wsData.Range("C11").Value = "Default Value"
    
    ' Example: Clear with a loop
    Dim r As Long
    For r = 10 To 20
        wsData.Range("B" & r).MergeArea.ClearContents
        wsData.Range("C" & r).MergeArea.ClearContents
    Next r

    Application.ScreenUpdating = True

    MsgBox "All fields have been cleared. Ready for new data entry.", _
           vbInformation, "Form Reset Complete"
End Sub
