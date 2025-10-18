' --- Dashboard Creation Module ---
' This module creates a dashboard with buttons to access the forms.
' To use this module:
' 1. In the VBA Editor, go to Insert > Module.
' 2. Change the module's name to "Dashboard" in the Properties window.
' 3. Paste the code below into the module.
' 4. Run the CreateDashboard subroutine.

Sub CreateDashboard()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Dashboard")
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(Before:=ThisWorkbook.Sheets(1))
        ws.Name = "Dashboard"
    End If
    On Error GoTo 0

    ws.Cells.Clear
    ws.Range("A1").Value = "Savings and Loans Management System"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 16

    ' --- Add Buttons ---
    Call AddButton(ws, "B3", "Add/Manage Customers", "CoreFunctions.ShowCustomerForm")
    Call AddButton(ws, "B5", "Savings Transactions", "CoreFunctions.ShowSavingsForm")
    Call AddButton(ws, "B7", "Loan Management", "CoreFunctions.ShowLoanForm")

    ws.Columns("B").AutoFit

    MsgBox "Dashboard created successfully!", vbInformation
End Sub

Sub AddButton(ByVal ws As Worksheet, ByVal cellAddress As String, ByVal buttonText As String, ByVal macroName As String)
    Dim btn As Object
    Set btn = ws.Buttons.Add(ws.Range(cellAddress).Left, ws.Range(cellAddress).Top, ws.Range(cellAddress).Width, ws.Range(cellAddress).Height)
    With btn
        .OnAction = macroName
        .Caption = buttonText
        .Name = buttonText
    End With
End Sub