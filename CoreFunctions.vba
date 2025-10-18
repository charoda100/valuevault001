' --- Core Functions Module ---
' This module contains the core logic for the application.
' To create this module:
' 1. In the VBA Editor, go to Insert > Module.
' 2. Change the module's name to "CoreFunctions" in the Properties window.
' 3. Paste the code below into the module.

' --- Form Display Functions ---
Sub ShowCustomerForm()
    CustomerForm.Show
End Sub

Sub ShowSavingsForm()
    SavingsForm.Show
End Sub

Sub ShowLoanForm()
    LoanForm.Show
End Sub

' --- Helper Function ---
Function CustomerExists(ByVal customerID As String) As Boolean
    Dim customersSheet As Worksheet
    Dim found As Range

    Set customersSheet = ThisWorkbook.Sheets("Customers")
    Set found = customersSheet.Range("A:A").Find(What:=customerID, LookIn:=xlValues, LookAt:=xlWhole)

    CustomerExists = Not found Is Nothing
End Function

' --- Customer Management ---
Function AddCustomer(ByVal customerName As String, ByVal phone As String, ByVal email As String) As String
    Dim customersSheet As Worksheet
    Dim nextRow As Long

    Set customersSheet = ThisWorkbook.Sheets("Customers")
    nextRow = customersSheet.Cells(customersSheet.Rows.Count, "A").End(xlUp).Row + 1

    Dim newID As String
    newID = "C" & Format(nextRow - 1, "000")

    customersSheet.Cells(nextRow, "A").Value = newID
    customersSheet.Cells(nextRow, "B").Value = customerName
    customersSheet.Cells(nextRow, "C").Value = phone
    customersSheet.Cells(nextRow, "D").Value = email

    ' Also create a savings account for the new customer
    Dim savingsSheet As Worksheet
    Dim savingsNextRow As Long
    Set savingsSheet = ThisWorkbook.Sheets("Savings")
    savingsNextRow = savingsSheet.Cells(savingsSheet.Rows.Count, "A").End(xlUp).Row + 1
    Dim newAccountID As String
    newAccountID = "SA" & Format(savingsNextRow - 1, "000")
    savingsSheet.Cells(savingsNextRow, "A").Value = newAccountID
    savingsSheet.Cells(savingsNextRow, "B").Value = newID
    savingsSheet.Cells(savingsNextRow, "C").Value = 0 ' Initial balance

    AddCustomer = newID
End Function

' --- Savings Account Management ---
Function UpdateSavingsBalance(ByVal customerID As String, ByVal amount As Double, ByVal transactionType As String) As String
    If Not CustomerExists(customerID) Then
        UpdateSavingsBalance = "Customer ID not found."
        Exit Function
    End If

    Dim savingsSheet As Worksheet
    Dim foundRow As Long

    Set savingsSheet = ThisWorkbook.Sheets("Savings")

    On Error Resume Next
    foundRow = Application.WorksheetFunction.Match(customerID, savingsSheet.Range("B:B"), 0)
    On Error GoTo 0

    If foundRow = 0 Then
        UpdateSavingsBalance = "Savings account not found for this customer."
        Exit Function
    End If

    Dim currentBalance As Double
    currentBalance = savingsSheet.Cells(foundRow, "C").Value

    If transactionType = "Withdraw" And amount > currentBalance Then
        UpdateSavingsBalance = "Insufficient funds."
        Exit Function
    End If

    If transactionType = "Withdraw" Then
        savingsSheet.Cells(foundRow, "C").Value = currentBalance - amount
        UpdateSavingsBalance = "Withdrawal successful."
    Else ' Deposit
        savingsSheet.Cells(foundRow, "C").Value = currentBalance + amount
        UpdateSavingsBalance = "Deposit successful."
    End If
End Function

Function GetSavingsBalance(ByVal customerID As String) As String
    If Not CustomerExists(customerID) Then
        GetSavingsBalance = "Customer ID not found."
        Exit Function
    End If

    Dim savingsSheet As Worksheet
    Dim foundRow As Long

    Set savingsSheet = ThisWorkbook.Sheets("Savings")

    On Error Resume Next
    foundRow = Application.WorksheetFunction.Match(customerID, savingsSheet.Range("B:B"), 0)
    On Error GoTo 0

    If foundRow = 0 Then
        GetSavingsBalance = "Savings account not found for this customer."
    Else
        GetSavingsBalance = "Current balance: " & FormatCurrency(savingsSheet.Cells(foundRow, "C").Value)
    End If
End Function

' --- Loan Management ---
Function ApplyForLoan(ByVal customerID As String, ByVal principal As Double, ByVal interestRate As Double, ByVal term As Integer) As String
    If Not CustomerExists(customerID) Then
        ApplyForLoan = "Customer ID not found."
        Exit Function
    End If

    Dim loansSheet As Worksheet
    Dim nextRow As Long

    Set loansSheet = ThisWorkbook.Sheets("Loans")
    nextRow = loansSheet.Cells(loansSheet.Rows.Count, "A").End(xlUp).Row + 1

    Dim newLoanID As String
    newLoanID = "L" & Format(nextRow - 1, "000")

    loansSheet.Cells(nextRow, "A").Value = newLoanID
    loansSheet.Cells(nextRow, "B").Value = customerID
    loansSheet.Cells(nextRow, "C").Value = principal
    loansSheet.Cells(nextRow, "D").Value = interestRate
    loansSheet.Cells(nextRow, "E").Value = term
    loansSheet.Cells(nextRow, "F").Value = principal
    loansSheet.Cells(nextRow, "G").Value = "Active"

    ApplyForLoan = "Loan application successful! Loan ID: " & newLoanID
End Function

Function RepayLoan(ByVal customerID As String, ByVal repaymentAmount As Double) As String
    If Not CustomerExists(customerID) Then
        RepayLoan = "Customer ID not found."
        Exit Function
    End If

    Dim loansSheet As Worksheet
    Dim foundRow As Long

    Set loansSheet = ThisWorkbook.Sheets("Loans")

    Dim searchRange As Range
    Set searchRange = loansSheet.Range("B:B")

    Dim cell As Range
    For Each cell In searchRange
        If cell.Value = customerID And loansSheet.Cells(cell.Row, "G").Value = "Active" Then
            foundRow = cell.Row
            Exit For
        End If
    Next cell

    If foundRow = 0 Then
        RepayLoan = "No active loan found for this Customer ID."
        Exit Function
    End If

    Dim outstandingBalance As Double
    outstandingBalance = loansSheet.Cells(foundRow, "F").Value

    If repaymentAmount > outstandingBalance Then
        repaymentAmount = outstandingBalance
    End If

    loansSheet.Cells(foundRow, "F").Value = outstandingBalance - repaymentAmount

    If loansSheet.Cells(foundRow, "F").Value <= 0 Then
        loansSheet.Cells(foundRow, "G").Value = "Paid Off"
        RepayLoan = "Loan has been fully paid off!"
    Else
        RepayLoan = "Repayment successful! New outstanding balance: " & FormatCurrency(loansSheet.Cells(foundRow, "F").Value)
    End If
End Function