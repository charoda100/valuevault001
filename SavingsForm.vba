' --- Code for SavingsForm ---
' To create this form:
' 1. In the VBA Editor, go to Insert > UserForm.
' 2. Change the UserForm's name to "SavingsForm" in the Properties window.
' 3. Add the following controls to the form:
'    - Labels for "CustomerID", "Amount".
'    - TextBoxes named "txtCustomerID", "txtAmount".
'    - A CommandButton named "btnDeposit" with the caption "Deposit".
'    - A CommandButton named "btnWithdraw" with the caption "Withdraw".
'    - A CommandButton named "btnCheckBalance" with the caption "Check Balance".
'    - A CommandButton named "btnClose" with the caption "Close".
' 4. Double-click the form to open its code module and paste the code below.

Private Sub btnDeposit_Click()
    Call ProcessTransaction("Deposit")
End Sub

Private Sub btnWithdraw_Click()
    Call ProcessTransaction("Withdraw")
End Sub

Private Sub ProcessTransaction(ByVal transactionType As String)
    Dim customerID As String
    Dim amount As Double

    customerID = Me.txtCustomerID.Value

    If Not IsNumeric(Me.txtAmount.Value) Or Me.txtAmount.Value <= 0 Then
        MsgBox "Please enter a valid amount.", vbExclamation
        Me.txtAmount.SetFocus
        Exit Sub
    End If

    amount = CDbl(Me.txtAmount.Value)

    Dim result As String
    result = UpdateSavingsBalance(customerID, amount, transactionType)

    MsgBox result, vbInformation

    ' Clear the form
    Me.txtCustomerID.Value = ""
    Me.txtAmount.Value = ""
End Sub

Private Sub btnCheckBalance_Click()
    Dim customerID As String
    customerID = Me.txtCustomerID.Value

    If Trim(customerID) = "" Then
        MsgBox "Please enter a Customer ID.", vbExclamation
        Exit Sub
    End If

    Dim result As String
    result = GetSavingsBalance(customerID)

    MsgBox result, vbInformation
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub