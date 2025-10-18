' --- Code for LoanForm ---
' To create this form:
' 1. In the VBA Editor, go to Insert > UserForm.
' 2. Change the UserForm's name to "LoanForm" in the Properties window.
' 3. Add the following controls to the form:
'    - Labels for "CustomerID", "Principal", "Interest Rate", "Term (Months)", "Repayment Amount".
'    - TextBoxes named "txtCustomerID", "txtPrincipal", "txtInterestRate", "txtTerm", "txtRepayment".
'    - A CommandButton named "btnApplyLoan" with the caption "Apply for Loan".
'    - A CommandButton named "btnRepayLoan" with the caption "Repay Loan".
'    - A CommandButton named "btnClose" with the caption "Close".
' 4. Double-click the form to open its code module and paste the code below.

Private Sub btnApplyLoan_Click()
    ' --- Data Validation ---
    If Trim(Me.txtCustomerID.Value) = "" Or Not IsNumeric(Me.txtPrincipal.Value) Or Not IsNumeric(Me.txtInterestRate.Value) Or Not IsNumeric(Me.txtTerm.Value) Then
        MsgBox "Please fill in all fields with valid data.", vbExclamation
        Exit Sub
    End If

    Dim result As String
    result = ApplyForLoan(Me.txtCustomerID.Value, CDbl(Me.txtPrincipal.Value), CDbl(Me.txtInterestRate.Value), CInt(Me.txtTerm.Value))

    MsgBox result, vbInformation

    ' Clear the form
    Me.txtCustomerID.Value = ""
    Me.txtPrincipal.Value = ""
    Me.txtInterestRate.Value = ""
    Me.txtTerm.Value = ""
End Sub

Private Sub btnRepayLoan_Click()
    If Trim(Me.txtCustomerID.Value) = "" Or Not IsNumeric(Me.txtRepayment.Value) Or Me.txtRepayment.Value <= 0 Then
        MsgBox "Please enter a Customer ID and a valid repayment amount.", vbExclamation
        Exit Sub
    End If

    Dim result As String
    result = RepayLoan(Me.txtCustomerID.Value, CDbl(Me.txtRepayment.Value))

    MsgBox result, vbInformation

    ' Clear the form
    Me.txtCustomerID.Value = ""
    Me.txtRepayment.Value = ""
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub