' --- Code for CustomerForm ---
' To create this form:
' 1. In the VBA Editor, go to Insert > UserForm.
' 2. Change the UserForm's name to "CustomerForm" in the Properties window.
' 3. Add the following controls to the form:
'    - Labels for "Name", "Phone", and "Email".
'    - TextBoxes named "txtName", "txtPhone", and "txtEmail".
'    - A CommandButton named "btnAddCustomer" with the caption "Add Customer".
'    - A CommandButton named "btnClose" with the caption "Close".
' 4. Double-click the form to open its code module and paste the code below.

Private Sub btnAddCustomer_Click()
    ' --- Data Validation ---
    If Trim(Me.txtName.Value) = "" Then
        MsgBox "Please enter a name.", vbExclamation
        Me.txtName.SetFocus
        Exit Sub
    End If

    Dim result As String
    result = AddCustomer(Me.txtName.Value, Me.txtPhone.Value, Me.txtEmail.Value)

    MsgBox "Customer added successfully! Customer ID: " & result, vbInformation

    ' Clear the form
    Me.txtName.Value = ""
    Me.txtPhone.Value = ""
    Me.txtEmail.Value = ""
    Me.txtName.SetFocus
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub