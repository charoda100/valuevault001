Sub CreateSheetsAndHeaders()
    Dim ws As Worksheet

    ' --- Create Customers Sheet ---
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Customers")
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = "Customers"
    End If
    On Error GoTo 0

    With ws
        .Cells.Clear
        .Range("A1").Value = "CustomerID"
        .Range("B1").Value = "Name"
        .Range("C1").Value = "Phone"
        .Range("D1").Value = "Email"
        .Range("A1:D1").Font.Bold = True
    End With

    ' --- Create Savings Sheet ---
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Savings")
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = "Savings"
    End If
    On Error GoTo 0

    With ws
        .Cells.Clear
        .Range("A1").Value = "AccountID"
        .Range("B1").Value = "CustomerID"
        .Range("C1").Value = "Balance"
        .Range("A1:C1").Font.Bold = True
    End With

    ' --- Create Loans Sheet ---
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Loans")
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = "Loans"
    End If
    On Error GoTo 0

    With ws
        .Cells.Clear
        .Range("A1").Value = "LoanID"
        .Range("B1").Value = "CustomerID"
        .Range("C1").Value = "Principal"
        .Range("D1").Value = "InterestRate"
        .Range("E1").Value = "TermMonths"
        .Range("F1").Value = "OutstandingBalance"
        .Range("G1").Value = "Status"
        .Range("A1:G1").Font.Bold = True
    End With

    MsgBox "Sheets 'Customers', 'Savings', and 'Loans' have been created successfully with headers.", vbInformation

End Sub