Attribute VB_Name = "TransactionCategorizer"
Option Explicit

Public Sub CategorizeTransactions()
    Dim ws As Worksheet
    Set ws = ActiveSheet

    Dim currentRow As Long
    currentRow = FirstDataRowInColumnB(ws)

    If currentRow = 0 Then
        MsgBox "No descriptions were found in column B.", vbInformation
        Exit Sub
    End If

    ' If a header is present, set the category header in D and start below it.
    If LCase$(Trim$(CStr(ws.Cells(currentRow, "B").Value2))) = "description" Then
        ws.Cells(currentRow, "D").Value = "Category"
        currentRow = currentRow + 1
    End If

    Do While currentRow <= ws.Rows.Count
        Dim transactionDescription As String
        transactionDescription = Trim$(CStr(ws.Cells(currentRow, "B").Value2))

        ' Stop processing when the first blank row in column B is reached.
        If Len(transactionDescription) = 0 Then Exit Do

        ws.Cells(currentRow, "D").Value = GetTransactionCategory(transactionDescription)
        currentRow = currentRow + 1
    Loop
End Sub

Private Function FirstDataRowInColumnB(ByVal ws As Worksheet) As Long
    Dim rowNum As Long

    For rowNum = 1 To ws.Rows.Count
        If Len(Trim$(CStr(ws.Cells(rowNum, "B").Value2))) > 0 Then
            FirstDataRowInColumnB = rowNum
            Exit Function
        End If
    Next rowNum

    FirstDataRowInColumnB = 0
End Function

Private Function GetTransactionCategory(ByVal descriptionText As String) As String
    Dim normalized As String
    normalized = LCase$(descriptionText)

    ' Add more ElseIf blocks here to expand your category rules.
    If ContainsAny(normalized, Array("woolworths", "coles", "aldi", "iga", "costco")) Then
        GetTransactionCategory = "Food/Essentials"

    ElseIf ContainsAny(normalized, Array("uber eats", "doordash", "menulog", "mcdonald", "kfc", "domino")) Then
        GetTransactionCategory = "Dining/Takeaway"

    ElseIf ContainsAny(normalized, Array("uber", "taxi", "myki", "opal", "shell", "bp", "caltex", "ampol", "fuel")) Then
        GetTransactionCategory = "Transport"

    ElseIf ContainsAny(normalized, Array("rent", "mortgage", "real estate")) Then
        GetTransactionCategory = "Housing"

    ElseIf ContainsAny(normalized, Array("telstra", "optus", "origin", "agl", "energy", "electricity", "gas", "water", "internet")) Then
        GetTransactionCategory = "Bills/Utilities"

    ElseIf ContainsAny(normalized, Array("netflix", "spotify", "disney", "binge", "apple.com/bill", "youtube")) Then
        GetTransactionCategory = "Entertainment"

    ElseIf ContainsAny(normalized, Array("chemist", "pharmacy", "medical", "hospital", "health")) Then
        GetTransactionCategory = "Health"

    ElseIf ContainsAny(normalized, Array("kmart", "target", "amazon", "ebay", "myer")) Then
        GetTransactionCategory = "Shopping"

    ElseIf ContainsAny(normalized, Array("salary", "payroll", "wages", "refund", "reversal")) Then
        GetTransactionCategory = "Income"

    Else
        GetTransactionCategory = "Uncategorized"
    End If
End Function

Private Function ContainsAny(ByVal textToSearch As String, ByVal keywords As Variant) As Boolean
    Dim keyword As Variant

    For Each keyword In keywords
        If InStr(1, textToSearch, CStr(keyword), vbTextCompare) > 0 Then
            ContainsAny = True
            Exit Function
        End If
    Next keyword
End Function
