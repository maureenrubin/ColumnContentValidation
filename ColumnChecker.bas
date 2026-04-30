Attribute VB_Name = "ColumnChecker"
' ============================================================
' MODULE: Data Validation Checker
' PURPOSE: Validates user-inputted data in the active sheet
'          against predefined column rules (mandatory fields,
'          exact match values, and max length constraints).
'          Results are reported via MsgBox.
' ENTRY POINT: RunChecker()
' ============================================================

' ColumnRule: holds metadata and validation result for a single cell
Type ColumnRule
    position    As String   ' Rule identifier (e.g. "ID1", "ID2")
    description As String   ' Human-readable column name
    comments    As String   ' Additional notes about the column
    dataType    As String   ' Data type indicator (e.g. "X" for text)
    mandatory   As String   ' "M" = mandatory, "NM" = not mandatory
    maxLen      As Long     ' Maximum allowed character length
    rules       As String   ' General rules description
    errorMsg    As String   ' Populated if validation fails, empty if passes
End Type

' ============================================================
Sub RunChecker()
' PURPOSE : Main entry point. Loads sheet data into an array,
'           loops through each user data row and column,
'           calls ColumnChecker() for validation, and
'           displays a summary MsgBox at the end.
' ASSUMES : - Row 6 is the header row
'           - User data starts at row 7
'           - Data starts at column A (col 1)
' ============================================================
    Dim ws       As Worksheet
    Dim data     As Variant  ' 2D array holding all sheet data
    Dim rule     As ColumnRule
    Dim lastCol  As Long     ' Last used column in header row
    Dim lastRow  As Long     ' Last used row in column A
    Dim row      As Long     ' Array row iterator
    Dim col      As Long     ' Array column iterator
    Dim hasError As Boolean  ' Tracks if any validation error was found
    Dim errorLog As String   ' Accumulates error messages for MsgBox

    Set ws = ActiveSheet

    ' Find the last row using column A as anchor
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).row

    ' Find the last column using header row 6 as anchor
    lastCol = ws.Cells(6, ws.Columns.Count).End(xlToLeft).Column

    ' Load sheet data into a 2D array starting from header row 6
    ' data(1, x) = headers (row 6)
    ' data(2, x) = first user data row (row 7)
    data = ws.Range(ws.Cells(6, 1), ws.Cells(lastRow, lastCol)).Value

    hasError = False
    errorLog = ""

    ' Loop through user data rows (array row 2 onwards = sheet row 7 onwards)
    For row = 2 To UBound(data, 1)

        ' Loop through each column in the current row
        For col = 1 To UBound(data, 2)

            ' Validate the cell value against the rule for this column
            rule = ColumnChecker(col, CStr(data(row, col)))

            If rule.position = "SKIP" Then
                ' Column has no defined rule — skip silently

            ElseIf rule.errorMsg <> "" Then
                ' Validation failed — log the error
                hasError = True
                errorLog = errorLog & "Row " & (row + 5) & " [" & rule.position & " - " & rule.description & "]: " & rule.errorMsg & vbNewLine

            End If

        Next col
    Next row

    ' Display validation result to the user
    If hasError Then
        MsgBox "Errors found:" & vbNewLine & vbNewLine & errorLog, vbCritical, "Validation Failed"
    Else
        MsgBox "All records passed validation!", vbInformation, "Validation Passed"
    End If

End Sub

' ============================================================
Function ColumnChecker(colIndex As Long, cellValue As String) As ColumnRule
' PURPOSE : Returns a ColumnRule for the given column index.
'           Defines all column rules in a 2D array (rules table)
'           and loops through to find a match for colIndex.
'           Runs three validation checks in order:
'             1. Mandatory — value must not be empty
'             2. Exact match — value must equal a specific string
'             3. Max length — value must not exceed maxLen characters
'           If colIndex has no rule, position is set to "SKIP".
' PARAMS  : colIndex  — sheet column number (1 = col A, 2 = col B, etc.)
'           cellValue — the cell's string value to validate
' RETURNS : A populated ColumnRule with errorMsg = "" if valid,
'           or errorMsg filled if validation fails.
' ============================================================
    Dim result      As ColumnRule
    Dim headerValue As String  ' Header label from row 6 for the current column
    Dim i           As Long    ' Loop counter for rules table

    ' -- Rules Table -----------------------------------------
    ' Each row defines one column's validation rule:
    ' Col 1: colIndex   — which sheet column this rule applies to
    ' Col 2: position   — rule ID (e.g. "ID1")
    ' Col 3: description— column label
    ' Col 4: comments   — additional context
    ' Col 5: dataType   — data type ("X" = text)
    ' Col 6: mandatory  — "M" = required, "NM" = optional
    ' Col 7: maxLen     — maximum character length allowed
    ' Col 8: exactMatch — if non-empty, cell must equal this value exactly
    ' --------------------------------------------------------
    ' To add a new column rule, increase array size and add a new rules(n, x) block
    Dim rules(1 To 2, 1 To 8) As Variant

    ' Rule 1: Column A — Record Type (must be exactly "ID")
    rules(1, 1) = 1
    rules(1, 2) = "ID1"
    rules(1, 3) = "Record Type"
    rules(1, 4) = "It must be ID"
    rules(1, 5) = "X"
    rules(1, 6) = "M"
    rules(1, 7) = 2
    rules(1, 8) = "ID"

    ' Rule 2: Column B — Provider Code (mandatory, max 8 chars, no exact match)
    rules(2, 1) = 2
    rules(2, 2) = "ID2"
    rules(2, 3) = "Provider Code"
    rules(2, 4) = "Credit Information Provider Code"
    rules(2, 5) = "X"
    rules(2, 6) = "M"
    rules(2, 7) = 8
    rules(2, 8) = ""   ' no exact match required

    ' Default result — SKIP means this column has no rule defined
    result.position = "SKIP"
    result.mandatory = "NM"
    result.maxLen = 0
    result.errorMsg = ""

    ' Get the header label from row 6 for use in error messages
    headerValue = Trim(CStr(ActiveSheet.Cells(6, colIndex).Value))

    ' Loop through rules table to find a matching rule for this column
    For i = 1 To UBound(rules, 1)
        If rules(i, 1) = colIndex Then

            ' Populate result with rule metadata
            result.position = rules(i, 2)
            result.description = rules(i, 3)
            result.comments = rules(i, 4)
            result.dataType = rules(i, 5)
            result.mandatory = rules(i, 6)
            result.maxLen = rules(i, 7)

            Dim exactMatch As String
            exactMatch = CStr(rules(i, 8))

            ' Check 1: Mandatory — cell must not be empty
            If result.mandatory = "M" And Trim(cellValue) = "" Then
                result.errorMsg = "[" & headerValue & "] " & result.description & " is mandatory"

            ' Check 2: Exact match — cell must equal the expected value
            ElseIf exactMatch <> "" And UCase(Trim(cellValue)) <> UCase(exactMatch) Then
                result.errorMsg = "[" & headerValue & "] Must be '" & exactMatch & "', got '" & cellValue & "'"

            ' Check 3: Max length — cell value must not exceed allowed length
            ElseIf Len(Trim(cellValue)) > result.maxLen Then
                result.errorMsg = "[" & headerValue & "] Exceeds max length of " & result.maxLen

            End If

            Exit For  ' Rule found and processed — stop looping
        End If
    Next i

    ColumnChecker = result
End Function
