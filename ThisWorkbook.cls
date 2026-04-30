VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True

' ============================================================
' MODULE: ThisWorkbook
' PURPOSE: Entry points for the Data Validation Checker.
'          - Auto-runs when workbook opens (optional)
'          - Assigns keyboard shortcut Ctrl+Shift+V to RunChecker
' ============================================================

Private Sub Workbook_Open()
    ' Assign keyboard shortcut Ctrl+Shift+V to RunChecker when workbook opens
    Application.OnKey "^+V", "RunChecker"

    ' Optional: Show a welcome message reminding user how to run checker
    MsgBox "Data Validation Checker loaded!" & vbNewLine & _
           "Press Ctrl+Shift+V to run validation.", _
           vbInformation, "Checker Ready"
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' Remove the keyboard shortcut when workbook closes
    ' to avoid conflicts with other workbooks
    Application.OnKey "^+V"
End Sub

