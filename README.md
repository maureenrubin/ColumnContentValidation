# Column Content Validation — VBA Module

## Overview

This VBA project validates user-inputted data in an Excel sheet against a set of predefined column rules. It is made up of two modules working together:

| Module | Location in VBA Editor | Purpose |
|---|---|---|
| `ThisWorkbook` | ThisWorkbook | Loads the keyboard shortcut when the file opens |
| `RunChecker` + `ColumnChecker` | Standard Module (e.g. Module1) | Contains all validation logic |

---

## ThisWorkbook Module

```vba
Private Sub Workbook_Open()
    Application.OnKey "^+V", "RunChecker"
    MsgBox "Data Validation Checker loaded!" & vbNewLine & _
           "Press Ctrl+Shift+V to run validation.", _
           vbInformation, "Checker Ready"
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Application.OnKey "^+V"
End Sub
```

### `Workbook_Open()`
- **Triggered automatically** every time the workbook is opened
- Registers the keyboard shortcut **Ctrl+Shift+V** to call `RunChecker`
- Shows a welcome MsgBox reminding the user how to run the validator

### `Workbook_BeforeClose()`
- **Triggered automatically** when the workbook is about to close
- Removes the **Ctrl+Shift+V** shortcut so it does not conflict with other open workbooks
- Passing no second argument to `Application.OnKey` clears the binding

### Shortcut Key Reference

| Symbol in Code | Keyboard Key |
|---|---|
| `^` | Ctrl |
| `+` | Shift |
| `%` | Alt |

So `"^+V"` = **Ctrl + Shift + V**

---

## How to Run the Validator

| Method | How |
|---|---|
| Keyboard shortcut | Press **Ctrl + Shift + V** after opening the file |
| Manually in VBA | Open VBA editor (`Alt+F11`), click inside `RunChecker`, press `F5` |

---

## What Happens When You Run It

1. The validator scans all data rows and columns defined in the rules table
2. Each cell is checked for:
   - **Mandatory** — must not be empty
   - **Exact match** — must equal a specific expected value
   - **Max length** — must not exceed the allowed number of characters
3. A MsgBox appears with the result:

**If all data is valid:**
```
All records passed validation!
```

**If errors are found:**
```
Errors found:

Row 8 [ID1 - Record Type]: [Record Type] Must be 'ID', got 'XX'
Row 9 [ID2 - Provider Code]: [Provider Code] Exceeds max length of 8
```

---

## Sheet Layout Assumptions

| What | Where |
|---|---|
| Header row | **Row 6** — contains column labels (e.g. "Record Type", "Provider Code") |
| User data starts | **Row 7** — first row of actual user input |
| Data columns start | **Column A (col 1)** |

---

## Rules Table (defined in `ColumnChecker`)

Each column's validation rule is defined as a row in a 2D array inside `ColumnChecker`. Here is the layout:

| Array Column | Field | Description |
|---|---|---|
| 1 | `colIndex` | Sheet column number (1 = col A, 2 = col B...) |
| 2 | `position` | Rule ID (e.g. `"ID1"`, `"ID2"`) |
| 3 | `description` | Column label shown in error messages |
| 4 | `comments` | Additional context about the column |
| 5 | `dataType` | `"X"` = text, `"N"` = number, `"D"` = date |
| 6 | `mandatory` | `"M"` = required, `"NM"` = not mandatory |
| 7 | `maxLen` | Max character length (0 = no limit) |
| 8 | `exactMatch` | Required exact value if applicable, `""` = none |

### Current Rules Defined

| Rule | Column | Description | Mandatory | Max Length | Exact Match |
|---|---|---|---|---|---|
| ID1 | A (col 1) | Record Type | Yes | 2 | Must be `"ID"` |
| ID2 | B (col 2) | Provider Code | Yes | 8 | None |

### How to Add a New Rule
1. Increase the array size — change `rules(1 To 2, ...)` to `rules(1 To 3, ...)`
2. Add a new block:
```vba
rules(3, 1) = 3           ' column C
rules(3, 2) = "ID3"       ' rule ID
rules(3, 3) = "Branch Code"
rules(3, 4) = "Branch identifier of the provider"
rules(3, 5) = "X"         ' text
rules(3, 6) = "NM"        ' not mandatory
rules(3, 7) = 5           ' max 5 characters
rules(3, 8) = ""          ' no exact match
```

---

## ColumnRule Custom Type

Defined at the top of the standard module. Holds both the rule definition and the validation result for a single cell.

| Field | Type | Description |
|---|---|---|
| `position` | String | Rule ID (e.g. `"ID1"`). `"SKIP"` = no rule for this column |
| `description` | String | Human-readable column name |
| `comments` | String | Additional notes about the column |
| `dataType` | String | `"X"` = text, `"N"` = number, `"D"` = date |
| `mandatory` | String | `"M"` = required, `"NM"` = not mandatory, `"D"` = dependent |
| `maxLen` | Long | Maximum allowed character length |
| `rules` | String | General rules description |
| `errorMsg` | String | Filled with error message if invalid; empty if valid |

---

## Common Issues and Fixes

| Problem | Likely Cause | Fix |
|---|---|---|
| Shortcut not working | File was not reopened after adding `ThisWorkbook` code | Close and reopen the file, or run `Workbook_Open()` manually in VBA |
| Welcome message does not appear | `Workbook_Open` not saved properly | Make sure code is in `ThisWorkbook`, not a standard module |
| All cells show SKIP | Column index in rules does not match actual sheet column | Verify `rules(n, 1)` matches the correct column number |
| Wrong row flagged in error | Row offset is incorrect | Confirm `row + 5` maps correctly to your sheet layout |

---

## Quick Reference

```
Ctrl + Shift + V  →  Run the Data Validation Checker
Alt + F11         →  Open the VBA Editor
F5 (in VBA)       →  Run the currently selected Sub manually
```
