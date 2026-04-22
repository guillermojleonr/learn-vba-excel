# VBA Excel Notes
## Filling a ComboBox

```vba
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
'Update by Extendoffice: 2020/01/16
'Declare variable types
Dim xCombox As OLEObject
Dim xStr As String
Dim xWs As Worksheet
Dim xArr

'Set xWs as the active worksheet
Set xWs = Application.ActiveSheet

'Ignore non-critical errors
On Error Resume Next
'Set xCombox as the specific ComboBox
Set xCombox = xWs.OLEObjects("TempCombo")

'Set specific properties of the ComboBox, especially to hide it
With xCombox
    .ListFillRange = ""
    .LinkedCell = ""
    .Visible = False
End With

If Target.Validation.Type = 3 Then
    Target.Validation.InCellDropdown = False
    Cancel = True
    xStr = Target.Validation.Formula1
    xStr = Right(xStr, Len(xStr) - 1)
    If xStr = "" Then Exit Sub
    With xCombox
        .Visible = True
        .Left = Target.Left
        .Top = Target.Top
        .Width = Target.Width + 5
        .Height = Target.Height + 5
        .ListFillRange = xStr
        If .ListFillRange = "" Then
            xArr = Split(xStr, ",")
            Me.TempCombo.List = xArr
        End If
        .LinkedCell = Target.Address
    End With
    xCombox.Activate
    Me.TempCombo.DropDown
End If
End Sub

Private Sub TempCombo_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
Select Case KeyCode
    Case 9
        Application.ActiveCell.Offset(0, 1).Activate
    Case 13
        Application.ActiveCell.Offset(1, 0).Activate
End Select
End Sub
```

---

## Personal Macro Workbook Location

```
C:\Users\guill\AppData\Roaming\Microsoft\Excel\XLSTART\PERSONAL.XLSB
```

---

## Running Procedures

### Functions

From the Immediate window, use:
```
?functionname(param1, param2, ...)
```

### Subroutines

From the Immediate window, use:
```
Call subroutinename
```
If the code is bound to an object:
```
Call objectname.subroutinename
```
Example:
```
Call Form_Dashboard.pruebasub
```

---

## Keywords

- **Me**: Refers to the form/object where your code is bound. If you run the procedure from a standalone module, replace `Me` with the object name.

---

## Printing the Value of a Control from a Standalone Module

You must include `objectname.controlname.value` and the form must be in form view, not design mode.

```vba
Sub test2()
    Debug.Print Form_DASHBOARD.Textbox_Split.Value
End Sub
```

`object.control.text` returns strings with spaces.

---

## How to Know the Type of a Variable

```vba
Vartype(myvariable)
```

---

## Arrays

### Print an Array in the Debug Window

```vba
Sub test2()
    Dim str1 As String
    Dim ArrSplit() As String
    Dim i As Long

    Form_DASHBOARD.Textbox_Split.SetFocus 'To use the NameControl.Text property, the control must be focused.
    str1 = Form_DASHBOARD.Textbox_Split.Text 'Textbox_Split.Value returns the string without spaces, .Text includes spaces
    Debug.Print (str1)
    ArrSplit = Split(str1)

    For i = LBound(ArrSplit) To UBound(ArrSplit)
        Debug.Print ArrSplit(i)
    Next i
End Sub
```

To print an array element:
```vba
Debug.Print arrayname(position)
```
If you don't include the position, it will throw an error. To print the entire array, loop through it and print each element. Use `LBound` and `UBound` to determine the array's bounds.

---

### Calculate the Size of an Array

```vba
Length = UBound(array) - LBound(array) + 1
```
Note: `UBound` alone is not always reliable, as arrays in VBA can start at different indexes (e.g., `Dim arr(2 to 10)`). `UBound` will only be correct if the array is 1-based (e.g., `Dim arr(1 to 10)`). Otherwise, it may return incorrect results.

[Reference: StackOverflow - Get length of array](https://stackoverflow.com/questions/30574814/get-length-of-array)

---

### Dynamic Arrays

Declare arrays without a fixed size:
```vba
Dim MyArray() As Vartype 'Cannot store values until size is declared.
```

Resize the array:
```vba
Redim MyArray(newSize) 'Redim erases previous values.
```

Resize while preserving values:
```vba
ReDim Preserve MyArray(0 To 3) 'Resource intensive, avoid inside loops.
```

---

## Rows vs Row

- **Row**: Property that returns the row number of the given range. Example: `Range("A28").Row` returns 28.
- **Rows**: Object representing a set of rows, with methods and properties. Example: `Rows.Count` counts the number of rows in the Rows object.

---

## Formulas and VBA

### Double Quotes in Formulas

When setting a formula in a cell, if it contains double quotes (`"`), replace them with double-double quotes (`""`).  
Example: `"original"` becomes `""original""`.

[Reference: StackOverflow - Excel macro error inserting formula with double quotes](https://stackoverflow.com/questions/46576843/excel-macro-error-inserting-formula-that-contains-double-quotes-into-activecel)

Other options:
- Use concatenation and `Chr(34)` for quotes inside the expression.
- Use a constant to store double-double quotes, e.g.:
    ```vba
    Const vbDoubleDoubleQuotes As String = """"""
    ```

---

### Formula Separators

When writing formulas in VBA, use the English formula names and the comma `,` as the default separator instead of the semicolon `;`. Error 1004 often occurs due to this.

---

## Get the Address of a Selected Range

```vba
Selection.Address 'Returns a string with the range address.
```

---

## Property Values

Often, you see this syntax:

```vba
ObjectName(ParameterName:= value)
```

The `:=` notation is used to set a specific parameter's value, leaving others as default.  
Example:
```vba
MsgBox mc.Address(RowAbsolute:=False)
```

You can also set parameter values by position:

```vba
PropertyName(ValueParam1, ValueParam2, ValueParam3, ..., ValueParamN)
```
If you want to skip a parameter, leave it empty:
```vba
PropertyName(ValueParam1, , , ValueParam4)
```

---

## Ranges, Select, and Selection

When working with the `Selection` property, you can use it to build ranges. Example:

```vba
Range(Selection, Selection.End(xlDown)).Select
```
This selects a range from the current selection to the last cell downwards.

---

## Assigning Values vs Assigning Objects

**Error:**  
Runtime error '91': Object variable or With block variable not set.

When assigning variables, distinguish between classic variables and object variables.

- Classic variables:
    ```vba
    MyVariable = Value
    'or
    Let MyVariable = Value
    ```

- Object variables (e.g., Range objects):
    ```vba
    Set MyObjectVariable = ObjectName
    ```

---

## F8 Stepping Through Not Working

Not solved, but a workaround:  
When using `CTRL + F8`, the cursor works as a breakpoint.

---

## Difference Between Worksheet, Worksheets, and Sheets

[Reference: StackOverflow - Difference between Worksheets, Worksheet, Sheets](https://stackoverflow.com/questions/32370081/difference-between-worksheets-worksheet-obj)

- **Worksheet**: Used only for declaring a variable, e.g.:
    ```vba
    Dim ws As Worksheet
    ```
- **Worksheets**: Used to manage the worksheets of the workbook, e.g.:
    ```vba
    ThisWorkbook.Worksheets("name")
    ```
- **Sheets**: Collection of all sheets in a workbook, including chart sheets and other types.