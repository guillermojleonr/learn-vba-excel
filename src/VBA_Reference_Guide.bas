Attribute VB_Name = "VBA_Reference_Guide"
Option Explicit

' ============================================================================
' VBA REFERENCE GUIDE
' ============================================================================
' This module contains reference examples, tips, and common patterns for VBA
' development. It serves as a quick reference for developers working with
' Excel VBA.
'
' Note: Most code here is for reference/educational purposes.
' See other utility modules for production-ready functions.
' ============================================================================

' ============================================================================
' DEBUGGING AND TESTING
' ============================================================================

' Running Procedures from Immediate Window:
' ------------------------------------------
' Functions:    ?functionname(param1, param2, ...)
' Subroutines:  Call subroutinename
' Object-bound: Call objectname.subroutinename
' Example:      Call Form_Dashboard.pruebasub

' Printing Control Values from Standalone Module:
' ------------------------------------------------
' Must include objectname.controlname.value
' Form must be in form view, not design mode
Sub Example_PrintControlValue()
    Debug.Print Form_DASHBOARD.Textbox_Split.Value
    ' Note: .Text returns strings with spaces, .Value does not
End Sub

' Get Variable Type:
' ------------------
' Use VarType(myvariable) to determine variable type
' Returns integer code (e.g., 8 = String, 2 = Integer, etc.)

' Debugging Tip:
' --------------
' F8 stepping not working? Use CTRL + F8 - cursor works as breakpoint


' ============================================================================
' ARRAYS
' ============================================================================

Sub Example_PrintArray()
    ' Print an array in the Debug Window
    Dim str1 As String
    Dim ArrSplit() As String
    Dim i As Long

    ' Example: Split a string and print each element
    str1 = "Hello World VBA"
    ArrSplit = Split(str1)

    For i = LBound(ArrSplit) To UBound(ArrSplit)
        Debug.Print ArrSplit(i)
    Next i
    
    ' To print single element: Debug.Print arrayname(position)
    ' Cannot print entire array without loop
End Sub

Function GetArrayLength(arr As Variant) As Long
    ' Calculate the size of an array
    ' Note: UBound alone is not reliable for non-zero-based arrays
    ' Example: Dim arr(2 to 10) - UBound returns 10, but length is 9
    GetArrayLength = UBound(arr) - LBound(arr) + 1
End Function

Sub Example_DynamicArrays()
    ' Dynamic Arrays - declare without fixed size
    Dim MyArray() As String
    
    ' Cannot store values until size is declared
    ' ReDim MyArray(5) ' Erases previous values
    
    ' Resize while preserving values (resource intensive, avoid in loops)
    ReDim Preserve MyArray(0 To 3)
    
    MyArray(0) = "First"
    MyArray(1) = "Second"
    
    ' Resize again, preserving existing values
    ReDim Preserve MyArray(0 To 5)
End Sub


' ============================================================================
' RANGES AND SELECTIONS
' ============================================================================

' Row vs Rows:
' ------------
' Row:  Property that returns row number. Example: Range("A28").Row returns 28
' Rows: Object representing set of rows. Example: Rows.Count

Sub Example_GetSelectedRangeAddress()
    ' Get the address of a selected range
    Dim addr As String
    addr = Selection.Address ' Returns string like "$A$1:$B$10"
    Debug.Print addr
End Sub

Sub Example_RangeSelection()
    ' Build ranges using Selection property
    ' Select from current selection to last cell downwards
    Range(Selection, Selection.End(xlDown)).Select
End Sub


' ============================================================================
' FORMULAS IN VBA
' ============================================================================

Sub Example_FormulaWithQuotes()
    ' Double Quotes in Formulas
    ' When setting formula with quotes, use double-double quotes
    ' "original" becomes ""original""
    
    Range("A1").Formula = "=IF(B1=""Yes"",""Approved"",""Denied"")"
    
    ' Alternative: Use Chr(34) for quotes
    Range("A2").Formula = "=IF(B2=" & Chr(34) & "Yes" & Chr(34) & ",1,0)"
    
    ' Or use a constant
    Const Q As String = """"""
    Range("A3").Formula = "=IF(B3=" & Q & "Yes" & Q & ",1,0)"
End Sub

' Formula Separators:
' -------------------
' IMPORTANT: Use English formula names and comma (,) as separator
' NOT semicolon (;) - this causes Error 1004
' Example: =SUM(A1,A2) not =SUMA(A1;A2)


' ============================================================================
' OBJECT VARIABLES AND ASSIGNMENT
' ============================================================================

Sub Example_VariableAssignment()
    ' Assigning Values vs Assigning Objects
    ' Error: "Runtime error '91': Object variable or With block variable not set"
    ' occurs when you confuse these two
    
    ' Classic variables - use direct assignment or Let
    Dim myNumber As Integer
    myNumber = 10
    ' or: Let myNumber = 10
    
    ' Object variables - MUST use Set keyword
    Dim myRange As Range
    Set myRange = Range("A1:B10")
    
    ' Common mistake: Forgetting Set for objects
    ' myRange = Range("A1:B10")  ' ERROR!
End Sub


' ============================================================================
' WORKSHEETS
' ============================================================================

' Worksheet vs Worksheets vs Sheets:
' -----------------------------------
' Worksheet:  Type for declaring variables. Example: Dim ws As Worksheet
' Worksheets: Collection of worksheets. Example: ThisWorkbook.Worksheets("Sheet1")
' Sheets:     Collection of ALL sheets (includes charts, etc.)

Sub Example_WorksheetReferences()
    Dim ws As Worksheet
    
    ' Reference by name
    Set ws = ThisWorkbook.Worksheets("Sheet1")
    
    ' Reference by index
    Set ws = ThisWorkbook.Worksheets(1)
    
    ' Sheets includes chart sheets too
    Debug.Print ThisWorkbook.Sheets.Count
    Debug.Print ThisWorkbook.Worksheets.Count ' May be different
End Sub


' ============================================================================
' KEYWORDS AND SPECIAL REFERENCES
' ============================================================================

' Me Keyword:
' -----------
' Refers to the form/object where code is bound
' If running from standalone module, replace Me with object name
' Example in UserForm: Me.TextBox1.Value
' Example in Module:   UserForm1.TextBox1.Value


' ============================================================================
' PROPERTY VALUES AND NAMED PARAMETERS
' ============================================================================

Sub Example_NamedParameters()
    ' Named Parameter Syntax: ParameterName:= value
    ' Allows setting specific parameters while leaving others as default
    
    Dim mc As Range
    Set mc = Range("A1")
    
    ' Using named parameters
    Debug.Print mc.Address(RowAbsolute:=False)
    Debug.Print mc.Address(RowAbsolute:=False, ColumnAbsolute:=True)
    
    ' Positional parameters (skip with empty commas)
    Debug.Print mc.Address(False, True)  ' Same as above
    Debug.Print mc.Address(, , xlR1C1)   ' Skip first two params
End Sub


' ============================================================================
' PERSONAL MACRO WORKBOOK
' ============================================================================

' Location: C:\Users\[username]\AppData\Roaming\Microsoft\Excel\XLSTART\PERSONAL.XLSB
' Store macros here to make them available across all workbooks
' Access via Alt+F11, look for PERSONAL.XLSB in Project Explorer


' ============================================================================
' COMMON REFERENCES AND RESOURCES
' ============================================================================

' Array Length: https://stackoverflow.com/questions/30574814/get-length-of-array
' Formula Quotes: https://stackoverflow.com/questions/46576843/
' Worksheet Types: https://stackoverflow.com/questions/32370081/
