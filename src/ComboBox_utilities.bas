Attribute VB_Name = "ComboBox_utilities"
Option Explicit

' ComboBox Utilities Module
' Contains helper functions and procedures for working with ComboBoxes in Excel VBA

' ============================================================================
' Dynamic ComboBox with Validation List
' ============================================================================
' This approach creates a dynamic ComboBox that appears when a cell with
' data validation is selected. The ComboBox replaces the standard dropdown.
'
' Requirements:
' 1. Add an ActiveX ComboBox control to the worksheet named "TempCombo"
' 2. Add this code to the worksheet module (not a standard module)
' 3. Cells must have data validation lists configured
'
' Benefits:
' - Larger, more user-friendly dropdown interface
' - Better visibility for long lists
' - Keyboard navigation support (Tab and Enter keys)
' ============================================================================

' Add this to the Worksheet module (e.g., Sheet1, Sheet2):
' ----------------------------------------------------------------------------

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
    Case 9  'Tab key
        Application.ActiveCell.Offset(0, 1).Activate
    Case 13 'Enter key
        Application.ActiveCell.Offset(1, 0).Activate
End Select
End Sub

' ============================================================================
' Alternative: Populate ComboBox from Named Range
' ============================================================================
' This is the approach used in the app_finanzas_personales application
' More straightforward for UserForms
' ============================================================================

Sub PopulateComboBoxFromRange(ByRef ComboBox As Object, RangeName As String, Optional SheetName As String = "")
    ' Populates a ComboBox with values from a named range
    ' Parameters:
    '   ComboBox: The ComboBox control to populate
    '   RangeName: Name of the Excel named range
    '   SheetName: Optional worksheet name (uses active sheet if omitted)
    
    Dim rango As Range
    Dim celda As Range
    Dim ws As Worksheet
    
    ' Determine which worksheet to use
    If SheetName = "" Then
        Set ws = ActiveSheet
    Else
        Set ws = Worksheets(SheetName)
    End If
    
    ' Get the named range
    Set rango = ws.Range(RangeName)
    
    ' Clear existing items
    ComboBox.Clear
    
    ' Add each cell value to the ComboBox
    For Each celda In rango
        If celda.Value <> "" Then ' Skip empty cells
            ComboBox.AddItem celda.Value
        End If
    Next celda
End Sub

' Example usage in UserForm_Initialize:
' ----------------------------------------------------------------------------
' Private Sub UserForm_Initialize()
'     Call PopulateComboBoxFromRange(Me.ComboBoxCuenta, "CUENTAS2", "CUENTAS_2")
'     Call PopulateComboBoxFromRange(Me.ComboBoxMoneda, "MONEDA", "LISTAS")
' End Sub
