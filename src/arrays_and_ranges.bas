Attribute VB_Name = "arrays_and_ranges"
Option Explicit

Function create_an_determinated_2D_array_from_sheet() As Variant

    Dim my_array() As Variant
    Dim i As Integer
    
    my_array = Range("A1:A10")
    
    'Checking for the array to be populated
    For i = LBound(my_array, 1) To UBound(my_array, 1)
        Debug.Print my_array(i, 1)
    Next
    
    create_an_2D_array_from_sheet = my_array
End Function


Public Sub add_font_bold_to_range()

    Dim my_array() As Variant
    Dim i As Integer, last_row As Integer
    Dim cell As Range, current_region As Range
    
    last_row = get_last_row_number(Range("A:A"))
    
    Set current_region = Range("A1").CurrentRegion
    
    For Each cell In current_region
        If cell.Value Mod 2 <> 0 Then
            cell.Font.Bold = True
        End If
    Next
    
End Sub

Public Sub create_an_undeterminated_2D_array_from_sheet()

    Dim my_array() As Variant
    Dim x As Integer, y As Integer, r As Integer, c As Integer
    Dim input_range As Range, cell As Range
    
    
    Set input_range = Range("A1").CurrentRegion
    my_array = input_range.Value

    For x = LBound(my_array, 1) To UBound(my_array, 1)
        For y = LBound(my_array, 2) To UBound(my_array, 2)
            Debug.Print my_array(x, y)
        Next y
    Next x
    
End Sub
