Attribute VB_Name = "Menu"
Option Explicit

Sub CreateMenu()
'Crea menu de comandos para ejecutar los procedimientos
Dim objPopUp As CommandBarPopup
Dim objBtn As CommandBarButton
   
   'Primera etapa para crear el menu
   With Application.CommandBars("Worksheet Menu Bar")
      On Error Resume Next
      .Controls("MyFunction").Delete
      On Error GoTo 0
      Set objPopUp = .Controls.Add( _
         Type:=msoControlPopup, _
         before:=.Controls.Count, _
         temporary:=True)
   End With
   
   objPopUp.Caption = "Operations" ' Nombre del desplegable
   
   'Boton
   Set objBtn = objPopUp.Controls.Add
   With objBtn
      .Caption = "Copy Paste Visible"
      .OnAction = "CopyVisibleToVisible"
      .Style = msoButtonCaption
   End With
   
End Sub

