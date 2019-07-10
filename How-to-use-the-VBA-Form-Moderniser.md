## (1) Add modules into your project

* Add all six class modules into your project.
* Add the FormModerniserModule, VFMUtility and VFMFactory modules into your project.
* Optionally add FormModerniserDevUtility and the appropriate one of FormModerniserDev[PPT|Word|Excel].

## (2) Add code to your userforms

* Ensure all your command buttons have a click method associated with them - for example `CommandButton1_Click`. This method will be created for you if you right click on a command button (in the editor) and choose "View code".
* Change the visibility of these click methods to Public.

* Add this declaration at the top of your userform code:
```VBScript
Private p_oLabelControlsManager As CLabelControlsManager
```

* Add this method to your userform code:
```VBScript
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
  p_oLabelControlsManager.LabelControls.UpdateControlButtonState
End Sub
```

* Also add this method to your userform code:
```vbscript
Public Sub InitiateProperties()

  ModerniseControls Me.Controls
    
  ' Optionally set these:
  FormModerniserModule.ActiveButton = vbNullString
  FormModerniserModule.DefaultButton = "CommandButton1"
  
  Dim arrLabelControlsOrder() As String
  ' The order of the controls for the purpose of stepping through them using the tab or arrow keys
  ' - separated by spaces.
  arrLabelControlsOrder = Split("CommandButton1 CommandButton2")
  
  Set p_oLabelControlsManager = VFMFactory.CreateCLabelControlsManager(Me.Controls, _
                                                                    arrLabelControlsOrder)

End Sub
```

## (3) Call the form

* Call the form like this:
```VBScript
  Dim oUSampleUserForm As USampleUserForm
  Set oUSampleUserForm = New USampleUserForm
  oUSampleUserForm.InitiateProperties
  
  Set FormModerniserModule.gb_colCurrentUserForms = New Collection
  FormModerniserModule.gb_colCurrentUserForms.Add oUSampleUserForm
  FormModerniserModule.ModerniseForm oUSampleUserForm
  
  oUSampleUserForm.Show
```
