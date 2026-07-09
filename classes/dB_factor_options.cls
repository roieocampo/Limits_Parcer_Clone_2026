Attribute VB_Name = "dB_factor_options"
Attribute VB_Base = "0{77B6729C-DC70-4C5E-AFDC-9841FC087587}{D2CD5F96-B6AD-475D-810A-C8B0E466A242}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit
'Move Listbox Items in UserForm
'code from Dave Peterson
'posted on www.contextures.com

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    If CloseMode = vbFormControlMenu Then
    
        Cancel = True
        MsgBox "Please use the Cancel button to close this form.", vbOKOnly
    
    End If

End Sub

Private Sub BTN_Cancel_Click()

    Cancel_Conversion = True
    Unload dB_factor_options

End Sub

Private Sub BTN_Continue_Click()

    Dim Size As Integer
    Dim i As Integer
    
    Size = Me.ListBox_factor_20.ListCount - 1
    For i = 0 To Size
        ReDim Preserve TESTS_IN_FACTOR20(i)
        TESTS_IN_FACTOR20(i) = Me.ListBox_factor_20.List(i)
    Next i
    
    Size = Me.ListBox_factor_10.ListCount - 1
    For i = 0 To Size
        ReDim Preserve TESTS_IN_FACTOR10(i)
        TESTS_IN_FACTOR10(i) = Me.ListBox_factor_10.List(i)
    Next i

    Cancel_Conversion = False
    Unload dB_factor_options

End Sub

Private Sub BTN_moveAllLeft_Click()
    Dim iCtr As Long

    For iCtr = 0 To Me.ListBox_factor_10.ListCount - 1
        Me.ListBox_factor_20.AddItem Me.ListBox_factor_10.List(iCtr)
    Next iCtr

    Me.ListBox_factor_10.clear
End Sub

Private Sub BTN_moveAllRight_Click()
    Dim iCtr As Long

    For iCtr = 0 To Me.ListBox_factor_20.ListCount - 1
        Me.ListBox_factor_10.AddItem Me.ListBox_factor_20.List(iCtr)
    Next iCtr

    Me.ListBox_factor_20.clear
End Sub

Private Sub BTN_MoveSelectedLeft_Click()
    Dim iCtr As Long

    For iCtr = 0 To Me.ListBox_factor_10.ListCount - 1
        If Me.ListBox_factor_10.Selected(iCtr) = True Then
            Me.ListBox_factor_20.AddItem Me.ListBox_factor_10.List(iCtr)
        End If
    Next iCtr

    For iCtr = Me.ListBox_factor_10.ListCount - 1 To 0 Step -1
        If Me.ListBox_factor_10.Selected(iCtr) = True Then
            Me.ListBox_factor_10.RemoveItem iCtr
        End If
    Next iCtr

End Sub

Private Sub BTN_MoveSelectedRight_Click()
    Dim iCtr As Long

    For iCtr = 0 To Me.ListBox_factor_20.ListCount - 1
        If Me.ListBox_factor_20.Selected(iCtr) = True Then
            Me.ListBox_factor_10.AddItem Me.ListBox_factor_20.List(iCtr)
        End If
    Next iCtr

    For iCtr = Me.ListBox_factor_20.ListCount - 1 To 0 Step -1
        If Me.ListBox_factor_20.Selected(iCtr) = True Then
            Me.ListBox_factor_20.RemoveItem iCtr
        End If
    Next iCtr

End Sub
