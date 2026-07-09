Attribute VB_Name = "tnum_list_form"
Attribute VB_Base = "0{3AE2487D-9040-4F76-BAAE-4AD965995A88}{D0B2EA99-8C78-4B03-A66B-4F34130E8046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub cancel_btn_Click()
    
    'tnum_list_form.Hide
    Extractor_Main.spec_tnum.value = False
    tnum_list_form.Hide

End Sub

Private Sub CommandButton1_Click()

    tnum_list_form.test_list_box.value = ""

End Sub

Private Sub ok_btn_Click()
    
    If tnum_list_form.test_list_box.value = "" Then
        MsgBox "Please provide valid test numbers, otherwise the tool will find nothing.", vbCritical, "Error: No test numbers found!"
        Exit Sub
    Else
        RB_TNUM_Array() = Split(tnum_list_form.test_list_box.value, vbCrLf)
        tnum_list_form.Hide
    End If
    
End Sub
