Attribute VB_Name = "Extractor_Main"
Attribute VB_Base = "0{F943AD59-7212-44ED-BDED-AD64CD153949}{C8D7CE6B-3F4D-4CCA-B425-6DDCD4D72E64}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub browse_button_Click()

    Extractor_Main.readback_dir = GetFolder
    Call save_current_folder(Extractor_Main.readback_dir)

End Sub

Private Sub delete_sheets_Click()

Dim answer As String
Dim MyNote As String
Dim count As Integer
 
    'Place your text here
    MyNote = "This will delete all generated sheets from previously exracted data, and generated plots in this workbook, are you sure?"
 
    'Display MessageBox
    answer = MsgBox(MyNote, vbQuestion + vbYesNo, "Delete All Sheets")
 
    If answer = vbNo Then
        'Code for No button Press
        'MsgBox "You pressed NO!"
    Else
        Call DeleteSheets(count)
        If count > 0 Then
            MsgBox "All previously generated sheets had been deleted!", vbInformation, "Delete Successful"
        Else
            MsgBox "No sheets to delete.", vbInformation, "Delete Unsuccessful"
        End If
    End If

    Worksheets("Home").Activate

End Sub

Private Sub exit_button_Click()

    Unload Extractor_Main

End Sub

Private Sub extract_button_Click()

    Extractor_Main.exit_button.Enabled = False
    Extractor_Main.extract_button.Enabled = False
    Extractor_Main.delete_sheets.Enabled = False
    
    Extractor_Main.gen_plots.Enabled = False
    Extractor_Main.en_expected.Enabled = False
    Extractor_Main.en_limits.Enabled = False
    Extractor_Main.chart_options.Enabled = False
    Extractor_Main.browse_button.Enabled = False
    Extractor_Main.readback_dir.Enabled = False
    Extractor_Main.filerenamer_button.Enabled = False
    Extractor_Main.spec_tnum.Enabled = False

    Call Execute_Extraction
    
    Extractor_Main.exit_button.Enabled = True
    Extractor_Main.extract_button.Enabled = True
    Extractor_Main.delete_sheets.Enabled = True
    Extractor_Main.browse_button.Enabled = True
    Extractor_Main.readback_dir.Enabled = True
    Extractor_Main.filerenamer_button.Enabled = True
    Extractor_Main.spec_tnum.Enabled = True
    
    Extractor_Main.gen_plots.Enabled = True
    If Extractor_Main.gen_plots.value = True Then
        Extractor_Main.en_expected.Enabled = True
        Extractor_Main.en_limits.Enabled = True
        Extractor_Main.chart_options.Enabled = True
    Else
        Extractor_Main.en_expected.Enabled = False
        Extractor_Main.en_limits.Enabled = False
        Extractor_Main.chart_options.Enabled = False
    End If

End Sub

Private Sub filerenamer_button_Click()

    Dim answer As String
    Dim MyNote As String
    
    Cancel_Exec = False
    
    'Place your text here
    MyNote = "This action will rename the readback files with each files's modified date in the _YYYYMMDDHHMMSS format. You will be asked to browse for the files' directory. This is necessary if you want your data to be displayed chronologically." & vbCrLf & vbCrLf & "Do you want to continue?"
 
    'Display MessageBox
    answer = MsgBox(MyNote, vbQuestion + vbYesNo, "Rename All Files?")
 
    If answer = vbNo Then
        'Code for No button Press
        'MsgBox "You pressed NO!"
    Else
    
        Extractor_Main.exit_button.Enabled = False
        Extractor_Main.extract_button.Enabled = False
        Extractor_Main.delete_sheets.Enabled = False
        
        Extractor_Main.gen_plots.Enabled = False
        Extractor_Main.en_expected.Enabled = False
        Extractor_Main.en_limits.Enabled = False
        Extractor_Main.chart_options.Enabled = False
        Extractor_Main.browse_button.Enabled = False
        Extractor_Main.readback_dir.Enabled = False
        Extractor_Main.filerenamer_button.Enabled = False
    
        Call Run
        MsgBox "Operation Complete!", vbInformation, "Rename Executed"
        
        Extractor_Main.exit_button.Enabled = True
        Extractor_Main.extract_button.Enabled = True
        Extractor_Main.delete_sheets.Enabled = True
        Extractor_Main.browse_button.Enabled = True
        Extractor_Main.readback_dir.Enabled = True
        Extractor_Main.filerenamer_button.Enabled = True
        
        Extractor_Main.gen_plots.Enabled = True
        If Extractor_Main.gen_plots.value = True Then
            Extractor_Main.en_expected.Enabled = True
            Extractor_Main.en_limits.Enabled = True
            Extractor_Main.chart_options.Enabled = True
        Else
            Extractor_Main.en_expected.Enabled = False
            Extractor_Main.en_limits.Enabled = False
            Extractor_Main.chart_options.Enabled = False
        End If
    
    End If

End Sub

Private Sub gen_plots_Click()

    If Extractor_Main.gen_plots.value = True Then
        Extractor_Main.en_expected.Enabled = True
        Extractor_Main.en_limits.Enabled = True
        Extractor_Main.chart_options.Enabled = True
    Else
        Extractor_Main.en_expected.Enabled = False
        Extractor_Main.en_limits.Enabled = False
        Extractor_Main.chart_options.Enabled = False
    End If

End Sub

Private Sub spec_tnum_Click()
    
    If spec_tnum.value = True Then
    
        tnum_list_form.Show
    
    End If

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    
    Dim answer As String
    
    If CloseMode = vbFormControlMenu Then
        
        'Cancel_Exec = True
        'MsgBox "Please use the Close/Cancel button to exit this window.", vbOKOnly, "Parser Message"
        If Extractor_Main.exit_button.Enabled = False Then
            Cancel = True 'to keep the main window from closing
            answer = MsgBox("Do you want to terminate the current execution?", vbQuestion + vbYesNo, "Cancel Operation?")
            If answer = vbNo Then
                Cancel_Exec = False
            Else
                Cancel_Exec = True
            End If
        Else
            Cancel = False
        End If

    End If

End Sub
