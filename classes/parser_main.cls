Attribute VB_Name = "parser_main"
Attribute VB_Base = "0{52E884A7-FA3B-4F11-8EFF-A357E03C854E}{16A92F69-20F5-4EBB-A4A5-64B105719836}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub browse_Click()

parser_main.dir_input = GetFolder
Call save_current_folder(parser_main.dir_input)

End Sub

Private Sub CommandButton1_Click()

Call Nth_help_Click

End Sub

Private Sub CommandButton2_Click()

    Dim msg As String

    msg = "Use this option to extract tests that are listed only in the 'Reference' sheet. " _
            & "Copy your tests into the aforementioned worksheet on column 'A' starting from cell address 'A1'. " _
            & "Ensure that there are no blank cells in between tests, as the parser will stop once " _
            & "an empty cell is detected. Please DO NOT include the test numbers similar to the test name in EXENSIO (separated by a comma)! " _
            & "There's a test name column in Exensio that does not merge the test number."
            
    MsgBox msg, vbInformation, "Test List Reference Help"

End Sub

Private Sub CommandButton3_Click()

Dim msg As String

msg = "Enter the number (for variable I8 usually found on Sta. Clara programs) that corresponds to your sequencer/limit set." & vbCrLf & vbCrLf _
       & "SAMPLE CODES you'll find on legacy Sta. Clara programs:" & vbCrLf & vbCrLf _
       & "       PRINT " & Chr(34) & "-----------------------------------" & Chr(34) & vbCrLf _
       & "       PRINT " & Chr(34) & "-     ENTER 1 FOR BBIS .........      -" & Chr(34) & vbCrLf _
       & "       PRINT " & Chr(34) & "-     ENTER 2 FOR ABIS .........      -" & Chr(34) & vbCrLf _
       & "       PRINT " & Chr(34) & "-     ENTER 3 FOR Q.A.  .........      -" & Chr(34) & vbCrLf _
       & "       PRINT " & Chr(34) & "-----------------------------------" & Chr(34) & vbCrLf & vbCrLf _
       & "This is just an example and may vary for every program, please check the actual!"

        
MsgBox msg, vbInformation, "ADPI/Sta Clara Sequencer Help"

End Sub

Private Sub CommandButton4_Click()

    Dim msg As String

    msg = "If you are too lazy to look for what MODEs are set inside the program, then check this option. " _
            & "The tool will automatically search for the MODE settings for you. " _
            & "In case the automatic detection does not work, then use the four Program MODE filters. "
            
    MsgBox msg, vbInformation, "MODE Setting Help"

End Sub

Private Sub open_other_options_Click()

    other_options.Show

End Sub

Private Sub delete_sheets_Click()

Dim answer As String
Dim MyNote As String
Dim count As Integer
 
    'Place your text here
    MyNote = "This will delete all generated sheets from previously parsed program(s) in this workbook, are you sure?"
 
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

    If parser_main.exit_button.Caption = "Close" Then
    
        Unload parser_main
    
    ElseIf parser_main.exit_button.Caption = "Cancel" Then
        
        'Cancel_Exec = True
        'DoEvents
        Call UserForm_QueryClose(0, 0)
        
    End If

End Sub


Private Sub mode_help_Click()

    Dim msg As String
    
    msg = "Some programs use these modes to select the type of test or set of limits to be used, " _
            & "i.e. MODE2=1 for FT, MODE2=2 for QC. If you don't know what you're doing better leave " _
            & "everything to 'ALL'. This will display all DLOGs and LIMITs under different modes. " _
            & "Refer to the program for which mode is assigned to the set of limits you want to extract."
            
    MsgBox msg, vbInformation, "Mode Select Help"

End Sub

Private Sub Nth_help_Click()

    Dim msg As String, msg2 As String
    
    msg = "If line and limits filtering using the 'MODE' options was not successful, you may try this option. " _
            & "It is helpful if you are seeing that the limits use variables, and multiple instances/values exist for that variable. " _
            & "Assigning 'N:' with 3 as an example, will use the 3rd value of the variable, and substitute that value to the variable/formula. " _
            & "You may want to pay attention to the 'LL/UL Variable Instances' columns as you can find there if there are " _
            & "multiple values under one variable. If only one value found for a variable, it is automatically substituted."
            
    msg2 = Chr(10) & Chr(10) & "The search direction is also an important factor, since it will determine the Nth position/index of the value of your limit variable. " _
            & "For programs that do not have limit sets, the suggested setting is to search from the current DLOG line going up. " _
            & "The 1st variable to be found is your best bet since it was the last to be assigned of a value. Make sense?"
            
    MsgBox msg + msg2, vbInformation, "Limit Variables Search Help"


End Sub

Private Sub modeautodetect_Click()

    If parser_main.modeautodetect.value = True Then
        parser_main.mode1_select.Enabled = False
        parser_main.mode2_select.Enabled = False
        parser_main.mode3_select.Enabled = False
        parser_main.mode4_select.Enabled = False
    Else
        parser_main.mode1_select.Enabled = True
        parser_main.mode2_select.Enabled = True
        parser_main.mode3_select.Enabled = True
        parser_main.mode4_select.Enabled = True
    End If

End Sub

Private Sub parse_button_Click()

    Dim Nth As Boolean, ADPI As Boolean

    Cancel_Exec = False
    
    Nth = validate_inputs(parser_main.Nth.value)
    ADPI = validate_inputs(parser_main.adpi_selector.value)
    
    If Nth = False Or ADPI = False Then
        MsgBox "Please enter a valid number/integer on the Nth and ADPI Sequencer input fields.", vbCritical, "Error: Values entered are not valid."
        Exit Sub
    End If
    
    parser_main.dir_input.Enabled = False
    parser_main.browse.Enabled = False
    parser_main.parse_button.Enabled = False
    parser_main.exit_button.Caption = "Cancel"
    parser_main.parse_limit_vars.Enabled = False
    
    parser_main.mode1_select.Enabled = False
    parser_main.mode2_select.Enabled = False
    parser_main.mode3_select.Enabled = False
    parser_main.mode4_select.Enabled = False
    parser_main.stop_at_find.Enabled = False
    parser_main.delete_sheets.Enabled = False
    parser_main.use_reference.Enabled = False
    parser_main.adpi_selector.Enabled = False
    parser_main.Label5.Enabled = False
    parser_main.modeautodetect.Enabled = False
    
    parser_main.search_all_option.Enabled = False
    parser_main.search_down_option.Enabled = False
    parser_main.search_up_option.Enabled = False
    parser_main.include_line_num.Enabled = False
    'parser_main.lim_var_options_frame.Enabled = False
    parser_main.Nth.Enabled = False
    parser_main.match_units.Enabled = False
    parser_main.Nth_label.Enabled = False
    'parser_main.parse_button.ForeColor = rgbDarkGray
    
    parser_main.open_other_options.Enabled = False
    
    If parser_main.parse_limit_vars.value = True Then
        FIND_VAR_LIMS_MATCH = True
    Else
        FIND_VAR_LIMS_MATCH = False
    End If
    
    If other_options.tnum_autofill = True Then
        TNUM_FILL = True
    Else
        TNUM_FILL = False
    End If
    
    parser_main.progress_bar.Width = 0 ' reset bar every start
    parser_main.time_remaining.Caption = "0%"
    
    'Call log_user
    
    If parser_main.use_reference.value = False Then
    
        'Call ParseFiles
        Call Parse_Tests
    
    Else
    
        Call Parse_with_Ref
    
    End If
    
    'parser_main.parse_button.ForeColor = vbBlack
    parser_main.Nth.Enabled = True
    
    If parser_main.modeautodetect = False Then
        parser_main.mode1_select.Enabled = True
        parser_main.mode2_select.Enabled = True
        parser_main.mode3_select.Enabled = True
        parser_main.mode4_select.Enabled = True
    End If
    
    parser_main.use_reference.Enabled = True
    
    If parser_main.parse_limit_vars.value = True Then
        parser_main.search_all_option.Enabled = True
        parser_main.search_down_option.Enabled = True
        parser_main.search_up_option.Enabled = True
        parser_main.include_line_num.Enabled = True
        parser_main.stop_at_find.Enabled = True
    End If
    
    parser_main.delete_sheets.Enabled = True
    parser_main.adpi_selector.Enabled = True
    parser_main.Label5.Enabled = True
    parser_main.modeautodetect.Enabled = True
    
    If parser_main.stop_at_find.value = True Then
        parser_main.Nth_label.Enabled = True
        parser_main.match_units.Enabled = True
    Else
        parser_main.Nth_label.Enabled = False
        parser_main.match_units.Enabled = False
    End If
    
    parser_main.open_other_options.Enabled = True
    
    parser_main.dir_input.Enabled = True
    parser_main.browse.Enabled = True
    parser_main.parse_button.Enabled = True
    parser_main.exit_button.Caption = "Close"
    parser_main.parse_limit_vars.Enabled = True
    'parser_main.lim_var_options_frame.Enabled = True

End Sub

Private Sub parse_limit_vars_Click()

    If parser_main.parse_limit_vars = True Then
        parser_main.search_all_option.Enabled = True
        parser_main.search_down_option.Enabled = True
        parser_main.search_up_option.Enabled = True
        parser_main.include_line_num.Enabled = True
        parser_main.match_units.Enabled = True

        parser_main.stop_at_find.Enabled = True
        If parser_main.stop_at_find.value = True Then
            parser_main.Nth.Enabled = True
            parser_main.Nth_label.Enabled = True
            parser_main.match_units.Enabled = True
        Else
            parser_main.Nth.Enabled = False
            parser_main.Nth_label.Enabled = False
            parser_main.match_units.Enabled = False
        End If
    Else
        parser_main.search_all_option.Enabled = False
        parser_main.search_down_option.Enabled = False
        parser_main.search_up_option.Enabled = False
        parser_main.include_line_num.Enabled = False
        parser_main.stop_at_find.Enabled = False
        parser_main.Nth.Enabled = False
        parser_main.Nth_label.Enabled = False
        parser_main.match_units.Enabled = False
    End If

End Sub

Private Sub stop_at_find_Click()

    If parser_main.stop_at_find.value = True Then
        parser_main.Nth.Enabled = True
        parser_main.Nth_label.Enabled = True
        parser_main.match_units.Enabled = True
    Else
        parser_main.Nth.Enabled = False
        parser_main.Nth_label.Enabled = False
        parser_main.match_units.Enabled = False
    End If

End Sub

Public Function validate_inputs(ByVal value As String) As Boolean

    If Not IsNumeric(value) Or InStr(1, value, ".") <> 0 Then
        validate_inputs = False
    Else
        validate_inputs = True
    End If

End Function

Private Sub use_reference_Click()
    
    If parser_main.use_reference.value = True Then
    
'        If MsgBox("Is your test list in the 'Reference' sheet generated from an ADGT-Converted STDF file, e.g. testnames similar to: " & vbCrLf & vbCrLf & "###.## TESTNAME [UNIT] ?" & vbCrLf & vbCrLf & "If not, and your test names exactly match those in your test program, select No.", vbYesNo + vbDefaultButton2, "Verify Source of Test List") = vbNo Then
'            GT_STDF = False
'        Else
'            GT_STDF = True
'        End If
        
        references.Show
   
    End If

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    
    Dim answer As String
    
    If CloseMode = vbFormControlMenu Then
        
        'Cancel_Exec = True
        'MsgBox "Please use the Close/Cancel button to exit this window.", vbOKOnly, "Parser Message"
        If parser_main.exit_button.Caption = "Cancel" Then
            Cancel = True 'to keep the main window from closing
            answer = MsgBox("Do you want to terminate the current execution?", vbQuestion + vbYesNo, "Cancel Parsing")
            If answer = vbNo Then
                Cancel_Exec = False
            Else
                Cancel_Exec = True
                Call Clear_All_Arrays
            End If
        Else
            Cancel = False
        End If

    End If

End Sub
