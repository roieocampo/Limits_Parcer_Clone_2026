Attribute VB_Name = "dB_Converter_Main"
Attribute VB_Base = "0{08FA9CDC-C17E-4996-B967-D882DC6098F7}{58F0D96C-D868-4A44-B68B-BAAC93910C71}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub about_button_Click()

    Dim msg As String
    
    msg = "In case you find bugs or have questions/suggestions, kindly send me an email through: " _
            & vbCrLf & vbCrLf & "julius.palon@analog.com" _
            & vbCrLf & vbCrLf & "Thanks."
     
     MsgBox msg, vbInformation, "About"

End Sub

Private Sub browse_for_tsr_Click()

    Dim strFileToOpen As String
    
    strFileToOpen = Application.GetOpenFilename _
    (Title:="Please choose a file to open", _
    FileFilter:="Exensio Exported TSR (*.TXT),")
    
    
    If strFileToOpen = "" Or strFileToOpen = "False" Then
        MsgBox "No file selected.", vbExclamation, "Sorry!"
        Exit Sub
    Else
        dB_Converter_Main.tsr_path.value = strFileToOpen
    End If

End Sub

Private Sub browse_for_xl_Click()

    Dim strFileToOpen As String
    
    strFileToOpen = Application.GetOpenFilename _
    (Title:="Please choose a file to open", _
    FileFilter:="Exensio Exported Data Table (*.xlsx),")
    
    
    If strFileToOpen = "" Or strFileToOpen = "False" Then
        MsgBox "No file selected.", vbExclamation, "Sorry!"
        Exit Sub
    Else
        dB_Converter_Main.xl_path.value = strFileToOpen
    End If

End Sub

Private Sub convert_button_Click()

    Cancel_Conversion = False

    If dB_Converter_Main.xl_path.value = "" Or dB_Converter_Main.tsr_path.value = "" Then
        MsgBox "No file(s) selected. Please browse for the correct data table and TSR file.", vbExclamation, "Sorry!"
        Exit Sub
    End If
    
    If dB_Converter_Main.dB_factor.value = "Per Test" Then
        
        Call Get_dB_Tests
        
        dB_factor_options.ListBox_factor_20.List = dB_TESTS
        
        dB_factor_options.Show
    
    End If
    
    If Cancel_Conversion = False Then
    
        dB_Converter_Main.xl_path.Enabled = False
        dB_Converter_Main.tsr_path.Enabled = False
        dB_Converter_Main.use_infinity_symbol.Enabled = False
        dB_Converter_Main.use_infinity_word.Enabled = False
        dB_Converter_Main.browse_for_tsr.Enabled = False
        dB_Converter_Main.browse_for_xl.Enabled = False
        dB_Converter_Main.limit_filename.Enabled = False
        dB_Converter_Main.convert_button.Enabled = False
        dB_Converter_Main.x10.Enabled = False
        dB_Converter_Main.x100.Enabled = False
        dB_Converter_Main.x1000.Enabled = False
        dB_Converter_Main.tname_suffix.Enabled = False
        dB_Converter_Main.open_limit_file.Enabled = False
        dB_Converter_Main.dB_factor.Enabled = False
    
        Call Parse_TSR_TXT_File
        Call Patch_Exensio_Raw_Data
        
        dB_Converter_Main.xl_path.Enabled = True
        dB_Converter_Main.tsr_path.Enabled = True
        dB_Converter_Main.use_infinity_symbol.Enabled = True
        dB_Converter_Main.use_infinity_word.Enabled = True
        dB_Converter_Main.browse_for_tsr.Enabled = True
        dB_Converter_Main.browse_for_xl.Enabled = True
        dB_Converter_Main.limit_filename.Enabled = True
        dB_Converter_Main.convert_button.Enabled = True
        dB_Converter_Main.x10.Enabled = True
        dB_Converter_Main.x100.Enabled = True
        dB_Converter_Main.x1000.Enabled = True
        dB_Converter_Main.tname_suffix.Enabled = True
        dB_Converter_Main.open_limit_file.Enabled = True
        dB_Converter_Main.dB_factor.Enabled = True
    
    End If

End Sub

Private Sub exit_button_Click()

    Unload dB_Converter_Main

End Sub

Private Sub help_button_Click()

    Dim msg1 As String, msg2 As String, msg3 As String
    
    msg1 = "1. From Exensio, generate a TSR from your data table, it must have the unit, lower and upper limits." & vbCrLf & vbCrLf _
          & "2. Export your current data table as *.xlsx while your TSR as *.txt with the correct limits." & vbCrLf & vbCrLf _
          & "3. Launch the dB Converter and browse for the files that you have just exported from Exensio." & vbCrLf & vbCrLf _
          & "4. Fill out all the options in the tool. Verify if your Exensio version uses the infinity symbol or word via the Exensio's limit editor." & vbCrLf & vbCrLf

    msg2 = "5. For the character to use in the limit file, choose the option based on what you've seen on the Exensio's limit editor." & vbCrLf & vbCrLf _
            & "6. Supply the filename that you like for the limit file to be generated, as well as the suffix for the new tests in linear scale to be created." & vbCrLf & vbCrLf _
            & "7. Select which multiplier you want for the original test numbers which will be appended on the new converted tests." & vbCrLf & vbCrLf _
            & "8. Hit Convert. Your excel file will then be patched and the limit file will be generated." & vbCrLf & vbCrLf
    
    msg3 = "9. You may then import the patched data table and its corresponding limit file back to Exensio." & vbCrLf & vbCrLf _
    
    MsgBox msg1 + msg2 + msg3, vbInformation, "How To Use:"

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    If CloseMode = vbFormControlMenu Then

        Cancel = True
        MsgBox "Please use the Exit button to close this window.", vbOKOnly

    End If

End Sub
