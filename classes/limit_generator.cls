Attribute VB_Name = "limit_generator"
Attribute VB_Base = "0{C360A120-D663-4BD2-8779-4E3F04D3F2DB}{EB412B95-4281-4D8B-BAB2-C63CA35430E5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private Sub browse_Click()

    limit_generator.dir_input = GetFolder

End Sub

Private Sub CommandButton2_Click()

    Dim msg As String
    msg = "This tool is used to create *.lim files compatible with ADI's Datatool. " _
            & "It pulls out the data extracted by the LTX Program Limits Parser, starting from cell address: " & vbCrLf & vbCrLf _
            & "B2 (TNUM)  |  C2 (TNAME)  |  D2 (LL)  |  E2 (UL)  |  F2 (Unit)" & vbCrLf & vbCrLf & "and so on... " & vbCrLf _
            & "Of course you can review and edit your limits data prior limit file generation." & vbCrLf & vbCrLf _
            & "NOTE: Somehow the STDF converter of ADI modifies test names and units, it appends tnums and units to the test name " _
            & "so you may have to rename what the Parser had extracted. The units are also altered like 'UA' to 'uUA', as well as " _
            & "the tnums being converted to whole numbers (multiplied by 10). Edit the extracted tnames, tnums and units to " _
            & "match that of the STDF. Make these necessary modifications to avoid errors when importing the generated limit file into Datatool." & vbCrLf & vbCrLf _
            & "For WINDOWS 7 users, you will need to replace the Infinity symbol (using Find and Replace) with the word 'Infinity' to be able to make it work with Exensio."
            
    MsgBox msg, vbInformation, "Limit Generator Help"

End Sub

Private Sub CommandButton3_Click()

    Dim msg As String
    
    msg = "In case you find bugs or have questions/suggestions, kindly send me an email through: " _
            & vbCrLf & vbCrLf & "julius.palon@analog.com" _
            & vbCrLf & vbCrLf & "Thanks."
     
     MsgBox msg, vbInformation, "About"

End Sub

Private Sub datatool_Click()

    If limit_generator.datatool.value = True Then
        limit_generator.filename_input.value = "<Filename.lim>"
        If limit_generator.use_sheet_name.value = True Then Me.filename_input.Text = limit_generator.sheet_list.value + "_limits.lim"
    End If

End Sub

Private Sub exensio_Click()

    Dim answer As String, msg As String

    If limit_generator.exensio.value = True Then
        limit_generator.filename_input.value = "<Filename.txt>"
        If limit_generator.use_sheet_name.value = True Then Me.filename_input.Text = limit_generator.sheet_list.value + "_limits.txt"
    End If
    
'    answer = MsgBox("Limit sets exported from Exensio may or may not have test numbers appended on their test names. Would you like to append the test number correspoding to the test name (e.g. CONTINUITY, 10.01)? NOTE: Your testnames should match those that appear on Exensio to be able to successfully import the generated limit file.", vbQuestion + vbYesNo, "Test Name Options")
'    If answer = vbNo Then
'        APPEND_TNUM = False
'    Else
'        APPEND_TNUM = True
'    End If
    
    'msg = "For WINDOWS 7 users, you will need to replace the Infinity symbol (using Find and Replace) with the word 'Infinity' to be able to make it work with Exensio."
            
    'MsgBox msg, vbInformation, "Note on Windows 7 Users"

End Sub

Private Sub histogrammer_Click()
    
    If limit_generator.histogrammer.value = True Then
        limit_generator.filename_input.value = "<Filename.CSV>"
        If limit_generator.use_sheet_name.value = True Then Me.filename_input.Text = limit_generator.sheet_list.value + "_limits.CSV"
    End If

End Sub

Private Sub exit_button_Click()

    Unload limit_generator

End Sub
Private Sub filename_input_Enter()
    
    If Me.filename_input.Text = "<Filename.lim>" Or Me.filename_input.Text = "<Filename.CSV>" Or Me.filename_input.Text = "<Filename.txt>" Then
        Me.filename_input.Text = ""
    End If

End Sub

Private Sub generate_button_Click()
    
    Dim answer As String
    
    'If Me.filename_input.Text <> "<Filename.lim>" And Me.filename_input.Text <> "<Filename.CSV>" And Me.filename_input.Text <> "<Filename.txt>" Then
    If DEBUG_RUN = False Then
        If IsValidFileName(limit_generator.filename_input.value) = False Then
            MsgBox "Filename is invalid. Please remove any special characters.", vbInformation, "Invalid Filename"
            Exit Sub
        End If
    End If
    
    If limit_generator.exensio.value = True Then
    
        'Moved questioning here. 1.0.7.3
        answer = MsgBox("Limit sets exported from Exensio may or may not have test numbers appended on their test names. Would you like to append the test number correspoding to the test name (e.g. CONTINUITY, 10.01)? NOTE: Your testnames should match those that appear on Exensio to be able to successfully import the generated limit file.", vbQuestion + vbYesNo, "Append Test Numbers To Test Names?")
        If answer = vbNo Then
            APPEND_TNUM = False
        Else
            APPEND_TNUM = True
        End If
    
        answer = MsgBox("Some versions of Windows/Exensio are choosy whether to use the 'Infinity' word or the symbol (horizontal 8) on blank limits. Do you want to use the symbol? ", vbQuestion + vbYesNo, "Use Infinity Symbol For Blank Limits?")
        If answer = vbNo Then
            use_infinity_symbol = False
        Else
            use_infinity_symbol = True
        End If
        
        answer = MsgBox("Would like to append the units? It will be added after the test number (if you opted to include it) or after the test name.", vbQuestion + vbYesNo, "Append Units?")
        If answer = vbNo Then
            APPEND_UNIT = False
        Else
            APPEND_UNIT = True
        End If
        
        If APPEND_TNUM = True Then
            answer = MsgBox("Would like to convert test numbers to decimal/subtest format (i.e. LTC format: 10.1 instead of 100001)?", vbQuestion + vbYesNo, "Convert Tnums to Decimal?")
            If answer = vbNo Then
                Convert_Tnum_to_Decimal = False
            Else
                Convert_Tnum_to_Decimal = True
            End If
        End If
        
    End If
    
    Generate_Limits

End Sub

Private Sub sheet_list_Change()

        If limit_generator.datatool.value = True Then
            If limit_generator.use_sheet_name.value = True Then Me.filename_input.Text = limit_generator.sheet_list.value + "_limits.lim"
        ElseIf limit_generator.histogrammer.value = True Then
            If limit_generator.use_sheet_name.value = True Then Me.filename_input.Text = limit_generator.sheet_list.value + "_limits.CSV"
        Else
            If limit_generator.use_sheet_name.value = True Then Me.filename_input.Text = limit_generator.sheet_list.value + "_limits.txt"
        End If

End Sub

Private Sub use_sheet_name_Click()

    If limit_generator.use_sheet_name.value = True Then
    
        limit_generator.filename_input.Enabled = False
        limit_generator.filename_input.BackColor = &H333533
        'limit_generator.filename_input.Text = "<Filename.lim>"
        If limit_generator.datatool.value = True Then
            If limit_generator.use_sheet_name.value = True Then Me.filename_input.Text = limit_generator.sheet_list.value + "_limits.lim"
        ElseIf limit_generator.histogrammer.value = True Then
            If limit_generator.use_sheet_name.value = True Then Me.filename_input.Text = limit_generator.sheet_list.value + "_limits.CSV"
        Else
            If limit_generator.use_sheet_name.value = True Then Me.filename_input.Text = limit_generator.sheet_list.value + "_limits.txt"
        End If
        
    Else
    
        limit_generator.filename_input.Enabled = True
        limit_generator.filename_input.BackColor = &H333533
        
    End If

End Sub
