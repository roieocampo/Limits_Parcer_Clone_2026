Attribute VB_Name = "adi0480_to_exensio_yield_limgen"
Attribute VB_Base = "0{7B8EAFD6-8C01-452A-8C85-0177A04F080B}{C34348C1-76DB-414A-A6C0-3FD741D36C12}"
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
            & vbCrLf & vbCrLf & "Thanks." _
            & vbCrLf & vbCrLf & "NOTES:" _
            & vbCrLf & "TSR - Test Summary Report generated from Exensio, must include the Parameter Number, Name." _
            & vbCrLf & "Don't confuse this with the limit file exported from your data table." _
            & vbCrLf & vbCrLf & "How to get the TSR in Exensio:" _
            & vbCrLf & "1. On your datatable, click 'Tools>Analysis>Test Summary Report and Chart Galleries'. A pop-up window will appear." _
            & vbCrLf & "2. On your 'Metrics' tab, ensure that your 'Parameter Name' and 'Parameter Number' are in the 'Selected Metrics'." _
            & vbCrLf & "3. After the TSR table had been generated in a new page, export it to an external *.txt file by clicking " _
            & "'File>Export>Data to File' and choose the 'Parameter Summary Table' visualization then give it a filename."
            
     MsgBox msg, vbInformation, "About"

End Sub

Private Sub browse_button_Click()

    Dim strFileToOpen As String
    
    strFileToOpen = Application.GetOpenFilename _
    (Title:="Please choose a file to open", _
    FileFilter:="ADI0480 Raw Limits (*.CSV),")
    
    
    If strFileToOpen = "" Or strFileToOpen = "False" Then
        MsgBox "No file selected.", vbExclamation, "Sorry!"
        Exit Sub
    Else
        adi0480_to_exensio_yield_limgen.path_input.value = strFileToOpen
    End If

End Sub

Private Sub browse_for_tsr_Click()

    Dim strFileToOpen As String
    
    strFileToOpen = Application.GetOpenFilename _
    (Title:="Please choose a file to open", _
    FileFilter:="ADI0480 Raw Limits (*.TXT),")
    
    
    If strFileToOpen = "" Or strFileToOpen = "False" Then
        MsgBox "No file selected.", vbExclamation, "Sorry!"
        Exit Sub
    Else
        adi0480_to_exensio_yield_limgen.tsr_path.value = strFileToOpen
    End If

End Sub

Private Sub exit_button_Click()
    
    Unload adi0480_to_exensio_yield_limgen

End Sub

Private Sub generate_button_Click()

    If adi0480_to_exensio_yield_limgen.path_input.value = "" Then
        MsgBox "Please provide a valid path to your ADI0480 raw limit file in *.CSV format.", vbExclamation, "Path Error!"
        Exit Sub
    End If
    
    If adi0480_to_exensio_yield_limgen.tsr_path.value = "" Then
        MsgBox "Please provide a valid path to your Exensio generated TSR in *.TXT format.", vbExclamation, "Path Error!"
        Exit Sub
    End If

    Call Parse_ADI0480_CSV

End Sub

Private Sub original_tname_Click()

'    If adi0480_to_exensio_yield_limgen.original_tname.value = True Then
'        adi0480_to_exensio_yield_limgen.ltx_tnum_format.Enabled = False
'        adi0480_to_exensio_yield_limgen.ets_tnum_format.Enabled = False
'        adi0480_to_exensio_yield_limgen.orig_tnum_format.Enabled = False
'        adi0480_to_exensio_yield_limgen.tnum_format_frame.Enabled = False
'    Else
'        adi0480_to_exensio_yield_limgen.ltx_tnum_format.Enabled = True
'        adi0480_to_exensio_yield_limgen.ets_tnum_format.Enabled = True
'        adi0480_to_exensio_yield_limgen.orig_tnum_format.Enabled = True
'        adi0480_to_exensio_yield_limgen.tnum_format_frame.Enabled = True
'    End If

End Sub

Private Sub tname_tnum_appended_Click()

'    If adi0480_to_exensio_yield_limgen.original_tname.value = True Then
'        adi0480_to_exensio_yield_limgen.ltx_tnum_format.Enabled = False
'        adi0480_to_exensio_yield_limgen.ets_tnum_format.Enabled = False
'        adi0480_to_exensio_yield_limgen.orig_tnum_format.Enabled = False
'        adi0480_to_exensio_yield_limgen.tnum_format_frame.Enabled = False
'    Else
'        adi0480_to_exensio_yield_limgen.ltx_tnum_format.Enabled = True
'        adi0480_to_exensio_yield_limgen.ets_tnum_format.Enabled = True
'        adi0480_to_exensio_yield_limgen.orig_tnum_format.Enabled = True
'        adi0480_to_exensio_yield_limgen.tnum_format_frame.Enabled = True
'    End If

End Sub
