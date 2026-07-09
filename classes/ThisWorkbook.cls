Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Private Sub Workbook_BeforeClose(Cancel As Boolean)
        
    On Error Resume Next
    Dim answer As String, parser_filename As String, path As String
    Dim x As Scripting.FileSystemObject
    Set x = CreateObject("scripting.filesystemobject")
    
    'parser_filename = "LTX Limits Parser [" & APP_VERSION & "].xlsm"
    parser_filename = ActiveWorkbook.Name
    parser_filename = Replace(parser_filename, "(", "[")
    parser_filename = Replace(parser_filename, ")", "]")
    path = ActiveWorkbook.path & "\"
    
    If Environ("USERNAME") = "JPalon" And DEBUG_RUN = True Then
        answer = MsgBox("Hi Julius, would you like to copy this version of the parser to '\\ADGTSECAD1\ltxlimit$\download\'?", vbQuestion + vbYesNo, "Copy Parser to Shared Folder")
        If answer = vbNo Then
            Exit Sub
        Else
            'Delete existing parser files
            Kill ("\\ADGTSECAD1\ltxlimit$\download\LTX Limits Parser*.xlsm")
            'Copy this version to L:\ drive
            'x.GetFile("C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\LTX Limits Parser\" & parser_filename).Copy "\\ADGTusr1\local Files\ENGINEER\jpalon\" & parser_filename
            'Debug.Print path & parser_filename
            x.GetFile(path & parser_filename).Copy "\\ADGTSECAD1\ltxlimit$\download\" & parser_filename
            DoEvents
            
            'Update the version on PEDATA as well
            Kill ("\\tellus\Pedata\jpalon\LTX Limits Parser*.xlsm")
            'x.GetFile("C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\LTX Limits Parser\" & parser_filename).Copy "\\tellus\Pedata\jpalon\" & parser_filename
            x.GetFile(path & parser_filename).Copy "\\tellus\Pedata\jpalon\" & parser_filename
            DoEvents
        End If
    End If

End Sub

Private Sub Workbook_Open()

    Call Init_UserForm
    'Call check_for_newer_version
    Call check_for_newer_version_from_web

End Sub

