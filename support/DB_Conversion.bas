Attribute VB_Name = "DB_Conversion"
Option Explicit
Public TSR_TNAME() As String
Public TSR_TNUM() As String
Public TSR_UNIT() As String
Public TSR_LL() As String
Public TSR_UL() As String
Public Cancel_Conversion As Boolean
Public dB_TESTS() As String
Public TESTS_IN_FACTOR10() As String
Public TESTS_IN_FACTOR20() As String


Public Function Parse_TSR_TXT_File()

    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim txtStream As TextStream
    Dim TextLine As String
    Dim i As Long, j As Long, k As Long, l As Long
    Dim FilePath As String
    Dim tname_index As Integer, t_unit_index As Integer, t_ll_index As Integer, t_ul_index As Integer, tnum_index As Integer
    
    Dim Row_Raw_Data() As String
    
    'FilePath = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\PROJECTS\LTC1667_6E1667V\LTC1667IG#PBF-PC\FT_TSR.txt"
    FilePath = dB_Converter_Main.tsr_path.value
    
    ' Get a FileSystem object
    Set fso = New FileSystemObject
    
    ' get the file you want
    If IsUnicodeFile(FilePath) = True Then
        Set txtStream = fso.OpenTextFile(FilePath, ForReading, False, -1) ' -1 for UNICODE
    Else
        Set txtStream = fso.OpenTextFile(FilePath, ForReading, False) ' -1 for UNICODE
    End If
    
    k = 0
    l = 0
    
    Do While Not txtStream.AtEndOfStream
    
        TextLine = Trim(txtStream.ReadLine) 'read line
        Row_Raw_Data() = Split(TextLine, vbTab)
        
        If k = 0 Then
            For i = LBound(Row_Raw_Data) To UBound(Row_Raw_Data)
                If Row_Raw_Data(i) = "Name" Then tname_index = i
                If Row_Raw_Data(i) = "Parameter Unit" Then t_unit_index = i
                If Row_Raw_Data(i) = "Parameter Number" Then tnum_index = i
                If InStr(1, Row_Raw_Data(i), "Limits.") <> 0 And InStr(1, Row_Raw_Data(i), ".Lower") <> 0 Then t_ll_index = i
                If InStr(1, Row_Raw_Data(i), "Limits.") <> 0 And InStr(1, Row_Raw_Data(i), ".Upper") <> 0 Then t_ul_index = i
            Next i
        Else
        
            ReDim Preserve TSR_TNAME(l)
            ReDim Preserve TSR_TNUM(l)
            ReDim Preserve TSR_UNIT(l)
            ReDim Preserve TSR_LL(l)
            ReDim Preserve TSR_UL(l)
            
            TSR_TNAME(l) = Row_Raw_Data(tname_index)
            TSR_TNUM(l) = Row_Raw_Data(tnum_index)
            TSR_UNIT(l) = Row_Raw_Data(t_unit_index)
            TSR_LL(l) = Row_Raw_Data(t_ll_index)
            TSR_UL(l) = Row_Raw_Data(t_ul_index)
            
            l = l + 1
        
        End If
        
        k = k + 1
    
    Loop


End Function

Public Function Patch_Exensio_Raw_Data()
    
    On Error Resume Next
    
    Dim ws As Worksheet, rng As range
    Dim column_header As String, i As Long, j As Long, k As Long, l As Integer, m As Integer
    Dim decibel As Double, new_header_name As String
    Dim Suffix As String, xls_path As String
    Dim sheet_list() As Variant, limit_filename_temp As String
    Dim limit_filename As String, limit_str As String, ll As String, ul As String
    Dim use_symbol As Boolean, multiplier As Double, db_test_counter As Integer, data_counter As Long
    Dim patch_status As String, conv_factor As Integer
    
    Dim Folder  As Object
    Dim Files As Variant
    Dim File As Variant
    Dim str_len As Integer
    Dim path As Variant
    Dim FilePath As String
    
    Dim fso As FileSystemObject
    Set fso = New FileSystemObject
    Dim fileStream As TextStream
    
    Dim objWorkbook As Workbook
    Dim appExcel As Application
    
    conv_factor = dB_Converter_Main.dB_factor.value
    
    Call Check_Trial_Period
    If EXPIRED = True Then Exit Function
    
    Call Get_Sheets2 'Get sheet names and store to SHEETS_ARR

'    Set ws = Worksheets(SHEETS_ARR(0))
'    Set rng = ws.Range("A1") 'starting cell/offset
    
    'Suffix = "_Linear"
    Suffix = dB_Converter_Main.tname_suffix.value
    If Suffix = "" Then Suffix = "_Linear"
    
    limit_filename = dB_Converter_Main.limit_filename.value
    If limit_filename = "" Then limit_filename = "Generated_Linear_Limits.txt"
    
    If InStr(1, limit_filename, ".txt") <> Len(limit_filename) - Len("txt") Then
        limit_filename = limit_filename & ".txt"
    End If
    'Path = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\PROJECTS\LTC1667_6E1667V\LTC1667IG#PBF-PC\"
    
    'xls_path = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\PROJECTS\LTC1667_6E1667V\LTC1667IG#PBF-PC\FT@25C_Raw_Data.xlsx"
    xls_path = dB_Converter_Main.xl_path.value
    path = Left(xls_path, InStrRev(xls_path, "\"))
    
    With CreateObject("Shell.Application")
        Set Folder = .Namespace(path)
    End With
    
    'suppress save-as/pop-ups
'    Application.EnableEvents = False
'    Application.ScreenUpdating = False
'    Application.DisplayAlerts = False

    'create new excel application object
    Set appExcel = New Application
    
    'set the applications visible property to false
    appExcel.Visible = False
    
    dB_Converter_Main.patch_status_label.Caption = "Opening data table and TSR file..."
    DoEvents
    
    'open the workbook with data
    Set objWorkbook = Workbooks.Open(xls_path)
    DoEvents
    
    If dB_Converter_Main.use_infinity_symbol.value = True Then
        use_symbol = True
    ElseIf dB_Converter_Main.use_infinity_word.value = True Then
        use_symbol = False
    End If
    
    If dB_Converter_Main.x10.value = True Then multiplier = 10
    If dB_Converter_Main.x100.value = True Then multiplier = 100
    If dB_Converter_Main.x1000.value = True Then multiplier = 1000
    
    i = 0
    For Each ws In objWorkbook.Worksheets
        If ws.Name <> "Home" And ws.Name <> "Reference" Then
            ReDim Preserve sheet_list(i)
            sheet_list(i) = ws.Name
            i = i + 1
        End If
    Next
    
    ActiveWindow.WindowState = xlMinimized
    dB_Converter_Main.Show
    DoEvents
    
    If IsVarArrayEmpty(sheet_list) = False Then
        
        For l = LBound(sheet_list) To UBound(sheet_list)
        
            db_test_counter = 0 'init to 0
            data_counter = 0
            
            If UBound(sheet_list) > 0 Then
                FilePath = path & sheet_list(l) & "_" & limit_filename
            Else
                FilePath = path & limit_filename
            End If
            
            'Write headers
            Set fileStream = fso.CreateTextFile(FilePath, , True) 'added true for unicode
            fileStream.WriteLine "Name" & Chr(9) & "Lower Limit" & Chr(9) & "Target Limit" & Chr(9) & "Upper Limit"
    
            Set ws = objWorkbook.Worksheets(sheet_list(l))
            Set rng = ws.range("A1") 'starting cell/offset
            
            If IsVarArrayEmpty(TSR_UNIT) = False Then
            
                For i = LBound(TSR_UNIT) To UBound(TSR_UNIT)
                    
                    If UCase(TSR_UNIT(i)) = "DB" Or UCase(TSR_UNIT(i)) = "DBM" Then
                    
                        db_test_counter = db_test_counter + 1
                    
                        For j = 0 To ws.Cells(1, Columns.count).End(xlToLeft).Column 'rightmost column with data - ubound
                            
                            column_header = Trim(rng.offset(0, j).value)
                            If TSR_TNAME(i) = column_header And TSR_TNAME(i) <> "" Then
                                
                                'added - 1.0.9.7
                                'Custom conversion factor per test
                                If dB_Converter_Main.dB_factor = "Per Test" Then
                                    If IsVarArrayEmpty(TESTS_IN_FACTOR20) = False Then
                                        For m = LBound(TESTS_IN_FACTOR20) To UBound(TESTS_IN_FACTOR20)
                                            If TSR_TNAME(i) = TESTS_IN_FACTOR20(m) And TESTS_IN_FACTOR20(m) <> "" Then
                                                'Debug.Print TESTS_IN_FACTOR20(m)
                                                conv_factor = 20
                                                Exit For
                                            Else
                                                conv_factor = 10
                                            End If
                                        Next m
                                    Else
                                        conv_factor = 10
                                    End If
                                End If
                                
                                new_header_name = Replace(TSR_TNAME(i), "," & TSR_TNUM(i), "") 'remove tnum from column header / test name
                                new_header_name = Replace(new_header_name, "," & TSR_UNIT(i), "") 'remove unit from column header / test name
                                If InStr(1, TSR_TNAME(i), "," & TSR_TNUM(i)) > 0 And InStr(1, TSR_TNAME(i), "," & TSR_UNIT(i)) = 0 Then
                                    new_header_name = new_header_name & Suffix & "," & CStr(CDbl(TSR_TNUM(i)) * multiplier)
                                'ElseIf InStr(1, TSR_TNAME(i), "," & TSR_TNUM(i)) > 0 And InStr(1, TSR_TNAME(i), "," & TSR_UNIT(i)) > 0 Then
                                '    new_header_name = new_header_name & SUFFIX & "," & CStr(CDbl(TSR_TNUM(i)) * 100) & "," & TSR_UNIT(i)
                                Else
                                    new_header_name = new_header_name & Suffix
                                End If
                                
                                rng.offset(0, j + 1).EntireColumn.Insert
                                rng.offset(0, j + 1).value = new_header_name
                                rng.offset(0, j + 1).Interior.Color = RGB(0, 102, 102)
                                rng.offset(0, j + 1).Font.Color = vbWhite
                                
                                For k = 1 To ws.Cells(Rows.count, 1).End(xlUp).row 'upper boundary of row
                                
                                    patch_status = "Converting test " & Chr(34) & TSR_TNAME(i) & Chr(34) & vbCrLf & "Processing row #(" & k & ") of " & ws.Cells(Rows.count, 1).End(xlUp).row
                                    dB_Converter_Main.patch_status_label.Caption = patch_status
                                    DoEvents
                                    
                                    decibel = rng.offset(k, j).value
                                    If IsNumeric(decibel) = True And IsEmpty(rng.offset(k, j)) = False Then
                                        rng.offset(k, j + 1).value = 10 ^ (decibel / conv_factor)
                                        rng.offset(k, j + 1).Interior.Color = RGB(230, 243, 255)
                                        data_counter = data_counter + 1
                                    Else
                                        rng.offset(k, j + 1).value = ""
                                    End If
                                    
                                    'Scroll down everytime the view is filled.
                                    'ws.Cells(ActiveSheet.Rows.count, Selection.Column).End(xlUp).Select
                                    'rng.offset(k + 1, j + 1).Select
                                    
                                Next k
                                
                            End If
                            
                        Next j 'loop of each device/row
                        
                        'Generate new limit sets with linear scale
                        If TSR_LL(i) <> "" Then
                            ll = 10 ^ (TSR_LL(i) / conv_factor)
                        Else
                            ll = "" 'just blank it
                        End If
                        
                        If TSR_UL(i) <> "" Then
                            ul = 10 ^ (TSR_UL(i) / conv_factor)
                        Else
                            ul = "" 'just blank it
                        End If
                        
                        If use_symbol = True Then
                            If ll = "" Then ll = "-" & ChrW(8734) ' negative infinity
                            If ul = "" Then ul = ChrW(8734) ' for infinity symbol
                        Else
                            If ll = "" Then ll = "-Infinity" ' negative infinity
                            If ul = "" Then ul = "Infinity" ' for infinity symbol
                        End If
                    
                        limit_str = TSR_TNAME(i) & Chr(9) & TSR_LL(i) & Chr(9) & "NaN" & Chr(9) & TSR_UL(i)
                        fileStream.WriteLine limit_str
                        
                        limit_str = new_header_name & Chr(9) & ll & Chr(9) & "NaN" & Chr(9) & ul
                        fileStream.WriteLine limit_str
                    
                    Else 'if not "DB"
                        
                        'Generate new limit sets with linear scale
                        ll = TSR_LL(i)
                        ul = TSR_UL(i)
                    
                        If use_symbol = True Then
                            If ll = "" Then ll = "-" & ChrW(8734) ' negative infinity
                            If ul = "" Then ul = ChrW(8734) ' for infinity symbol
                        Else
                            If ll = "" Then ll = "-Infinity" ' negative infinity
                            If ul = "" Then ul = "Infinity" ' for infinity symbol
                        End If
                    
                        limit_str = TSR_TNAME(i) & Chr(9) & ll & Chr(9) & "NaN" & Chr(9) & ul
                        fileStream.WriteLine limit_str
                    
                    End If 'if unit is DB
                
                Next i 'loop of each unit
                
            End If
        
            fileStream.Close
            
            If DEBUG_RUN = False Then
                limit_filename_temp = Left(FilePath, InStrRev(FilePath, "\"))
                limit_filename_temp = Replace(FilePath, limit_filename_temp, "")
                Call log_user_dB_Converter(limit_filename_temp, UBound(TSR_UNIT), db_test_counter)
            End If
            
            If dB_Converter_Main.open_limit_file = True Then
                Shell ("C:\Windows\system32\notepad.exe" & " " & FilePath), vbNormalFocus
            End If
            DoEvents
        
        Next l 'loop of each worksheet
    
    End If
    
    'fileStream.Close
    
    dB_Converter_Main.patch_status_label.Caption = "Saving the patched data table." & vbCrLf & "Please wait..."
    DoEvents
    
    objWorkbook.Save
    dB_Converter_Main.patch_status_label.Caption = "Conversion of dB tests complete!" & vbCrLf & "Total parameters converted: " & CStr(db_test_counter) & "/" & UBound(TSR_TNAME) & " tests and " & data_counter & " values processed."
    DoEvents
    
    'Clean up
    If IsVarArrayEmpty(TSR_TNAME) = False Then
        Erase TSR_TNAME
        Erase TSR_TNUM
        Erase TSR_UNIT
        Erase TSR_LL
        Erase TSR_UL
    End If
    
    If IsVarArrayEmpty(sheet_list) = False Then
        Erase sheet_list
    End If
    
    If IsVarArrayEmpty(TESTS_IN_FACTOR20) = False Then
        Erase TESTS_IN_FACTOR20
    End If
    
    If IsVarArrayEmpty(TESTS_IN_FACTOR10) = False Then
        Erase TESTS_IN_FACTOR10
    End If
    
    If IsVarArrayEmpty(dB_TESTS) = False Then
        Erase dB_TESTS
    End If
    
    MsgBox "dB conversion and patching of the Excel file complete!" & vbCrLf & "You can now import the data table and the limit file back to Exensio.", vbInformation, "Patching Complete"

End Function

Public Function Get_Sheets2() As Boolean

    Dim sheet_list() As Variant
    Dim xWs As Worksheet
    Dim i As Integer
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    i = 0
    For Each xWs In Application.ActiveWorkbook.Worksheets
        If xWs.Name <> "Home" And xWs.Name <> "Reference" Then
            ReDim Preserve sheet_list(i)
            sheet_list(i) = xWs.Name
            i = i + 1
        End If
    Next
    
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    
    If i > 0 Then
        SHEETS_ARR = RemoveDupesColl(sheet_list)
    End If
    
    If i = 0 Then
        'MsgBox "No sheet(s) found that was generated from the Parser! Kindly run the Parser or paste your limits on a new sheet. Refer to the '?' button.", vbCritical, "Limit Sheet Error"
        'Exit Function
        Get_Sheets2 = False
    Else
        Get_Sheets2 = True
    End If

End Function

' Log user usage for monitoring to improve app
Public Function log_user_dB_Converter(ByVal filename As String, ByVal no_of_tests As Integer, ByVal no_of_db_tests As Integer)

    Dim username As String
    Dim use_date As Date
    Dim log_location As String
    Dim ltc_log_location As String
    Dim log1 As String
    'Dim log2 As String
    
    'On Error GoTo ErrHandler
    On Error Resume Next
    
    username = Environ("USERNAME")
    If username = "JPalon" And DEBUG_RUN = True Then
        log_location = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\LTX Limits Parser\adi0480_limgen_log.dat"
    Else
        'log_location = "\\adgtusr1\Local Files\ENGINEER\jpalon\dB_converter_log.dat"
        'ltc_log_location = "\\tellus\Pedata\jpalon\dB_converter_log.dat"
        log_location = "\\ADGTSECAD1\ltxlimit$\logs\dB_converter_log.dat"
        ltc_log_location = "\\ADGTSECAD1\ltxlimit$\logs\dB_converter_log.dat"
        
    End If
    
    Open log_location For Append As #4
    
    log1 = CStr(Now) + ", User: " + username + ", Filename: " + filename + ", # of tests: " + CStr(no_of_tests) + ", # of dB tests: " + CStr(no_of_db_tests)
    
    Write #4, log1
    Close #4
    
    If DEBUG_RUN = False Then
        Open ltc_log_location For Append As #5
        Write #5, log1
        Close #5
    End If
    
    If DEBUG_RUN = False Then
        'FileCopy "\\adgtusr1\Local Files\ENGINEER\jpalon\adi0480_limgen_log.dat", _
            "\\jpalon-l01\public\Parser_Log\adi0480_limgen_log" & _
              Format(Now, "yyyy-mm-dd_hh-mm-ss") & ".dat"
    End If
    
'ErrHandler:
'
'    Close #4
'    Exit Function
    
End Function

Public Function Get_dB_Tests()
    
    Dim i As Integer, j As Integer
    Dim listbox_column_width As Integer
    
    Call Parse_TSR_TXT_File
        
    j = 0
    listbox_column_width = 210
    If IsVarArrayEmpty(TSR_UNIT) = False Then
        
        For i = LBound(TSR_UNIT) To UBound(TSR_UNIT)
            
            If UCase(TSR_UNIT(i)) = "DB" Or UCase(TSR_UNIT(i)) = "DBM" Then
            
                ReDim Preserve dB_TESTS(j)
                dB_TESTS(j) = TSR_TNAME(i)
                j = j + 1
                
                If Len(TSR_TNAME(i)) > listbox_column_width Then
                    listbox_column_width = Len(TSR_TNAME(i))
                End If
                
            End If
            
        Next i
    
    End If
    
    dB_factor_options.ListBox_factor_20.ColumnWidths = listbox_column_width
    dB_factor_options.ListBox_factor_10.ColumnWidths = listbox_column_width

End Function

Sub Launch_dB_Converter()

    Dim answer As String
    
    DEBUG_RUN = False ' init state
    
    dB_Converter_Main.dB_factor.List = Array("10", "20", "Per Test")
    
    If Environ("USERNAME") = "JPalon" Then
        
        answer = MsgBox("Hi Julius. Is this a DEBUG run?", vbQuestion + vbYesNo, "DEBUG OPTIONS")
        If answer = vbNo Then
            DEBUG_RUN = False
        Else
            DEBUG_RUN = True
        End If
        
    End If

    dB_Converter_Main.Show
    
End Sub
