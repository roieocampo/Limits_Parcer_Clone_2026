Attribute VB_Name = "ParseRef"
Option Explicit
Public TEST_LIST() As Variant
Public LINENUM_DUPLICATE As Boolean
Public LIMLINE_DUPLICATE As Boolean
Public TNAME_DUPLICATE As Boolean

Public CalcState As Long
Public EventState As Boolean
Public PageBreakState As Boolean
Public GT_STDF As Boolean

Public REF_SHEET_OPT As Boolean
Public LTX_DLOG_OPT As Boolean
Public DTOOL_LIM_OPT As Boolean
Public STDF_OPT As Boolean

Public LINENUM_COLLECTOR() As String
Public TNAME_COLLECTOR() As String
Public LL_COLLECTOR() As String
Public UL_COLLECTOR() As String
Public UNIT_COLLECTOR() As String

'1.1.0.9
Public dlog_linenum As String
Public LIM_LINENUM As String
Public GOTO_LINENUM As String
Public IN_BETWEEN_LINES As Boolean
Public VALID_FILE As Boolean
Public REM_FAIL As Boolean
Public BOGUS_LIMITS As Boolean
Public CONDITIONAL_DLOG As Boolean

'1.1.7.2
Public PREV_VAR2DLOG As String
Public CURR_VAR2DLOG As String



Public Function Parse_with_Ref()

    'Dim test_item As String, f As Long
    'Dim ws_ref As Worksheet, ref_rng As Range
    'Set ws_ref = Worksheets("Reference")
    'Set ref_rng = ws_ref.Range("A1")
    'On Error GoTo ErrHandler
    
    Dim Data()  As Byte
    Dim File    As Variant
    Dim Files   As Variant
    Dim Folder  As Object
    Dim Line    As Variant
    Dim lines   As Variant
    Dim key     As Variant
    Dim Keys    As Variant
    Dim path    As Variant

    Dim Text    As String
    Dim s       As Integer
    Dim t       As Integer
    Dim u       As Integer
    Dim v       As Integer
    Dim y       As Double
    Dim w       As Double
    Dim b       As Integer
    Dim rng     As range
    Dim ws      As Variant
    Dim Wks     As Worksheet
    
    Dim linenum As String
    Dim search_str As String
    
    'offsets only not actual address
    Dim col_strlin
    Dim col_tname As Integer
    Dim col_llunit As Integer
    Dim col_ulunit As Integer
    Dim col_ll As Integer
    Dim col_ul As Integer
    Dim col_ll_val As Integer
    Dim col_ul_val As Integer
    Dim col_ll_vars As Integer, col_ul_vars As Integer
    Dim col_tnum As Integer
    Dim col_unit As Integer
    Dim col_comms As Integer
    Dim col_linenum As Integer
    Dim cell_add As String
    Dim elesi As String
    Dim strline As String
    Dim ref_type As String
    
    Dim test_unit As String
    
    Dim output As String, d As Long
    Dim i As Long, j As Long, prev_x As Long
    Dim n As Long, l As Integer, m As Long
    Dim x As Long, C As Long, o As Integer, z As Integer
    Dim total_line_count As Long
    Dim line_counter As Long
    Dim test_counter As Long
    Dim tests_found As Long
    Dim file_cnt As Integer
    
    Dim test_list_counter As Integer
    
    Dim TEST_FOUND As Boolean
    
    Dim LINENUM_COLLECTOR() As String
    Dim LimLine_Collector() As String
    Dim Duplicate_Line_Collector() As String
    
    Dim test As Variant
    Dim total_test As Integer
    Dim search_start As Long
    
    Dim comma As Integer
    Dim backslash As Integer
    Dim teststr As Integer
    Dim tnum_line As String
    
    Dim StartTime As Date
    Dim Per_File_Start As Date
    Dim EndTime As Date
    Dim Elapsed As Double
    Dim TimeRemaining As Double
    Dim percent_complete As Double
    
    Dim hours As Integer
    Dim minutes As Integer
    Dim seconds As Integer
    Dim rem_time As Variant
    
    Dim I8_Selector As Integer
    Dim var_i As Integer
    Dim total_limlines As Integer
    
    If parser_main.search_all_option.value = True Then SEARCH_ALL = True Else SEARCH_ALL = False
    If parser_main.search_down_option.value = True Then SEARCH_DOWN = True Else SEARCH_DOWN = False
    If parser_main.search_up_option.value = True Then SEARCH_UP = True Else SEARCH_UP = False
    If parser_main.include_line_num.value = True Then INCLD_LINENUM = True Else INCLD_LINENUM = False
    If parser_main.stop_at_find.value = True Then STOP_WHEN_FOUND = True Else STOP_WHEN_FOUND = False
    If parser_main.match_units.value = True Then SUB_MATCH_UNITS = True Else SUB_MATCH_UNITS = False
    
    If SEARCH_ALL = True Then
        SEARCH_DIRECTION = "Full"
    ElseIf SEARCH_DOWN = True Then
        SEARCH_DIRECTION = "Down"
    ElseIf SEARCH_UP = True Then
        SEARCH_DIRECTION = "Up"
    End If
    
    If parser_main.stop_at_find.value = False Then
       SUB_MATCH_UNITS = False 'disable even if it checked
    End If
    
    If other_options.line_jumping.value = True Then
        LINE_SKIP = True
    Else
        LINE_SKIP = False
    End If
    
    CANCELED_Displayed = False
    
    Dim reference_source As String
     
    If parser_main.mode1_select.value = 0 Then MODE1_0 = True Else MODE1_0 = False
    If parser_main.mode1_select.value = 1 Then MODE1_1 = True Else MODE1_1 = False
    If parser_main.mode1_select.value = 2 Then MODE1_2 = True Else MODE1_2 = False
    If parser_main.mode1_select.value = 3 Then MODE1_3 = True Else MODE1_3 = False
    If parser_main.mode1_select.value = 4 Then MODE1_4 = True Else MODE1_4 = False
    If parser_main.mode1_select.value = 5 Then MODE1_5 = True Else MODE1_5 = False
    If parser_main.mode1_select.value = "ALL" Then MODE1_ALL = True Else MODE1_ALL = False
    
    If parser_main.mode2_select.value = 0 Then MODE2_0 = True Else MODE2_0 = False
    If parser_main.mode2_select.value = 1 Then MODE2_1 = True Else MODE2_1 = False
    If parser_main.mode2_select.value = 2 Then MODE2_2 = True Else MODE2_2 = False
    If parser_main.mode2_select.value = 3 Then MODE2_3 = True Else MODE2_3 = False
    If parser_main.mode2_select.value = 4 Then MODE2_4 = True Else MODE2_4 = False
    If parser_main.mode2_select.value = 5 Then MODE2_5 = True Else MODE2_5 = False
    If parser_main.mode2_select.value = "ALL" Then MODE2_ALL = True Else MODE2_ALL = False
    
    If parser_main.mode3_select.value = 0 Then MODE3_0 = True Else MODE3_0 = False
    If parser_main.mode3_select.value = 1 Then MODE3_1 = True Else MODE3_1 = False
    If parser_main.mode3_select.value = 2 Then MODE3_2 = True Else MODE3_2 = False
    If parser_main.mode3_select.value = 3 Then MODE3_3 = True Else MODE3_3 = False
    If parser_main.mode3_select.value = 4 Then MODE3_4 = True Else MODE3_4 = False
    If parser_main.mode3_select.value = 5 Then MODE3_5 = True Else MODE3_5 = False
    If parser_main.mode3_select.value = "ALL" Then MODE3_ALL = True Else MODE3_ALL = False
    
    If parser_main.mode4_select.value = 0 Then MODE4_0 = True Else MODE4_0 = False
    If parser_main.mode4_select.value = 1 Then MODE4_1 = True Else MODE4_1 = False
    If parser_main.mode4_select.value = 2 Then MODE4_2 = True Else MODE4_2 = False
    If parser_main.mode4_select.value = 3 Then MODE4_3 = True Else MODE4_3 = False
    If parser_main.mode4_select.value = 4 Then MODE4_4 = True Else MODE4_4 = False
    If parser_main.mode4_select.value = 5 Then MODE4_5 = True Else MODE4_5 = False
    If parser_main.mode4_select.value = "ALL" Then MODE4_ALL = True Else MODE4_ALL = False
    
    If parser_main.mode1_select.value = 0 Then Mode1 = "0"
    If parser_main.mode1_select.value = 1 Then Mode1 = "1"
    If parser_main.mode1_select.value = 2 Then Mode1 = "2"
    If parser_main.mode1_select.value = 3 Then Mode1 = "3"
    If parser_main.mode1_select.value = 4 Then Mode1 = "4"
    If parser_main.mode1_select.value = 5 Then Mode1 = "5"
    If parser_main.mode1_select.value = "ALL" Then Mode1 = "ALL"

    If parser_main.mode2_select.value = 0 Then Mode2 = "0"
    If parser_main.mode2_select.value = 1 Then Mode2 = "1"
    If parser_main.mode2_select.value = 2 Then Mode2 = "2"
    If parser_main.mode2_select.value = 3 Then Mode2 = "3"
    If parser_main.mode2_select.value = 4 Then Mode2 = "4"
    If parser_main.mode2_select.value = 5 Then Mode2 = "5"
    If parser_main.mode2_select.value = "ALL" Then Mode2 = "ALL"

    If parser_main.mode3_select.value = 0 Then Mode3 = "0"
    If parser_main.mode3_select.value = 1 Then Mode3 = "1"
    If parser_main.mode3_select.value = 2 Then Mode3 = "2"
    If parser_main.mode3_select.value = 3 Then Mode3 = "3"
    If parser_main.mode3_select.value = 4 Then Mode3 = "4"
    If parser_main.mode3_select.value = 5 Then Mode3 = "5"
    If parser_main.mode3_select.value = "ALL" Then Mode3 = "ALL"

    If parser_main.mode4_select.value = 0 Then Mode4 = "0"
    If parser_main.mode4_select.value = 1 Then Mode4 = "1"
    If parser_main.mode4_select.value = 2 Then Mode4 = "2"
    If parser_main.mode4_select.value = 3 Then Mode4 = "3"
    If parser_main.mode4_select.value = 4 Then Mode4 = "4"
    If parser_main.mode4_select.value = 5 Then Mode4 = "5"
    If parser_main.mode4_select.value = "ALL" Then Mode4 = "ALL"
    
    VALID_FILE = True
    REM_FAIL = False
    BOGUS_LIMITS = False
    
    If parser_main.modeautodetect.value = True Then AUTODETECT_MODE = True Else AUTODETECT_MODE = False
    If other_options.sel_var_auto.value Then SEL_VAR_AUTO_DET = True Else SEL_VAR_AUTO_DET = False
    
    'test list reference choices
    If references.reference_sheet_option.value = True Then REF_SHEET_OPT = True Else REF_SHEET_OPT = False
    If references.dtool_limfile_option.value = True Then DTOOL_LIM_OPT = True Else DTOOL_LIM_OPT = False
    If references.dlog_file_option.value = True Then LTX_DLOG_OPT = True Else LTX_DLOG_OPT = False
    If references.stdf_option.value = True Then STDF_OPT = True Else STDF_OPT = False
    
    CUST_LINE_FILT_EN = True
    If other_options.custom_line_filter1.value = "" And _
        other_options.custom_line_filter2.value = "" And _
        other_options.custom_line_filter3.value = "" Then
        CUST_LINE_FILT_EN = False
    End If
    
    LEVEL2_SUB_EN = other_options.level2_sub.value
    LEVEL3_SUB_EN = other_options.level2_sub.value
     
    Nth = parser_main.Nth.value
    I8_Selector = parser_main.adpi_selector.value
    
    Call Check_Trial_Period
    If EXPIRED = True Then Exit Function 'added 1.0.2.0
    
    'Color formatting values
    linenum_color = RGB(19, 78, 117)
    tname_color = RGB(12, 84, 34)
    unit_color = RGB(12, 84, 34)
    ll_ul_color = RGB(104, 18, 104)
    vars_color = RGB(102, 9, 9)
    comments_color = RGB(81, 72, 1)
    
    If REF_SHEET_OPT = True Then
    
'        Erase TEST_LIST 'clear prior start
'        f = 0
'        test_item = ref_rng.Offset(f, 0).value ' initialize loop
'        'store test list in an array
'        While test_item <> ""
'
'            test_item = ref_rng.Offset(f, 0).value
'            If test_item <> "" Then
'                ReDim Preserve TEST_LIST(f)
'                TEST_LIST(f) = test_item
'                f = f + 1
'            End If
'
'        Wend
'
'        total_test = f
'
'        If f = 0 Then
'            MsgBox "No test list found on the 'Reference' Sheet! Please check.", vbCritical, "Notification"
'            Exit Function
'        End If
        total_test = UBound(TEST_LIST) + 1

    End If
    
'    If DTOOL_LIM_OPT = True Then
'        Call Parse_Dtool_LimFile
'        total_test = UBound(TEST_LIST) + 1
'    End If
'    If LTX_DLOG_OPT = True Then
'        Call Parse_Dlog_File
'        total_test = UBound(TEST_LIST) + 1
'    End If

    If DTOOL_LIM_OPT = True Or LTX_DLOG_OPT = True Or STDF_OPT = True Then
        total_test = UBound(TEST_LIST) + 1
    End If
    
' ========== from main
    path = parser_main.dir_input
    
    ' Open the folder using it's path.
    With CreateObject("Shell.Application")
        Set Folder = .Namespace(path)
    End With

    ' Check that the folder exists.
    If Folder Is Nothing Then
        MsgBox path & " - Directory not found. Please select a valid directory where your LTX programs are located.", vbExclamation, "Directory ERROR"
        Exit Function
    End If

    ' Return all files, links, and folders in the folder.
    Set Files = Folder.Items

    ' Filter out only text files.
    Files.Filter 64, "*.txt;*.00;*.01;*.02;*.03;*.04;*.05;*.06;*.07;*.08;*.09;*.10;*.11;*.12;*.13;*.14;*.15;*.pm;*.pd;*.qc;*.ck"
        
    ' Step through each text file in the folder.
    
    cell_add = "A2"
    'col_strlin = 0
    col_linenum = 0
    col_tnum = 1
    col_tname = 2
    'col_llunit = 3
    'col_ulunit = 4
    col_ll_val = 3
    col_ul_val = 4
    col_unit = 5
    If FIND_VAR_LIMS_MATCH = True Then
        col_ll = 6 '4
        col_ul = 7 '5
        col_comms = 10 '6
        col_ll_vars = 8
        col_ul_vars = 9
    Else
        col_ll = 6 '4
        col_ul = 7 '5
        col_comms = 8 '6
        col_ll_vars = 9
        col_ul_vars = 10
    End If
    'col_unit = 5 '6
    
    total_line_count = 0
    line_counter = 0
    parser_main.output_log.Text = ""
    
    'Remember time when macro starts
    StartTime = Now
    

    If references.dlog_file_option.value = True Then
        reference_source = Chr(34) & "LTX *.DLOG" & Chr(34) & " file"
    ElseIf references.reference_sheet_option.value = True Then
        reference_source = Chr(34) & "Reference" & Chr(34) & " sheet"
    ElseIf references.stdf_option.value = True Then
        reference_source = Chr(34) & "STDF" & Chr(34) & " file"
    Else
        reference_source = Chr(34) & "Datatool *.lim" & Chr(34) & " file"
    End If

'LOG LOG LOG LOG
    o = 0
    For Each File In Files

        o = o + 1
        file_cnt = o
        Open File.path For Binary Access Read As #1
            ReDim Data(LOF(1))
            Get #1, , Data
        Close #1
        ' Convert the byte array to a text string.
        Text = StrConv(Data, vbUnicode)
        ' Divide the text into individual lines using the carriage return and line feed characters.
        lines = Split(Text, vbCrLf)
        
        If UBound(lines) < 10 Then
            lines = Split(Text, vbLf)
        End If
        
        'if still less than 10 lines
        If UBound(lines) < 10 Then
            
            Post parser_main.output_log, vbCrLf & "NOTE: Your file '" & File & "' doesn't seem to have any line feeds or not a valid LTX program!" & vbCrLf & _
                "Copy your program to Wordpad then save it back to a '*.txt' file." & vbCrLf, False
            
            deletedatasheet (File)
            'Exit Function
            GoTo NEXT_FILE
            
        End If
        
        If Check_If_LTX_Program(lines) = True Then
            total_line_count = total_line_count + UBound(lines) + 1
        End If
        
    Next File
    
    If LINE_SKIP = True Then
        tbox_output = vbCrLf & "***  " & Chr(34) & "GO TO Line Skipping" & Chr(34) & " option enabled." & vbCrLf & _
            "***  If some tests/limits are being jumped over/missed, then disable it in the " & vbCrLf & "***  " & Chr(34) & "Additional Settings" & Chr(34) & " menu via the green asterisk (" & Chr(34) & "*" & Chr(34) & ") button."
        Post parser_main.output_log, vbCrLf & tbox_output & vbCrLf, False
        DoEvents
    Else
        tbox_output = vbCrLf & "***  " & Chr(34) & "GO TO Line Skipping" & Chr(34) & " option disabled." & vbCrLf & _
            "***  If you want to simulate program jumps via GO TO command, then enable it in the " & vbCrLf & "***  " & Chr(34) & "Additional Settings" & Chr(34) & " menu via the green asterisk (" & Chr(34) & "*" & Chr(34) & ") button."
        Post parser_main.output_log, vbCrLf & tbox_output & vbCrLf, False
        DoEvents
    End If
    
    tbox_output = "Found a total of " & o & " file(s)."
    Post parser_main.output_log, vbCrLf & tbox_output & vbCrLf, False
    DoEvents
        
    'Call OptimizeCode_Begin
    'GT_STDF = True
    o = 1 '1.0.7.0
        
    For Each File In Files
            
        'Ensure that this is reset in each file
        If other_options.line_jumping.value = True Then
            LINE_SKIP = True
        Else
            LINE_SKIP = False
        End If

        MODE1_LINE = ""
        MODE2_LINE = ""
        MODE3_LINE = ""
        MODE4_LINE = ""
        PREV_VAR2DLOG = "" '1.1.7.2

        total_limlines = 0 'reset per file
        
        'LOG LOG LOG LOG - 1.0.7.0
        tbox_output = "Parsing file '" & File & "', (" & o & " of " & file_cnt & ")."
        Post parser_main.output_log, vbCrLf & tbox_output, False
        o = o + 1
        DoEvents
        'END END END of LOG

        Per_File_Start = Now
        TOTAL_LIMITS = 0
        
        tests_found = 0
        test_counter = 0
        n = 0
        x = 0
        C = 0
        d = 0
        z = 0
        MODE_FILTER_CNTR = 0 '2/28/19
        
        'delete any existing sheet for overwrite
        deletedatasheet (File)
        
        'Create a new sheet for writing
        With ThisWorkbook
            Set ws = .Sheets.Add(after:=.Sheets(.Sheets.count))
            ws.Name = File
        End With
        
        Set ws = ActiveSheet
        Set rng = ws.range(cell_add)
        
        'Write column headers (Tname, LL, UL, Unit)
        rng.offset(-1, 0).value = "Line #"
        rng.offset(-1, 1).value = "Tnum"
        rng.offset(-1, 2).value = "Test Name"
        rng.offset(-1, 3).value = "Lower Limit"
        rng.offset(-1, 4).value = "Upper Limit"
        rng.offset(-1, 5).value = "Units"
        rng.offset(-1, 6).value = "LL Extracted"
        rng.offset(-1, 7).value = "UL Extracted"
        
        'color formatting
        Worksheets(ws.Name).range("A1:K1").Interior.Color = RGB(14, 97, 130)
        Worksheets(ws.Name).range("A1:K1").Font.Color = vbWhite
        
        Worksheets(ws.Name).range("A2:A1500").Font.Color = linenum_color
        Worksheets(ws.Name).range("C2:C1500").Font.Color = tname_color
        Worksheets(ws.Name).range("F2:F1500").Font.Color = unit_color
        Worksheets(ws.Name).range("G2:H1500").Font.Color = ll_ul_color
        Worksheets(ws.Name).range("I2:J1500").Font.Color = vars_color
        Worksheets(ws.Name).range("K2:K1500").Font.Color = comments_color
        
        If FIND_VAR_LIMS_MATCH = True Then
            rng.offset(-1, 10).value = "Remarks"
            rng.offset(-1, 8).value = "LL Variable Instances"
            rng.offset(-1, 9).value = "UL Variable Instances"
        Else
            rng.offset(-1, 8).value = "Remarks"
        End If
      
        range(cell_add).offset(-1, 0).EntireRow.Font.Bold = True
        
        Worksheets(ws.Name).Columns("A").ColumnWidth = 6.5
        Worksheets(ws.Name).Columns("B").ColumnWidth = 7
        Worksheets(ws.Name).Columns("C").ColumnWidth = 50
        Worksheets(ws.Name).Columns("D").ColumnWidth = 10.6
        Worksheets(ws.Name).Columns("E").ColumnWidth = 10.6
        Worksheets(ws.Name).Columns("F").ColumnWidth = 8
        Worksheets(ws.Name).Columns("G").ColumnWidth = 11.5
        Worksheets(ws.Name).Columns("H").ColumnWidth = 11.5
        Worksheets(ws.Name).Columns("I").ColumnWidth = 18
        Worksheets(ws.Name).Columns("J").ColumnWidth = 18
        Worksheets(ws.Name).Columns("K").ColumnWidth = 80
        ActiveWindow.Zoom = 80
        
        Call FreezeCell ' Freeze pane
        Application.GoTo ActiveSheet.range("A2"), True
        
        ' Read all of the text into a byte array.
        Open File.path For Binary Access Read As #1
            ReDim Data(LOF(1))
            Get #1, , Data
        Close #1
        
        ' Convert the byte array to a text string.
        Text = StrConv(Data, vbUnicode)
        
        ' Divide the text into individual lines using the carriage return and line feed characters.
        lines = Split(Text, vbCrLf)
        
        If UBound(lines) < 10 Then
            
            lines = Split(Text, vbLf)
            
        End If
        
        'if still less than 10 lines
        If UBound(lines) < 10 Then
            
            Post parser_main.output_log, vbCrLf & "NOTE: Your file '" & File & "' doesn't seem to have any line feeds or not a valid LTX program!" & vbCrLf & _
                "Copy your program to Wordpad then save it back to a '*.txt' file." & vbCrLf, False
            
            deletedatasheet (File)
            'Exit Function
            GoTo NEXT_FILE
            
        End If

        If Check_If_LTX_Program(lines) = False Then
            deletedatasheet (File)
            Post parser_main.output_log, vbCrLf & "NOTE: Your file '" & File & "' doesn't seem to be a valid LTX program! Parsing skipped." & vbCrLf, False
            VALID_FILE = False
            GoTo NEXT_FILE
        End If
        
        If IsVarArrayEmpty(VAR_S) = False Then Erase VAR_S ' clear contents
        If IsVarArrayEmpty(FILTERED_TNUMS) = False Then Erase FILTERED_TNUMS
        If AUTODETECT_MODE = True Then Call Auto_Detect_Modes(lines) '3/1/19
        If SEL_VAR_AUTO_DET = True Then Call Detect_Lim_Selectors(lines) '1.0.1.6
        
        'Message - Prescan
        tbox_output = "Searching/pre-loading SUBs pointed by MODEs and variables..."
        Post parser_main.output_log, vbCrLf & tbox_output, False
        DoEvents
        
        For x = 0 To UBound(lines)
            'mark subs not needed - 1.0.4.4
            Line = Trim(lines(x))
                        
            parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "]" _
                                & " - Pre-scanning [line: (" & x + 1 & ") of " & UBound(lines) + 1 & "]"
            If (x Mod 200 = 0) Then
                DoEvents
            End If
            
            If Line <> "" Then
                'added to mark subs not needed 2/28/19
                If AUTODETECT_MODE = True Then
                    If InStr(1, Line, " MODE") > 0 And InStr(1, Line, " GO ") > 0 And (InStr(1, Line, " SUB ") > 0 Or InStr(1, Line, " TO ") > 0) Then
                        Call Mode_Filter_Start(Line, lines)
                    End If
                End If
                
                If IsVarArrayEmpty(VAR_S) = False Then
                    For var_i = 0 To UBound(VAR_S)
                        If InStr(1, Line, VAR_S(var_i)) > 0 And VAR_S(var_i) <> "" And InStr(1, Line, " GO ") > 0 And (InStr(1, Line, " SUB ") > 0 Or InStr(1, Line, " TO ") > 0) Then
                            Call Custom_Var_Filter_Start(Line, lines)
                        End If
                    Next var_i
                End If
                
                If AUTODETECT_MODE = True Or SEL_VAR_AUTO_DET = True Then
                    Call Mark_Lines_ON_func(Line, lines)
                End If
                
                '1.1.2.8
                Call Read_Data_Array(Line, lines, x)
                
                '1.1.3.0
                Call Load_Vars_with_TNUMs(Line, lines, x)
                
                '1.1.4.0 - load subs that are not conditional
                If InStr(1, Line, " IF") = 0 And InStr(1, Line, " THEN ") = 0 And (InStr(1, Line, " GO ") > 0 Or InStr(1, Line, " SUB ") > 0) And x < 150 Then
                    Call Load_Subs(Line, lines)
                End If
            
            End If
            
            If Cancel_Exec = True Then
                tbox_output = vbCrLf & vbCrLf & "==============================" _
                                     & vbCrLf & "  ** PROGRAM EXECUTION WAS CANCELED! **" _
                                     & vbCrLf & "==============================" & vbCrLf
                If CANCELED_Displayed = False Then
                    Post parser_main.output_log, vbCrLf & tbox_output, False
                    CANCELED_Displayed = True
                End If
                DoEvents
                Exit Function
            End If
            
        Next x
        
        'Message - Post Scan
        tbox_output = " - Done." & vbCrLf
        Post parser_main.output_log, tbox_output, False
        DoEvents
        
        search_start = 0
'############# Look for each test on the entire program ################
        For Each test In TEST_LIST
        
            LL_PREV_INDEX = 0 '1.1.8.0
            UL_PREV_INDEX = 0 '1.1.8.0
        
            LINENUM_DUPLICATE = False
            LIMLINE_DUPLICATE = False
            TEST_FOUND = False
            test_counter = test_counter + 1
            
            If test = "X DIE LOCATION" Or test = "Y DIE LOCATION" Then GoTo NEXT_TEST ' 1.1.5.8 - no need to search as these will never be found
            
            '1.0.5.6
            If IsVarArrayEmpty(Duplicate_Line_Collector) = False Then
                For s = 0 To UBound(Duplicate_Line_Collector)
                    If Duplicate_Line_Collector(s) = test Then
                        LINENUM_DUPLICATE = True '1.0.5.8
                        GoTo NEXT_TEST
                    End If
                Next s
            End If
            
            'ADPI/STA CLARA FORMAT
            Call Extract_Limits_from_Array(I8_Selector, lines)
            
            'remove any leading and trailing spaces
            test = Trim(test)
            
            '===================================================================================================================
            '1.1.6.9 to 7.1 - Skip search if string is not in the "Text" var (whole program)
            TNAME_DUPLICATE = False
            If IsVarArrayEmpty(TNAME_COLLECTOR) = False Then
                For s = 0 To UBound(TNAME_COLLECTOR)
                    If TNAME_COLLECTOR(s) = test Then
                        TNAME_DUPLICATE = True
                    End If
                Next s
            End If
            
'            If GT_STDF = True Then
'
'                'GT test list appends the tnum and the unit on the test name
'                '19.0 O/P ERROR @ VINL=0.8V [LSB]
'                'Need to remove the xx.xx affix and [unit] suffix prior comparison
'                'find the 1st space
'
'                u = InStr(1, test, " ") ' location of the 1st space
'                'trim down the test number from the line
'                search_str = Mid(test, u + 1, Len(test) - u)
'                v = InStr(1, search_str, "[")
'                b = InStr(v + 1, search_str, "[")
'
'                If v <> 0 And b = 0 And v >= 2 Then
'                    'remove the "[]"
'                    search_str = Trim(Mid(search_str, 1, v - 2)) ' -2 char & space
'                ElseIf b <> 0 Then
'                    v = InStr(b + 1, search_str, "[") ' check if there's a 3rd "["
'                    If v = 0 Then
'                        search_str = Trim(Mid(search_str, 1, b - 2)) '-2 char & space
'                    End If
'                End If
'
'                y = InStr(1, Text, search_str)
'
'                If y = 0 And v = 0 Then
'                    TEST_FOUND = False
'                    GoTo NEXT_TEST
'                ElseIf y <> 0 And InStr(y + 1, Text, search_str) = 0 And TNAME_DUPLICATE = True Then 'no other occurrence of the test
'                    TEST_FOUND = False
'                    GoTo NEXT_TEST
'                End If
'
'            Else
                
                y = InStr(1, Text, test)
            
                If y = 0 Then 'try GT format
                
                    u = InStr(1, test, " ") ' location of the 1st space
                    'trim down the test number from the line
                    search_str = Mid(test, u + 1, Len(test) - u)
                    v = InStr(1, search_str, "[")
                    b = InStr(v + 1, search_str, "[")
                    
                    If v <> 0 And b = 0 And v >= 2 Then
                        'remove the "[]"
                        search_str = Trim(Mid(search_str, 1, v - 2)) ' -2 char & space
                    ElseIf b <> 0 Then
                        v = InStr(b + 1, search_str, "[") ' check if there's a 3rd "["
                        If v = 0 Then
                            search_str = Trim(Mid(search_str, 1, b - 2)) '-2 char & space
                        End If
                    End If
                    
                    w = InStr(1, Text, search_str)
                    
                    If w = 0 Then
                        TEST_FOUND = False
                        GoTo NEXT_TEST
                    ElseIf w <> 0 And InStr(w + 1, Text, search_str) = 0 And TNAME_DUPLICATE = True Then 'no other occurrence of the test
                        TEST_FOUND = False
                        GoTo NEXT_TEST
                    End If
                
                'if y is not 0
                ElseIf y <> 0 And InStr(y + 1, Text, test) = 0 And TNAME_DUPLICATE = True Then 'no other occurrence of the test
                    TEST_FOUND = False
                    GoTo NEXT_TEST
                
                End If
                
'            End If
            '======================= 1.1.7.1 ===================================================================================

' Step through each line of text.
            For x = search_start To UBound(lines)
                
                'remove any leading and trailing spaces
                'test = Trim(test)
                
                'If test = "FS ADJ ERROR" Then
                '    Debug.Print ("")
                'End If
                LINENUM_DUPLICATE = False
                
                VAR2DLOG_MODDED = False
                LIM_INDEX = 0
                linenum = ""
                
                If Cancel_Exec = True Then
                    'LOG LOG LOG LOG
                    tbox_output = vbCrLf & vbCrLf & "==============================" _
                                         & vbCrLf & "  ** PROGRAM EXECUTION WAS CANCELED! **" _
                                         & vbCrLf & "==============================" & vbCrLf
                    If CANCELED_Displayed = False Then
                        Post parser_main.output_log, vbCrLf & tbox_output, False
                        CANCELED_Displayed = True
                    End If
                    DoEvents
                    Exit Function
                    'END END END of LOG
                End If
                
                'LOG LOG LOG LOG
'                If x Mod 100 = 0 Then elesi = " /"
'                If x Mod 200 = 0 Then elesi = " \"
'                If x Mod 300 = 0 Then elesi = " --"
'                If x Mod 400 = 0 Then elesi = " --"
                
                tbox_output = "Processing test(s) from " & reference_source & ", # (" & test_counter & ") of " & total_test & "." & vbCrLf & "Searching for test parameter " & Chr(34) & test & Chr(34) & vbCrLf & "Scanning line#" & x
                Post parser_main.output_log, tbox_output, True
                DoEvents
'                If test_counter = total_test Then
'                    tbox_output = "Processing test(s) from " & reference_source & ", # (" & test_counter & ") of " & total_test & " - 100%. " _
'                        & vbCrLf & "Test Parameter Search: Complete." _
'                        & vbCrLf & "Found a total of " & tests_found & "/" & test_counter & " test parameters and " & TOTAL_LIMITS & " limits." _
'                        & vbCrLf & "Number of Test(s) missed: " & test_counter - tests_found
'                    Post parser_main.output_log, tbox_output & vbCrLf, True
'                    DoEvents
'                End If
                
                'END END END of LOG
                
                ' Remove any leading or trailing spaces.
                Line = Trim(lines(x))
                               
'                'added to mark subs not needed 2/28/19
'                If InStr(1, Line, " MODE") > 0 And InStr(1, Line, " GO ") > 0 And InStr(1, Line, " SUB ") > 0 Then
'                    Call Mode_Filter_Start(Line, lines)
'                End If
                
                'Detect if the entire line is commented out
                'Do not bother if the line is a comment to save time
                s = InStr(1, Line, " REM")
                t = InStr(1, Line, "\")
                If s > 0 And t = 0 And s < 13 Then ' 13 chars after REM
                    COMMENT_FLAG = True
                Else
                    COMMENT_FLAG = False
                End If
                
                If COMMENT_FLAG = False And test <> "" Then
                
                    Call Custom_Line_Filter(Line, strline) '1.0.1.0 - remove lines with the specified filter string (other options)
                    
                    Line = strline
                
                    'Check if line contaings "DLOG"
                    Check_Line_If_Dlog (Line)
                      
'                    'TNUM ONLY
'                    comma = InStr(1, Line, ",")
'                    backslash = InStr(1, Line, "\")
'                    teststr = InStr(1, Line, "TEST #")
'                    If teststr > 0 Then
'                        TNUM = "" 'clear everytime "TEST #" is found
'                        If (comma > backslash) Or (comma = 0 And backslash > 0) Then
'                            'Trim until the \ REM
'                            tnum_line = Mid(Line, 1, backslash)
'                            If (Strip(Getstring(tnum_line, "# "), True)) <> "" And teststr > 0 Then
'                                TNUM = Strip(Getstring(tnum_line, "# "), True)
'                                'Rng.Offset(n, col_tnum).Value = tnum1
'                            End If
'                        ElseIf comma = 0 And backslash = 0 Then
'                            s = InStr(1, Line, "#")
'                            tnum_line = Mid(Line, s + 1, Len(Line) - s)
'                            TNUM = Trim(tnum_line)
'                            'Rng.Offset(n, col_tnum).Value = ""
'                        End If
'                        ' "+" character detected prior REM so probably tnum is a variable
'                        s = InStr(1, Line, "+")
'                        If s > 0 And s < backslash Then
'                            TNUM = ""
'                        End If
'                    End If
'                    'END OF TNUM
                    
                    If CURR_LINE_DLOG = True Then
                    
                        'Check if the line contains the test name
                        s = InStr(1, Line, Chr(34) & test & Chr(34))
                        If s = 0 Then 'try if there's a leading or trailing space
                            s = InStr(1, Line, Chr(34) & " " & test & Chr(34))
                        End If
                        
                        If s = 0 Then 'try if there's a leading or trailing space
                            s = InStr(1, Line, Chr(34) & " " & test & " " & Chr(34))
                        End If
                        
                        If s = 0 Then 'try if there's a leading or trailing space
                            s = InStr(1, Line, test & " " & Chr(34))
                        End If
                        
                        'in case the test in exensio is truncated to 40 characters 'ver. 9.9.9
                        If s = 0 And Len(test) = 40 And InStr(1, Line, " DLOG ") > 0 And (InStr(1, Line, " REM ") > 6 Or InStr(1, Line, " REM ") = 0) Then
                             s = InStr(1, Line, Chr(34) & test)
                             If s = 0 Then
                                s = InStr(1, Line, Chr(34) & " " & test)
                             End If
                        End If
                        
    'GT Exported test list:
    
                        'If linenum = "7180" Then
                        '    Debug.Print ""
                        'End If
                            
                        If s = 0 Then 'And GT_STDF = True Then
                        
                            'GT test list appends the tnum and the unit on the test name
                            '19.0 O/P ERROR @ VINL=0.8V [LSB]
                            'Need to remove the xx.xx affix and [unit] suffix prior comparison
                            'find the 1st space
    
                            u = InStr(1, test, " ") ' location of the 1st space
                            'trim down the test number from the line
                            search_str = Mid(test, u + 1, Len(test) - u)
                            v = InStr(1, search_str, "[")
                            b = InStr(v + 1, search_str, "[")
                            
                            If v <> 0 And b = 0 And v >= 2 Then
                                'remove the "[]"
                                search_str = Trim(Mid(search_str, 1, v - 2)) ' -2 char & space
                            ElseIf b <> 0 Then
                                v = InStr(b + 1, search_str, "[") ' check if there's a 3rd "["
                                If v = 0 Then
                                    search_str = Trim(Mid(search_str, 1, b - 2)) '-2 char & space
                                End If
                            End If
                            
                            s = InStr(1, Line, Chr(34) & search_str & Chr(34)) + InStr(1, Line, Chr(34) & " " & search_str & Chr(34)) + InStr(1, Line, Chr(34) & " " & search_str & " " & Chr(34)) _
                                + InStr(1, Line, Chr(34) & search_str & " " & Chr(34))
                            
                        End If
                        
                        If s > 0 And CURR_LINE_DLOG = True Or test = Trim(Getstring(Line, """")) Then
                            
                            'DoEvents
                            
                            DLOG_LINE = Line
                            linenum = Trim(line_num)
                            
                            '1.1.0.9
                            dlog_linenum = Get_LineNum(Line)
                                                            
'                            If linenum = "56670" Then
'                                Debug.Print ""
'                            End If
                            
                            l = 0
                            If C > 0 Then
                                For j = 0 To UBound(LINENUM_COLLECTOR)
                                    If linenum = LINENUM_COLLECTOR(j) Then
                                        l = l + 1
                                    End If
                                    If l > 0 Then ' means that line num is already present
                                        LINENUM_DUPLICATE = True
                                        GoTo NEXT_LINE '1.0.5.6
                                    Else
                                        LINENUM_DUPLICATE = False
                                    End If
                                Next j
                            End If
                            
                            '1.1.2.0 - if DLOG line is conditional, the limits can be reused.
                            l = InStr(1, Line, " IF ")
                            b = InStr(1, Line, " THEN ")
                            v = InStr(1, Line, " DLOG ")
                            If l <> 0 And b <> 0 And v <> 0 Then
                                If l < b And b < v Then
                                    CONDITIONAL_DLOG = True
                                End If
                            Else
                                CONDITIONAL_DLOG = False
                            End If
                            
                            Call Search_For_Lim_Lines(Line, x, lines)
                            
                            '1.1.3.4
                            If LIM_LINE = "" And LIM_INDEX = 0 Then
                                Call Search_For_2nd_Var2dlog(lines, x)
                            End If
                            
                            l = 0
                            LIMLINE_DUPLICATE = False
                            If d > 0 And LIM_LINE <> "" Then
                                For j = 0 To UBound(LimLine_Collector)
                                    If Trim(Get_LineNum(LIM_LINE)) = LimLine_Collector(j) Then
                                        l = l + 1
                                    End If
                                    If l > 0 Then ' means that line num is already present
                                        LIMLINE_DUPLICATE = True
                                    Else
                                        LIMLINE_DUPLICATE = False
                                    End If
                                Next j
                                If PREV_VAR2DLOG <> CURR_VAR2DLOG Then LIMLINE_DUPLICATE = False ' 1.1.7.2
                            End If

                            'Blank the limit line if it was already used in previous tests
                            If LIMLINE_DUPLICATE = True And SUB_LINES_INDEX = 0 And CONDITIONAL_DLOG = False Then LIM_LINE = ""
                            
                            '1.0.8.7 - loop detection
                            If LIMLINE_DUPLICATE = True Or (LIM_LINE = "" And LIM_INDEX = 0) Then '1.1.3.9 - added lim_index
                                If Is_Within_Loop(lines, x, VAR2DLOG_COMMENT, LIMLINE_DUPLICATE) = True Then
                                    LIMLINE_DUPLICATE = False
                                    Call Search_For_Lim_Lines(Line, x, lines) ' make another search
                                End If
                            End If
                            
                            If LIM_INDEX = 0 And LINENUM_DUPLICATE = False Then
                            
                                TEST_FOUND = True
                                
                                'If GT_STDF = True Then DLOG_LINE = test
                                DLOG_LINE = test
                            
                                Call Mode_Filter(LIM_LINE, LIM_LINE)
                                
                                If LIM_LINE <> "" Then
                                
                                    'Call Remove_Extra_Mode_Conditions(LIM_LINE, LIM_LINE) 'removed 1.0.1.1
                                    
                                    s = InStr(1, LIM_LINE, " OR ")
                                    t = InStr(1, LIM_LINE, " AND ")
                                    If s > 0 And t = 0 Then
                                        UTL = Trim(Getstring(LIM_LINE, ">"))
                                        LTL = Trim(Getstring(LIM_LINE, "<"))
                                    ElseIf t > 0 And s = 0 Then
                                        UTL = Trim(Getstring(LIM_LINE, "<"))
                                        LTL = Trim(Getstring(LIM_LINE, ">"))
                                    Else 'default
                                        UTL = Trim(Getstring(LIM_LINE, ">"))
                                        LTL = Trim(Getstring(LIM_LINE, "<"))
                                    End If
                                    
                                    LIM_LINE_COMM = LIM_LINE

                                    test_unit = UNIT2DLOG
                                    UTL_Val = CStr(Evaluate(Convert_Units(UTL, UNIT2DLOG)))
                                    LTL_Val = CStr(Evaluate(Convert_Units(LTL, UNIT2DLOG)))
                                    
                                    If InStr(1, UTL_Val, "Error") > 0 Then
                                        UTL_Val = Strip(UTL, True)
                                    End If
                                    If InStr(1, LTL_Val, "Error") > 0 Then
                                        LTL_Val = Strip(LTL, True)
                                    End If
                                    
                                    'Write decimals on test numbers A LA LTX datalog
                                    If DTOOL_LIM_OPT = True Or STDF_OPT = True Then
                                        tnum = Autofill_Tnums_with_Ref(x, lines) 'just to obtain tnum 1st
                                        tnum = TEST_LIST_TNUM(test_counter - 1)
                                        test_unit = TEST_LIST_UNIT(test_counter - 1)
                                    Else
                                        tnum = Autofill_Tnums_with_Ref(x, lines)
                                    End If
                                    rng.offset(n, col_tnum).NumberFormat = "@"
                                    
                                    If FIND_VAR_LIMS_MATCH = True Then 'search for variable limits
                                                                         
                                        LIM_VARS_INDEX = 0 'reset
                                        Call Search_Limits_Vars(UTL, lines, x, True, False)
                                        If LIM_VARS_INDEX > 0 Then UTL_Val = ""
                                                                              
                                        LIM_VARS_INDEX = 0 'reset
                                        Call Search_Limits_Vars(LTL, lines, x, False, True)
                                        If LIM_VARS_INDEX > 0 Then LTL_Val = ""
                                        'PREV_INDEX = x

                                    End If 'search for variable limits
                                    
                                    If FIND_VAR_LIMS_MATCH = True Then
                                        If UTL_Val = "" And STOP_WHEN_FOUND = True Then
                                            UTL_Val = UTL_Val1
                                            UTL_unit = UTL_unit1
                                        End If
                                        If LTL_Val = "" And STOP_WHEN_FOUND = True Then
                                            LTL_Val = LTL_Val1
                                            LTL_unit = LTL_unit1
                                        End If
                                        UTL_Val1 = ""
                                        LTL_Val1 = ""
                                        UTL_unit1 = ""
                                        LTL_unit1 = ""
                                    End If
                                    
                                    If FIND_VAR_LIMS_MATCH = True Then
                                        '2nd level of substitution 1.0.0.5
                                        If LEVEL2_SUB_EN = True Then
                                            If InStr(1, LTL_Val, "'=") > 0 Then
                                                LIM_VARS_INDEX = 0 'reset
                                                LTL = Mid(LTL_Val, 3, Len(LTL_Val))
                                                Call Search_Limits_Vars(LTL, lines, LL_PREV_INDEX, False, True)
                                                LTL_Val = LTL_Val1
                                                LTL_Val1 = ""
                                                LTL_unit1 = ""
                                            End If
                                            
                                            If InStr(1, UTL_Val, "'=") > 0 Then
                                                LIM_VARS_INDEX = 0 'reset
                                                UTL = Mid(UTL_Val, 3, Len(UTL_Val))
                                                Call Search_Limits_Vars(UTL, lines, UL_PREV_INDEX, True, False)
                                                UTL_Val = UTL_Val1
                                                UTL_Val1 = ""
                                                UTL_unit1 = ""
                                            End If ' end of 2nd level
                                        End If
                                        
                                        '3rd level of substitution
                                        If LEVEL3_SUB_EN = True Then
                                            If InStr(1, LTL_Val, "'=") > 0 Then
                                                LTL = Mid(LTL_Val, 3, Len(LTL_Val))
                                                Call Search_Limits_Vars(LTL, lines, LL_PREV_INDEX, False, True)
                                                LTL_Val = LTL_Val1
                                                LTL_Val1 = ""
                                                LTL_unit1 = ""
                                            End If
    
                                            If InStr(1, UTL_Val, "'=") > 0 Then
                                                UTL = Mid(UTL_Val, 3, Len(UTL_Val))
                                                Call Search_Limits_Vars(UTL, lines, UL_PREV_INDEX, True, False)
                                                UTL_Val = UTL_Val1
                                                UTL_Val1 = ""
                                                UTL_unit1 = ""
                                            End If ' end of 3rd level
                                        End If
                                    End If
                                    
                                    Call Assess_Comments
                                    Call Gen_Tname_Comment
                                    
                                    'Collect linenumbers to check for redundancy - for dlog line
                                    ReDim Preserve LINENUM_COLLECTOR(C)
                                    LINENUM_COLLECTOR(C) = linenum
                                    C = C + 1
                                    
                                    'Collect limit line numbers to check for redundancy
                                    ReDim Preserve LimLine_Collector(d)
                                    LimLine_Collector(d) = Trim(Get_LineNum(LIM_LINE))
                                    total_limlines = total_limlines + 1
                                    d = d + 1
                                    
                                    '1.1.2.1 - erase contents of limline collector after certain #
                                    'too many items in array may cause slow down if there's many parameters
                                    If UBound(LimLine_Collector) > 20 And IsVarArrayEmpty(LimLine_Collector) = False Then
                                        Erase LimLine_Collector
                                        d = 0 'reset indexing
                                    End If
                                    
                                    'Remove application error when "<>" is encountered on the limits
                                    If InStr(1, UTL_Val, "<") <> 0 Or InStr(1, UTL_Val, ">") <> 0 Then
                                        UTL_Val = ""
                                        rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                        rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                    End If
                                    
                                    If InStr(1, LTL_Val, "<") <> 0 Or InStr(1, LTL_Val, ">") <> 0 Then
                                        LTL_Val = ""
                                        rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                        rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                    End If
                                    
                                    'Gray out cells of limits using "<>"
                                    If (UTL_Val = LTL_Val) And UTL_Val <> "" Then
                                        rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                        rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                    End If
                                    
                                    'Highlight limits if LTL > UTL
                                    BOGUS_LIMITS = False
                                    If IsNumeric(LTL_Val) = True And IsNumeric(UTL_Val) = True Then
                                        If Evaluate(LTL_Val) > Evaluate(UTL_Val) Then
                                            rng.offset(n, col_ll_val).Interior.ColorIndex = 38
                                            rng.offset(n, col_ul_val).Interior.ColorIndex = 38
                                            'rng.Offset(n, col_ll_val).AddComment Text:="Lower limit is greater than the upper limit. Please check program conditions."
                                            'rng.Offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                            BOGUS_LIMITS = True
                                            Comments = "Please check the limit condition, looks like it will never FAIL!."
                                        End If
                                    Else
                                        BOGUS_LIMITS = False
                                    End If
                                    
                                    Call Limits_Counter(LTL_Val, UTL_Val) '1.0.2.7
      
                                    rng.offset(n, col_linenum).value = linenum
                                    rng.offset(n, col_tnum).value = tnum
                                    rng.offset(n, col_tname).NumberFormat = "@"
                                    rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                        rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                        rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                    rng.offset(n, col_ul_val).value = UTL_Val
                                    rng.offset(n, col_ll_val).value = LTL_Val
                                    If UTL_Val <> "" And UTL_note <> "" Then
                                        rng.offset(n, col_ul_val).AddComment Text:=UTL_note
                                        rng.offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                    End If
                                    If LTL_Val <> "" And LTL_note <> "" Then
                                        rng.offset(n, col_ll_val).AddComment Text:=LTL_note
                                        rng.offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                    End If
                                    rng.offset(n, col_unit).value = test_unit
                                    rng.offset(n, col_ul).value = UTL
                                    rng.offset(n, col_ll).value = LTL
                
                                    rng.offset(n, col_comms).value = Comments
                                    If UTL <> "" And LTL <> "" Then
                                        rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                        rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                    ElseIf UTL <> "" And LTL = "" Then
                                        rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                    ElseIf UTL = "" And LTL <> "" Then
                                        rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                    Else
                                        rng.offset(n, col_ll_vars).value = ""
                                        rng.offset(n, col_ul_vars).value = ""
                                    End If
                                    
                                    
                                    'Save Data for the DUPLICATE cases*********
                                    '1.0.8.8
                                    ReDim Preserve LINENUM_COLLECTOR(n)
                                    LINENUM_COLLECTOR(n) = linenum
                                    
                                    ReDim Preserve TNAME_COLLECTOR(n)
                                    TNAME_COLLECTOR(n) = DLOG_LINE
                                    
                                    ReDim Preserve LL_COLLECTOR(n)
                                    LL_COLLECTOR(n) = LTL_Val
                                    
                                    ReDim Preserve UL_COLLECTOR(n)
                                    UL_COLLECTOR(n) = UTL_Val
                                    
                                    ReDim Preserve UNIT_COLLECTOR(n)
                                    UNIT_COLLECTOR(n) = test_unit
                                    '******************************************
                
                                    n = n + 1 'advance to next row
                                    tests_found = tests_found + 1
                
                                    'clear once written
                                    tnum = ""
                                    TNAME_COMMENT = ""
                                    COMMENTS_UL = ""
                                    COMMENTS_LL = ""
                                    Comments = ""
                                    UTL = ""
                                    LTL = ""
                                    UTL_Val = ""
                                    LTL_Val = ""
                                    UTL_note = ""
                                    LTL_note = ""
                                    test_unit = ""
                
                                    Call Clean_up_vars 'clear limit vars
                                    
                                    search_start = x
                                    
                                    GoTo NEXT_TEST ' exit line loop
                                
                                ElseIf DLOG_LINE <> "" Then ' just write the dlog name without the limits
                                    
                                    'If GT_STDF = True Then DLOG_LINE = test
                                    DLOG_LINE = test
                                    test_unit = UNIT2DLOG
                                    
                                    Call Assess_Comments
                                    Call Gen_Tname_Comment
                                    
                                    'Collect linenumbers to check for redundancy
                                    ReDim Preserve LINENUM_COLLECTOR(C)
                                    LINENUM_COLLECTOR(C) = linenum
                                    C = C + 1
                                    
                                    Call Limits_Counter(LTL_Val, UTL_Val) '1.0.2.7
                                    
                                    'Write decimals on test numbers A LA LTX datalog
                                    If DTOOL_LIM_OPT = True Or STDF_OPT = True Then
                                        tnum = Autofill_Tnums_with_Ref(x, lines) 'just to obtain tnum 1st
                                        tnum = TEST_LIST_TNUM(test_counter - 1)
                                        test_unit = TEST_LIST_UNIT(test_counter - 1)
                                    Else
                                        tnum = Autofill_Tnums_with_Ref(x, lines)
                                    End If
                                    rng.offset(n, col_tnum).NumberFormat = "@"
                     
                                    rng.offset(n, col_linenum).value = linenum
                                    rng.offset(n, col_tnum).value = tnum
                                    rng.offset(n, col_tname).NumberFormat = "@"
                                    rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                        rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                        rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                    rng.offset(n, col_ul_val).value = UTL_Val
                                    rng.offset(n, col_ll_val).value = LTL_Val
                                    If UTL_Val <> "" And UTL_note <> "" Then
                                        rng.offset(n, col_ul_val).AddComment Text:=UTL_note
                                        rng.offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                    End If
                                    If LTL_Val <> "" And LTL_note <> "" Then
                                        rng.offset(n, col_ll_val).AddComment Text:=LTL_note
                                        rng.offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                    End If
                                    
                                    rng.offset(n, col_unit).value = test_unit
                                    rng.offset(n, col_ul).value = UTL
                                    rng.offset(n, col_ll).value = LTL
                
                                    rng.offset(n, col_comms).value = Comments
                                    If UTL <> "" And LTL <> "" Then
                                        rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                        rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                    ElseIf UTL <> "" And LTL = "" Then
                                        rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                    ElseIf UTL = "" And LTL <> "" Then
                                        rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                    Else
                                        rng.offset(n, col_ll_vars).value = ""
                                        rng.offset(n, col_ul_vars).value = ""
                                    End If
                                    
                                    'Save Data for the DUPLICATE cases*********
                                    '1.0.8.8
                                    ReDim Preserve LINENUM_COLLECTOR(n)
                                    LINENUM_COLLECTOR(n) = linenum
                                    
                                    ReDim Preserve TNAME_COLLECTOR(n)
                                    TNAME_COLLECTOR(n) = DLOG_LINE
                                    
                                    ReDim Preserve LL_COLLECTOR(n)
                                    LL_COLLECTOR(n) = LTL_Val
                                    
                                    ReDim Preserve UL_COLLECTOR(n)
                                    UL_COLLECTOR(n) = UTL_Val
                                    
                                    ReDim Preserve UNIT_COLLECTOR(n)
                                    UNIT_COLLECTOR(n) = test_unit
                                    '******************************************
                
                                    n = n + 1 'advance to next row
                                    tests_found = tests_found + 1
                
                                    'clear once written
                                    tnum = ""
                                    TNAME_COMMENT = ""
                                    COMMENTS_UL = ""
                                    COMMENTS_LL = ""
                                    Comments = ""
                                    UTL = ""
                                    LTL = ""
                                    UTL_Val = ""
                                    LTL_Val = ""
                                    UTL_note = ""
                                    LTL_note = ""
                                    test_unit = ""
                
                                    Call Clean_up_vars 'clear limit vars
                                    
                                    search_start = x
                                    
                                    GoTo NEXT_TEST ' exit line loop
                                    
                                End If
                            
                            ElseIf LIM_INDEX > 0 And LINENUM_DUPLICATE = False Then
                            'ElseIf LIM_INDEX > 0 Then
                            
                                TEST_FOUND = True
                                
                                'If GT_STDF = True Then DLOG_LINE = test
                                DLOG_LINE = test
                            
                                'For i = 0 To UBound(LIM_LINE_ARR2)
                                For i = UBound(LIM_LINE_ARR2) To LBound(LIM_LINE_ARR2) Step -1 'reversed logging - 1.0.5.4
                                
                                    l = 0
                                    LIMLINE_DUPLICATE = False
                                    If d > 0 And LIM_LINE_ARR2(i) <> "" Then
                                        For j = 0 To UBound(LimLine_Collector)
                                            If Trim(Get_LineNum(LIM_LINE_ARR2(i))) = LimLine_Collector(j) Then
                                                l = l + 1
                                            End If
                                            If l > 0 Then ' means that line num is already present
                                                LIMLINE_DUPLICATE = True
                                            Else
                                                LIMLINE_DUPLICATE = False
                                            End If
                                        Next j
                                        If PREV_VAR2DLOG <> CURR_VAR2DLOG Then LIMLINE_DUPLICATE = False ' 1.1.7.2
                                    End If
                                    
'                                    '1.1.2.0 - if DLOG line is conditional, the limits can be reused.
'                                    l = InStr(1, Line, " IF ")
'                                    b = InStr(1, Line, " THEN ")
'                                    v = InStr(1, Line, " DLOG ")
'                                    If l <> 0 And b <> 0 And v <> 0 Then
'                                        If l < b And b < v Then
'                                            CONDITIONAL_DLOG = True
'                                        End If
'                                    Else
'                                        CONDITIONAL_DLOG = False
'                                    End If
                                    
                                    'Blank the limit line if it was already used in previous tests
                                    If LIMLINE_DUPLICATE = True And SUB_LINES_INDEX = 0 And CONDITIONAL_DLOG = False Then LIM_LINE_ARR2(i) = ""
                                
                                    Call Mode_Filter(CStr(LIM_LINE_ARR2(i)), output)
                                    
                                    LIM_LINE_ARR2(i) = output

                                    '1.1.0.9
                                    LIM_LINENUM = Get_LineNum(LIM_LINE_ARR2(i))
                                    
                                    LIM_LINE_COMM = LIM_LINE_ARR2(i)
                                    
                                    If LIM_LINE_ARR2(i) <> "" Then
                                    
                                        'Call Remove_Extra_Mode_Conditions(CStr(LIM_LINE_ARR2(i)), output) '1.0.1.1
                                        
                                        LIM_LINE_ARR2(i) = output
                                                        
                                        s = InStr(1, LIM_LINE_ARR2(i), " OR ")
                                        t = InStr(1, LIM_LINE_ARR2(i), " AND ")
                                        If s > 0 And t = 0 Then
                                            UTL = Trim(Getstring(LIM_LINE_ARR2(i), ">"))
                                            LTL = Trim(Getstring(LIM_LINE_ARR2(i), "<"))
                                        ElseIf t > 0 And s = 0 Then
                                            UTL = Trim(Getstring(LIM_LINE_ARR2(i), "<"))
                                            LTL = Trim(Getstring(LIM_LINE_ARR2(i), ">"))
                                        Else 'default
                                            UTL = Trim(Getstring(LIM_LINE_ARR2(i), ">"))
                                            LTL = Trim(Getstring(LIM_LINE_ARR2(i), "<"))
                                        End If
                                        
                                        test_unit = UNIT2DLOG
                                        UTL_Val = CStr(Evaluate(Convert_Units(UTL, UNIT2DLOG)))
                                        LTL_Val = CStr(Evaluate(Convert_Units(LTL, UNIT2DLOG)))
                                        
                                        If InStr(1, UTL_Val, "Error") > 0 Then
                                            UTL_Val = Strip(UTL, True)
                                        End If
                                        If InStr(1, LTL_Val, "Error") > 0 Then
                                            LTL_Val = Strip(LTL, True)
                                        End If
                                        
                                        'Write decimals on test numbers A LA LTX datalog
                                        'If PREV_DLOG_LINE <> DLOG_LINE And linenum <> PREV_LINE_NUM Then
                                        If linenum <> PREV_LINE_NUM Then
                                            'Write decimals on test numbers A LA LTX datalog
                                            If DTOOL_LIM_OPT = True Or STDF_OPT = True Then
                                                tnum = Autofill_Tnums_with_Ref(x, lines) 'just to obtain tnum 1st
                                                tnum = TEST_LIST_TNUM(test_counter - 1)
                                                test_unit = TEST_LIST_UNIT(test_counter - 1)
                                            Else
                                                tnum = Autofill_Tnums_with_Ref(x, lines)
                                            End If
                                            PREV_TNUM = tnum
                                        Else
                                            tnum = PREV_TNUM
                                        End If
                                        rng.offset(n, col_tnum).NumberFormat = "@"
                                    
                                        If FIND_VAR_LIMS_MATCH = True Then 'search for variable limits
                                                                             
                                            LIM_VARS_INDEX = 0 'reset
                                            Call Search_Limits_Vars(UTL, lines, x, True, False)
                                            If LIM_VARS_INDEX > 0 Then UTL_Val = ""
                                         
                                            LIM_VARS_INDEX = 0 'reset
                                            Call Search_Limits_Vars(LTL, lines, x, False, True)
                                            If LIM_VARS_INDEX > 0 Then LTL_Val = ""
                                            'PREV_INDEX = x

                                        End If 'search for variable limits
                                                                           
                                        If FIND_VAR_LIMS_MATCH = True Then
                                            If UTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                UTL_Val = UTL_Val1
                                                UTL_unit = UTL_unit1
                                            End If
                                            If LTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                LTL_Val = LTL_Val1
                                                LTL_unit = LTL_unit1
                                            End If
                                            UTL_Val1 = ""
                                            LTL_Val1 = ""
                                            UTL_unit1 = ""
                                            LTL_unit1 = ""
                                        End If
    
                                        If FIND_VAR_LIMS_MATCH = True Then
                                            '2nd level of substitution 1.0.0.5
                                            If LEVEL2_SUB_EN = True Then
                                                If InStr(1, LTL_Val, "'=") > 0 Then
                                                    LIM_VARS_INDEX = 0 'reset
                                                    LTL = Mid(LTL_Val, 3, Len(LTL_Val))
                                                    Call Search_Limits_Vars(LTL, lines, LL_PREV_INDEX, False, True)
                                                    LTL_Val = LTL_Val1
                                                    LTL_Val1 = ""
                                                    LTL_unit1 = ""
                                                End If
                                                
                                                If InStr(1, UTL_Val, "'=") > 0 Then
                                                    LIM_VARS_INDEX = 0 'reset
                                                    UTL = Mid(UTL_Val, 3, Len(UTL_Val))
                                                    Call Search_Limits_Vars(UTL, lines, UL_PREV_INDEX, True, False)
                                                    UTL_Val = UTL_Val1
                                                    UTL_Val1 = ""
                                                    UTL_unit1 = ""
                                                End If ' end of 2nd level
                                            End If
                                            
                                            '3rd level of substitution
                                            If LEVEL3_SUB_EN = True Then
                                                If InStr(1, LTL_Val, "'=") > 0 Then
                                                    LTL = Mid(LTL_Val, 3, Len(LTL_Val))
                                                    Call Search_Limits_Vars(LTL, lines, LL_PREV_INDEX, False, True)
                                                    LTL_Val = LTL_Val1
                                                    LTL_Val1 = ""
                                                    LTL_unit1 = ""
                                                End If
    
                                                If InStr(1, UTL_Val, "'=") > 0 Then
                                                    UTL = Mid(UTL_Val, 3, Len(UTL_Val))
                                                    Call Search_Limits_Vars(UTL, lines, UL_PREV_INDEX, True, False)
                                                    UTL_Val = UTL_Val1
                                                    UTL_Val1 = ""
                                                    UTL_unit1 = ""
                                                End If ' end of 3rd level
                                            End If
                                        End If

                                        Call Assess_Comments
                                        Call Gen_Tname_Comment
                                        
                                        'Collect linenumbers to check for redundancy - for dlog line
                                        ReDim Preserve LINENUM_COLLECTOR(C)
                                        LINENUM_COLLECTOR(C) = linenum
                                        C = C + 1
                                        
                                        'Collect limit line numbers to check for redundancy
                                        ReDim Preserve LimLine_Collector(d)
                                        LimLine_Collector(d) = Trim(Get_LineNum(LIM_LINE_ARR2(i)))
                                        total_limlines = total_limlines + 1
                                        d = d + 1
                                        
                                        '1.1.2.1 - erase contents of limline collector after certain #
                                        'too many items in array may cause slow down if there's many parameters
                                        If UBound(LimLine_Collector) > 20 And IsVarArrayEmpty(LimLine_Collector) = False Then
                                            Erase LimLine_Collector
                                            d = 0 'reset indexing
                                        End If
                                        
                                        PREV_DLOG_LINE = DLOG_LINE
                                        PREV_LINE_NUM = linenum
                                        
                                        
                                        'Remove application error when "<>" is encountered on the limits
                                        If InStr(1, UTL_Val, "<") <> 0 Or InStr(1, UTL_Val, ">") <> 0 Then
                                            UTL_Val = ""
                                            rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                            rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                        End If
                                        
                                        If InStr(1, LTL_Val, "<") <> 0 Or InStr(1, LTL_Val, ">") <> 0 Then
                                            LTL_Val = ""
                                            rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                            rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                        End If
                                        
                                        'Gray out cells of limits using "<>"
                                        If (UTL_Val = LTL_Val) And UTL_Val <> "" Then
                                            rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                            rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                        End If
                                        
                                        '1.1.1.8 - blank limit if FAIL command is commented out
                                        If x > 1 Then
                                            'If InStr(1, lines(x - 1), " REM FAIL") <> 0 Then
                                            If (InStr(1, lines(x - 1), " REM FAIL") <> 0 Or InStr(1, lines(x - 2), " REM FAIL") <> 0 Or InStr(1, lines(x - 1), " REMFAIL") <> 0 Or InStr(1, lines(x - 2), " REMFAIL") <> 0) _
                                                And InStr(1, LIM_LINE_ARR2(i), "GO TO") <> 0 Then '1.1.3.8
                                                'LIM_LINE_ARR2(i) = ""
                                                LTL_Val = ""
                                                UTL_Val = ""
                                                REM_FAIL = True
                                                Comments = "FAIL command was commented out, hence limits are irrelevant."
                                            Else
                                                REM_FAIL = False
                                            End If
                                        End If
                                        
                                        'Highlight limits if LTL > UTL
                                        BOGUS_LIMITS = False
                                        If IsNumeric(LTL_Val) = True And IsNumeric(UTL_Val) = True Then
                                            If Evaluate(LTL_Val) > Evaluate(UTL_Val) Then
                                                rng.offset(n, col_ll_val).Interior.ColorIndex = 38
                                                rng.offset(n, col_ul_val).Interior.ColorIndex = 38
                                                'rng.Offset(n, col_ll_val).AddComment Text:="Lower limit is greater than the upper limit. Please check program conditions."
                                                'rng.Offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                                BOGUS_LIMITS = True
                                                Comments = "Please check the limit condition, looks like it will never FAIL!."
                                            End If
                                        Else
                                            BOGUS_LIMITS = False
                                        End If
                                        
                                        Call Limits_Counter(LTL_Val, UTL_Val) '1.0.2.7
                
                                        rng.offset(n, col_linenum).value = linenum
                                        rng.offset(n, col_tnum).value = tnum
                                        rng.offset(n, col_tname).NumberFormat = "@"
                                        rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                            rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                            rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                        rng.offset(n, col_ul_val).value = UTL_Val
                                        rng.offset(n, col_ll_val).value = LTL_Val
                                        If UTL_Val <> "" And UTL_note <> "" Then
                                            rng.offset(n, col_ul_val).AddComment Text:=UTL_note
                                            rng.offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                        End If
                                        If LTL_Val <> "" And LTL_note <> "" Then
                                            rng.offset(n, col_ll_val).AddComment Text:=LTL_note
                                            rng.offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                        End If
                                        rng.offset(n, col_unit).value = test_unit
                                        rng.offset(n, col_ul).value = UTL
                                        rng.offset(n, col_ll).value = LTL
                                        
                                        '1.1.0.9
                                        Call Get_GOTO_LineNum(LIM_LINE_ARR2(i), GOTO_LINENUM)
                                        
                                        rng.offset(n, col_comms).value = Comments
                                        s = InStr(1, LIM_LINE_ARR2(i), "GO TO") + InStr(1, LIM_LINE_ARR2(i), "GO  TO") + InStr(1, LIM_LINE_ARR2(i), "GO   TO")
                                        If InStr(1, LIM_LINE_ARR2(i), linenum) > 0 And s > 0 Or IN_BETWEEN_LINES = True Or _
                                            (InStr(1, LIM_LINE_ARR2(i), Trim(Get_LineNum(lines(x - 1)))) > 0 _
                                            And x > 1 And InStr(1, lines(x - 1), " REM") > 0 _
                                            And InStr(1, lines(x - 1), " FAIL") = 0 And (InStr(1, lines(x - 1), " GO TO") = 0 Or InStr(1, lines(x - 1), " THEN GO TO") > 0)) Then 'checking if the conditions go to the dlog line number
                                            'rng.Offset(n, col_comms).Value = "Condition(" & i + 1 & "): " & LIM_LINE_ARR2(i)
                                            If REM_FAIL = False And BOGUS_LIMITS = False Then rng.offset(n, col_comms).value = "Condition(" & (UBound(LIM_LINE_ARR2) - i) + 1 & "): " & LIM_LINE_ARR2(i) ' reverse number
                                        ElseIf SUB_LINES_INDEX > 0 And s > 0 Then 'checking if the conditions go to the dlog line number
                                            If REM_FAIL = False And BOGUS_LIMITS = False Then rng.offset(n, col_comms).value = "Condition(" & i + 1 & "): " & LIM_LINE_ARR2(i)
                                            'rng.Offset(n, col_comms).Value = "Condition(" & (UBound(LIM_LINE_ARR2) - i) + 1 & "): " & LIM_LINE_ARR2(i) ' reverse number
                                        ElseIf InStr(1, LIM_LINE_ARR2(i), "THEN FAIL") > 0 Or InStr(1, LIM_LINE_ARR2(i), "THEN  FAIL") > 0 Then
                                            'rng.Offset(n, col_comms).Value = "Condition(" & i + 1 & "): " & LIM_LINE_ARR2(i)
                                            If REM_FAIL = False And BOGUS_LIMITS = False Then rng.offset(n, col_comms).value = "Condition(" & (UBound(LIM_LINE_ARR2) - i) + 1 & "): " & LIM_LINE_ARR2(i) ' reverse number
                                        End If
                                        
                                        If UBound(LIM_LINE_ARR2) > 0 Then
                                            rng.offset(n, col_tname).Interior.ColorIndex = 20
                                            rng.offset(n, col_tnum).Interior.ColorIndex = 20
                                            rng.offset(n, col_linenum).Interior.ColorIndex = 20
                                            rng.offset(n, col_comms).Interior.ColorIndex = 20
                                        End If
                    
                                        'rng.Offset(n, col_comms).Value = Comments
                                        If UTL <> "" And LTL <> "" Then
                                            rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                            rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                        ElseIf UTL <> "" And LTL = "" Then
                                            rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                        ElseIf UTL = "" And LTL <> "" Then
                                            rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                        Else
                                            rng.offset(n, col_ll_vars).value = ""
                                            rng.offset(n, col_ul_vars).value = ""
                                        End If
                                        
                                        'Save Data for the DUPLICATE cases*********
                                        '1.0.8.8
                                        ReDim Preserve LINENUM_COLLECTOR(n)
                                        LINENUM_COLLECTOR(n) = linenum
                                        
                                        ReDim Preserve TNAME_COLLECTOR(n)
                                        TNAME_COLLECTOR(n) = DLOG_LINE
                                        
                                        ReDim Preserve LL_COLLECTOR(n)
                                        LL_COLLECTOR(n) = LTL_Val
                                        
                                        ReDim Preserve UL_COLLECTOR(n)
                                        UL_COLLECTOR(n) = UTL_Val
                                        
                                        ReDim Preserve UNIT_COLLECTOR(n)
                                        UNIT_COLLECTOR(n) = test_unit
                                        '******************************************
                    
                                        n = n + 1 'advance to next row
                    
                                        'clear once written
                                        tnum = ""
                                        TNAME_COMMENT = ""
                                        COMMENTS_UL = ""
                                        COMMENTS_LL = ""
                                        Comments = ""
                                        UTL = ""
                                        LTL = ""
                                        UTL_Val = ""
                                        LTL_Val = ""
                                        UTL_note = ""
                                        LTL_note = ""
                                        test_unit = ""
                                        
                                        '1.1.0.9
                                        dlog_linenum = ""
                                        GOTO_LINENUM = ""
                                        LIM_LINENUM = ""
                                        
                    
                                        Call Clean_up_vars 'clear limit vars
                                    
                                    Else ' just write the dlog name
                                        
                                        Call Assess_Comments
                                        Call Gen_Tname_Comment
                                        test_unit = UNIT2DLOG
                                    
                                        'Collect linenumbers to check for redundancy
                                        ReDim Preserve LINENUM_COLLECTOR(C)
                                        LINENUM_COLLECTOR(C) = linenum
                                        C = C + 1
                                        
                                        'Write decimals on test numbers A LA LTX datalog
                                        If DTOOL_LIM_OPT = True Or STDF_OPT = True Then
                                            tnum = Autofill_Tnums_with_Ref(x, lines) 'just to obtain tnum 1st
                                            tnum = TEST_LIST_TNUM(test_counter - 1)
                                            test_unit = TEST_LIST_UNIT(test_counter - 1)
                                        Else
                                            tnum = Autofill_Tnums_with_Ref(x, lines)
                                        End If
                                        rng.offset(n, col_tnum).NumberFormat = "@"
                      
                                        rng.offset(n, col_linenum).value = linenum
                                        rng.offset(n, col_tnum).value = tnum
                                        rng.offset(n, col_tname).NumberFormat = "@"
                                        rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                            rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                            rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                        rng.offset(n, col_unit).value = test_unit
                                        rng.offset(n, col_comms).value = Comments
                                        
                                        'Save Data for the DUPLICATE cases*********
                                        '1.0.8.8
                                        ReDim Preserve LINENUM_COLLECTOR(n)
                                        LINENUM_COLLECTOR(n) = linenum
                                        
                                        ReDim Preserve TNAME_COLLECTOR(n)
                                        TNAME_COLLECTOR(n) = DLOG_LINE
                                        
                                        ReDim Preserve LL_COLLECTOR(n)
                                        LL_COLLECTOR(n) = LTL_Val
                                        
                                        ReDim Preserve UL_COLLECTOR(n)
                                        UL_COLLECTOR(n) = UTL_Val
                                        
                                        ReDim Preserve UNIT_COLLECTOR(n)
                                        UNIT_COLLECTOR(n) = test_unit
                                        '******************************************
                                        
                                        n = n + 1 'advance to next row
                    
                                        'clear once written
                                        tnum = ""
                                        TNAME_COMMENT = ""
                                        COMMENTS_UL = ""
                                        COMMENTS_LL = ""
                                        Comments = ""
                                        UTL = ""
                                        LTL = ""
                                        UTL_Val = ""
                                        LTL_Val = ""
                                        UTL_note = ""
                                        LTL_note = ""
                                        test_unit = ""
                    
                                        Call Clean_up_vars 'clear limit vars
                            
                                    End If
                                                
                                Next i
                                
                                ' 1.0.15 - clear vars after looping into lims array
                                DLOG_LINE_COMM = ""
                                VAR2DLOG_COMMENT = ""
                                
                                tests_found = tests_found + 1
                                search_start = x
                                
                                GoTo NEXT_TEST ' exit line loop
                            
                            End If
                            
                        End If
                    
                    End If ' if CURERNT_LINE_DLOG
                
                End If 'comment_flag = false
                
' IF TEST WASN'T FOUND
                If TEST_FOUND = False And LINENUM_DUPLICATE = False Then
                    
                    For m = 0 To UBound(lines) ' search from start again
                    
                        test = Trim(test)
                        
                        VAR2DLOG_MODDED = False
                        LIM_INDEX = 0
                        linenum = ""
                        
                        If Cancel_Exec = True Then
                            'LOG LOG LOG LOG
                            tbox_output = vbCrLf & vbCrLf & "==============================" _
                                                 & vbCrLf & "  ** PROGRAM EXECUTION WAS CANCELED! **" _
                                                 & vbCrLf & "==============================" & vbCrLf
                            If CANCELED_Displayed = False Then
                                Post parser_main.output_log, vbCrLf & tbox_output, False
                                CANCELED_Displayed = True
                            End If
                            DoEvents
                            Exit Function
                            'END END END of LOG
                        End If
                        
'                        'LOG LOG LOG LOG
'                        tbox_output = "Processing test # (" & test_counter + 1 & ") of " & total_test & "." & vbCrLf & "Searching for " & Chr(34) & test & Chr(34)
'                        Post parser_main.output_log, vbCrLf & tbox_output, True
'                        If test_counter = total_test - 1 Then
'                            Post parser_main.output_log, ". -Done. " & vbCrLf, False
'                            tbox_output = "Found a total of " & test_counter & " test parameters."
'                            Post parser_main.output_log, tbox_output & vbCrLf, True
'                        End If
                        'DoEvents
                        'END END END of LOG
                        
                        ' Remove any leading or trailing spaces.
                        Line = Trim(lines(m))
                            
'                        'added to mark subs not needed 2/28/19
'                        If InStr(1, Line, " MODE") > 0 And InStr(1, Line, " GO ") > 0 And InStr(1, Line, " SUB ") > 0 Then
'                            Call Mode_Filter_Start(Line, lines)
'                        End If
                        
                        'Detect if the entire line is commented out
                        'Do not bother if the line is a comment to save time
                        s = InStr(1, Line, " REM")
                        t = InStr(1, Line, "\")
                        
                        If s > 0 And t = 0 And s < 13 Then ' 13 chars after REM
                            COMMENT_FLAG = True
                        Else
                            COMMENT_FLAG = False
                        End If
                        
                        TEST_FOUND = False
                        
                        If COMMENT_FLAG = False And test <> "" Then
                        
                            Call Custom_Line_Filter(Line, strline) '1.0.1.0 - remove lines with the specified filter string (other options)
                        
                            Line = strline
                        
                            'Check if line contaings "DLOG"
                            Check_Line_If_Dlog (Line)
                                
'                            'TNUM ONLY
'                            comma = InStr(1, Line, ",")
'                            backslash = InStr(1, Line, "\")
'                            teststr = InStr(1, Line, "TEST #")
'                            If teststr > 0 Then
'                                TNUM = "" 'clear everytime "TEST #" is found
'                                If (comma > backslash) Or (comma = 0 And backslash > 0) Then
'                                    'Trim until the \ REM
'                                    tnum_line = Mid(Line, 1, backslash)
'                                    If (Strip(Getstring(tnum_line, "# "), True)) <> "" And teststr > 0 Then
'                                        TNUM = Strip(Getstring(tnum_line, "# "), True)
'                                        'Rng.Offset(n, col_tnum).Value = tnum1
'                                    End If
'                                ElseIf comma = 0 And backslash = 0 Then
'                                    s = InStr(1, Line, "#")
'                                    tnum_line = Mid(Line, s + 1, Len(Line) - s)
'                                    TNUM = Trim(tnum_line)
'                                    'Rng.Offset(n, col_tnum).Value = ""
'                                End If
'                                ' "+" character detected prior REM so probably tnum is a variable
'                                s = InStr(1, Line, "+")
'                                If s > 0 And s < backslash Then
'                                    TNUM = ""
'                                End If
'                            End If
'                            'END OF TNUM

                            
                            If CURR_LINE_DLOG = True Then
                            
                                'Check if the line contains the test name
                                s = InStr(1, Line, Chr(34) & test & Chr(34))
                                If s = 0 Then 'try if there's a leading or trailing space
                                    s = InStr(1, Line, Chr(34) & " " & test & Chr(34))
                                End If
                                
                                If s = 0 Then 'try if there's a leading or trailing space
                                    s = InStr(1, Line, Chr(34) & " " & test & " " & Chr(34))
                                End If
                                
                                If s = 0 Then 'try if there's a leading or trailing space
                                    s = InStr(1, Line, test & " " & Chr(34))
                                End If
                                
                                'in case the test in exensio is truncated to 40 characters 'ver. 9.9.9
                                If s = 0 And Len(test) = 40 And InStr(1, Line, " DLOG ") > 0 And (InStr(1, Line, " REM ") > 6 Or InStr(1, Line, " REM ") = 0) Then
                                     s = InStr(1, Line, Chr(34) & test)
                                     If s = 0 Then
                                        s = InStr(1, Line, Chr(34) & " " & test)
                                     End If
                                End If
                                
    'GT Exported test list:
                            If linenum = "12090" Then
                                Debug.Print ""
                            End If
    
                                If s = 0 Then ' And GT_STDF = True Then
                                
                                    'GT test list appends the tnum and the unit on the test name
                                    '19.0 O/P ERROR @ VINL=0.8V [LSB]
                                    'Need to remove the xx.xx affix and [unit] suffix prior comparison
                                    'find the 1st space
            
                                    u = InStr(1, test, " ") ' location of the 1st space
                                    'trim down the test number from the line
                                    search_str = Mid(test, u + 1, Len(test) - u)
                                    v = InStr(1, search_str, "[")
                                    b = InStr(v + 1, search_str, "[")
                                    
                                    If v <> 0 And b = 0 And v >= 2 Then
                                        'remove the "[]"
                                        search_str = Trim(Mid(search_str, 1, v - 2)) ' -2 char & space
                                    ElseIf b <> 0 Then
                                        v = InStr(b + 1, search_str, "[") ' check if there's a 3rd "["
                                        If v = 0 Then
                                            search_str = Trim(Mid(search_str, 1, b - 2)) '-2 char & space
                                        End If
                                    End If
                                    
                                    s = InStr(1, Line, Chr(34) & search_str & Chr(34)) + InStr(1, Line, Chr(34) & " " & search_str & Chr(34)) + InStr(1, Line, Chr(34) & " " & search_str & " " & Chr(34)) _
                                        + InStr(1, Line, Chr(34) & search_str & " " & Chr(34)) + InStr(1, Line, Chr(34) & " " & search_str & "  " & Chr(34))
                                    
                                End If
                                
                                If s > 0 And CURR_LINE_DLOG = True Or test = Trim(Getstring(Line, """")) Then
                                    
                                    DLOG_LINE = Line
                                    linenum = Trim(line_num)
                                    
                                    '1.1.0.9
                                    dlog_linenum = Get_LineNum(Line)
                                    
                                    If linenum = "21070" Then
                                        Debug.Print ""
                                    End If
                                    
                                    l = 0
                                    If C > 0 Then
                                        For j = 0 To UBound(LINENUM_COLLECTOR)
                                            If linenum = LINENUM_COLLECTOR(j) Then
                                                l = l + 1
                                            End If
                                            If l > 0 Then ' means that line num is already present
                                                LINENUM_DUPLICATE = True '1.0.5.6
                                                GoTo NEXT_LINE
                                            Else
                                                LINENUM_DUPLICATE = False
                                            End If
                                        Next j
                                    End If
                                    
                                    '1.1.2.0 - if DLOG line is conditional, the limits can be reused.
                                    l = InStr(1, Line, " IF ")
                                    b = InStr(1, Line, " THEN ")
                                    v = InStr(1, Line, " DLOG ")
                                    If l <> 0 And b <> 0 And v <> 0 Then
                                        If l < b And b < v Then
                                            CONDITIONAL_DLOG = True
                                        End If
                                    Else
                                        CONDITIONAL_DLOG = False
                                    End If
                                    
                                    Call Search_For_Lim_Lines(Line, m, lines)
                                    
                                    '1.1.3.4
                                    If LIM_LINE = "" And LIM_INDEX = 0 Then
                                        Call Search_For_2nd_Var2dlog(lines, m)
                                    End If
                                    
                                    l = 0
                                    LIMLINE_DUPLICATE = False
                                    If d > 0 And LIM_LINE <> "" Then
                                        For j = 0 To UBound(LimLine_Collector)
                                            If Trim(Get_LineNum(LIM_LINE)) = LimLine_Collector(j) Then
                                                l = l + 1
                                            End If
                                            If l > 0 Then ' means that line num is already present
                                                LIMLINE_DUPLICATE = True
                                            Else
                                                LIMLINE_DUPLICATE = False
                                            End If
                                        Next j
                                        If PREV_VAR2DLOG <> CURR_VAR2DLOG Then LIMLINE_DUPLICATE = False ' 1.1.7.2
                                    End If
                                                                       
                                    'Blank the limit line if it was already used in previous tests
                                    If LIMLINE_DUPLICATE = True And SUB_LINES_INDEX = 0 And CONDITIONAL_DLOG = False Then LIM_LINE = ""
                                    
                                    '1.0.8.6 - loop detection
                                    If LIMLINE_DUPLICATE = True Or (LIM_LINE = "" And LIM_INDEX = 0) Then '1.1.3.9 - added lim_index
                                        If Is_Within_Loop(lines, m, VAR2DLOG_COMMENT, LIMLINE_DUPLICATE) = True Then
                                            LIMLINE_DUPLICATE = False
                                            Call Search_For_Lim_Lines(Line, m, lines) ' make another search
                                        End If
                                    End If
                                    
                                    If LIM_INDEX = 0 And LINENUM_DUPLICATE = False And DLOG_LINE <> "" Then
                                    
                                        TEST_FOUND = True
                                        
                                        'If GT_STDF = True Then DLOG_LINE = test
                                        DLOG_LINE = test
                                    
                                        Call Mode_Filter(LIM_LINE, LIM_LINE)
                                        
                                        If LIM_LINE <> "" Then
                                        
                                            'Call Remove_Extra_Mode_Conditions(LIM_LINE, LIM_LINE) '1.0.1.1
                                            
                                            s = InStr(1, LIM_LINE, " OR ")
                                            t = InStr(1, LIM_LINE, " AND ")
                                            If s > 0 And t = 0 Then
                                                UTL = Trim(Getstring(LIM_LINE, ">"))
                                                LTL = Trim(Getstring(LIM_LINE, "<"))
                                            ElseIf t > 0 And s = 0 Then
                                                UTL = Trim(Getstring(LIM_LINE, "<"))
                                                LTL = Trim(Getstring(LIM_LINE, ">"))
                                            Else 'default
                                                UTL = Trim(Getstring(LIM_LINE, ">"))
                                                LTL = Trim(Getstring(LIM_LINE, "<"))
                                            End If
                                                    
                                            LIM_LINE_COMM = LIM_LINE
  
                                            test_unit = UNIT2DLOG
                                            UTL_Val = CStr(Evaluate(Convert_Units(UTL, UNIT2DLOG)))
                                            LTL_Val = CStr(Evaluate(Convert_Units(LTL, UNIT2DLOG)))
                                            
                                            If InStr(1, UTL_Val, "Error") > 0 Then
                                                UTL_Val = Strip(UTL, True)
                                            End If
                                            If InStr(1, LTL_Val, "Error") > 0 Then
                                                LTL_Val = Strip(LTL, True)
                                            End If
                                                                                   
                                            'Write decimals on test numbers A LA LTX datalog
                                            If DTOOL_LIM_OPT = True Or STDF_OPT = True Then
                                                tnum = Autofill_Tnums_with_Ref(m, lines) 'just to obtain tnum 1st
                                                tnum = TEST_LIST_TNUM(test_counter - 1)
                                                test_unit = TEST_LIST_UNIT(test_counter - 1)
                                            Else
                                                tnum = Autofill_Tnums_with_Ref(m, lines)
                                            End If
                                            rng.offset(n, col_tnum).NumberFormat = "@"
                                                                                    
                                            If FIND_VAR_LIMS_MATCH = True Then 'search for variable limits
                                                                                 
                                                LIM_VARS_INDEX = 0 'reset
                                                Call Search_Limits_Vars(UTL, lines, m, True, False)
                                                If LIM_VARS_INDEX > 0 Then UTL_Val = ""
                                          
                                                LIM_VARS_INDEX = 0 'reset
                                                Call Search_Limits_Vars(LTL, lines, m, False, True)
                                                If LIM_VARS_INDEX > 0 Then LTL_Val = ""
                                                'PREV_INDEX = m
       
                                            End If 'search for variable limits
                                            
                                            If FIND_VAR_LIMS_MATCH = True Then
                                                If UTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                    UTL_Val = UTL_Val1
                                                    UTL_unit = UTL_unit1
                                                End If
                                                If LTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                    LTL_Val = LTL_Val1
                                                    LTL_unit = LTL_unit1
                                                End If
                                                UTL_Val1 = ""
                                                LTL_Val1 = ""
                                                UTL_unit1 = ""
                                                LTL_unit1 = ""
                                            End If
                                            
                                            If FIND_VAR_LIMS_MATCH = True Then
                                                '2nd level of substitution 1.0.0.5
                                                If LEVEL2_SUB_EN = True Then
                                                    If InStr(1, LTL_Val, "'=") > 0 Then
                                                        LIM_VARS_INDEX = 0 'reset
                                                        LTL = Mid(LTL_Val, 3, Len(LTL_Val))
                                                        Call Search_Limits_Vars(LTL, lines, LL_PREV_INDEX, False, True)
                                                        LTL_Val = LTL_Val1
                                                        LTL_Val1 = ""
                                                        LTL_unit1 = ""
                                                    End If
                                                    
                                                    If InStr(1, UTL_Val, "'=") > 0 Then
                                                        LIM_VARS_INDEX = 0 'reset
                                                        UTL = Mid(UTL_Val, 3, Len(UTL_Val))
                                                        Call Search_Limits_Vars(UTL, lines, UL_PREV_INDEX, True, False)
                                                        UTL_Val = UTL_Val1
                                                        UTL_Val1 = ""
                                                        UTL_unit1 = ""
                                                    End If ' end of 2nd level
                                                End If
                                                
                                                '3rd level of substitution
                                                If LEVEL2_SUB_EN = True Then
                                                    If InStr(1, LTL_Val, "'=") > 0 Then
                                                        LTL = Mid(LTL_Val, 3, Len(LTL_Val))
                                                        Call Search_Limits_Vars(LTL, lines, LL_PREV_INDEX, False, True)
                                                        LTL_Val = LTL_Val1
                                                        LTL_Val1 = ""
                                                        LTL_unit1 = ""
                                                    End If
    
                                                    If InStr(1, UTL_Val, "'=") > 0 Then
                                                        UTL = Mid(UTL_Val, 3, Len(UTL_Val))
                                                        Call Search_Limits_Vars(UTL, lines, UL_PREV_INDEX, True, False)
                                                        UTL_Val = UTL_Val1
                                                        UTL_Val1 = ""
                                                        UTL_unit1 = ""
                                                    End If ' end of 3rd level
                                                End If
                                            End If

                                            Call Assess_Comments
                                            Call Gen_Tname_Comment
                                            
                                            'Collect linenumbers to check for redundancy
                                            ReDim Preserve LINENUM_COLLECTOR(C)
                                            LINENUM_COLLECTOR(C) = linenum
                                            C = C + 1
                                            
                                            'Collect limit line numbers to check for redundancy
                                            ReDim Preserve LimLine_Collector(d)
                                            LimLine_Collector(d) = Trim(Get_LineNum(LIM_LINE))
                                            total_limlines = total_limlines + 1
                                            d = d + 1
                                            
                                            '1.1.2.1 - erase contents of limline collector after certain #
                                            'too many items in array may cause slow down if there's many parameters
                                            If UBound(LimLine_Collector) > 20 And IsVarArrayEmpty(LimLine_Collector) = False Then
                                                Erase LimLine_Collector
                                                d = 0 'reset indexing
                                            End If
                                            
                                            'Remove application error when "<>" is encountered on the limits
                                            If InStr(1, UTL_Val, "<") <> 0 Or InStr(1, UTL_Val, ">") <> 0 Then
                                                UTL_Val = ""
                                                rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                                rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                            End If
                                            
                                            If InStr(1, LTL_Val, "<") <> 0 Or InStr(1, LTL_Val, ">") <> 0 Then
                                                LTL_Val = ""
                                                rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                                rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                            End If
                                            
                                            'Gray out cells of limits using "<>"
                                            If (UTL_Val = LTL_Val) And UTL_Val <> "" Then
                                                rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                                rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                            End If
                                                        
                                            'Highlight limits if LTL > UTL
                                            BOGUS_LIMITS = False
                                            If IsNumeric(LTL_Val) = True And IsNumeric(UTL_Val) = True Then
                                                If Evaluate(LTL_Val) > Evaluate(UTL_Val) Then
                                                    rng.offset(n, col_ll_val).Interior.ColorIndex = 38
                                                    rng.offset(n, col_ul_val).Interior.ColorIndex = 38
                                                    'rng.Offset(n, col_ll_val).AddComment Text:="Lower limit is greater than the upper limit. Please check program conditions."
                                                    'rng.Offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                                    BOGUS_LIMITS = True
                                                    Comments = "Please check the limit condition, looks like it will never FAIL!."
                                                End If
                                            Else
                                                BOGUS_LIMITS = False
                                            End If
                                            
                                            Call Limits_Counter(LTL_Val, UTL_Val) '1.0.2.7
                                       
                                            rng.offset(n, col_linenum).value = linenum
                                            rng.offset(n, col_tnum).value = tnum
                                            rng.offset(n, col_tname).NumberFormat = "@"
                                            rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                                rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                                rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                            rng.offset(n, col_ul_val).value = UTL_Val
                                            rng.offset(n, col_ll_val).value = LTL_Val
                                            If UTL_Val <> "" And UTL_note <> "" Then
                                                rng.offset(n, col_ul_val).AddComment Text:=UTL_note
                                                rng.offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                            End If
                                            If LTL_Val <> "" And LTL_note <> "" Then
                                                rng.offset(n, col_ll_val).AddComment Text:=LTL_note
                                                rng.offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                            End If
                                            rng.offset(n, col_unit).value = test_unit
                                            rng.offset(n, col_ul).value = UTL
                                            rng.offset(n, col_ll).value = LTL
                        
                                            rng.offset(n, col_comms).value = Comments
                                            If UTL <> "" And LTL <> "" Then
                                                rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                                rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                            ElseIf UTL <> "" And LTL = "" Then
                                                rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                            ElseIf UTL = "" And LTL <> "" Then
                                                rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                            Else
                                                rng.offset(n, col_ll_vars).value = ""
                                                rng.offset(n, col_ul_vars).value = ""
                                            End If
                                            
                                            'Save Data for the DUPLICATE cases*********
                                            '1.0.8.8
                                            ReDim Preserve LINENUM_COLLECTOR(n)
                                            LINENUM_COLLECTOR(n) = linenum
                                            
                                            ReDim Preserve TNAME_COLLECTOR(n)
                                            TNAME_COLLECTOR(n) = DLOG_LINE
                                            
                                            ReDim Preserve LL_COLLECTOR(n)
                                            LL_COLLECTOR(n) = LTL_Val
                                            
                                            ReDim Preserve UL_COLLECTOR(n)
                                            UL_COLLECTOR(n) = UTL_Val
                                            
                                            ReDim Preserve UNIT_COLLECTOR(n)
                                            UNIT_COLLECTOR(n) = test_unit
                                            '******************************************
                        
                                            n = n + 1 'advance to next row
                                            tests_found = tests_found + 1
                        
                                            'clear once written
                                            tnum = ""
                                            TNAME_COMMENT = ""
                                            COMMENTS_UL = ""
                                            COMMENTS_LL = ""
                                            Comments = ""
                                            UTL = ""
                                            LTL = ""
                                            UTL_Val = ""
                                            LTL_Val = ""
                                            UTL_note = ""
                                            LTL_note = ""
                                            test_unit = ""
                        
                                            Call Clean_up_vars 'clear limit vars
                                            
                                            search_start = m
                                            
                                            GoTo NEXT_TEST ' exit line loop
                                        
                                        ElseIf DLOG_LINE <> "" Then ' just write the dlog name without the limits
                                            
                                            test_unit = UNIT2DLOG
                                            
                                            'If GT_STDF = True Then DLOG_LINE = test
                                            DLOG_LINE = test
                                            
                                            Call Assess_Comments
                                            Call Gen_Tname_Comment
                                            
                                            'Collect linenumbers to check for redundancy
                                            ReDim Preserve LINENUM_COLLECTOR(C)
                                            LINENUM_COLLECTOR(C) = linenum
                                            C = C + 1
                                            
                                            'Write decimals on test numbers A LA LTX datalog
                                            If DTOOL_LIM_OPT = True Or STDF_OPT = True Then
                                                tnum = Autofill_Tnums_with_Ref(m, lines) 'just to obtain tnum 1st
                                                tnum = TEST_LIST_TNUM(test_counter - 1)
                                                test_unit = TEST_LIST_UNIT(test_counter - 1)
                                            Else
                                                tnum = Autofill_Tnums_with_Ref(m, lines)
                                            End If
                                            rng.offset(n, col_tnum).NumberFormat = "@"
                                      
                                            rng.offset(n, col_linenum).value = linenum
                                            rng.offset(n, col_tnum).value = tnum
                                            rng.offset(n, col_tname).NumberFormat = "@"
                                            rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                                rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                                rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                            'rng.Offset(n, col_ul_val).Value = UTL_Val
                                            'rng.Offset(n, col_ll_val).Value = LTL_Val
                                            'If UTL_Val <> "" And UTL_note <> "" Then
                                            '    rng.Offset(n, col_ul_val).AddComment Text:=UTL_note
                                            '    rng.Offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                            'End If
                                            'If LTL_Val <> "" And LTL_note <> "" Then
                                            '    rng.Offset(n, col_ll_val).AddComment Text:=LTL_note
                                            '    rng.Offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                            'End If
                                            rng.offset(n, col_unit).value = test_unit
                                            'rng.Offset(n, col_ul).Value = UTL
                                            'rng.Offset(n, col_ll).Value = LTL
                        
                                            rng.offset(n, col_comms).value = Comments
                                            'If UTL <> "" And LTL <> "" Then
                                            '    rng.Offset(n, col_ll_vars).Value = COMMENTS_LL
                                            '    rng.Offset(n, col_ul_vars).Value = COMMENTS_UL
                                            'ElseIf UTL <> "" And LTL = "" Then
                                            '    rng.Offset(n, col_ul_vars).Value = COMMENTS_UL
                                            'ElseIf UTL = "" And LTL <> "" Then
                                            '    rng.Offset(n, col_ll_vars).Value = COMMENTS_LL
                                            'Else
                                            '    rng.Offset(n, col_ll_vars).Value = ""
                                            '    rng.Offset(n, col_ul_vars).Value = ""
                                            'End If
                                            
                                            'Save Data for the DUPLICATE cases*********
                                            '1.0.8.8
                                            ReDim Preserve LINENUM_COLLECTOR(n)
                                            LINENUM_COLLECTOR(n) = linenum
                                            
                                            ReDim Preserve TNAME_COLLECTOR(n)
                                            TNAME_COLLECTOR(n) = DLOG_LINE
                                            
                                            ReDim Preserve LL_COLLECTOR(n)
                                            LL_COLLECTOR(n) = LTL_Val
                                            
                                            ReDim Preserve UL_COLLECTOR(n)
                                            UL_COLLECTOR(n) = UTL_Val
                                            
                                            ReDim Preserve UNIT_COLLECTOR(n)
                                            UNIT_COLLECTOR(n) = test_unit
                                            '******************************************
                        
                                            n = n + 1 'advance to next row
                                            tests_found = tests_found + 1
                        
                                            'clear once written
                                            tnum = ""
                                            TNAME_COMMENT = ""
                                            COMMENTS_UL = ""
                                            COMMENTS_LL = ""
                                            Comments = ""
                                            UTL = ""
                                            LTL = ""
                                            UTL_Val = ""
                                            LTL_Val = ""
                                            UTL_note = ""
                                            LTL_note = ""
                                            test_unit = ""
                        
                                            Call Clean_up_vars 'clear limit vars
                                            
                                            search_start = m
                                            
                                            GoTo NEXT_TEST ' exit line loop
                                            
                                        End If
                                    
                                    ElseIf LIM_INDEX > 0 And LINENUM_DUPLICATE = False And DLOG_LINE <> "" Then
                                    'ElseIf LIM_INDEX > 0 And DLOG_LINE <> "" Then
                                    
                                        TEST_FOUND = True
                                                                               
                                        'If GT_STDF = True Then DLOG_LINE = test
                                        DLOG_LINE = test
                                    
                                        'For i = 0 To UBound(LIM_LINE_ARR2)
                                        For i = UBound(LIM_LINE_ARR2) To LBound(LIM_LINE_ARR2) Step -1 'reversed logging - 1.0.5.4
                                        
                                            l = 0
                                            LIMLINE_DUPLICATE = False
                                            If d > 0 And LIM_LINE_ARR2(i) <> "" Then
                                                For j = 0 To UBound(LimLine_Collector)
                                                    If Trim(Get_LineNum(LIM_LINE_ARR2(i))) = LimLine_Collector(j) Then
                                                        l = l + 1
                                                    End If
                                                    If l > 0 Then ' means that line num is already present
                                                        LIMLINE_DUPLICATE = True
                                                    Else
                                                        LIMLINE_DUPLICATE = False
                                                    End If
                                                Next j
                                                If PREV_VAR2DLOG <> CURR_VAR2DLOG Then LIMLINE_DUPLICATE = False ' 1.1.7.2
                                            End If
                                            
'                                            '1.1.2.0 - if DLOG line is conditional, the limits can be reused.
'                                            l = InStr(1, Line, " IF ")
'                                            b = InStr(1, Line, " THEN ")
'                                            v = InStr(1, Line, " DLOG ")
'                                            If l <> 0 And b <> 0 And v <> 0 Then
'                                                If l < b And b < v Then
'                                                    CONDITIONAL_DLOG = True
'                                                End If
'                                            Else
'                                                CONDITIONAL_DLOG = False
'                                            End If
                                            
                                            'Blank the limit line if it was already used in previous tests
                                            If LIMLINE_DUPLICATE = True And SUB_LINES_INDEX = 0 And CONDITIONAL_DLOG = False Then LIM_LINE_ARR2(i) = ""
                                        
                                            Call Mode_Filter(CStr(LIM_LINE_ARR2(i)), output)
                                            
                                            LIM_LINE_ARR2(i) = output
                                            
                                            '1.1.0.9
                                            LIM_LINENUM = Get_LineNum(LIM_LINE_ARR2(i))
                                            
                                            LIM_LINE_COMM = LIM_LINE_ARR2(i)
                                            
                                            If LIM_LINE_ARR2(i) <> "" Then
                                            
                                                'Call Remove_Extra_Mode_Conditions(CStr(LIM_LINE_ARR2(i)), output) 'removed 1.0.1.1
                                                
                                                LIM_LINE_ARR2(i) = output
                                                
                                                s = InStr(1, LIM_LINE_ARR2(i), " OR ")
                                                t = InStr(1, LIM_LINE_ARR2(i), " AND ")
                                                If s > 0 And t = 0 Then
                                                    UTL = Trim(Getstring(LIM_LINE_ARR2(i), ">"))
                                                    LTL = Trim(Getstring(LIM_LINE_ARR2(i), "<"))
                                                ElseIf t > 0 And s = 0 Then
                                                    UTL = Trim(Getstring(LIM_LINE_ARR2(i), "<"))
                                                    LTL = Trim(Getstring(LIM_LINE_ARR2(i), ">"))
                                                Else 'default
                                                    UTL = Trim(Getstring(LIM_LINE_ARR2(i), ">"))
                                                    LTL = Trim(Getstring(LIM_LINE_ARR2(i), "<"))
                                                End If

                                                test_unit = UNIT2DLOG
                                                UTL_Val = CStr(Evaluate(Convert_Units(UTL, UNIT2DLOG)))
                                                LTL_Val = CStr(Evaluate(Convert_Units(LTL, UNIT2DLOG)))
                                                
                                                If InStr(1, UTL_Val, "Error") > 0 Then
                                                    UTL_Val = Strip(UTL, True)
                                                End If
                                                If InStr(1, LTL_Val, "Error") > 0 Then
                                                    LTL_Val = Strip(LTL, True)
                                                End If

                                                'Write decimals on test numbers A LA LTX datalog
                                                'If PREV_DLOG_LINE <> DLOG_LINE And linenum <> PREV_LINE_NUM Then
                                                If linenum <> PREV_LINE_NUM Then
                                                    'Write decimals on test numbers A LA LTX datalog
                                                    If DTOOL_LIM_OPT = True Or STDF_OPT = True Then
                                                        tnum = Autofill_Tnums_with_Ref(m, lines) 'just to obtain tnum 1st
                                                        tnum = TEST_LIST_TNUM(test_counter - 1)
                                                        test_unit = TEST_LIST_UNIT(test_counter - 1)
                                                    Else
                                                        tnum = Autofill_Tnums_with_Ref(m, lines)
                                                    End If
                                                    PREV_TNUM = tnum
                                                Else
                                                    tnum = PREV_TNUM
                                                End If
                                                rng.offset(n, col_tnum).NumberFormat = "@"
                                                
                                                PREV_DLOG_LINE = DLOG_LINE
                                                PREV_LINE_NUM = linenum
                                                
                                                If FIND_VAR_LIMS_MATCH = True Then 'search for variable limits
                                                                                     
                                                    LIM_VARS_INDEX = 0 'reset
                                                    Call Search_Limits_Vars(UTL, lines, m, True, False)
                                                    If LIM_VARS_INDEX > 0 Then UTL_Val = ""
                                 
                                                    LIM_VARS_INDEX = 0 'reset
                                                    Call Search_Limits_Vars(LTL, lines, m, False, True)
                                                    If LIM_VARS_INDEX > 0 Then LTL_Val = ""
                                                    'PREV_INDEX = m
  
                                                End If 'search for variable limits
                                                                                   
                                                If FIND_VAR_LIMS_MATCH = True Then
                                                    If UTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                        UTL_Val = UTL_Val1
                                                        UTL_unit = UTL_unit1
                                                    End If
                                                    If LTL_Val = "" And STOP_WHEN_FOUND = True Then
                                                        LTL_Val = LTL_Val1
                                                        LTL_unit = LTL_unit1
                                                    End If
                                                    UTL_Val1 = ""
                                                    LTL_Val1 = ""
                                                    UTL_unit1 = ""
                                                    LTL_unit1 = ""
                                                End If
                                                            
                                                If FIND_VAR_LIMS_MATCH = True Then
                                                    '2nd level of substitution 1.0.0.5
                                                    If LEVEL2_SUB_EN = True Then
                                                        If InStr(1, LTL_Val, "'=") > 0 Then
                                                            LIM_VARS_INDEX = 0 'reset
                                                            LTL = Mid(LTL_Val, 3, Len(LTL_Val))
                                                            Call Search_Limits_Vars(LTL, lines, LL_PREV_INDEX, False, True)
                                                            LTL_Val = LTL_Val1
                                                            LTL_Val1 = ""
                                                            LTL_unit1 = ""
                                                        End If
                                                        
                                                        If InStr(1, UTL_Val, "'=") > 0 Then
                                                            LIM_VARS_INDEX = 0 'reset
                                                            UTL = Mid(UTL_Val, 3, Len(UTL_Val))
                                                            Call Search_Limits_Vars(UTL, lines, UL_PREV_INDEX, True, False)
                                                            UTL_Val = UTL_Val1
                                                            UTL_Val1 = ""
                                                            UTL_unit1 = ""
                                                        End If ' end of 2nd level
                                                    End If
                                                    
                                                    '3rd level of substitution
                                                    If LEVEL3_SUB_EN = True Then
                                                        If InStr(1, LTL_Val, "'=") > 0 Then
                                                            LTL = Mid(LTL_Val, 3, Len(LTL_Val))
                                                            Call Search_Limits_Vars(LTL, lines, LL_PREV_INDEX, False, True)
                                                            LTL_Val = LTL_Val1
                                                            LTL_Val1 = ""
                                                            LTL_unit1 = ""
                                                        End If
    
                                                        If InStr(1, UTL_Val, "'=") > 0 Then
                                                            UTL = Mid(UTL_Val, 3, Len(UTL_Val))
                                                            Call Search_Limits_Vars(UTL, lines, UL_PREV_INDEX, True, False)
                                                            UTL_Val = UTL_Val1
                                                            UTL_Val1 = ""
                                                            UTL_unit1 = ""
                                                        End If ' end of 3rd level
                                                    End If
                                                End If
  
                                                Call Assess_Comments
                                                Call Gen_Tname_Comment
                                                
                                                'Collect linenumbers to check for redundancy
                                                ReDim Preserve LINENUM_COLLECTOR(C)
                                                LINENUM_COLLECTOR(C) = linenum
                                                C = C + 1
                                                
                                                'Collect limit line numbers to check for redundancy
                                                ReDim Preserve LimLine_Collector(d)
                                                LimLine_Collector(d) = Trim(Get_LineNum(LIM_LINE_ARR2(i)))
                                                total_limlines = total_limlines + 1
                                                d = d + 1
                                                
                                                '1.1.2.1 - erase contents of limline collector after certain #
                                                'too many items in array may cause slow down if there's many parameters
                                                If UBound(LimLine_Collector) > 20 And IsVarArrayEmpty(LimLine_Collector) = False Then
                                                    Erase LimLine_Collector
                                                    d = 0 'reset indexing
                                                End If
                                                
                                                'Remove application error when "<>" is encountered on the limits
                                                If InStr(1, UTL_Val, "<") <> 0 Or InStr(1, UTL_Val, ">") <> 0 Then
                                                    UTL_Val = ""
                                                    rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                                    rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                                End If
                                                
                                                If InStr(1, LTL_Val, "<") <> 0 Or InStr(1, LTL_Val, ">") <> 0 Then
                                                    LTL_Val = ""
                                                    rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                                    rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                                End If
                                                
                                                'Gray out cells of limits using "<>"
                                                If (UTL_Val = LTL_Val) And UTL_Val <> "" Then
                                                    rng.offset(n, col_ll_val).Interior.ColorIndex = 15
                                                    rng.offset(n, col_ul_val).Interior.ColorIndex = 15
                                                End If
                                                
                                                '1.1.1.8 - blank limit if FAIL command is commented out
                                                If m > 1 Then
                                                    'If InStr(1, lines(m - 1), " REM FAIL") <> 0 Then
                                                If (InStr(1, lines(m - 1), " REM FAIL") <> 0 Or InStr(1, lines(m - 2), " REM FAIL") <> 0 Or InStr(1, lines(m - 1), " REMFAIL") <> 0 Or InStr(1, lines(m - 2), " REMFAIL") <> 0) _
                                                    And InStr(1, LIM_LINE_ARR2(i), "GO TO") <> 0 Then '1.1.3.8
                                                        'LIM_LINE_ARR2(i) = ""
                                                        LTL_Val = ""
                                                        UTL_Val = ""
                                                        REM_FAIL = True
                                                        Comments = "FAIL command was commented out, hence limits are irrelevant."
                                                    Else
                                                        REM_FAIL = False
                                                    End If
                                                End If
                                                                                                
                                                'Highlight limits if LTL > UTL
                                                BOGUS_LIMITS = False
                                                If IsNumeric(LTL_Val) = True And IsNumeric(UTL_Val) = True Then
                                                    If Evaluate(LTL_Val) > Evaluate(UTL_Val) Then
                                                        rng.offset(n, col_ll_val).Interior.ColorIndex = 38
                                                        rng.offset(n, col_ul_val).Interior.ColorIndex = 38
                                                        'rng.Offset(n, col_ll_val).AddComment Text:="Lower limit is greater than the upper limit. Please check program conditions."
                                                        'rng.Offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                                        BOGUS_LIMITS = True
                                                        Comments = "Please check the limit condition, looks like it will never FAIL!."
                                                    End If
                                                Else
                                                    BOGUS_LIMITS = False
                                                End If
                                                
                                                Call Limits_Counter(LTL_Val, UTL_Val) '1.0.2.7
                                        
                                                rng.offset(n, col_linenum).value = linenum
                                                rng.offset(n, col_tnum).value = tnum
                                                rng.offset(n, col_tname).NumberFormat = "@"
                                                rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                                    rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                                    rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                                rng.offset(n, col_ul_val).value = UTL_Val
                                                rng.offset(n, col_ll_val).value = LTL_Val
                                                If UTL_Val <> "" And UTL_note <> "" Then
                                                    rng.offset(n, col_ul_val).AddComment Text:=UTL_note
                                                    rng.offset(n, col_ul_val).comment.Shape.TextFrame.AutoSize = True
                                                End If
                                                If LTL_Val <> "" And LTL_note <> "" Then
                                                    rng.offset(n, col_ll_val).AddComment Text:=LTL_note
                                                    rng.offset(n, col_ll_val).comment.Shape.TextFrame.AutoSize = True
                                                End If
                                                rng.offset(n, col_unit).value = test_unit
                                                rng.offset(n, col_ul).value = UTL
                                                rng.offset(n, col_ll).value = LTL
                                                
                                                '1.1.0.9
                                                Call Get_GOTO_LineNum(LIM_LINE_ARR2(i), GOTO_LINENUM)
                                                
                                                rng.offset(n, col_comms).value = Comments
                                                s = InStr(1, LIM_LINE_ARR2(i), "GO TO") + InStr(1, LIM_LINE_ARR2(i), "GO  TO") + InStr(1, LIM_LINE_ARR2(i), "GO   TO")
                                                If InStr(1, LIM_LINE_ARR2(i), linenum) > 0 And s > 0 Or IN_BETWEEN_LINES = True Or _
                                                    (InStr(1, LIM_LINE_ARR2(i), Trim(Get_LineNum(lines(m - 1)))) > 0 _
                                                    And m > 1 And InStr(1, lines(m - 1), " REM") > 0 _
                                                    And InStr(1, lines(m - 1), " FAIL") = 0 And (InStr(1, lines(m - 1), " GO TO") = 0 Or InStr(1, lines(m - 1), " THEN GO TO") > 0)) Then 'checking if the conditions go to the dlog line number
                                                    'rng.Offset(n, col_comms).Value = "Condition(" & i + 1 & "): " & LIM_LINE_ARR2(i)
                                                    If REM_FAIL = False And BOGUS_LIMITS = False Then rng.offset(n, col_comms).value = "Condition(" & (UBound(LIM_LINE_ARR2) - i) + 1 & "): " & LIM_LINE_ARR2(i) ' reverse number
                                                ElseIf SUB_LINES_INDEX > 0 And s > 0 Then 'checking if the conditions go to the dlog line number
                                                    If REM_FAIL = False And BOGUS_LIMITS = False Then rng.offset(n, col_comms).value = "Condition(" & i + 1 & "): " & LIM_LINE_ARR2(i)
                                                    'rng.Offset(n, col_comms).Value = "Condition(" & (UBound(LIM_LINE_ARR2) - i) + 1 & "): " & LIM_LINE_ARR2(i) ' reverse number
                                                ElseIf InStr(1, LIM_LINE_ARR2(i), "THEN FAIL") > 0 Or InStr(1, LIM_LINE_ARR2(i), "THEN  FAIL") > 0 Then
                                                    'rng.Offset(n, col_comms).Value = "Condition(" & i + 1 & "): " & LIM_LINE_ARR2(i)
                                                    If REM_FAIL = False And BOGUS_LIMITS = False Then rng.offset(n, col_comms).value = "Condition(" & (UBound(LIM_LINE_ARR2) - i) + 1 & "): " & LIM_LINE_ARR2(i) ' reverse number
                                                End If
                                                
                                                If UBound(LIM_LINE_ARR2) > 0 Then
                                                    rng.offset(n, col_tname).Interior.ColorIndex = 20
                                                    rng.offset(n, col_tnum).Interior.ColorIndex = 20
                                                    rng.offset(n, col_linenum).Interior.ColorIndex = 20
                                                    rng.offset(n, col_comms).Interior.ColorIndex = 20
                                                End If
                            
                                                'rng.Offset(n, col_comms).Value = Comments
                                                If UTL <> "" And LTL <> "" Then
                                                    rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                                    rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                                ElseIf UTL <> "" And LTL = "" Then
                                                    rng.offset(n, col_ul_vars).value = COMMENTS_UL
                                                ElseIf UTL = "" And LTL <> "" Then
                                                    rng.offset(n, col_ll_vars).value = COMMENTS_LL
                                                Else
                                                    rng.offset(n, col_ll_vars).value = ""
                                                    rng.offset(n, col_ul_vars).value = ""
                                                End If
                                                    
                                                'Save Data for the DUPLICATE cases*********
                                                '1.0.8.8
                                                ReDim Preserve LINENUM_COLLECTOR(n)
                                                LINENUM_COLLECTOR(n) = linenum
                                                
                                                ReDim Preserve TNAME_COLLECTOR(n)
                                                TNAME_COLLECTOR(n) = DLOG_LINE
                                                
                                                ReDim Preserve LL_COLLECTOR(n)
                                                LL_COLLECTOR(n) = LTL_Val
                                                
                                                ReDim Preserve UL_COLLECTOR(n)
                                                UL_COLLECTOR(n) = UTL_Val
                                                
                                                ReDim Preserve UNIT_COLLECTOR(n)
                                                UNIT_COLLECTOR(n) = test_unit
                                                '******************************************
                            
                                                n = n + 1 'advance to next row
                            
                                                'clear once written
                                                tnum = ""
                                                TNAME_COMMENT = ""
                                                COMMENTS_UL = ""
                                                COMMENTS_LL = ""
                                                Comments = ""
                                                UTL = ""
                                                LTL = ""
                                                UTL_Val = ""
                                                LTL_Val = ""
                                                UTL_note = ""
                                                LTL_note = ""
                                                test_unit = ""
                                                
                                                '1.1.0.9
                                                dlog_linenum = ""
                                                GOTO_LINENUM = ""
                                                LIM_LINENUM = ""
                            
                                                Call Clean_up_vars 'clear limit vars
                                            
                                            Else ' just write the dlog name
                                                
                                                Call Assess_Comments
                                                Call Gen_Tname_Comment
                                                test_unit = UNIT2DLOG
                                            
                                                'Collect linenumbers to check for redundancy
                                                ReDim Preserve LINENUM_COLLECTOR(C)
                                                LINENUM_COLLECTOR(C) = linenum
                                                C = C + 1
                                                
                                                'Write decimals on test numbers A LA LTX datalog
                                                If DTOOL_LIM_OPT = True Or STDF_OPT = True Then
                                                    tnum = Autofill_Tnums_with_Ref(m, lines) 'just to obtain tnum 1st
                                                    tnum = TEST_LIST_TNUM(test_counter - 1)
                                                    test_unit = TEST_LIST_UNIT(test_counter - 1)
                                                Else
                                                    tnum = Autofill_Tnums_with_Ref(m, lines)
                                                End If
                                                rng.offset(n, col_tnum).NumberFormat = "@"
                                    
                                                rng.offset(n, col_linenum).value = linenum
                                                rng.offset(n, col_tnum).value = tnum
                                                rng.offset(n, col_tname).NumberFormat = "@"
                                                rng.offset(n, col_tname).value = Trim(DLOG_LINE) ' TNAME
                                                    rng.offset(n, col_tname).AddComment Text:=TNAME_COMMENT
                                                    rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                                                rng.offset(n, col_unit).value = test_unit
                                                rng.offset(n, col_comms).value = Comments
                                                    
                                                'Save Data for the DUPLICATE cases*********
                                                '1.0.8.8
                                                ReDim Preserve LINENUM_COLLECTOR(n)
                                                LINENUM_COLLECTOR(n) = linenum
                                                
                                                ReDim Preserve TNAME_COLLECTOR(n)
                                                TNAME_COLLECTOR(n) = DLOG_LINE
                                                
                                                ReDim Preserve LL_COLLECTOR(n)
                                                LL_COLLECTOR(n) = LTL_Val
                                                
                                                ReDim Preserve UL_COLLECTOR(n)
                                                UL_COLLECTOR(n) = UTL_Val
                                                
                                                ReDim Preserve UNIT_COLLECTOR(n)
                                                UNIT_COLLECTOR(n) = test_unit
                                                '******************************************
                                                
                                                n = n + 1 'advance to next row
                            
                                                'clear once written
                                                tnum = ""
                                                TNAME_COMMENT = ""
                                                COMMENTS_UL = ""
                                                COMMENTS_LL = ""
                                                Comments = ""
                                                UTL = ""
                                                LTL = ""
                                                UTL_Val = ""
                                                LTL_Val = ""
                                                UTL_note = ""
                                                LTL_note = ""
                                                test_unit = ""
                            
                                                Call Clean_up_vars 'clear limit vars
                                                
                                            End If
                                                        
                                        Next i
                                        
                                        ' 1.0.15 - clear vars after looping into lims array
                                        DLOG_LINE_COMM = ""
                                        VAR2DLOG_COMMENT = ""
                                        
                                        tests_found = tests_found + 1
                                        search_start = m
                                        
                                        GoTo NEXT_TEST ' exit line loop
                                    
                                    End If
                                    
                                End If
                            
                            End If 'if CURR_LINE_DLOG
                        
                        End If 'comment_flag = false
                    
                    Next m
                
                End If
'Next Line
NEXT_LINE:
            Next x
       
NEXT_TEST:
            
            '1.1.7.2
            PREV_VAR2DLOG = CURR_VAR2DLOG
            
            'just write the test if never found so that the number of tests will still match that of the reference list
            If TEST_FOUND = False Then
 
                If DTOOL_LIM_OPT = True Or STDF_OPT = True Then
                    tnum = TEST_LIST_TNUM(test_counter - 1)
                    test_unit = TEST_LIST_UNIT(test_counter - 1)
                    rng.offset(n, col_tnum).NumberFormat = "@"
                    rng.offset(n, col_tnum).value = tnum
                    rng.offset(n, col_unit).value = test_unit
                End If
                
                rng.offset(n, col_tname).NumberFormat = "@"
                rng.offset(n, col_linenum).value = "----"
                rng.offset(n, col_tname).value = test
                rng.offset(n, col_tname).Interior.ColorIndex = 15
                    If LINENUM_DUPLICATE = True Or TNAME_DUPLICATE = True Then
                        ReDim Preserve Duplicate_Line_Collector(z)
                        Duplicate_Line_Collector(z) = test
                        z = z + 1
                        
                        '1.0.8.8 ******************
                        If IsVarArrayEmpty(TNAME_COLLECTOR) = False Then
                            For i = 0 To UBound(TNAME_COLLECTOR)
                                If test = TNAME_COLLECTOR(i) Then
                                    rng.offset(n, col_linenum).value = LINENUM_COLLECTOR(i)
                                    'rng.offset(n, col_tnum).value = TNUM_COLLECTOR(i)
                                    rng.offset(n, col_tname).NumberFormat = "@"
                                    'rng.offset(n, col_tname).value = TNAME_COLLECTOR(i)
                                    rng.offset(n, col_ul_val).value = UL_COLLECTOR(i)
                                    rng.offset(n, col_ll_val).value = LL_COLLECTOR(i)
                                    rng.offset(n, col_unit).value = UNIT_COLLECTOR(i)
                                    rng.offset(n, col_comms).value = "Test is a DUPLICATE of a previous test."
                                    Exit For
                                End If
                            Next i
                        End If
                        '**************************
                        
                        rng.offset(n, col_tname).AddComment Text:="Test is a DUPLICATE. " & Chr(10) & "Program seems to call this line multiple times or it is inside a loop or sub."
                    Else
                        rng.offset(n, col_tname).AddComment Text:="NOT FOUND! " & Chr(10) & "Please check the program, possible that the line has been commented out using 'REM'."
                    End If
                    rng.offset(n, col_tname).comment.Shape.TextFrame.AutoSize = True
                n = n + 1
                VAR2DLOG_COMMENT = "" 'clear var2dlog comments
            End If
       
            'Scroll down everytime the view is filled.
            ActiveSheet.Cells(ActiveSheet.Rows.count, Selection.Column).End(xlUp).Select
            
            line_counter = line_counter + 1
            percent_complete = (test_counter / total_test) * 100
            'parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "] by Julz" & " - Overall Progress: " & CInt(percent_complete) & "%"
            'parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "] by Julz" & " ETR: " & Format(TimeRemaining, "hh:mm:ss")
            parser_main.progress_bar.Width = (test_counter / total_test) * 365
            
            Elapsed = StartTime - Now
            TimeRemaining = (100 - percent_complete) * Elapsed / percent_complete
            'parser_main.time_remaining.Caption = Format(TimeRemaining, "hh:mm:ss")
            parser_main.time_remaining.Caption = CInt(percent_complete) & "%"
            rem_time = Split(Format(TimeRemaining, "hh:mm:ss"), ":")

            hours = CInt(rem_time(0))
            minutes = CInt(rem_time(1))
            seconds = CInt(rem_time(2))
            
            If (line_counter Mod 10) = 0 Then ' every 100 lines only
                If hours > 0 Then
                    parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "]" _
                        & " - ETR: " & hours & " hrs, " & minutes & " mins, " & seconds & " secs left"
                ElseIf minutes > 0 Then
                    parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "]" _
                        & " - ETR: " & minutes & " mins, " & seconds & " secs left"
                ElseIf seconds > 0 Then
                    parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "]" _
                        & " - ETR: " & seconds & " secs left"
                End If
            End If

        Next test
        
        Worksheets(ws.Name).range("A:Z").Columns.AutoFit
        Worksheets(ws.Name).Columns("I").ColumnWidth = 50
        Worksheets(ws.Name).Columns("J").ColumnWidth = 50
        Worksheets(ws.Name).Columns("D").ColumnWidth = 10
        Worksheets(ws.Name).Columns("E").ColumnWidth = 10
        Worksheets(ws.Name).Columns("G").ColumnWidth = 10
        Worksheets(ws.Name).Columns("H").ColumnWidth = 10
        
'        If UBound(lines) < 10 Then
'
'            Post parser_main.output_log, vbCrLf & "NOTE: Your program '" & File & "' doesn't seem to have any line feeds!" & vbCrLf & _
'                "Copy your program to Wordpad or Notepad++ then save it back to a '*.txt' file." & vbCrLf, False
'
'        End If
        
        'log user activity into file to monitor app usage
'        x = 0
'        If IsVarArrayEmpty(LimLine_Collector) = False Then
'            For i = 0 To UBound(LimLine_Collector)
'                If LimLine_Collector(i) <> "" Then
'                    x = x + 1
'                End If
'            Next i
'        End If
        
        If references.reference_sheet_option.value = True Then ref_type = "Ref='Reference Sheet'"
        If references.stdf_option.value = True And references.patch_stdf.value = False Then ref_type = "Ref='STDF/NoLimPatch'"
        If references.stdf_option.value = True And references.patch_stdf.value = True Then ref_type = "Ref='STDF/WithLimPatch'"
        If references.dtool_limfile_option.value = True Then ref_type = "Ref='Datatool Limit File'"
        If references.dlog_file_option.value = True Then ref_type = "Ref='DLOG File'"
        
        'Call log_user(File, CStr(Format((Now - Per_File_Start), "hh:mm:ss")), CStr(tests_found), ref_type, CStr(x), CStr(UBound(lines) + 1))
        Call log_user(File, CStr(Format((Now - Per_File_Start), "hh:mm:ss")), CStr(tests_found), ref_type, CStr(total_limlines), CStr(UBound(lines) + 1))
        
        'Clear line number collector for next file.
        If IsVarArrayEmpty(LINENUM_COLLECTOR) = False Then
'            For i = 0 To UBound(LINENUM_COLLECTOR)
'                LINENUM_COLLECTOR(i) = ""
'            Next i
            Erase LINENUM_COLLECTOR
        End If
        
        If IsVarArrayEmpty(FILTERED_TNUMS) = False Then
'            For i = 0 To UBound(FILTERED_TNUMS)
'                FILTERED_TNUMS(i) = ""
'            Next i
            Erase FILTERED_TNUMS
        End If
        
        'Clear line number collector for next file.
        If IsVarArrayEmpty(LimLine_Collector) = False Then
'            For i = 0 To UBound(LimLine_Collector)
'                LimLine_Collector(i) = ""
'            Next i
            Erase LimLine_Collector
        End If
        
        '1.0.8.8 ******************
        If IsVarArrayEmpty(TNAME_COLLECTOR) = False Then
            Erase LINENUM_COLLECTOR
            Erase TNAME_COLLECTOR
            Erase UL_COLLECTOR
            Erase LL_COLLECTOR
            Erase UNIT_COLLECTOR
        End If
        '**************************
        
        ' Reset the column counter.
        n = 0
        ' Advance to the next row on the worksheet.
        Set rng = rng.offset(1, 0)
        
        Application.GoTo ActiveSheet.range("A1"), True
        
        Call Clean_up_vars 'clear limit vars
        
        If IsVarArrayEmpty(Duplicate_Line_Collector) = False Then Erase Duplicate_Line_Collector
        If IsVarArrayEmpty(SUB_LINES) = False Then Erase SUB_LINES '1.1.2.7
        
        'Post parser_main.output_log, vbCrLf & "Total extracted limits: " & TOTAL_LIMITS & " (lower + upper limits)", False
        
        If test_counter = total_test Then
            tbox_output = "Processing test(s) from " & reference_source & ", # (" & test_counter & ") of " & total_test & " - 100%. " _
                & vbCrLf & "Test Parameter Search: Complete." _
                & vbCrLf & "Found a total of " & tests_found & "/" & test_counter & " test parameters and " & TOTAL_LIMITS & " limits." _
                & vbCrLf & "Number of Test(s) missed: " & test_counter - tests_found
            Post parser_main.output_log, tbox_output & vbCrLf, True
            DoEvents
        End If
        
        Call copy_program_file(path, File)
        
        If IsVarArrayEmpty(Limit_Array) = False Then Erase Limit_Array
        If IsVarArrayEmpty(DATA_ARR) = False Then Erase DATA_ARR
        If IsVarArrayEmpty(DATA_ARR_LineNum) = False Then Erase DATA_ARR_LineNum
        If IsVarArrayEmpty(LOADED_SUBS) = False Then Erase LOADED_SUBS
        
NEXT_FILE:
    
    If references.patch_stdf.value = True And references.stdf_option = True And VALID_FILE = True Then
'         tbox_output = "Injecting extracted limits to the STDF, please wait......"
'         Post parser_main.output_log, tbox_output & vbCrLf, True
'         DoEvents
         
         Call Update_STDF(File)
         
'         tbox_output = "New STDF file generated with the embedded limits."
'         Post parser_main.output_log, tbox_output & vbCrLf, True
    End If
    
    LAST_LINE_SEARCHED = 0
    
ErrHandler:

    Next File
    
    'Call OptimizeCode_End
    
    parser_main.Caption = "LTX Program Limits Parser [" & APP_VERSION & "]" & " - Parsing Complete"
            
    Post parser_main.output_log, vbCrLf & "-----------------------------------", False
    If file_cnt > 1 Then
        Post parser_main.output_log, vbCrLf & "Parsing of programs complete!", False
        'parser_main.output_log.Value = "Parsing of program(s) complete!"
    ElseIf file_cnt = 1 Then
        Post parser_main.output_log, vbCrLf & "Parsing of program complete!", False
    Else
        Post parser_main.output_log, vbCrLf & "No programs found to process.", False
    End If
    Post parser_main.output_log, vbCrLf & "-----------------------------------", False

    EndTime = Now
    Elapsed = EndTime - StartTime
    Post parser_main.output_log, vbCrLf & "Elapsed time: " & Format(Elapsed, "hh:mm:ss") & " (hh:mm:ss)", False

    Worksheets("Home").Activate
    If file_cnt > 0 Then
        MsgBox "Parsing of program(s) complete!", vbInformation, "Notification"
    Else
        MsgBox "No valid LTX programs found! Please check if your directory is correct. Or try renaming your program to *.txt.", vbCritical, "Notification"
    End If
    
    ' Set focus to msgbox
    'AppActivate Application.Caption
    'DoEvents

End Function

Sub OptimizeCode_Begin()

Application.ScreenUpdating = False

EventState = Application.EnableEvents
Application.EnableEvents = False

CalcState = Application.Calculation
Application.Calculation = xlCalculationManual

PageBreakState = ActiveSheet.DisplayPageBreaks
ActiveSheet.DisplayPageBreaks = False

End Sub

Sub OptimizeCode_End()

ActiveSheet.DisplayPageBreaks = PageBreakState
Application.Calculation = CalcState
Application.EnableEvents = EventState
Application.ScreenUpdating = True

End Sub
