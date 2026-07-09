Attribute VB_Name = "Lim_Gen"
Option Explicit

Public SHEETS_ARR() As Variant
Public LIM_FILENAME As String
Public SAVETO_DIR As String
Public SOURCE_SHEET As String
Public APPEND_TNUM As Boolean '1.0.2.5
Public APPEND_UNIT As Boolean '1.1.1.0
Public use_infinity_symbol As Boolean
Public Convert_Tnum_to_Decimal As Boolean '1.1.6.4

Public Function Get_Sheets() As Boolean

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
        MsgBox "No sheet(s) found that was generated from the Parser! Kindly run the Parser or paste your limits on a new sheet. Refer to the '?' button.", vbCritical, "Limit Sheet Error"
        Exit Function
        Get_Sheets = False
    Else
        Get_Sheets = True
    End If

End Function

Public Function init_lim_gen()
    
    Dim username As String, answer As String
    
    Call read_prev_dir
    limit_generator.sheet_list.List = SHEETS_ARR
    limit_generator.sheet_list.Text = limit_generator.sheet_list.List(0)
    
    username = Environ("USERNAME")
    
    DEBUG_RUN = False ' init state
    
    If username = "JPalon" Then
        
        answer = MsgBox("Hi Julius. Is this a DEBUG run?", vbQuestion + vbYesNo, "DEBUG OPTIONS")
        If answer = vbNo Then
            DEBUG_RUN = False
        Else
            DEBUG_RUN = True
        End If
        
    End If
    
End Function

Sub launch_lim_gen()

    If Get_Sheets = True Then
        Call init_lim_gen
    End If
    
    limit_generator.Show

End Sub

Public Function Generate_Limits()
    
    Dim Folder  As Object
    Dim Files As Variant
    Dim File As Variant
    Dim str_len As Integer
    Dim path As Variant
    Dim FilePath As String
    Dim j As Integer, i As Integer, z As Integer
    Dim TestName_Collector() As String
    Dim tname_counter As Integer
    Dim test As Variant
    Dim tnum_temp As String, tnum_str() As String
    
    ' Go to Tools -> References... and check "Microsoft Scripting Runtime" to be able to use
    ' the FileSystemObject which has many useful features for handling files and folders
    Dim fso As FileSystemObject
    Set fso = New FileSystemObject
    Dim fileStream As TextStream
    Dim tnum As String
    Dim Tname As String
    Dim TNAME_DUPLICATE As String
    Dim ll As String
    Dim ul As String
    Dim Unit As String
    Dim limit_str As String
    
    Dim space1 As String, space2 As String, space3 As String, space4 As String
    Dim space5 As String, space6 As String, space7 As String, space8 As String
    Dim space9 As String, space10 As String, space11 As String
    
    Dim tnum_arr() As String
    
    Dim ws As Worksheet, rng As range
    
    LIM_FILENAME = limit_generator.filename_input.value
    SAVETO_DIR = limit_generator.dir_input.value
    SOURCE_SHEET = limit_generator.sheet_list.value
    path = limit_generator.dir_input.value
    
    Call Check_Trial_Period
    If EXPIRED = True Then Exit Function 'added 1.0.2.0
    
    'Field check - directory empty
    If path = "" Then
        MsgBox "Please provide the directory you want to save your file into!", vbCritical, "Directory Error"
        Exit Function
    End If
    
    'Field check - filename empty
    If LIM_FILENAME = "" And limit_generator.use_sheet_name.value = False Then
        MsgBox "Please provide a filename!", vbCritical, "Filename Error"
        Exit Function
    End If
    
    If limit_generator.datatool.value = True Then
        'append a file extension if not present
        If InStr(1, LIM_FILENAME, ".lim") = 0 And InStr(1, LIM_FILENAME, ".LIM") = 0 Then
            LIM_FILENAME = LIM_FILENAME & ".lim"
        End If
    ElseIf limit_generator.histogrammer.value = True Then
        'append a file extension if not present
        If InStr(1, LIM_FILENAME, ".csv") = 0 And InStr(1, LIM_FILENAME, ".CSV") = 0 Then
            LIM_FILENAME = LIM_FILENAME & ".CSV"
        End If
    Else
        'append a file extension if not present
        If InStr(1, LIM_FILENAME, ".txt") = 0 And InStr(1, LIM_FILENAME, ".txt") = 0 Then
            LIM_FILENAME = LIM_FILENAME & ".txt"
        End If
    End If
    
    If SOURCE_SHEET = "" Then
        MsgBox "No sheet(s) found that was generated from the Parser! Kindly run the Parser or paste your limits on a new sheet.", vbCritical, "Limit Sheet Error"
        Exit Function
    End If
    
    With CreateObject("Shell.Application")
        Set Folder = .Namespace(path)
    End With
    
    'Check that the folder exists.
    If Folder Is Nothing Then
        MsgBox SAVETO_DIR & " - Directory not found. ", vbExclamation, "Directory ERROR"
        Exit Function
    End If
       
    'put a backslash to the end of the dir if not existing
    str_len = Len(SAVETO_DIR)
    If Mid(SAVETO_DIR, str_len, 1) <> "\" Then
        SAVETO_DIR = SAVETO_DIR & "\"
    End If
    
    If DEBUG_RUN = True Then
        If limit_generator.datatool.value = True Then
            If LIM_FILENAME = "<Filename.lim>" Or limit_generator.use_sheet_name = True Then
                LIM_FILENAME = limit_generator.sheet_list.value & "_datatool_limits.lim"
            End If
        ElseIf limit_generator.histogrammer.value = True Then
            If LIM_FILENAME = "<Filename.CSV>" Or limit_generator.use_sheet_name = True Then
                LIM_FILENAME = limit_generator.sheet_list.value & "_histogrammer_limits.CSV"
            End If
        Else
            If LIM_FILENAME = "<Filename.txt>" Or limit_generator.use_sheet_name = True Then
                LIM_FILENAME = limit_generator.sheet_list.value & "_exensio_limits.txt"
            End If
        End If
    End If
    
    'check if file already exists
    Set Files = Folder.Items
    For Each File In Files
        If File = LIM_FILENAME Then
            If MsgBox("File already exists, do you want to overwrite?", vbYesNo, "Filename Duplicate") = vbNo Then
                'limit_generator.filename_input.BackColor = vbWhite
                'limit_generator.filename_input.Enabled = True
                If limit_generator.use_sheet_name.value = False Then
                    limit_generator.filename_input.SetFocus
                End If
                Exit Function
            End If
        End If
    Next File
    
    FilePath = SAVETO_DIR & LIM_FILENAME
    
    If limit_generator.exensio.value = True Then
        Set fileStream = fso.CreateTextFile(FilePath, , True) 'added true for unicode
    Else
        Set fileStream = fso.CreateTextFile(FilePath)
    End If
    
    Set ws = Worksheets(SOURCE_SHEET)
    Set rng = ws.range("B2")
    
    If limit_generator.datatool.value = True Then
        'Write headers
        fileStream.WriteLine "# Limit file for file(s):"
        fileStream.WriteLine "# Generated from sheet " & Chr(34) & SOURCE_SHEET & Chr(34) & " using Limit File Generator for Datatool by Julius Palon."
        fileStream.WriteLine "# TestNum                          TestName Unit      LoQC      HiQC LoBogus HiBogus     Guardband      loPD      hiPD  FailBin"
        fileStream.WriteLine "#"
    ElseIf limit_generator.histogrammer.value = True Then
        'Write headers
        'fileStream.WriteLine "Test#,Description,Units,DS Min,DS Max,EFR Min,EFR Max,EQR Min,EQR Max,EQT Min,EQT Max,WS Min,WS Max,FT Min,FT Max,QAR Min,QAR Max,QAT Min,QAT Max"
        fileStream.WriteLine "Test#,Description,Units,DS Min,DS Max"
    Else
        'exensio
        fileStream.WriteLine "Name" & Chr(9) & "Lower Limit" & Chr(9) & "Target Limit" & Chr(9) & "Upper Limit"
    End If
    
    j = 0
    Tname = rng.offset(j, 1).value ' initialize loop
    If rng.offset(j, 1).value = "" Then
        MsgBox Chr(34) & limit_generator.sheet_list.value & Chr(34) & " doesn't seem to contain anything. Please check!", vbExclamation, "Limit Sheet Error"
        Exit Function
    End If
    
    z = 0
    
    'Write each row in the sheet into the text file
    While Tname <> ""
        
        tnum = Trim(rng.offset(j, 0).value)
        Tname = Trim(rng.offset(j, 1).value)
        ll = Trim(rng.offset(j, 2).value)
        ul = Trim(rng.offset(j, 3).value)
        Unit = Trim(rng.offset(j, 4).value)
        If Unit = "" Then Unit = " " 'Datatool has a space
        j = j + 1
        
        If InStr(1, ll, "=") > 0 Then ll = "" 'blank LL if there's formula
        If InStr(1, ul, "=") > 0 Then ul = "" 'blank UL if there's formula
        
        If limit_generator.datatool.value = True Then
            'Calculate spaces so that the columns are still aligned after writing
            'Total length for the column - test data
            str_len = 3
            space1 = ""
            
            'if tnums contain subtests then convert to whole number
            If InStr(1, tnum, ".") > 1 And IsNumeric(tnum) = True Then
                tnum_arr = Split(tnum, ".")
                'Tnum = CStr(Evaluate(CLng(tnum_arr(0) * 100000) + CLng(tnum_arr(1))))
                tnum = CStr(Evaluate(CLng(tnum_arr(0) * 100) + CLng(tnum_arr(1)))) 'changed to 100 to match LTC's STDF Converter
            End If
            
            If str_len < Len(tnum) Then
                space1 = "" ' no need as this is at the edge
            Else
                For i = 0 To str_len - Len(tnum)
                    space1 = space1 & " "
                Next i
            End If
            
            str_len = 33
            space2 = ""
            If str_len <= Len(Tname) Then
                space2 = " "
            Else
                For i = 0 To str_len - Len(Tname)
                    space2 = space2 & " "
                Next i
            End If
            
            str_len = 3
            space3 = ""
            If str_len <= Len(Unit) Then
                space3 = " "
            Else
                For i = 0 To str_len - Len(Unit)
                    space3 = space3 & " "
                Next i
            End If
            
            str_len = 7
            space4 = ""
            If str_len <= Len(ll) Then
                space4 = " "
            Else
                For i = 0 To str_len - Len(ll)
                    space4 = space4 & " "
                Next i
            End If
            
            str_len = 7
            space5 = ""
            If str_len <= Len(ul) Then
                space5 = " "
            Else
                For i = 0 To str_len - Len(ul)
                    space5 = space5 & " "
                Next i
            End If
            
            'Constant spaces
            space6 = "     "
            space7 = "     "
            space8 = "             "
            
            str_len = 7
            space9 = ""
            If str_len <= Len(ll) Then
                space9 = " "
            Else
                For i = 0 To str_len - Len(ll)
                    space9 = space9 & " "
                Next i
            End If
            
            str_len = 7
            space10 = ""
            If str_len <= Len(ul) Then
                space10 = " "
            Else
                For i = 0 To str_len - Len(ul)
                    space10 = space10 & " "
                Next i
            End If
            
            'Constant space
            space11 = "    "
            
            'Write each row
            limit_str = space1 & Chr(34) & tnum & Chr(34) & space2 & Chr(34) & Tname & Chr(34) & space3 & Chr(34) & Unit & Chr(34) & space4 _
                    & Chr(34) & ll & Chr(34) & space5 & Chr(34) & ul & Chr(34) & space6 & Chr(34) & Chr(34) & space7 & Chr(34) & Chr(34) & space8 _
                    & Chr(34) & "0" & Chr(34) & space9 & Chr(34) & ll & Chr(34) & space10 & Chr(34) & ul & Chr(34) & space11 & Chr(34) & Chr(34)
        ElseIf limit_generator.histogrammer.value = True Then
            'histogrammer
            
            If ll = "" Or IsNumeric(ll) = False Then ll = "NaN"
            If ul = "" Or IsNumeric(ul) = False Then ul = "NaN"
            
            '1.0.9.0 -  convert datatool tnum format into histogrammer format
            If InStr(1, tnum, ".") = 0 And tnum <> "" And IsNumeric(tnum) = True Then
                If (CLng(tnum) / 100000) > 1 Or (CLng(tnum) / 100000) = 1 Then
                    tnum_temp = (CLng(tnum)) / 100000
                    tnum_str = Split(CStr(tnum_temp), ".")
            
                    If (CLng(tnum)) Mod 100000 = 0 Then 'to check for whole numbers
                        tnum = CStr(CLng(tnum_str(0))) & ".0"
                    Else
                        'tnum_str(1) = "001" - debug
                        If Len(CStr(CLng(tnum_str(1)))) = 1 Then
                            If Len(CStr(tnum_str(1))) = 5 Then
                                tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1)))
                            ElseIf Len(CStr(tnum_str(1))) = 4 Then
                                tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1))) & "0"
                            ElseIf Len(CStr(tnum_str(1))) = 3 Then
                                tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1))) & "00"
                            End If
                        ElseIf Len(CStr(CLng(tnum_str(1)))) = 2 Then
                            If Len(CStr(tnum_str(1))) = 5 Then
                                tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1)))
                            ElseIf Len(CStr(tnum_str(1))) = 4 Then
                                tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1))) & "0"
                            ElseIf Len(CStr(tnum_str(1))) = 3 Then
                                tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1))) & "00"
                            End If
                        Else
                            tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1)))
                        End If
                    End If
                Else
                    tnum_temp = (CLng(tnum)) / 100
                    tnum_str = Split(CStr(tnum_temp), ".")
                    If (CLng(tnum)) Mod 100 = 0 Then 'to check for whole numbers
                        tnum = CStr(CLng(tnum_str(0))) & ".0"
                    Else
                        tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1)))
                    End If
                End If
            End If
            ' end 1.0.9.0
            
            'Write each row
            'limit_str = "    " & tnum & "," & Chr(34) & tname & Chr(34) & "," & unit & "," & ll & "," & ul & "," & ll & "," & ul & "," & ll & "," & ul & "," & ll & "," & ul & "," & ll & "," & ul & "," & ll & "," & ul & "," & ll & "," & ul & "," & ll & "," & ul
            limit_str = "    " & tnum & "," & Chr(34) & Tname & Chr(34) & "," & Unit & "," & ll & "," & ul
        Else
            'exensio
            tname_counter = 0
            If APPEND_TNUM = False Then
                If IsVarArrayEmpty(TestName_Collector) = False Then
                    For Each test In TestName_Collector
                        If Tname = test Then
                            tname_counter = tname_counter + 1
                        End If
                    Next test
                End If
            End If
            
            ' append (#) after the tname, where # is the number of duplicated tname
            If tname_counter > 0 Then
                TNAME_DUPLICATE = Tname & " (" & tname_counter + 1 & ")"
            Else
                TNAME_DUPLICATE = Tname
            End If
            
            '1.1.6.4 - Remove N/A that causes Exensio to report "invalid format".
            If IsNumeric(ll) = False Then ll = ""
            If IsNumeric(ul) = False Then ul = ""
            
            If use_infinity_symbol = False Then
                If ll = "" Then ll = "-Infinity"
                If ul = "" Then ul = "Infinity"
            Else
                If ll = "" Then ll = "-" & ChrW(8734) ' negative infinity
                If ul = "" Then ul = ChrW(8734) ' for infinity symbol
            End If
            
            '1.1.6.4 - option to convert test numbers to decimal
            If APPEND_TNUM = True And Convert_Tnum_to_Decimal = True Then
                If InStr(1, tnum, ".") = 0 And tnum <> "" And IsNumeric(tnum) = True Then
                    If (CLng(tnum) / 100000) > 1 Or (CLng(tnum) / 100000) = 1 Then
                        tnum_temp = (CLng(tnum)) / 100000
                        tnum_str = Split(CStr(tnum_temp), ".")
                
                        If (CLng(tnum)) Mod 100000 = 0 Then 'to check for whole numbers
                            tnum = CStr(CLng(tnum_str(0))) & ".0"
                        Else
                            'tnum_str(1) = "001" - debug
                            If Len(CStr(CLng(tnum_str(1)))) = 1 Then
                                If Len(CStr(tnum_str(1))) = 5 Then
                                    tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1)))
                                ElseIf Len(CStr(tnum_str(1))) = 4 Then
                                    tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1))) & "0"
                                ElseIf Len(CStr(tnum_str(1))) = 3 Then
                                    tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1))) & "00"
                                End If
                            ElseIf Len(CStr(CLng(tnum_str(1)))) = 2 Then
                                If Len(CStr(tnum_str(1))) = 5 Then
                                    tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1)))
                                ElseIf Len(CStr(tnum_str(1))) = 4 Then
                                    tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1))) & "0"
                                ElseIf Len(CStr(tnum_str(1))) = 3 Then
                                    tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1))) & "00"
                                End If
                            Else
                                tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1)))
                            End If
                        End If
                    Else
                        tnum_temp = (CLng(tnum)) / 100
                        tnum_str = Split(CStr(tnum_temp), ".")
                        If (CLng(tnum)) Mod 100 = 0 Then 'to check for whole numbers
                            tnum = CStr(CLng(tnum_str(0))) & ".0"
                        Else
                            tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1)))
                        End If
                    End If
                End If
            End If
            
            If APPEND_TNUM = True Then
                If APPEND_UNIT = True Then
                    '1.1.5.4 - if unit is 'NA' then blank it as Exensio does not recognize "NA"
                    If Unit = "NA" Or Unit = " " Then Unit = ""
                    limit_str = TNAME_DUPLICATE & "," & tnum & "," & Unit & Chr(9) & ll & Chr(9) & "NaN" & Chr(9) & ul
                Else
                    limit_str = TNAME_DUPLICATE & "," & tnum & Chr(9) & ll & Chr(9) & "NaN" & Chr(9) & ul
                End If
            Else
                If APPEND_UNIT = True Then
                    limit_str = TNAME_DUPLICATE & "," & Unit & Chr(9) & ll & Chr(9) & "NaN" & Chr(9) & ul
                Else
                    limit_str = TNAME_DUPLICATE & Chr(9) & ll & Chr(9) & "NaN" & Chr(9) & ul
                End If
            End If
            
            'collect tnames after writing
            ReDim Preserve TestName_Collector(z)
            TestName_Collector(z) = Tname
            z = z + 1
            
        End If
            
        If Tname <> "" Then
                fileStream.WriteLine limit_str
        End If
              
    Wend
    
    If limit_generator.datatool.value = True Then
        If (Tname <> "Test Site Number" Or Tname <> "Test Head Number" Or Tname <> "Wafer Number" Or Tname <> "Wafer X Coordinate" Or Tname <> "Wafer Y Coordinate") And InStr(1, tnum, "-") = 0 Then
            
            fileStream.WriteLine "  " & Chr(34) & -1 & Chr(34) & "                  " & Chr(34) & "Test Site Number" & Chr(34) & "   " & Chr(34) & " " & Chr(34) & "        " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "     " & Chr(34) & Chr(34) & "     " & Chr(34) & Chr(34) & "              " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "    " & Chr(34) & Chr(34)
            fileStream.WriteLine "  " & Chr(34) & -2 & Chr(34) & "                  " & Chr(34) & "Test Head Number" & Chr(34) & "   " & Chr(34) & " " & Chr(34) & "        " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "     " & Chr(34) & Chr(34) & "     " & Chr(34) & Chr(34) & "              " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "    " & Chr(34) & Chr(34)
            fileStream.WriteLine "  " & Chr(34) & -3 & Chr(34) & "                      " & Chr(34) & "Wafer Number" & Chr(34) & "   " & Chr(34) & " " & Chr(34) & "        " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "     " & Chr(34) & Chr(34) & "     " & Chr(34) & Chr(34) & "              " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "    " & Chr(34) & Chr(34)
            fileStream.WriteLine "  " & Chr(34) & -4 & Chr(34) & "                " & Chr(34) & "Wafer X Coordinate" & Chr(34) & "   " & Chr(34) & " " & Chr(34) & "        " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "     " & Chr(34) & Chr(34) & "     " & Chr(34) & Chr(34) & "              " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "    " & Chr(34) & Chr(34)
            fileStream.WriteLine "  " & Chr(34) & -5 & Chr(34) & "                " & Chr(34) & "Wafer Y Coordinate" & Chr(34) & "   " & Chr(34) & " " & Chr(34) & "        " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "     " & Chr(34) & Chr(34) & "     " & Chr(34) & Chr(34) & "              " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "        " & Chr(34) & Chr(34) & "    " & Chr(34) & Chr(34)
        
        End If
    End If
    
    'Close
    fileStream.Close
    
    If fso.FileExists(FilePath) Then
    '& vbCrLf
        'MsgBox Chr(34) & LIM_FILENAME & Chr(34) & " was successfully generated in " & Chr(34) & SAVETO_DIR & Chr(34) & ".", vbInformation, "Limit File Creation Successful"
        MsgBox "The following file was successfully generated:" & vbCrLf & vbCrLf & Chr(34) & LIM_FILENAME & Chr(34) & vbCrLf & vbCrLf & "located at:" & vbCrLf & vbCrLf & Chr(34) & SAVETO_DIR & Chr(34), vbInformation, "Limit File Creation Successful"
    
    If limit_generator.datatool.value = True Then
        MsgBox "Please do note that to be able to use the generated *.lim file in Datatool, the user should follow the instructions on the Home sheet or use the STDF file as your Test List Reference (check the reference option and browse for your STDF prior parsing), otherwise it probably won't work!", vbInformation, "Datatool Limit File Notes"
    End If
    
    End If
    
    Set fileStream = Nothing
    Set fso = Nothing
    
    If limit_generator.open_file.value = True Then
        Shell "C:\WINDOWS\explorer.exe """ & SAVETO_DIR & "", vbNormalFocus
        Shell ("C:\Windows\system32\notepad.exe" & " " & FilePath), vbNormalFocus
    End If
    
    Call log_user_lim_gen(LIM_FILENAME, SOURCE_SHEET, j - 1) '1.0.2.0
    
End Function
