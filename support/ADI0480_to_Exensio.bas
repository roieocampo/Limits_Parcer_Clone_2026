Attribute VB_Name = "ADI0480_to_Exensio"
Option Explicit

Public QAL() As String
Public QAU() As String
Public No_of_Columns As Integer
Public Headers() As String
Public Column_Data(2500, 40) As String
Public Total_Output_Files As Integer
Public SAVETO_DIR As String
Public LIM_FILENAME_Collector() As String
Public Filename_Index As Integer
Public TSR_TNAME() As String
Public TSR_TNUM() As String
Public DUPLICATE_TNUMS() As String
Public TSR_TNUM_COLLECTOR() As String

Public Function Parse_ADI0480_CSV()

    On Error Resume Next

    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim txtStream As TextStream
    Dim TextLine As String
    Dim i As Long, j As Long, k As Long, l As Long
    Dim FilePath As String
    
    Dim Row_Raw_Data() As String
    
    'Dim Tname() As String
    'Dim Tnum() As String
    'Dim Unit() As String
    
    Dim comma_next As Integer
    Dim comma_prev As Integer
    Dim temp_counter As Integer
    Dim test_counter As Integer
    Dim output_filename As String
    Dim Temperature As String
    Dim temp_str As String
    Dim end_of_str_counter As Long
    
    Dim msg0 As String, msg1 As String, msg2 As String, msg3 As String, msg4 As String, msg5 As String, msg6 As String
    
    Call Check_Trial_Period
    'If EXPIRED = True Then Exit Function 'added 1.0.2.0
    
    'Read TNUMs and TNAMEs from Exensio TSR in *.TXT
    Call Parse_TSR_TXT
    
    Filename_Index = 0 ' reset
    test_counter = 0
    
    FilePath = adi0480_to_exensio_yield_limgen.path_input.value
    'FilePath = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\LTX Limits Parser\ADI0480 to Exensio Limits\MULTI_PASS_DS.csv"
    
    ' Get a FileSystem object
    Set fso = New FileSystemObject
    
    If IsUnicodeFile(FilePath) = True Then
        Set txtStream = fso.OpenTextFile(FilePath, ForReading, False, -1) ' -1 for UNICODE
    Else
        Set txtStream = fso.OpenTextFile(FilePath, ForReading, False) ' -1 for UNICODE
    End If
    
    i = 0 'to offset column for each line
    j = 0
    end_of_str_counter = 0
    ' Read the file one line at a time
    Do While Not txtStream.AtEndOfStream
    
        TextLine = Trim(txtStream.ReadLine) 'read line
        'increment
        
        'Parse the header from left to right and count how many columns/limit set there are
        'Sample header:
        '   Test Number,Test Name,Units,PDL @-60,PDU @-60,PDL @25,PDU @25,PDL @155,PDU @155,VirtualYield @-60,VirtualYield @25,VirtualYield @155,QAL, QAU,
        If i = 0 Then
        
            'Remove the last "," - 1.1.6.3
            'Extra commas in the end of the line messes with my count
            While Mid(TextLine, Len(TextLine), 1) = ","
                TextLine = Mid(TextLine, 1, Len(TextLine) - 1)
            Wend
            
            'append a "," in the end to not alter the previous algo
            TextLine = TextLine & ","
        
            'Test Number
            comma_prev = InStr(1, TextLine, ",")
            comma_next = InStr(comma_prev + 1, TextLine, ",")
            If comma_prev > 0 And comma_prev < Len(TextLine) Then
                ReDim Preserve Headers(j)
                Headers(j) = Mid(TextLine, 1, comma_next - comma_prev + 1)
                Column_Data(0, j) = Headers(j)
                j = j + 1
            End If
            
            'Test Name, Units and onwards
            'While comma_prev < Len(TextLine) And end_of_str_counter <> Len(TextLine)
            While comma_prev < Len(TextLine) And comma_next <> 0
                comma_next = InStr(comma_prev + 1, TextLine, ",")
                If comma_prev > 0 And comma_prev < Len(TextLine) Then
                    ReDim Preserve Headers(j)
                    Headers(j) = Trim(Mid(TextLine, comma_prev + 1, comma_next - comma_prev - 1))
                    Column_Data(0, j) = Headers(j)
                    j = j + 1
                End If
                comma_prev = InStr(comma_next, TextLine, ",")
                'end_of_str_counter = end_of_str_counter + 1
            Wend
            
            No_of_Columns = j

        End If
        
        'Read the column values from right to left and store to array
        'Sample Data:
        '   1000000,Continuity_EN,mVOLTS,-779.3080778074527,-745.9925861829363,-715.1911147744811,-688.9145779695684,-568.4106249001577,-548.565146700797,NaN,92.5350511557408,97.77777777777777,-716.9613824353794,-687.1443105646206,
        If i > 0 Then
            
'            'Remove the last ","
'            If Mid(TextLine, Len(TextLine), 1) = "," Then
'                TextLine = Mid(TextLine, 1, Len(TextLine) - 1)
'            End If
            
            'Remove the last "," - 1.1.6.3
            'Extra commas in the end of the line messes with my count
            While Mid(TextLine, Len(TextLine), 1) = ","
                TextLine = Mid(TextLine, 1, Len(TextLine) - 1)
            Wend
            
            'Split text line into an array using "," as delimiter
            Row_Raw_Data = Split(TextLine, ",")
            
            'Store data per column but skip the test parameter name
            l = 0
            For k = UBound(Row_Raw_Data) To LBound(Row_Raw_Data) Step -1
                Column_Data(i, ((No_of_Columns - 1) - l)) = Row_Raw_Data(k)
                l = l + 1
                If l = No_of_Columns - 1 Then Exit For
            Next k
            
            'Tnum - always 1st
            Column_Data(i, 0) = Row_Raw_Data(0)
            
            'Test name: if indexes are equal
            If UBound(Row_Raw_Data) = UBound(Headers) Then
                Column_Data(i, 1) = Row_Raw_Data(1)
            Else 'dependent on the position of the unit
                If Column_Data(i, 2) <> "" Then 'if unit not blank
                    comma_prev = InStr(1, TextLine, ",")
                    temp_counter = InStr(1, TextLine, Column_Data(i, 2) + "," + Column_Data(i, 3)) 'use the unit and the next column data
                    If temp_counter > 0 Then
                        Column_Data(i, 1) = Mid(TextLine, comma_prev + 1, temp_counter - comma_prev - 2)
                    End If
                Else 'if unit is blank
                    comma_prev = InStr(1, TextLine, ",")
                    temp_counter = InStr(1, TextLine, ",," & Column_Data(i, 3))
                    If temp_counter > 0 Then
                        Column_Data(i, 1) = Mid(TextLine, comma_prev + 1, temp_counter - comma_prev - 1)
                    End If
                End If
            End If
            
            Column_Data(i, 1) = Replace(Column_Data(i, 1), "_ ", ", ") '1.0.8.9 - ADI0480 converts ", " (comma and space) into "_ " (underscore and space).
            
        End If
        
        i = i + 1
        
    Loop

    test_counter = i

    ' Close file - no longer needed as data have been read already
    txtStream.Close
    
    'Determine how many limit files that need to be generated -  parse the Headers() variable
    
    For k = 3 To No_of_Columns - 1 ' loc 0,1,2 reserved for Tnum, Tname, Units
    
        'Get limits in pairs and get choose output filename
        If InStr(1, Headers(k), "QAU") > 0 And InStr(1, Headers(k - 1), "QAL") > 0 Then
            If InStr(1, Headers(k), "@") > 0 And InStr(1, Headers(k - 1), "@") > 0 Then
                j = InStr(1, Headers(k), "@")
                Temperature = Mid(Headers(k), j + 1, Len(Headers(k)) - j + 1)
                If InStr(1, Headers(k - 1), Temperature) > 0 Then ' temp is common on both headers
                    output_filename = "QA@" & Temperature
                End If
            Else 'no temp found, use strip instead to get numerical value
                If (Strip(Headers(k), True) = Strip(Headers(k - 1), True)) And Len(Strip(Headers(k), True)) > 0 Then
                    Temperature = Strip(Headers(k), True)
                    output_filename = "QA@" & Temperature
                Else
                    output_filename = "QA"
                End If
            End If
            'Call a function to write the txt file
            Call Write_Exensio_Limits(k - 1, k, output_filename)
            
        End If
        
        'Get limits in pairs and get choose output filename
        If InStr(1, Headers(k), "PDU") > 0 And InStr(1, Headers(k - 1), "PDL") > 0 Then
            If InStr(1, Headers(k), "@") > 0 And InStr(1, Headers(k - 1), "@") > 0 Then
                j = InStr(1, Headers(k), "@")
                Temperature = Mid(Headers(k), j + 1, Len(Headers(k)) - j + 1)
                If InStr(1, Headers(k - 1), Temperature) > 0 Then ' temp is common on both headers
                    output_filename = "PD@" & Temperature
                End If
            Else 'no temp
                If (Strip(Headers(k), True) = Strip(Headers(k - 1), True)) And Len(Strip(Headers(k), True)) > 0 Then
                    Temperature = Strip(Headers(k), True)
                    output_filename = "PD@" & Temperature
                Else
                    output_filename = "PD"
                End If
            End If
            'Call a function to write the txt file
            Call Write_Exensio_Limits(k - 1, k, output_filename)
            
        End If
        
        'Get limits in pairs and get choose output filename
        If InStr(1, Headers(k), "DSU") > 0 And InStr(1, Headers(k - 1), "DSL") > 0 Then
            If InStr(1, Headers(k), "@") > 0 And InStr(1, Headers(k - 1), "@") > 0 Then
                j = InStr(1, Headers(k), "@")
                Temperature = Mid(Headers(k), j + 1, Len(Headers(k)) - j + 1)
                If InStr(1, Headers(k - 1), Temperature) > 0 Then ' temp is common on both headers
                    output_filename = "DS@" & Temperature
                End If
            Else 'no temp
                If (Strip(Headers(k), True) = Strip(Headers(k - 1), True)) And Len(Strip(Headers(k), True)) > 0 Then
                    Temperature = Strip(Headers(k), True)
                    output_filename = "DS@" & Temperature
                Else
                    output_filename = "DS"
                End If
            End If
            'Call a function to write the txt file
            Call Write_Exensio_Limits(k - 1, k, output_filename)
            
        End If
    
    Next k
    
    For i = 0 To UBound(LIM_FILENAME_Collector)
        If i = 0 Then msg1 = LIM_FILENAME_Collector(i) & vbCrLf
        If i = 1 Then msg2 = LIM_FILENAME_Collector(i) & vbCrLf
        If i = 2 Then msg3 = LIM_FILENAME_Collector(i) & vbCrLf
        If i = 3 Then msg4 = LIM_FILENAME_Collector(i) & vbCrLf
        If i = 4 Then msg5 = LIM_FILENAME_Collector(i) & vbCrLf
        If i = 5 Then msg6 = LIM_FILENAME_Collector(i) & vbCrLf
    Next i
    
    'Log usage
    temp_str = Replace(FilePath, SAVETO_DIR, "")
    Call log_user_adi0480_lim_gen(temp_str, test_counter - 1, i + 1)
    
    msg0 = "Limit file(s) generation complete!" & vbCrLf & "The following file(s) were created:" & vbCrLf & vbCrLf
    
    MsgBox msg0 + msg1 + msg2 + msg3 + msg4 + msg5 + msg6 & vbCrLf & "You can find your limit file(s) in: " & vbCrLf & SAVETO_DIR, vbInformation, "Limit File(s) Creation Successful"
    
    If adi0480_to_exensio_yield_limgen.open_location.value = True Then
        Shell "C:\WINDOWS\explorer.exe """ & SAVETO_DIR & "", vbNormalFocus
    End If

'ErrorHandler:

    Set txtStream = Nothing
    Set fso = Nothing
    Erase Column_Data
    Erase TSR_TNAME
    Erase TSR_TNUM

End Function

Public Function Write_Exensio_Limits(ByVal LL_index As Integer, ByVal UL_index As Integer, ByVal filename As String)

    On Error Resume Next

    Dim Folder  As Object
    Dim Files As Variant
    Dim File As Variant
    Dim str_len As Integer
    Dim path As Variant
    Dim FilePath As String
    Dim j As Integer, i As Integer, z As Integer, k As Integer
    Dim TestName_Collector() As String
    Dim tname_counter As Integer
    Dim test As Variant, temp As String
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
    
    Dim tnum_arr() As String
    
    'APPEND_TNUM = adi0480_to_exensio_yield_limgen.tname_tnum_appended.value
    
    'Dim ws As Worksheet, rng As Range
    
    temp = adi0480_to_exensio_yield_limgen.filename.value
    If temp = "" Then
        adi0480_to_exensio_yield_limgen.filename.value = "ADI0480"
    End If

    LIM_FILENAME = adi0480_to_exensio_yield_limgen.filename.value & "_" & filename & "_exensio_limits"
    'SAVETO_DIR = adi0480_to_exensio_yield_limgen.path_input.value
    path = adi0480_to_exensio_yield_limgen.path_input.value
    
'    Call Check_Trial_Period
'    If EXPIRED = True Then Exit Function 'added 1.0.2.0
    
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
    
    'append a file extension if not present
    If InStr(1, LIM_FILENAME, ".txt") = 0 And InStr(1, LIM_FILENAME, ".txt") = 0 Then
        LIM_FILENAME = LIM_FILENAME & ".txt"
    End If
    
    With CreateObject("Shell.Application")
        path = Left(path, InStrRev(path, "\"))
        Set Folder = .Namespace(path)
        SAVETO_DIR = path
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
    
'    If DEBUG_RUN = True Then
'        If LIM_FILENAME = "<Filename.txt>" Or limit_generator.use_sheet_name = True Then
'            LIM_FILENAME = limit_generator.sheet_list.value & "_exensio_limits.txt"
'        End If
'    End If
    
    'check if file already exists
'    Set Files = Folder.Items
'    For Each File In Files
'        If File = LIM_FILENAME Then
'            If MsgBox("File already exists, do you want to overwrite?", vbYesNo, "Filename Duplicate") = vbNo Then
'                'limit_generator.filename_input.BackColor = vbWhite
'                'limit_generator.filename_input.Enabled = True
'                If limit_generator.use_sheet_name.value = False Then
'                    limit_generator.filename_input.SetFocus
'                End If
'                Exit Function
'            End If
'        End If
'    Next File
    
    FilePath = SAVETO_DIR & LIM_FILENAME
    
    'If limit_generator.exensio.value = True Then
        Set fileStream = fso.CreateTextFile(FilePath, , True) 'added true for unicode
    'Else
    '    Set fileStream = fso.CreateTextFile(FilePath)
    'End If

    'Write headers
    fileStream.WriteLine "Name" & Chr(9) & "Lower Limit" & Chr(9) & "Target Limit" & Chr(9) & "Upper Limit"

    j = 1
    z = 0
    
'    Tname = Column_Data(j, 1) 'init for the while loop to run
'
'    'Write each row in the sheet into the text file
'    While Tname <> ""
'
'        Tname = Column_Data(j, 1)
'        ll = Column_Data(j, LL_index)
'        UL = Column_Data(j, UL_index)
'
'
'        If adi0480_to_exensio_yield_limgen.tname_tnum_appended.value = True Then
'            Tnum = Column_Data(j, 0)
'            'Convert to LTX format
'            tnum_temp = (CLng(Tnum)) / 100000
'            tnum_str = Split(CStr(tnum_temp), ".")
'
'            If (CLng(Tnum)) Mod 100000 = 0 Then 'to check for whole numbers
'                If adi0480_to_exensio_yield_limgen.ltx_tnum_format.value = True Then
'                    Tnum = CStr(CLng(tnum_str(0))) & ".00"
'                Else
'                    Tnum = CStr(CLng(tnum_str(0))) & ".0"
'                End If
'            Else
'                'tnum_str(1) = "001" - debug
'                If Len(CStr(CLng(tnum_str(1)))) = 1 Then
'                    If Len(CStr(tnum_str(1))) = 5 Then
'                        If adi0480_to_exensio_yield_limgen.ltx_tnum_format.value = True Then
'                            Tnum = CStr(CLng(tnum_str(0))) & ".0" & CStr(CLng(tnum_str(1)))
'                        Else
'                            Tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1)))
'                        End If
'                    ElseIf Len(CStr(tnum_str(1))) = 4 Then
'                        Tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1))) & "0"
'                    ElseIf Len(CStr(tnum_str(1))) = 3 Then
'                        Tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1))) & "00"
'                    End If
'                ElseIf Len(CStr(CLng(tnum_str(1)))) = 2 Then
'                    If Len(CStr(tnum_str(1))) = 5 Then
'                        Tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1)))
'                    ElseIf Len(CStr(tnum_str(1))) = 4 Then
'                        Tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1))) & "0"
'                    ElseIf Len(CStr(tnum_str(1))) = 3 Then
'                        Tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1))) & "00"
'                    End If
'                Else
'                    Tnum = CStr(CLng(tnum_str(0))) & "." & CStr(CLng(tnum_str(1)))
'                End If
'            End If
'            'as is that is in the csv file
'            If adi0480_to_exensio_yield_limgen.orig_tnum_format.value = True Then
'                Tnum = Column_Data(j, 0)
'            End If
'        End If
'
'
'        'Unit = Column_Data(j, 2)
'        'If Unit = "" Then Unit = " " 'Datatool has a space
'        j = j + 1
'
'        'exensio
'        tname_counter = 0
'        If APPEND_TNUM = False Then
'            If IsVarArrayEmpty(TestName_Collector) = False Then
'                For Each test In TestName_Collector
'                    If Tname = test Then
'                        tname_counter = tname_counter + 1
'                    End If
'                Next test
'            End If
'        End If
'
'        ' append (#) after the tname, where # is the number of duplicated tname
'        If tname_counter > 0 Then
'            tname_duplicate = Tname & " (" & tname_counter + 1 & ")"
'        Else
'            tname_duplicate = Tname
'        End If
'
'        'If USE_INFINITY_SYMBOL = False Then
'        '    If ll = "" Then ll = "-Infinity"
'        '    If ul = "" Then ul = "Infinity"
'        'Else
'            If ll = "" Then ll = "-" & ChrW(8734) ' negative infinity
'            If UL = "" Then UL = ChrW(8734) ' for infinity symbol
'        'End If
'
'        If APPEND_TNUM = True Then
'            limit_str = tname_duplicate & "," & Tnum & Chr(9) & ll & Chr(9) & "NaN" & Chr(9) & UL
'        Else
'            limit_str = tname_duplicate & Chr(9) & ll & Chr(9) & "NaN" & Chr(9) & UL
'        End If
'
'        'collect tnames after writing
'        ReDim Preserve TestName_Collector(z)
'        TestName_Collector(z) = Tname
'        z = z + 1
'
'        If Tname <> "" Then
'            fileStream.WriteLine limit_str
'        End If
'
'        Tname = Column_Data(j, 1) ' for loop termination
'
'    Wend

    For i = LBound(TSR_TNUM) To UBound(TSR_TNUM)
        
        If TSR_TNUM(i) <> "" Then
        
            'convert TSR_TNUM to whole number to match ADI0480
            If InStr(1, TSR_TNUM(i), ".") > 0 Then
                tnum_str = Split(TSR_TNUM(i), ".")
                If adi0480_to_exensio_yield_limgen.x100k = True Then 'added option to let user choose the x factor
                    tnum_temp = CStr(CLng(Trim(tnum_str(0))) * 100000 + CLng(Trim(tnum_str(1))))
                Else
                    tnum_temp = CStr(CLng(Trim(tnum_str(0))) * 100 + CLng(Trim(tnum_str(1))))
                End If
            Else 'if TSR test number does not contain subtests - 1.1.5.7
                tnum_temp = TSR_TNUM(i)
            End If
                
                For j = LBound(Column_Data, 1) To UBound(Column_Data, 1)
                    
                    If tnum_temp = Trim(Column_Data(j, 0)) Then
                        
                        Tname = TSR_TNAME(i)
                        ll = Column_Data(j, LL_index)
                        ul = Column_Data(j, UL_index)
                        
                        If ll = "" Then ll = "-" & ChrW(8734) ' negative infinity
                        If ul = "" Then ul = ChrW(8734) ' for infinity symbol
                        
                        'If APPEND_TNUM = True Then
                        '    limit_str = Tname & "," & Tnum & Chr(9) & LL & Chr(9) & "NaN" & Chr(9) & UL
                        'Else
                            limit_str = Tname & Chr(9) & ll & Chr(9) & "NaN" & Chr(9) & ul
                        'End If
                        
                        fileStream.WriteLine limit_str
                        
                        If IsVarArrayEmpty(TSR_TNUM_COLLECTOR) = False Then
                            For k = LBound(TSR_TNUM_COLLECTOR) To UBound(TSR_TNUM_COLLECTOR)
                                If tnum_temp = TSR_TNUM_COLLECTOR(k) And tnum_temp <> "" Then
                                    
                                    ReDim Preserve DUPLICATE_TNUMS(z)
                                    DUPLICATE_TNUMS(z) = TSR_TNUM(i)
                                    z = z + 1
                                    
                                End If
                            Next k
                        End If
                        
                        ReDim Preserve TSR_TNUM_COLLECTOR(i)
                        TSR_TNUM_COLLECTOR(i) = tnum_temp
                        
                    End If
                    
                Next j
                
            'End If
        
        End If

    Next i
    
    'Close
    fileStream.Close
    
'    If fso.FileExists(FilePath) Then
'    '& vbCrLf
'        'MsgBox Chr(34) & LIM_FILENAME & Chr(34) & " was successfully generated in " & Chr(34) & SAVETO_DIR & Chr(34) & ".", vbInformation, "Limit File Creation Successful"
'        MsgBox "The following file was successfully generated:" & vbCrLf & vbCrLf & Chr(34) & LIM_FILENAME & Chr(34) & vbCrLf & vbCrLf & "located at:" & vbCrLf & vbCrLf & Chr(34) & SAVETO_DIR & Chr(34), vbInformation, "Limit File Creation Successful"
'    End If

    If IsVarArrayEmpty(DUPLICATE_TNUMS) = False Then
        
        'FilePath = SAVETO_DIR & adi0480_to_exensio_yield_limgen.filename.value & "_" & filename & "_Duplicate_TNUMS.txt"
        FilePath = SAVETO_DIR & adi0480_to_exensio_yield_limgen.filename.value & "_" & "TSR" & "_Duplicate_TNUMS.txt"
        Set fileStream = fso.CreateTextFile(FilePath, , True) 'added true for unicode
        
        fileStream.WriteLine "The following parameters have duplicate test numbers found on your TSR file:"
        fileStream.WriteLine "You can delete one from each pair prior loading your limit file(s) into Exensio." & vbCrLf
        For i = LBound(DUPLICATE_TNUMS) To UBound(DUPLICATE_TNUMS)
            For j = LBound(TSR_TNUM) To UBound(TSR_TNUM)
                If DUPLICATE_TNUMS(i) = TSR_TNUM(j) Then
                    fileStream.WriteLine "Test #" & DUPLICATE_TNUMS(i) & ": " & Chr(34) & TSR_TNAME(j) & Chr(34)
                End If
            Next j
            fileStream.WriteLine vbCrLf
        Next i
        
        Erase DUPLICATE_TNUMS
        
    End If
    
    If IsVarArrayEmpty(TSR_TNUM_COLLECTOR) = False Then
        Erase TSR_TNUM_COLLECTOR
    End If
    
    Set fileStream = Nothing
    Set fso = Nothing
    Erase TestName_Collector
    
'    If limit_generator.open_file.value = True Then
'        Shell "C:\WINDOWS\explorer.exe """ & SAVETO_DIR & "", vbNormalFocus
'        Shell ("C:\Windows\system32\notepad.exe" & " " & FilePath), vbNormalFocus
'    End If
    
    ReDim Preserve LIM_FILENAME_Collector(Filename_Index)
    LIM_FILENAME_Collector(Filename_Index) = LIM_FILENAME
    Filename_Index = Filename_Index + 1

End Function

Sub Launch_ADI0480_Lim_File_Gen()

    Call ADI0480_init_lim_gen
    adi0480_to_exensio_yield_limgen.Show
    
End Sub

' Log user usage for monitoring to improve app
Public Function log_user_adi0480_lim_gen(ByVal filename As String, ByVal no_of_tests As Integer, ByVal no_of_lim_files As Integer)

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
        'log_location = "\\adgtusr1\Local Files\ENGINEER\jpalon\adi0480_limgen_log.dat"
        'ltc_log_location = "\\tellus\Pedata\jpalon\adi0480_limgen_log.dat"
        ltc_log_location = "\\ADGTSECAD1\ltxlimit$\logs\adi0480_limgen_log.dat"
    End If
    
    'Open log_location For Append As #2
    
    log1 = CStr(Now) + ", User: " + username + ", Filename: " + filename + ", No of tests: " + CStr(no_of_tests) + ", GeneratedFiles: " + CStr(no_of_lim_files)
    
    'Write #2, log1
    'Close #2
    
    If DEBUG_RUN = False Then
        Open ltc_log_location For Append As #3
        Write #3, log1
        Close #3
    End If
    
    If DEBUG_RUN = False Then
        'FileCopy "\\adgtusr1\Local Files\ENGINEER\jpalon\adi0480_limgen_log.dat", _
            "\\jpalon-l01\public\Parser_Log\adi0480_limgen_log" & _
              Format(Now, "yyyy-mm-dd_hh-mm-ss") & ".dat"
    End If
    
ErrHandler:
    
    Close #2
    Exit Function
    
End Function

Public Function ADI0480_init_lim_gen()
    
    Dim username As String, answer As String
    
    'Call read_prev_dir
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

Public Function Parse_TSR_TXT()

    Dim fso As FileSystemObject: Set fso = New FileSystemObject
    Dim txtStream As TextStream
    Dim TextLine As String
    Dim i As Long, j As Long, k As Long, l As Long
    Dim FilePath As String
    Dim tname_index As Integer, tnum_index As Integer
    
    Dim Row_Raw_Data() As String
    
    'FilePath = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\LTX Limits Parser\ADI0480 to Exensio Limits\TSR_-60C.txt"
    FilePath = adi0480_to_exensio_yield_limgen.tsr_path.value
    
    ' Get a FileSystem object
    Set fso = New FileSystemObject
    
    ' get the file you want
    If IsUnicodeFile(FilePath) = True Then
        Set txtStream = fso.OpenTextFile(FilePath, ForReading, False, -1) ' -1 for UNICODE
    Else
        Set txtStream = fso.OpenTextFile(FilePath, ForReading, False) ' -1 for UNICODE
    End If
    
    i = 0 'to offset column for each line
    j = 0
    
    Do While Not txtStream.AtEndOfStream
    
        TextLine = Trim(txtStream.ReadLine) 'read line
        
        If i = 0 Then ' headers
            
            Row_Raw_Data = Split(TextLine, vbTab)
            
            For k = LBound(Row_Raw_Data) To UBound(Row_Raw_Data)
                
                If Row_Raw_Data(k) = "Name" Then tname_index = k
                If Row_Raw_Data(k) = "Parameter Number" Then tnum_index = k
                
            Next k
            
        End If
        
        If i > 0 Then
            
            Row_Raw_Data = Split(TextLine, vbTab)
            
            For k = LBound(Row_Raw_Data) To UBound(Row_Raw_Data)
                
                If tname_index = k Then
                    ReDim Preserve TSR_TNAME(j)
                    TSR_TNAME(j) = Row_Raw_Data(k)
                End If
                If tnum_index = k Then
                    ReDim Preserve TSR_TNUM(j)
                    TSR_TNUM(j) = Row_Raw_Data(k)
                End If
                
            Next k
            
            j = j + 1
            
        End If
    
        i = i + 1
    
    Loop

End Function

    Public Function IsUnicodeFile(FilePath)
        Dim objFSO
        Dim objStream

        Dim intAsc1Chr
        Dim intAsc2Chr


        Set objFSO = CreateObject("Scripting.FileSystemObject")
        If (objFSO.FileExists(FilePath) = False) Then
            IsUnicodeFile = False
            Exit Function
        End If

        ' 1=Read-only, False==do not create if not exist, -1=Unicode 0=ASCII
        Set objStream = objFSO.OpenTextFile(FilePath, 1, False, 0)
        intAsc1Chr = Asc(objStream.Read(1))
        intAsc2Chr = Asc(objStream.Read(1))
        objStream.Close

        If (intAsc1Chr = 255) And (intAsc2Chr = 254) Then
            IsUnicodeFile = True
        Else
            IsUnicodeFile = False
        End If

        Set objStream = Nothing
        Set objFSO = Nothing
End Function
