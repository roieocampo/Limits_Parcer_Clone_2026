Attribute VB_Name = "Readback_Extractor"
Option Explicit
Public Type RB_Data
    Program As String
    Run_Date As String
    Temperature As String
    Dut_Serial As String
    Board_Site As String
    Binning() As String
    tnum() As String
    Unit() As String
    Measured_Val() As String
    Expected_Val() As String
    Val_Error() As String
    Tolerance() As String
    Fname As String
    FamilyName As String
End Type

Public Type Plot_Series
    range As String
    part_id As String
    site    As String
    expected As String
    ll     As String
    ul     As String
End Type
    
Global Const SFVVO_SHOWEXTENSIONS As Long = 2
Public Readback_Data() As RB_Data
Public Col_Offset As Integer
Public RB_TNUM_Array() As String ' 1.1.7.6

Sub Extract_Readback()

    On Error Resume Next

    Dim Data()  As Byte
    Dim File    As Variant
    Dim Files   As Variant
    Dim Folder  As Object
    Dim Line    As Variant
    Dim lines   As Variant
    Dim path    As Variant
    Dim Text    As String

    Dim x       As Long
    Dim i       As Long 'readback array counter
    Dim j       As Integer ' local to each file
    Dim o       As Integer 'file counter
    Dim k       As Integer
    
    Dim string_pos As Integer
    Dim temp_str As String
    Dim start_of_data As Boolean
    Dim string_array() As String
    
    Dim tbox_output As String
    Dim valid_file_counter As Integer
    
    'assign a temporary dir
    'path = "C:\Users\jpalon\OneDrive - Analog Devices, Inc\LTC - Hillview Fabtransfer\LTX Limits Parser\ETS Readback Extractor\Readback Files"
    path = Extractor_Main.readback_dir.value
    
    'log
    tbox_output = "Reading from DIR: " & vbCrLf & path
    Post Extractor_Main.output_log, vbCrLf & tbox_output & vbCrLf, True
    DoEvents
    
        ' Open the folder using it's path.
    With CreateObject("Shell.Application")
        Set Folder = .Namespace(path)
    End With

    ' Check that the folder exists.
    If Folder Is Nothing Then
        MsgBox path & " - Directory not found.", vbExclamation, "Directory ERROR"
        Exit Sub
    End If

    ' Return all files, links, and folders in the folder.
    Set Files = Folder.Items
    
    k = 0
    For Each File In Files
        k = k + 1
    Next File
    
    'log
    tbox_output = "Found " & k & " file(s). Beginning extraction..."
    Post Extractor_Main.output_log, vbCrLf & tbox_output & vbCrLf & vbCrLf, False
    DoEvents

    ' Filter out only text files.
    Files.Filter 64, "*.txt"
    
    o = 0
    
    'Loop through each file
    For Each File In Files
    
        valid_file_counter = 0
        
        'log
        o = o + 1
        tbox_output = "Parsing file (" & o & "/" & k & ") " & File & "..."
        Post Extractor_Main.output_log, tbox_output, False
        DoEvents

        ' Read all of the text into a byte array.
        Open File.path For Binary Access Read As #1
            ReDim Data(LOF(1))
            Get #1, , Data
        Close #1
        
        ' Convert the byte array to a text string.
        Text = StrConv(Data, vbUnicode)
        
        ' Divide the text into individual lines using the carriage return and line feed characters.
        lines = Split(Text, vbCrLf)
        
        For x = 0 To UBound(lines)
            ' Remove any leading or trailing spaces.
            Line = Trim(lines(x))

            If (InStr(1, Line, "On: ") = 1) Then valid_file_counter = valid_file_counter + 1
            If (InStr(1, Line, "Test Name: ") = 1) Then valid_file_counter = valid_file_counter + 1
            If (InStr(1, Line, "Family Name: ") = 1) Then valid_file_counter = valid_file_counter + 1
            If InStr(1, Line, "Top Level Part Number: ") > 0 Then valid_file_counter = valid_file_counter + 1
            If InStr(1, Line, "Report for DUT Serial#:") = 1 Then valid_file_counter = valid_file_counter + 1
            
        Next x
        
        If valid_file_counter < 3 Then
            
            tbox_output = "File (" & o & "/" & k & ") " & File & " does not seem to be in a valid ETS readback format. Skipping..."
            Post Extractor_Main.output_log, tbox_output & vbCrLf & vbCrLf, False
            DoEvents
            GoTo NEXT_FILE ' jump over to the next file
        End If
        
        j = 0 'local array counter
        start_of_data = False 'reset for each file
        
        ' Scan each line to get the important data
        For x = 0 To UBound(lines)
        
            If Cancel_Exec = True Then
                tbox_output = vbCrLf & vbCrLf & "==============================" _
                                     & vbCrLf & "  ** PROGRAM EXECUTION WAS CANCELED! **" _
                                     & vbCrLf & "==============================" & vbCrLf
                If CANCELED_Displayed = False Then
                    Post Extractor_Main.output_log, vbCrLf & tbox_output, False
                    CANCELED_Displayed = True
                End If
                DoEvents
                Exit Sub
            End If
                        
            ' Remove any leading or trailing spaces.
            Line = Trim(lines(x))
            
            'Get the date of correlation run
            ReDim Preserve Readback_Data(i)
            Readback_Data(i).Fname = File
            If (InStr(1, Line, "On: ") = 1) Then
                Readback_Data(i).Run_Date = Replace(Line, "On: ", "")
            End If
            
            'Get the program name:
            If (InStr(1, Line, "Test Name: ") = 1) Then
                Readback_Data(i).Program = Replace(Line, "Test Name: ", "")
            End If
            
            'Get the family name:
            If (InStr(1, Line, "Family Name: ") = 1) Then
                Readback_Data(i).FamilyName = Replace(Line, "Family Name: ", "")
            End If
            
            'Get the temp:
            If InStr(1, Line, "Top Level Part Number: ") > 0 Then
                string_array = Split(Line, "|")
                Readback_Data(i).Temperature = Trim(string_array(1))
            End If
            
            'Dut serial:
            If InStr(1, Line, "Report for DUT Serial#:") = 1 Then
                string_pos = InStr(1, Line, ",")
                temp_str = Mid(Line, 1, string_pos - 1)
                Readback_Data(i).Dut_Serial = Trim(Replace(temp_str, "Report for DUT Serial#:", ""))
            End If
            
            'Dut Site:
            If InStr(1, Line, "Report for DUT Serial#:") = 1 And InStr(1, Line, "Site #") <> 0 Then
                string_pos = InStr(1, Line, "Site #")
                temp_str = Mid(Line, string_pos + Len("Site #"), 4) ' 4 to include succeeding spaces or digits
                Readback_Data(i).Board_Site = Trim(temp_str)
            End If
            
            'Extract the data table
            If start_of_data = True And Trim(Line) <> "" And Len(Trim(Line)) > 1 Then
            
                ReDim Preserve Readback_Data(i).Binning(j)
                ReDim Preserve Readback_Data(i).tnum(j)
                ReDim Preserve Readback_Data(i).Unit(j)
                ReDim Preserve Readback_Data(i).Measured_Val(j)
                ReDim Preserve Readback_Data(i).Expected_Val(j)
                ReDim Preserve Readback_Data(i).Val_Error(j)
                ReDim Preserve Readback_Data(i).Tolerance(j)
                
                While InStr(1, Line, "  ") <> 0
                    Line = Replace(Line, "  ", " ")
                Wend
                
                'remove the space on 'Deg C' -  1.1.7.9
                Line = Replace(Line, "Deg C", "Deg_C")
                Line = Replace(Line, "Deg F", "Deg_F")
                
                string_array = Split(Line, " ")
                
                Readback_Data(i).Binning(j) = string_array(0)
                Readback_Data(i).tnum(j) = string_array(2)
                Readback_Data(i).Unit(j) = string_array(3)
                Readback_Data(i).Measured_Val(j) = string_array(4)
                Readback_Data(i).Expected_Val(j) = string_array(5)
                Readback_Data(i).Val_Error(j) = string_array(6)
                Readback_Data(i).Tolerance(j) = string_array(7)
                
                j = j + 1
                
            End If
            
            If InStr(1, Line, "--- ------- ---------") <> 0 Then start_of_data = True
                   
        Next x
        
        'Increment only after each file
        i = i + 1
        
        'log
        tbox_output = "Done."
        Post Extractor_Main.output_log, tbox_output & vbCrLf, False
        DoEvents
    
NEXT_FILE:
    
    Next File
    
End Sub

Sub Write_Data_to_Excel()

    On Error GoTo ErrorHandler

    Dim rng         As range
    Dim ws          As Variant
    Dim cell_add    As String
    Dim i           As Long
    Dim k           As Long 'programs counter
    Dim l           As Long 'loop counter, can be reused
    Dim m           As Long 'part id counter
    Dim q           As Long 'site counter
    Dim p           As Long 'date counter
    Dim j           As Long 'loop counter
    Dim serial      As Variant
    Dim table_offset As Long
    Dim row         As Long
    Dim col         As Long
    Dim max_row     As Long
    Dim first_find  As Boolean
    Dim tnum        As Variant '1.1.7.6

    Dim program_entities()  As String
    Dim sites()     As String
    Dim part_ids()  As String
    Dim dates()     As String
    Dim specific_tnums As Boolean
    
    Dim entity      As Variant
    Dim matched As Boolean
    
    Dim tbox_output As String
    
    Dim ll          As String
    Dim ul          As String
    Dim targetval_str    As String
    Dim tolerance_str    As String
    Dim counter As Long

    cell_add = "A1"
    k = 0
    m = 0
    q = 0
    p = 0
    
    specific_tnums = Extractor_Main.spec_tnum.value

    'log
    tbox_output = "Writing the data into worksheet(s) per Program..."
    Post Extractor_Main.output_log, vbCrLf & tbox_output & vbCrLf, False
    DoEvents

    'identify number of distinct program_entities of program in the Readback_Data array
    For i = LBound(Readback_Data) To UBound(Readback_Data)
        
    
        'programs array
        If IsVarArrayEmpty(program_entities) = True Then
            ReDim Preserve program_entities(k)
            'initial value
            program_entities(k) = Readback_Data(i).FamilyName & "_" & Readback_Data(i).Program
            k = k + 1
        Else
            'compare if the program already exist, otherwise write a new entry
            matched = False 'reset for every program
            For l = 0 To UBound(program_entities)
                If program_entities(l) = Readback_Data(i).FamilyName & "_" & Readback_Data(i).Program Then
                    matched = True
                End If
            Next l
            If matched = False Then
                ReDim Preserve program_entities(k)
                program_entities(k) = Readback_Data(i).FamilyName & "_" & Readback_Data(i).Program
                k = k + 1
            End If
        End If
        
        'part id's array
        If IsVarArrayEmpty(part_ids) = True Then
            ReDim Preserve part_ids(m)
            'initial value
            part_ids(m) = Readback_Data(i).Dut_Serial
            m = m + 1
        Else
            'compare if the dut id already exist, otherwise write a new entry
            matched = False 'reset for every program
            For l = 0 To UBound(part_ids)
                If part_ids(l) = Readback_Data(i).Dut_Serial Then
                    matched = True
                End If
            Next l
            If matched = False Then
                ReDim Preserve part_ids(m)
                part_ids(m) = Readback_Data(i).Dut_Serial
                m = m + 1
            End If
        End If
        
        'sites array
        If IsVarArrayEmpty(sites) = True Then
            ReDim Preserve sites(q)
            'initial value
            sites(q) = Readback_Data(i).Board_Site
            q = q + 1
        Else
            'compare if the site already exist, otherwise write a new entry
            matched = False 'reset for every program
            For l = 0 To UBound(sites)
                If sites(l) = Readback_Data(i).Board_Site Then
                    matched = True
                End If
            Next l
            If matched = False Then
                ReDim Preserve sites(q)
                sites(q) = Readback_Data(i).Board_Site
                q = q + 1
            End If
        End If
        
        'dates array
        If IsVarArrayEmpty(dates) = True Then
            ReDim Preserve dates(p)
            'initial value
            dates(p) = Readback_Data(i).Run_Date
            p = p + 1
        Else
            'compare if the site already exist, otherwise write a new entry
            matched = False 'reset for every program
            For l = 0 To UBound(dates)
                If dates(l) = Readback_Data(i).Run_Date Then
                    matched = True
                End If
            Next l
            If matched = False Then
                ReDim Preserve dates(p)
                dates(p) = Readback_Data(i).Run_Date
                p = p + 1
            End If
        End If
        
    Next i
    
    
    'Write data
    For Each entity In program_entities
        
        'log
        tbox_output = "Writing the data for program " & entity & "."
        Post Extractor_Main.output_log, vbCrLf & tbox_output & vbCrLf, False
        DoEvents
        
        'delete any existing sheet for overwrite
        deletedatasheet (entity)
        
        'Create a new sheet for writing
        With ThisWorkbook
            Set ws = .Sheets.Add(after:=.Sheets(.Sheets.count))
            ws.Name = entity
        End With
        
        Set ws = ActiveSheet
        Set rng = ws.range(cell_add)
        table_offset = 0
        max_row = 0
        
        For Each serial In part_ids
        
            If Cancel_Exec = True Then
                tbox_output = vbCrLf & vbCrLf & "==============================" _
                                     & vbCrLf & "  ** PROGRAM EXECUTION WAS CANCELED! **" _
                                     & vbCrLf & "==============================" & vbCrLf
                If CANCELED_Displayed = False Then
                    Post Extractor_Main.output_log, vbCrLf & tbox_output, False
                    CANCELED_Displayed = True
                End If
                DoEvents
                Exit Sub
            End If
                    
            For i = 0 To UBound(Readback_Data)
            
                If entity = Readback_Data(i).FamilyName & "_" & Readback_Data(i).Program And entity <> "_" Then
                               
                    If serial = Readback_Data(i).Dut_Serial And Readback_Data(i).Dut_Serial <> "" Then ' added part id check
                                                                                           
                        'log
                        tbox_output = "Writing the data for DUT ID #" & serial & "..."
                        Post Extractor_Main.output_log, vbCrLf & tbox_output & vbCrLf, False
                        DoEvents
                        
                        'position of next table
                        row = table_offset
                        counter = 0

                        'Write headers in excel
                        rng.offset(row, col).value = "Part ID"
                        rng.offset(row, col + 1).value = "Site"
                        rng.offset(row, col + 2).value = "Date"
                        rng.offset(row, col + 3).value = "Temp"
                        rng.offset(row, col + 4).value = "Test #"
                        rng.offset(row, col + 5).value = "Lower Limit"
                        rng.offset(row, col + 6).value = "Upper Limit"
                        rng.offset(row, col + 7).value = "Units"
                        rng.offset(row, col + 8).value = "Measured"
                        rng.offset(row, col + 9).value = "Expected"
                        rng.offset(row, col + 10).value = "Error"
                        rng.offset(row, col + 11).value = "Tolerance"
                        rng.offset(row, col + 12).value = "Pass/Fail"

                        row = row + 1
                        
                        'Write actual data
                        For l = 0 To UBound(dates)
                            If dates(l) = Readback_Data(i).Run_Date Then
                            
                                For j = 0 To UBound(Readback_Data(i).tnum)
                                
                                    targetval_str = Readback_Data(i).Expected_Val(j)
                                    tolerance_str = Readback_Data(i).Tolerance(j)
                                    If IsNumeric(targetval_str) = True And IsNumeric(tolerance_str) = True Then
                                        ll = CStr(CDbl(targetval_str) - CDbl(tolerance_str))
                                        ul = CStr(CDbl(targetval_str) + CDbl(tolerance_str))
                                    Else
                                        ll = "N/A"
                                        ul = "N/A"
                                    End If
                                
                                    If specific_tnums = True Then ' only write those the matches the tnums in the list '1.1.7.6
                                                                                
                                        For Each tnum In RB_TNUM_Array()
                                        
                                            If Trim(tnum) = Readback_Data(i).tnum(j) And tnum <> "" Then
                                                                                                
                                                rng.offset(row, col).value = Readback_Data(i).Dut_Serial
                                                rng.offset(row, col + 1).value = Readback_Data(i).Board_Site
                                                rng.offset(row, col + 2).value = Readback_Data(i).Run_Date
                                                rng.offset(row, col + 3).value = Readback_Data(i).Temperature
                                                rng.offset(row, col + 4).NumberFormat = "@"
                                                rng.offset(row, col + 4).value = Readback_Data(i).tnum(j)
                                                rng.offset(row, col + 5).value = ll
                                                rng.offset(row, col + 6).value = ul
                                                rng.offset(row, col + 7).value = Readback_Data(i).Unit(j)
                                                rng.offset(row, col + 8).value = Readback_Data(i).Measured_Val(j)
                                                rng.offset(row, col + 9).value = Readback_Data(i).Expected_Val(j)
                                                rng.offset(row, col + 10).value = Readback_Data(i).Val_Error(j)
                                                rng.offset(row, col + 11).value = Readback_Data(i).Tolerance(j)
                                                rng.offset(row, col + 12).value = Readback_Data(i).Binning(j)
                                                
                                                row = row + 1
                                                counter = counter + 1
                                                If UBound(RB_TNUM_Array) > max_row Then
                                                    max_row = UBound(RB_TNUM_Array) + 1
                                                Else
                                                    max_row = counter + 2
                                                End If
                                            
                                            End If
                                                
                                        Next tnum
                                                                                                                                                         
                                    Else 'write like before
                                    
                                        rng.offset(row, col).value = Readback_Data(i).Dut_Serial
                                        rng.offset(row, col + 1).value = Readback_Data(i).Board_Site
                                        rng.offset(row, col + 2).value = Readback_Data(i).Run_Date
                                        rng.offset(row, col + 3).value = Readback_Data(i).Temperature
                                        rng.offset(row, col + 4).NumberFormat = "@"
                                        rng.offset(row, col + 4).value = Readback_Data(i).tnum(j)
                                        rng.offset(row, col + 5).value = ll
                                        rng.offset(row, col + 6).value = ul
                                        rng.offset(row, col + 7).value = Readback_Data(i).Unit(j)
                                        rng.offset(row, col + 8).value = Readback_Data(i).Measured_Val(j)
                                        rng.offset(row, col + 9).value = Readback_Data(i).Expected_Val(j)
                                        rng.offset(row, col + 10).value = Readback_Data(i).Val_Error(j)
                                        rng.offset(row, col + 11).value = Readback_Data(i).Tolerance(j)
                                        rng.offset(row, col + 12).value = Readback_Data(i).Binning(j)
                                        
                                        row = row + 1
                                        If UBound(Readback_Data(i).tnum) > max_row Then max_row = UBound(Readback_Data(i).tnum) + 3
                                    
                                    End If
                                   
                                Next j
                                
                                'log
                                tbox_output = "Written " & UBound(Readback_Data(i).tnum) + 1 & " distinct tests for date: " & dates(l)
                                Post Extractor_Main.output_log, tbox_output & vbCrLf, False
                                DoEvents
                                                    
                                'Scroll down everytime the view is filled.
                                'ActiveSheet.UsedRange.Columns(ws.UsedRange.Columns.count).Select
                                ActiveSheet.Cells(ActiveSheet.Rows.count, Selection.Column).End(xlUp).Select

                            End If 'dates
                  
                        Next l
                        
                        col = col + Col_Offset
                        If Extractor_Main.gen_plots.value = False Then
                            table_offset = row + 1 'table_offset + max_row ' insert - for melvin damot's request
                        End If
                        
                    End If 'serial
                    
                End If 'Entity
                
                If Cancel_Exec = True Then
                    tbox_output = vbCrLf & vbCrLf & "==============================" _
                                         & vbCrLf & "  ** PROGRAM EXECUTION WAS CANCELED! **" _
                                         & vbCrLf & "==============================" & vbCrLf
                    If CANCELED_Displayed = False Then
                        Post Extractor_Main.output_log, vbCrLf & tbox_output, False
                        CANCELED_Displayed = True
                    End If
                    DoEvents
                    Exit Sub
                End If
                        
            Next i
            
            col = 0
            If Extractor_Main.gen_plots.value = True Then table_offset = table_offset + max_row
            If specific_tnums = True Then max_row = 0
                
Next_Serial:
    
        Next serial
        
ErrorHandler:
        
        row = 0
        col = 0
        max_row = 0
        table_offset = 0
        
        Application.GoTo ActiveSheet.range("A1"), True
        Worksheets(ws.Name).range("A:ZZ").Columns.AutoFit
        
    Next entity ' end of each program entity
    
End Sub

Public Function Execute_Extraction()
    
    Dim Elapsed As Double
    Dim StartTime As Date
    Dim EndTime As Date
    Dim tbox_output As String
    
    'Remember time when macro starts
    StartTime = Now
    
    If Extractor_Main.gen_plots.value = True Then
        Col_Offset = 14
    Else
        Col_Offset = 0
    End If
    
    Cancel_Exec = False

    Call Extract_Readback
    Call Write_Data_to_Excel
    
    If Extractor_Main.gen_plots.value = True Then
        Call Generate_Plots
    End If
    
    Worksheets("Home").Activate
    
    If Cancel_Exec = False Then
        'log
        tbox_output = "EXTRACTION COMPLETE!" & vbCrLf & "Please find the extracted data in the sheets within this workbook."
        Post Extractor_Main.output_log, vbCrLf & vbCrLf & tbox_output & vbCrLf, False
        DoEvents
    End If
    
    EndTime = Now
    Elapsed = EndTime - StartTime
    Post Extractor_Main.output_log, "Elapsed time: " & Format(Elapsed, "hh:mm:ss") & " (hh:mm:ss)" & vbCrLf, False
    
    If Cancel_Exec = True Then
        MsgBox "Extraction of ETS Readback file(s) was terminated!", vbInformation, "Notification"
    Else
        MsgBox "Extraction of ETS Readback file(s) complete!", vbInformation, "Notification"
    End If

End Function

Sub launch_rb_extractor()

    Extractor_Main.Show
    Call read_prev_dir
    
    Extractor_Main.readback_dir.value = PREV_FOLDER

End Sub

Sub Generate_Plots()

' Needed data for plotting:
'   - cell addresses of the values
'   - should be per site
'   - per test
' Need to loop through each sheet and get the names then generate new sheets that contain the plots

'    ActiveChart.FullSeriesCollection(1).Name = "=""Unit12"""
'    ActiveChart.FullSeriesCollection(1).Values = _
'        "=V19282P01B!$I$2,V19282P01B!$W$2,V19282P01B!$AK$2,V19282P01B!$AY$2,V19282P01B!$BM$2"
    'On Error GoTo ErrorHandler

    Dim sheetname   As Variant

    Dim part_ids()  As Integer
    Dim sites()     As Integer
    Dim tnums()      As String
    Dim i           As Long ' part id counter
    Dim j           As Integer ' site counter
    Dim l           As Integer ' local counter
    Dim m           As Integer ' tnum counter
    Dim x           As Integer
    Dim y           As Integer
    Dim n           As Integer
    Dim z           As Integer
    
    Dim chart_x_pos As Long
    Dim chart_y_pos As Long
    
    Dim row         As Long
    Dim col         As Long
    
    Dim ws As Worksheet, rng As range
    Dim matched     As Boolean
    
    Dim embeddedchart As ChartObject
    Dim existing       As Boolean
    Dim plot_container As String
    
    Dim series_address() As Plot_Series
    Dim targetval_address As String
    Dim ll_address  As String
    Dim ul_address  As String
    Dim XValues     As String
    Dim dates       As String
    Dim k           As Integer ' series counter
    Dim s           As Integer
    
    Dim temp_str    As String
    Dim comma       As String
    Dim test_unit   As String
    
    Dim textbox_output As String

    ' Get sheet names and store them to SHEETS_ARR()
    Call Get_Sheets
    
    For Each sheetname In SHEETS_ARR
        'Read through each sheet and
        'Determine number of sites
        ThisWorkbook.Sheets(sheetname).Activate
        
        Set ws = Worksheets(sheetname)
        Set rng = ws.range("A1")
        
        col = 0
        row = 0
        i = 0
        j = 0
        m = 0
        l = 0
        y = 0
        
        'loop down until 3 consecutive cells are blank
        While Not (rng.offset(row, col).value = "" And _
              rng.offset(row + 1, col).value = "" And _
              rng.offset(row + 2, col).value = "" And _
              rng.offset(row + 3, col).value = "")
            
            'part id's array
            If IsNumeric(rng.offset(row, col).value) = True And Not (rng.offset(row, col).value = "") Then
                If IsVarArrayEmpty(part_ids) = True Then
                    ReDim Preserve part_ids(i)
                    'initial value
                    part_ids(i) = rng.offset(row, col).value
                    i = i + 1
                Else
                    'compare if the dut id already exist, otherwise write a new entry
                    matched = False 'reset for every program
                    For l = 0 To UBound(part_ids)
                        If part_ids(l) = rng.offset(row, col).value Then
                            matched = True
                        End If
                    Next l
                    If matched = False Then
                        ReDim Preserve part_ids(i)
                        part_ids(i) = rng.offset(row, col).value
                        i = i + 1
                    End If
                End If
            End If
            
            'sites array
            While Not (rng.offset(row, col).value = "" And _
                  rng.offset(row, col + 1).value = "" And _
                  rng.offset(row, col + 2).value = "" And _
                  rng.offset(row, col + 3).value = "")

                If IsNumeric(rng.offset(row, col + 1).value) = True And Not (rng.offset(row, col + 1).value = "") Then
                    If IsVarArrayEmpty(sites) = True Then
                        ReDim Preserve sites(j)
                        'initial value
                        sites(j) = rng.offset(row, col + 1).value
                        j = j + 1
                    Else
                        'compare if the site already exist, otherwise write a new entry
                        matched = False 'reset for every program
                        For l = 0 To UBound(sites)
                            If sites(l) = rng.offset(row, col + 1).value Then
                                matched = True
                            End If
                        Next l
                        If matched = False Then
                            ReDim Preserve sites(j)
                            sites(j) = rng.offset(row, col + 1).value
                            j = j + 1
                        End If
                    End If
                End If
                
                'tnums array
                If IsNumeric(rng.offset(row, col + 4).value) = True And Not (rng.offset(row, col + 4).value = "") Then
                    If IsVarArrayEmpty(tnums) = True Then
                        ReDim Preserve tnums(m)
                        'initial value
                        tnums(m) = rng.offset(row, col + 4).value
                        m = m + 1
                    Else
                        'compare if the dut id already exist, otherwise write a new entry
                        matched = False 'reset for every program
                        For l = 0 To UBound(tnums)
                            If tnums(l) = rng.offset(row, col + 4).value Then
                                matched = True
                            End If
                        Next l
                        If matched = False Then
                            ReDim Preserve tnums(m)
                            tnums(m) = rng.offset(row, col + 4).value
                            m = m + 1
                        End If
                    End If
                End If
                
                col = col + 14 ' Col_Offset
            Wend
            
            col = 0
            row = row + 1
        Wend
        ' END: part ID, tnum and site counting
        
        'Generate the series string per tnum per unit + site
        col = 4 'offset for tnum column
        row = 0 'reset
        k = 0
        temp_str = ""
        
        If IsVarArrayEmpty(tnums) Then Exit Sub
        
        For i = 0 To UBound(tnums)
        
            row = 0
            
            'loop down until 3 consecutive cells are blank
            While Not (rng.offset(row, col).value = "" And _
                  rng.offset(row + 1, col).value = "" And _
                  rng.offset(row + 2, col).value = "" And _
                  rng.offset(row + 3, col).value = "")
                                       
                  '"=V19282P01B!$I$2,V19282P01B!$W$2,V19282P01B!$AK$2,V19282P01B!$AY$2,V19282P01B!$BM$2"
                  If tnums(i) = rng.offset(row, col).value Then
    
                        For n = 0 To UBound(part_ids)
                        
                            ll_address = ""
                            ul_address = ""
                            test_unit = ""
                            targetval_address = ""
                            XValues = ""
                        
                            y = 0 ' part id location

                            If part_ids(n) = rng.offset(row, y).value Then
                    
                                For m = 0 To UBound(sites) 'site matching
                                    x = 1
                                    XValues = "" 'clear per site?
                                    targetval_address = "" 'clear per site?
                                    ll_address = ""
                                    ul_address = ""
                                    
                                    While rng.offset(row, x).value <> "" And IsNumeric(rng.offset(row, x).value)
                                        If sites(m) = rng.offset(row, x).value Then
                                        
                                            'target value
                                            If targetval_address = "" Then comma = "" Else comma = ","
                                            If IsNumeric(rng.offset(row, x + 8).value) = True Then
                                                targetval_address = targetval_address & comma & sheetname & "!" & Trim(rng.offset(row, x + 8).Address)
                                            End If
                                            
                                            'lower limit
                                            If ll_address = "" Then comma = "" Else comma = ","
                                            ll_address = ll_address & comma & sheetname & "!" & Trim(rng.offset(row, x + 4).Address)
                                            
                                            'upper limit
                                            If ul_address = "" Then comma = "" Else comma = ","
                                            ul_address = ul_address & comma & sheetname & "!" & Trim(rng.offset(row, x + 5).Address)
                                            
                                            If test_unit = "" Then
                                                test_unit = Trim(rng.offset(row, x + 6).value)
                                            End If
                                            
'                                            'x-coordinate labels
'                                            If XValues = "" Then comma = "" Else comma = ","
'                                            XValues = XValues & comma & sheetname & "!" & Trim(rng.offset(row, x + 1).Address)
                                                            
                                            'Measured Value
                                            If temp_str = "" Then comma = "" Else comma = ","
                                            temp_str = temp_str & comma & sheetname & "!" & Trim(rng.offset(row, x + 7).Address)
                                        End If
                                        
                                        'x-coordinate labels
                                        If XValues = "" Then comma = "" Else comma = ","
                                        If (rng.offset(row, x + 1).value) <> "" Then
                                            XValues = XValues & comma & sheetname & "!" & Trim(rng.offset(row, x + 1).Address)
                                        End If
                                            
                                        x = x + 14 'Col_Offset
                                    Wend
                                    'found all posible matches of sites and part ids
                                    If temp_str <> "" Then
                                        ReDim Preserve series_address(k)
                                        series_address(k).range = temp_str
                                        series_address(k).part_id = part_ids(n)
                                        series_address(k).site = sites(m)
                                        series_address(k).expected = targetval_address
                                        series_address(k).ll = ll_address
                                        series_address(k).ul = ul_address
                                        k = k + 1
                                        temp_str = ""
                                    End If
                                Next m 'next site
                                
                            Else
                                GoTo EXIT_SEARCH
                            End If

                            '===================================
                            'Generate your plot here:
                            '===================================
                            
                            'log
                            tbox_output = "Generating Plot for Test#" & tnums(i) & " (" & i + 1 & "/" & UBound(tnums) + 1 & "), Program: " & sheetname
                            Post Extractor_Main.output_log, vbCrLf & tbox_output, True
                            DoEvents
                            
                            plot_container = sheetname & "_Plots"
                            
                            existing = False
                            For Each ws In Application.ActiveWorkbook.Worksheets
                                If ws.Name = plot_container Then
                                    existing = True
                                End If
                            Next
                            If existing = False Then
                                With ThisWorkbook
                                    'delete any existing sheet for overwrite
                                    deletedatasheet (plot_container)
                                    Set ws = .Sheets.Add(after:=.Sheets(.Sheets.count))
                                    ws.Name = plot_container
                                End With
                            Else
                                Worksheets(plot_container).Activate
                            End If
                            
                            'Chart positioning
                            chart_y_pos = i * 320 + 20
                            chart_x_pos = n * 630
                                                 
                            'Create new chart
                            Set embeddedchart = Sheets(plot_container).ChartObjects.Add(Left:=chart_x_pos + 10, Width:=600, Top:=chart_y_pos, Height:=300)
                            'Set properties
                            With embeddedchart.Chart
                                .ChartType = xlLineMarkers
                                .Axes(xlCategory).TickLabelPosition = xlTickLabelPositionLow
                                .HasTitle = True
                                .ChartTitle.Text = "Test #" & tnums(i) & " | Device#" & part_ids(n)
                                '.Axes(xlCategory).TickLabels.Orientation = 45 ' degrees
                                .Axes(xlValue, xlPrimary).HasTitle = True
                                .Axes(xlValue, xlPrimary).AxisTitle.Characters.Text = "Unit:= " & test_unit
                                .Axes(xlCategory, xlPrimary).HasTitle = True
                                .Axes(xlCategory, xlPrimary).AxisTitle.Characters.Text = "Data Point (Time)"
                            End With
                            
                            For z = 0 To UBound(series_address)
                                With embeddedchart.Chart.SeriesCollection.NewSeries
                                    .Name = "Unit# " & series_address(z).part_id & "[Site" & series_address(z).site & "]"
                                    .Values = "=" & series_address(z).range
                                    '.XValues = "=" & XValues
                                End With
                                embeddedchart.Chart.Legend.Font.Size = 8
                                If Extractor_Main.en_expected.value = True Then
                                    With embeddedchart.Chart.SeriesCollection.NewSeries
                                        .Name = "Expected for Unit# " & series_address(z).part_id & "[Site" & series_address(z).site & "]"
                                        .Values = "=" & series_address(z).expected
                                        '.XValues = "=" & XValues
                                        .Format.Line.Transparency = 0.7
                                        .MarkerStyle = xlMarkerStyleNone
                                        .Format.Line.DashStyle = msoLineSysDot  ' or msoLineSysDash
                                    End With
                                    embeddedchart.Chart.Legend.Font.Size = 8
                                End If
                                If Extractor_Main.en_limits.value = True Then
                                    With embeddedchart.Chart.SeriesCollection.NewSeries
                                        .Name = "Lower Limit for Unit# " & series_address(z).part_id & "[Site" & series_address(z).site & "]"
                                        .Values = "=" & series_address(z).ll
                                        .MarkerStyle = xlMarkerStyleNone
                                        .Format.Line.DashStyle = msoLineSysDash
                                    End With
                                    embeddedchart.Chart.Legend.Font.Size = 8
                                    With embeddedchart.Chart.SeriesCollection.NewSeries
                                        .Name = "Upper Limit for Unit# " & series_address(z).part_id & "[Site" & series_address(z).site & "]"
                                        .Values = "=" & series_address(z).ul
                                        .MarkerStyle = xlMarkerStyleNone
                                        .Format.Line.DashStyle = msoLineSysDash
                                    End With
                                    embeddedchart.Chart.Legend.Font.Size = 8
                                End If
                            Next z
                            'embeddedchart.chart.SeriesCollection.NewSeries.XValues = "=" & XValues
                            
                            'With embeddedchart.chart.SeriesCollection.NewSeries
                            '    .Name = "Upper Limit"
                            '    .Values = "=" & ul_address
                            '     .XValues = "=" & XValues
                            'End With
                            
                            'With embeddedchart.chart.SeriesCollection.NewSeries
                            '    .Name = "Lower Limit"
                            '    .Values = "=" & ll_address
                            '    .XValues = "=" & XValues
                            'End With
                            
                            'With embeddedchart.chart.SeriesCollection.NewSeries
                            '    .Name = "Expected Value"
                            '    .Values = "=" & targetval_address
                            '    .XValues = "=" & XValues
                            'End With
                            
                            'End of Plot Gen
                            '===================================
                            
                            Erase series_address
                            k = 0 'reset series data per tnum
EXIT_SEARCH:
                        Next n 'next part id
                            
                  End If 'if tnum match
                  
                    If Cancel_Exec = True Then
                        tbox_output = vbCrLf & vbCrLf & "==============================" _
                                             & vbCrLf & "  ** PROGRAM EXECUTION WAS CANCELED! **" _
                                             & vbCrLf & "==============================" & vbCrLf
                        If CANCELED_Displayed = False Then
                            Post Extractor_Main.output_log, vbCrLf & tbox_output, False
                            CANCELED_Displayed = True
                        End If
                        DoEvents
                        Exit Sub
                    End If

                col = 4
                row = row + 1
                
            Wend
            
            If Extractor_Main.gen_plots.value = False Then
                col = col + Col_Offset
            End If

        Next i 'Next tnum
        
        'log
        tbox_output = "... Done."
        Post Extractor_Main.output_log, tbox_output & vbCrLf, False
        DoEvents
    
ErrorHandler:
    
    Erase part_ids
    Erase tnums
    Next sheetname 'exit for

End Sub

' Written:  October 07, 2016
' Author:   Leith Ross
' Summary   Renames all files in a folder by adding the last date modified to the file name.
'           The date format is MM-dd-yy. The depth of subfolder recursion can be controlled.
'           -1 is used for the parent folder and all subfolders of subfolders ad infinitum.
'           Zero renames only the files in the parent folder.
'           Any positive number will stop recursion at that depth.

Sub RenameAllFiles(ByVal FolderPath As Variant, Optional SubFolderDepth As Long)

    On Error Resume Next

    Dim File        As Object
    Dim FileExt     As String
    Dim filename    As String
    Dim Files       As Object
    Dim Folder      As Variant
    Dim LastDate    As Variant
    Dim NewName     As String
    Dim oShell      As Object
    Dim SubFolder   As Object
    Dim SubFolders  As Variant
    Dim x           As Long
    Dim y           As Long
    Dim tbox_output As String


        Set oShell = CreateObject("Shell.Application")
        
            Set Folder = oShell.Namespace(FolderPath)
                If Folder Is Nothing Then
                    MsgBox "The Folder Path was Not Found..." & vbLf & vbLf & FolderPath, vbOKOnly + vbExclamation
                    Exit Sub
                End If
                
            If Folder.Self.Type Like "*zipped*" Then Exit Sub
            
            'Extractor_Main.readback_dir.Text = File.path
            
            'log
            tbox_output = "Renaming of files in folder '" & CStr(Folder) & "'..."
            Post Extractor_Main.output_log, vbCrLf & vbCrLf & tbox_output & vbCrLf, True
            DoEvents
            
            Set Files = Folder.Items
                Files.Filter 64, "*.*"
            
            For Each File In Files
            
                LastDate = File.ModifyDate
                
                ' Get the file name with the extension.
                filename = IIf(Not oShell.GetSetting(SFVVO_SHOWEXTENSIONS), dir(File.path), File.Name)
                
                ' Don't change the file name if a date has been added.
                If Not (filename Like "*_##############.*" Or File Like "*_##############") Then
                    x = InStrRev(filename, "AUTOCORR_REPORT") + Len("AUTOCORR_REPORT")
                    y = InStrRev(filename, ".")
                    
                    If x > 0 Then
                        FileExt = Right(filename, Len(filename) - y + 1)
                        NewName = Left(filename, x - 1) & Format(LastDate, "_yyyymmddhhmmss") & FileExt
                    Else
                        NewName = filename & Format(LastDate, "_yyyymmddhhmmss")
                    End If
                    
                    'log
                    tbox_output = "Renaming " & CStr(File) & " to " & NewName
                    Post Extractor_Main.output_log, vbCrLf & tbox_output & vbCrLf, False
                    DoEvents
                    
                    Name File.path As Folder.Self.path & "\" & NewName
                End If
                
                If Cancel_Exec = True Then
                    tbox_output = vbCrLf & vbCrLf & "==============================" _
                                         & vbCrLf & "  ** PROGRAM EXECUTION WAS CANCELED! **" _
                                         & vbCrLf & "==============================" & vbCrLf
                    If CANCELED_Displayed = False Then
                        Post Extractor_Main.output_log, vbCrLf & tbox_output, False
                        CANCELED_Displayed = True
                    End If
                    DoEvents
                    Exit Sub
                End If
                
            Next File
                
            Set SubFolders = Folder.Items
            SubFolders.Filter 32, "*"
            
            If SubFolderDepth <> 0 Then
                For Each SubFolder In SubFolders
                    Call RenameAllFiles(SubFolder, SubFolderDepth - 1)
                Next SubFolder
            End If
            

            
End Sub

Sub Run()
    
        With Application.FileDialog(msoFileDialogFolderPicker)
            .Show
            If .SelectedItems.count = 0 Then Exit Sub
            Call RenameAllFiles(.SelectedItems(1), -1)
        End With

End Sub
