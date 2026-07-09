Attribute VB_Name = "Loops"
Option Explicit
Public VAR2DLOG_MODDED As Boolean
Public VAR2DLOG_ARRAY As String

Public Function Is_Within_Loop(ByVal line_array As Variant, ByVal current_line As Long, ByVal dlog_var As String, ByVal duplicate_status As Boolean) As Boolean

    Dim var_is_array As Boolean: var_is_array = False
    Dim loop_var As String, i As Long, search_line As String
    Dim s As Integer, t As Integer, k As Integer, u As Integer
    Dim inside_loop As Boolean: inside_loop = False
    Dim loop_start As Boolean: loop_start = False
    Dim loop_end As Boolean: loop_end = False
    
    VAR2DLOG_MODDED = False
    
    'Possible var types that are inside a loop:
    '   O(I), O1(I), O(I+4), O1(I+4)
    If Len(dlog_var) = 4 Then
        '                   A(I)                            A(1)
        If dlog_var Like "[A-Z]([A-Z])" Or dlog_var Like "[A-Z]([0-9])" Then var_is_array = True
    ElseIf Len(dlog_var) = 5 Then
        '                       A1(I)                                A1(1)                              A(10)
        If dlog_var Like "[A-Z][0-9]([A-Z])" Or dlog_var Like "[A-Z][0-9]([0-9])" Or dlog_var Like "[A-Z]([0-9][0-9])" Then var_is_array = True
    ElseIf Len(dlog_var) = 6 Then
        '                       A(A+1)                              A1(10)                                      A(123)
        If dlog_var Like "[A-Z]([A-Z]+[0-9])" Or dlog_var Like "[A-Z][0-9]([0-9][0-9])" Or dlog_var Like "[A-Z]([0-9][0-9][0-9])" Then var_is_array = True
    ElseIf Len(dlog_var) = 7 Then
        '                       A1(A+1)                                     A1(123)
        If dlog_var Like "[A-Z][0-9]([A-Z]+[0-9])" Or dlog_var Like "[A-Z][0-9]([0-9][0-9][0-9])" Then var_is_array = True
    End If
    
    'Extract loop variable
    's = InStr(1, dlog_var, "(")
    'loop_var = Mid(dlog_var, s + 1, 1)
    
    If duplicate_status = True Or var_is_array = True Then
    
        'search if there is for loop command i.e. FOR I=1 TO 8 above the dlog line(s)
        For i = current_line - 1 To LBound(line_array) Step -1  'search up
            search_line = Trim(line_array(i))
            
            REM_Check (search_line)
            
            For k = 0 To UBound(VALID_STR)
            
                If (InStr(1, VALID_STR(k), " TEST #") + InStr(1, VALID_STR(k), " TEST  #")) > 0 Then Exit For
            
                Call Mode_Filter(VALID_STR(k), VALID_STR(k)) 'removes unwanted MODES
                If VALID_STR(k) <> "" Then
                    s = InStr(1, VALID_STR(k), " FOR ")
                    t = InStr(1, VALID_STR(k), "=")
                    u = InStr(1, VALID_STR(k), " TO ")
                    
                    If s > 0 And t > 0 And u > 0 _
                        And s < t And t < u Then
                        loop_start = True
                        'get the loop_var, it is between FOR and  '='
                        loop_var = Trim(Mid(VALID_STR(k), s + 4, t - (s + 4)))
                        GoTo EXIT_SEARCH_UP
                    End If
                    
                End If
            Next k
            
        Next i
        
EXIT_SEARCH_UP:
        
        If loop_start = True Then ' look for loop end only if there's a start
            
            For i = current_line + 1 To UBound(line_array) Step 1  'search down
                search_line = Trim(line_array(i))
                
                REM_Check (search_line)
                
                For k = 0 To UBound(VALID_STR)
                
                If (InStr(1, VALID_STR(k), " TEST #") + InStr(1, VALID_STR(k), " TEST  #")) > 0 Then Exit For
                
                    If VALID_STR(k) <> "" Then
                        If (InStr(1, VALID_STR(k), " NEXT " & loop_var) + InStr(1, VALID_STR(k), " NEXT  " & loop_var)) > 0 Then
                        loop_end = True
                        GoTo EXIT_SEARCH_DOWN
                        End If
                    End If
                Next k
                
            Next i

        End If
        
EXIT_SEARCH_DOWN:

        If loop_start = True And loop_end = True Then
            Is_Within_Loop = True
            '                   A(1)                            A1(1)                               A(12)                                           A1(23)                              A(123)
            'If dlog_var Like "[A-Z]([0-9])" Or dlog_var Like "[A-Z][0-9]([0-9])" Or dlog_var Like "[A-Z]([0-9][0-9])" Or dlog_var Like "[A-Z][0-9]([0-9][0-9])" Or dlog_var Like "[A-Z]([0-9][0-9][0-9])" Or dlog_var Like "[A-Z]([0-9][0-9][0-9])" Then
            If var_is_array = True Then
                'replace the numbers with the loop_var
                s = InStr(1, dlog_var, "(")
                t = InStr(1, dlog_var, ")")
                dlog_var = Mid(dlog_var, 1, s) & loop_var & Mid(dlog_var, t, 1)
                VAR2DLOG_ARRAY = dlog_var
                VAR2DLOG_MODDED = True
            End If
        Else
            Is_Within_Loop = False
        End If

    End If 'If duplicate_status = True And var_is_array = False Then

End Function
