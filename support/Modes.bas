Attribute VB_Name = "Modes"
Option Explicit

Public Function Mode_Filter(ByVal strline As String, output As String)

    Dim Accept_Keys1 As Variant, Accept_Keys2 As Variant, Accept_Keys3 As Variant, Accept_Keys4 As Variant
    Dim Mode1 As Boolean, Mode2 As Boolean, Mode3 As Boolean, Mode4 As Boolean, goto_line As String
    Dim key As Variant, i As Integer, s As Integer, t As Integer, j As Integer
    
    s = 0
    t = 0
    output = ""
    
    If strline <> "" Then
         
        Call Custom_Line_Filter(strline, strline) '1.0.1.0 - remove lines with the specified filter string (other options)
        Call Custom_Var_Filter(strline, strline) '1.0.1.5
        
        'determine if the line has either MODE1/2/3/4 first
        t = InStr(1, strline, " MODE")
        If t > 0 And t < Len(strline) Then
        
            '**********************************************************************************
            'MODE1 comparison and accept keys assignment
            

            If MODE1_ALL = False Then
            
                If MODE1_0 = True Then
                        
                    Accept_Keys1 = Array("MODE1=0", "MODE1<>1", "MODE1<1", "MODE1<>2", "MODE1<2", _
                                "MODE1<>3", "MODE1<3", "MODE1<>4", "MODE1<4", "MODE1<>5", "MODE1<5", _
                                "MODE1<=1", "MODE1<=2", "MODE1<=3", "MODE1<=4", "MODE1<=5", "MODE1>=0", "MODE1<>6", "MODE1<6", "MODE1<=6")
                
                End If
                
                If MODE1_1 = True Then
                        
                    Accept_Keys1 = Array("MODE1=1", "MODE1<>0", "MODE1>0", "MODE1<>2", "MODE1<2", _
                                "MODE1<>3", "MODE1<3", "MODE1<>4", "MODE1<4", "MODE1<>5", "MODE1<5", _
                                "MODE1>=1", "MODE1>=0", _
                                "MODE1<=1", "MODE1<=2", "MODE1<=3", "MODE1<=4", "MODE1<=5", "MODE1<>6", "MODE1<6", "MODE1<=6")
                
                End If
                
                If MODE1_2 = True Then
                        
                    Accept_Keys1 = Array("MODE1=2", "MODE1<>0", "MODE1>0", "MODE1<>1", "MODE1>1", _
                                "MODE1<>3", "MODE1<3", "MODE1<>4", "MODE1<4", "MODE1<>5", "MODE1<5", _
                                "MODE1>=2", "MODE1>=1", "MODE1>=0", _
                                "MODE1<=2", "MODE1<=3", "MODE1<=4", "MODE1<=5", "MODE1<>6", "MODE1<6", "MODE1<=6")
                
                End If
                
                If MODE1_3 = True Then
                        
                    Accept_Keys1 = Array("MODE1=3", "MODE1<>0", "MODE1>0", "MODE1<>1", "MODE1>1", _
                                "MODE1<>2", "MODE1>2", "MODE1<>4", "MODE1<4", "MODE1<>5", "MODE1<5", _
                                "MODE1>=3", "MODE1>=2", "MODE1>=1", "MODE1>=0", _
                                "MODE1<=3", "MODE1<=4", "MODE1<=5", "MODE1<>6", "MODE1<6", "MODE1<=6")
                
                End If
                
                If MODE1_4 = True Then
                        
                    Accept_Keys1 = Array("MODE1=4", "MODE1<>0", "MODE1>0", "MODE1<>1", "MODE1>1", _
                                "MODE1<>2", "MODE1>2", "MODE1<>3", "MODE1>3", "MODE1<>5", "MODE1<5", _
                                "MODE1>=4", "MODE1>=3", "MODE1>=2", "MODE1>=1", "MODE1>=0", _
                                "MODE1<=4", "MODE1<=5", "MODE1<>6", "MODE1<6", "MODE1<=6")
                
                End If
                
                If MODE1_5 = True Then
                        
                    Accept_Keys1 = Array("MODE1=5", "MODE1<>0", "MODE1>0", "MODE1<>1", "MODE1>1", _
                                "MODE1<>2", "MODE1>2", "MODE1<>3", "MODE1>3", "MODE1<>4", "MODE1>4", _
                                "MODE1>=5", "MODE1>=4", "MODE1>=3", "MODE1>=2", "MODE1>=1", "MODE1>=0", _
                                "MODE1<=5", "MODE1<>6", "MODE1<6", "MODE1<=6")
                
                End If
                
                If MODE1_6 = True Then
                        
                    Accept_Keys1 = Array("MODE1=6", "MODE1<>0", "MODE1>0", "MODE1<>1", "MODE1>1", _
                                "MODE1<>2", "MODE1>2", "MODE1<>3", "MODE1>3", "MODE1<>4", "MODE1>4", _
                                "MODE1>=5", "MODE1>=4", "MODE1>=3", "MODE1>=2", "MODE1>=1", "MODE1>=0", _
                                "MODE1>5", "MODE1<>5", "MODE1<=6")
                
                End If
                
            End If
            
            '**********************************************************************************
            'MODE2 comparison and accept keys assignment
            If MODE2_ALL = False Then
                
                If MODE2_0 = True Then
                        
                    Accept_Keys2 = Array("MODE2=0", "MODE2<>1", "MODE2<1", "MODE2<>2", "MODE2<2", _
                                "MODE2<>3", "MODE2<3", "MODE2<>4", "MODE2<4", "MODE2<>5", "MODE2<5", _
                                "MODE2<=1", "MODE2<=2", "MODE2<=3", "MODE2<=4", "MODE2<=5", "MODE2>=0", "MODE2<>6", "MODE2<6", "MODE2<=6")
                
                End If
                
                If MODE2_1 = True Then
                        
                    Accept_Keys2 = Array("MODE2=1", "MODE2<>0", "MODE2>0", "MODE2<>2", "MODE2<2", _
                                "MODE2<>3", "MODE2<3", "MODE2<>4", "MODE2<4", "MODE2<>5", "MODE2<5", _
                                "MODE2>=1", "MODE2>=0", _
                                "MODE2<=1", "MODE2<=2", "MODE2<=3", "MODE2<=4", "MODE2<=5", "MODE2<>6", "MODE2<6", "MODE2<=6")
                
                End If
                
                If MODE2_2 = True Then
                        
                    Accept_Keys2 = Array("MODE2=2", "MODE2<>0", "MODE2>0", "MODE2<>1", "MODE2>1", _
                                "MODE2<>3", "MODE2<3", "MODE2<>4", "MODE2<4", "MODE2<>5", "MODE2<5", _
                                "MODE2>=2", "MODE2>=1", "MODE2>=0", _
                                "MODE2<=2", "MODE2<=3", "MODE2<=4", "MODE2<=5", "MODE2<>6", "MODE2<6", "MODE2<=6")
                
                End If
                
                If MODE2_3 = True Then
                        
                    Accept_Keys2 = Array("MODE2=3", "MODE2<>0", "MODE2>0", "MODE2<>1", "MODE2>1", _
                                "MODE2<>2", "MODE2>2", "MODE2<>4", "MODE2<4", "MODE2<>5", "MODE2<5", _
                                "MODE2>=3", "MODE2>=2", "MODE2>=1", "MODE2>=0", _
                                "MODE2<=3", "MODE2<=4", "MODE2<=5", "MODE2<>6", "MODE2<6", "MODE2<=6")
                
                End If
                
                If MODE2_4 = True Then
                        
                    Accept_Keys2 = Array("MODE2=4", "MODE2<>0", "MODE2>0", "MODE2<>1", "MODE2>1", _
                                "MODE2<>2", "MODE2>2", "MODE2<>3", "MODE2>3", "MODE2<>5", "MODE2<5", _
                                "MODE2>=4", "MODE2>=3", "MODE2>=2", "MODE2>=1", "MODE2>=0", _
                                "MODE2<=4", "MODE2<=5", "MODE2<>6", "MODE2<6", "MODE2<=6")
                
                End If
                
                If MODE2_5 = True Then
                        
                    Accept_Keys2 = Array("MODE2=5", "MODE2<>0", "MODE2>0", "MODE2<>1", "MODE2>1", _
                                "MODE2<>2", "MODE2>2", "MODE2<>3", "MODE2>3", "MODE2<>4", "MODE2>4", _
                                "MODE2>=5", "MODE2>=4", "MODE2>=3", "MODE2>=2", "MODE2>=1", "MODE2>=0", _
                                "MODE2<=5", "MODE2<>6", "MODE2<6", "MODE2<=6")
                
                End If
                
                If MODE2_6 = True Then
                        
                    Accept_Keys2 = Array("MODE2=6", "MODE2<>0", "MODE2>0", "MODE2<>1", "MODE2>1", _
                                "MODE2<>2", "MODE2>2", "MODE2<>3", "MODE2>3", "MODE2<>4", "MODE2>4", _
                                "MODE2>=5", "MODE2>=4", "MODE2>=3", "MODE2>=2", "MODE2>=1", "MODE2>=0", _
                                "MODE2>5", "MODE2<>5", "MODE2<=6")
                
                End If
            
            End If
            
            '**********************************************************************************
            'MODE3 comparison and accept keys assignment
            If MODE3_ALL = False Then
        
                If MODE3_0 = True Then
                        
                    Accept_Keys3 = Array("MODE3=0", "MODE3<>1", "MODE3<1", "MODE3<>2", "MODE3<2", _
                                "MODE3<>3", "MODE3<3", "MODE3<>4", "MODE3<4", "MODE3<>5", "MODE3<5", _
                                "MODE3<=1", "MODE3<=2", "MODE3<=3", "MODE3<=4", "MODE3<=5", "MODE3>=0", "MODE3<>6", "MODE3<6", "MODE3<=6")
                
                End If
                
                If MODE3_1 = True Then
                        
                    Accept_Keys3 = Array("MODE3=1", "MODE3<>0", "MODE3>0", "MODE3<>2", "MODE3<2", _
                                "MODE3<>3", "MODE3<3", "MODE3<>4", "MODE3<4", "MODE3<>5", "MODE3<5", _
                                "MODE3>=1", "MODE3>=0", _
                                "MODE3<=1", "MODE3<=2", "MODE3<=3", "MODE3<=4", "MODE3<=5", "MODE3<>6", "MODE3<6", "MODE3<=6")
                
                End If
                
                If MODE3_2 = True Then
                        
                    Accept_Keys3 = Array("MODE3=2", "MODE3<>0", "MODE3>0", "MODE3<>1", "MODE3>1", _
                                "MODE3<>3", "MODE3<3", "MODE3<>4", "MODE3<4", "MODE3<>5", "MODE3<5", _
                                "MODE3>=2", "MODE3>=1", "MODE3>=0", _
                                "MODE3<=2", "MODE3<=3", "MODE3<=4", "MODE3<=5", "MODE3<>6", "MODE3<6", "MODE3<=6")
                
                End If
                
                If MODE3_3 = True Then
                        
                    Accept_Keys3 = Array("MODE3=3", "MODE3<>0", "MODE3>0", "MODE3<>1", "MODE3>1", _
                                "MODE3<>2", "MODE3>2", "MODE3<>4", "MODE3<4", "MODE3<>5", "MODE3<5", _
                                "MODE3>=3", "MODE3>=2", "MODE3>=1", "MODE3>=0", _
                                "MODE3<=3", "MODE3<=4", "MODE3<=5", "MODE3<>6", "MODE3<6", "MODE3<=6")
                
                End If
                
                If MODE3_4 = True Then
                        
                    Accept_Keys3 = Array("MODE3=4", "MODE3<>0", "MODE3>0", "MODE3<>1", "MODE3>1", _
                                "MODE3<>2", "MODE3>2", "MODE3<>3", "MODE3>3", "MODE3<>5", "MODE3<5", _
                                "MODE3>=4", "MODE3>=3", "MODE3>=2", "MODE3>=1", "MODE3>=0", _
                                "MODE3<=4", "MODE3<=5", "MODE3<>6", "MODE3<6", "MODE3<=6")
                
                End If
                
                If MODE3_5 = True Then
                        
                    Accept_Keys3 = Array("MODE3=5", "MODE3<>0", "MODE3>0", "MODE3<>1", "MODE3>1", _
                                "MODE3<>2", "MODE3>2", "MODE3<>3", "MODE3>3", "MODE3<>4", "MODE3>4", _
                                "MODE3>=5", "MODE3>=4", "MODE3>=3", "MODE3>=2", "MODE3>=1", "MODE3>=0", _
                                "MODE3<=5", "MODE3<>6", "MODE3<6", "MODE3<=6")
                
                End If
                
                If MODE3_6 = True Then
                        
                    Accept_Keys3 = Array("MODE3=6", "MODE3<>0", "MODE3>0", "MODE3<>1", "MODE3>1", _
                                "MODE3<>2", "MODE3>2", "MODE3<>3", "MODE3>3", "MODE3<>4", "MODE3>4", _
                                "MODE3>=5", "MODE3>=4", "MODE3>=3", "MODE3>=2", "MODE3>=1", "MODE3>=0", _
                                "MODE3>5", "MODE3<>5", "MODE3<=6")
                
                End If
            
            End If
            
            '**********************************************************************************
            'MODE4 comparison and accept keys assignment
            If MODE4_ALL = False Then
            
                If MODE4_0 = True Then
                        
                    Accept_Keys4 = Array("MODE4=0", "MODE4<>1", "MODE4<1", "MODE4<>2", "MODE4<2", _
                                "MODE4<>3", "MODE4<3", "MODE4<>4", "MODE4<4", "MODE4<>5", "MODE4<5", _
                                "MODE4<=1", "MODE4<=2", "MODE4<=3", "MODE4<=4", "MODE4<=5", "MODE4>=0", "MODE4<>6", "MODE4<6", "MODE4<=6")
                
                End If
                
                If MODE4_1 = True Then
                        
                    Accept_Keys4 = Array("MODE4=1", "MODE4<>0", "MODE4>0", "MODE4<>2", "MODE4<2", _
                                "MODE4<>3", "MODE4<3", "MODE4<>4", "MODE4<4", "MODE4<>5", "MODE4<5", _
                                "MODE4>=1", "MODE4>=0", _
                                "MODE4<=1", "MODE4<=2", "MODE4<=3", "MODE4<=4", "MODE4<=5", "MODE4<>6", "MODE4<6", "MODE4<=6")
                
                End If
                
                If MODE4_2 = True Then
                        
                    Accept_Keys4 = Array("MODE4=2", "MODE4<>0", "MODE4>0", "MODE4<>1", "MODE4>1", _
                                "MODE4<>3", "MODE4<3", "MODE4<>4", "MODE4<4", "MODE4<>5", "MODE4<5", _
                                "MODE4>=2", "MODE4>=1", "MODE4>=0", _
                                "MODE4<=2", "MODE4<=3", "MODE4<=4", "MODE4<=5", "MODE4<>6", "MODE4<6", "MODE4<=6")
                
                End If
                
                If MODE4_3 = True Then
                        
                    Accept_Keys4 = Array("MODE4=3", "MODE4<>0", "MODE4>0", "MODE4<>1", "MODE4>1", _
                                "MODE4<>2", "MODE4>2", "MODE4<>4", "MODE4<4", "MODE4<>5", "MODE4<5", _
                                "MODE4>=3", "MODE4>=2", "MODE4>=1", "MODE4>=0", _
                                "MODE4<=3", "MODE4<=4", "MODE4<=5", "MODE4<>6", "MODE4<6", "MODE4<=6")
                
                End If
                
                If MODE4_4 = True Then
                        
                    Accept_Keys4 = Array("MODE4=4", "MODE4<>0", "MODE4>0", "MODE4<>1", "MODE4>1", _
                                "MODE4<>2", "MODE4>2", "MODE4<>3", "MODE4>3", "MODE4<>5", "MODE4<5", _
                                "MODE4>=4", "MODE4>=3", "MODE4>=2", "MODE4>=1", "MODE4>=0", _
                                "MODE4<=4", "MODE4<=5", "MODE4<>6", "MODE4<6", "MODE4<=6")
                
                End If
                
                If MODE4_5 = True Then
                        
                    Accept_Keys4 = Array("MODE4=5", "MODE4<>0", "MODE4>0", "MODE4<>1", "MODE4>1", _
                                "MODE4<>2", "MODE4>2", "MODE4<>3", "MODE4>3", "MODE4<>4", "MODE4>4", _
                                "MODE4>=5", "MODE4>=4", "MODE4>=3", "MODE4>=2", "MODE4>=1", "MODE4>=0", _
                                "MODE4<=5", "MODE4<>6", "MODE4<6", "MODE4<=6")
                
                End If
                
                If MODE4_6 = True Then
                        
                    Accept_Keys4 = Array("MODE4=6", "MODE4<>0", "MODE4>0", "MODE4<>1", "MODE4>1", _
                                "MODE4<>2", "MODE4>2", "MODE4<>3", "MODE4>3", "MODE4<>4", "MODE4>4", _
                                "MODE4>=5", "MODE4>=4", "MODE4>=3", "MODE4>=2", "MODE4>=1", "MODE4>=0", _
                                "MODE4>5", "MODE4<>5", "MODE4<=6")
                
                End If
            
            End If
            
            s = InStr(1, strline, "MODE1")
            If s > 0 And s < Len(strline) Then
                If MODE1_ALL = False Then
                    j = 0 'init
                    For Each key In Accept_Keys1
                        t = InStr(1, strline, key)
                        If t > 0 And t < Len(strline) Then
                            j = j + 1
                            If j > 0 Then Exit For 'key found
                        End If
                    Next key
                    If j > 0 Then ' accept key found on string
                        output = strline
                    Else
                        output = "" 'if key not found, blank the string
                        Exit Function
                    End If
                Else
                    output = strline
                End If
            End If
            
            s = InStr(1, strline, "MODE2")
            If s > 0 And s < Len(strline) Then
                If MODE2_ALL = False Then
                j = 0 'init
                    For Each key In Accept_Keys2
                        t = InStr(1, strline, key)
                        If t > 0 And t < Len(strline) Then
                            j = j + 1
                            If j > 0 Then Exit For 'key found
                        End If
                    Next key
                    If j > 0 Then ' accept key found on string
                        output = strline
                    Else
                        output = "" 'if key not found, blank the string
                        Exit Function
                    End If
                Else
                    output = strline
                End If
            End If
            
            s = InStr(1, strline, "MODE3")
            If s > 0 And s < Len(strline) Then
                If MODE3_ALL = False Then
                    j = 0 'init
                    For Each key In Accept_Keys3
                        t = InStr(1, strline, key)
                        If t > 0 And t < Len(strline) Then
                            j = j + 1
                            If j > 0 Then Exit For 'key found
                        End If
                    Next key
                    If j > 0 Then ' accept key found on string
                        output = strline
                    Else
                        output = "" 'if key not found, blank the string
                        Exit Function
                    End If
                Else
                    output = strline
                End If
            End If
            
            s = InStr(1, strline, "MODE4")
            If s > 0 And s < Len(strline) Then
                If MODE4_ALL = False Then
                    j = 0 'init
                    For Each key In Accept_Keys4
                        t = InStr(1, strline, key)
                        If t > 0 And t < Len(strline) Then
                            j = j + 1
                            If j > 0 Then Exit For 'key found
                        End If
                    Next key
                    If j > 0 Then ' accept key found on string
                        output = strline
                    Else
                        output = "" 'if key not found, blank the string
                        Exit Function
                    End If
                Else
                    output = strline
                End If
            End If
            
            'if only "MODE" was found, probably this is just a test name
            If InStr(1, strline, "MODE") > 0 And InStr(1, strline, "MODE1") = 0 And _
                InStr(1, strline, "MODE2") = 0 And InStr(1, strline, "MODE3") = 0 And _
                InStr(1, strline, "MODE4") = 0 Then
                output = strline
            End If
            
        Else
            
            'if no "MODE" found
            output = strline
        
        End If
    
    End If

End Function

'Mark line numbers for sublines
Public Function Mode_Filter_Start(ByVal strline As String, ByVal line_array As Variant)

    Dim Accept_Keys1 As Variant, Accept_Keys2 As Variant, Accept_Keys3 As Variant, Accept_Keys4 As Variant
    Dim Mode1 As Boolean, Mode2 As Boolean, Mode3 As Boolean, Mode4 As Boolean, goto_line As String, current_line As String
    Dim key As Variant, i As Integer, s As Integer, t As Integer, j As Integer
    
    s = 0
    t = 0
    
    strline = Remarks_Cleaner(strline) '1.1.4.0
    
    If strline <> "" Then
    
        'Reset line skipping for every loop so that it is not stuck on false
        If other_options.line_jumping.value = True Then
            LINE_SKIP = True
        Else
            LINE_SKIP = False
        End If
    
        Call Reduce_Spaces(strline, strline)
           
        'determine if the line has either MODE1/2/3/4 first
        t = InStr(1, strline, " MODE")
        If t > 0 And t < Len(strline) Then
        
            '**********************************************************************************
            'MODE1 comparison and accept keys assignment
            

            If MODE1_ALL = False Then
            
                If MODE1_0 = True Then
                        
                    Accept_Keys1 = Array("MODE1=0", "MODE1<>1", "MODE1<1", "MODE1<>2", "MODE1<2", _
                                "MODE1<>3", "MODE1<3", "MODE1<>4", "MODE1<4", "MODE1<>5", "MODE1<5", _
                                "MODE1<=1", "MODE1<=2", "MODE1<=3", "MODE1<=4", "MODE1<=5", "MODE1>=0", "MODE1<>6", "MODE1<6", "MODE1<=6")
                
                End If
                
                If MODE1_1 = True Then
                        
                    Accept_Keys1 = Array("MODE1=1", "MODE1<>0", "MODE1>0", "MODE1<>2", "MODE1<2", _
                                "MODE1<>3", "MODE1<3", "MODE1<>4", "MODE1<4", "MODE1<>5", "MODE1<5", _
                                "MODE1>=1", "MODE1>=0", _
                                "MODE1<=1", "MODE1<=2", "MODE1<=3", "MODE1<=4", "MODE1<=5", "MODE1<>6", "MODE1<6", "MODE1<=6")
                
                End If
                
                If MODE1_2 = True Then
                        
                    Accept_Keys1 = Array("MODE1=2", "MODE1<>0", "MODE1>0", "MODE1<>1", "MODE1>1", _
                                "MODE1<>3", "MODE1<3", "MODE1<>4", "MODE1<4", "MODE1<>5", "MODE1<5", _
                                "MODE1>=2", "MODE1>=1", "MODE1>=0", _
                                "MODE1<=2", "MODE1<=3", "MODE1<=4", "MODE1<=5", "MODE1<>6", "MODE1<6", "MODE1<=6")
                
                End If
                
                If MODE1_3 = True Then
                        
                    Accept_Keys1 = Array("MODE1=3", "MODE1<>0", "MODE1>0", "MODE1<>1", "MODE1>1", _
                                "MODE1<>2", "MODE1>2", "MODE1<>4", "MODE1<4", "MODE1<>5", "MODE1<5", _
                                "MODE1>=3", "MODE1>=2", "MODE1>=1", "MODE1>=0", _
                                "MODE1<=3", "MODE1<=4", "MODE1<=5", "MODE1<>6", "MODE1<6", "MODE1<=6")
                
                End If
                
                If MODE1_4 = True Then
                        
                    Accept_Keys1 = Array("MODE1=4", "MODE1<>0", "MODE1>0", "MODE1<>1", "MODE1>1", _
                                "MODE1<>2", "MODE1>2", "MODE1<>3", "MODE1>3", "MODE1<>5", "MODE1<5", _
                                "MODE1>=4", "MODE1>=3", "MODE1>=2", "MODE1>=1", "MODE1>=0", _
                                "MODE1<=4", "MODE1<=5", "MODE1<>6", "MODE1<6", "MODE1<=6")
                
                End If
                
                If MODE1_5 = True Then
                        
                    Accept_Keys1 = Array("MODE1=5", "MODE1<>0", "MODE1>0", "MODE1<>1", "MODE1>1", _
                                "MODE1<>2", "MODE1>2", "MODE1<>3", "MODE1>3", "MODE1<>4", "MODE1>4", _
                                "MODE1>=5", "MODE1>=4", "MODE1>=3", "MODE1>=2", "MODE1>=1", "MODE1>=0", _
                                "MODE1<=5", "MODE1<>6", "MODE1<6", "MODE1<=6")
                
                End If
                
                If MODE1_6 = True Then
                        
                    Accept_Keys1 = Array("MODE1=6", "MODE1<>0", "MODE1>0", "MODE1<>1", "MODE1>1", _
                                "MODE1<>2", "MODE1>2", "MODE1<>3", "MODE1>3", "MODE1<>4", "MODE1>4", _
                                "MODE1>=5", "MODE1>=4", "MODE1>=3", "MODE1>=2", "MODE1>=1", "MODE1>=0", _
                                "MODE1>5", "MODE1<>5", "MODE1<=6")
                
                End If
                
            End If
            
            '**********************************************************************************
            'MODE2 comparison and accept keys assignment
            If MODE2_ALL = False Then
                
                If MODE2_0 = True Then
                        
                    Accept_Keys2 = Array("MODE2=0", "MODE2<>1", "MODE2<1", "MODE2<>2", "MODE2<2", _
                                "MODE2<>3", "MODE2<3", "MODE2<>4", "MODE2<4", "MODE2<>5", "MODE2<5", _
                                "MODE2<=1", "MODE2<=2", "MODE2<=3", "MODE2<=4", "MODE2<=5", "MODE2>=0", "MODE2<>6", "MODE2<6", "MODE2<=6")
                
                End If
                
                If MODE2_1 = True Then
                        
                    Accept_Keys2 = Array("MODE2=1", "MODE2<>0", "MODE2>0", "MODE2<>2", "MODE2<2", _
                                "MODE2<>3", "MODE2<3", "MODE2<>4", "MODE2<4", "MODE2<>5", "MODE2<5", _
                                "MODE2>=1", "MODE2>=0", _
                                "MODE2<=1", "MODE2<=2", "MODE2<=3", "MODE2<=4", "MODE2<=5", "MODE2<>6", "MODE2<6", "MODE2<=6")
                
                End If
                
                If MODE2_2 = True Then
                        
                    Accept_Keys2 = Array("MODE2=2", "MODE2<>0", "MODE2>0", "MODE2<>1", "MODE2>1", _
                                "MODE2<>3", "MODE2<3", "MODE2<>4", "MODE2<4", "MODE2<>5", "MODE2<5", _
                                "MODE2>=2", "MODE2>=1", "MODE2>=0", _
                                "MODE2<=2", "MODE2<=3", "MODE2<=4", "MODE2<=5", "MODE2<>6", "MODE2<6", "MODE2<=6")
                
                End If
                
                If MODE2_3 = True Then
                        
                    Accept_Keys2 = Array("MODE2=3", "MODE2<>0", "MODE2>0", "MODE2<>1", "MODE2>1", _
                                "MODE2<>2", "MODE2>2", "MODE2<>4", "MODE2<4", "MODE2<>5", "MODE2<5", _
                                "MODE2>=3", "MODE2>=2", "MODE2>=1", "MODE2>=0", _
                                "MODE2<=3", "MODE2<=4", "MODE2<=5", "MODE2<>6", "MODE2<6", "MODE2<=6")
                
                End If
                
                If MODE2_4 = True Then
                        
                    Accept_Keys2 = Array("MODE2=4", "MODE2<>0", "MODE2>0", "MODE2<>1", "MODE2>1", _
                                "MODE2<>2", "MODE2>2", "MODE2<>3", "MODE2>3", "MODE2<>5", "MODE2<5", _
                                "MODE2>=4", "MODE2>=3", "MODE2>=2", "MODE2>=1", "MODE2>=0", _
                                "MODE2<=4", "MODE2<=5", "MODE2<>6", "MODE2<6", "MODE2<=6")
                
                End If
                
                If MODE2_5 = True Then
                        
                    Accept_Keys2 = Array("MODE2=5", "MODE2<>0", "MODE2>0", "MODE2<>1", "MODE2>1", _
                                "MODE2<>2", "MODE2>2", "MODE2<>3", "MODE2>3", "MODE2<>4", "MODE2>4", _
                                "MODE2>=5", "MODE2>=4", "MODE2>=3", "MODE2>=2", "MODE2>=1", "MODE2>=0", _
                                "MODE2<=5", "MODE2<>6", "MODE2<6", "MODE2<=6")
                
                End If
                
                If MODE2_6 = True Then
                        
                    Accept_Keys2 = Array("MODE2=6", "MODE2<>0", "MODE2>0", "MODE2<>1", "MODE2>1", _
                                "MODE2<>2", "MODE2>2", "MODE2<>3", "MODE2>3", "MODE2<>4", "MODE2>4", _
                                "MODE2>=5", "MODE2>=4", "MODE2>=3", "MODE2>=2", "MODE2>=1", "MODE2>=0", _
                                "MODE2>5", "MODE2<>5", "MODE2<=6")
                
                End If
            
            End If
            
            '**********************************************************************************
            'MODE3 comparison and accept keys assignment
            If MODE3_ALL = False Then
        
                If MODE3_0 = True Then
                        
                    Accept_Keys3 = Array("MODE3=0", "MODE3<>1", "MODE3<1", "MODE3<>2", "MODE3<2", _
                                "MODE3<>3", "MODE3<3", "MODE3<>4", "MODE3<4", "MODE3<>5", "MODE3<5", _
                                "MODE3<=1", "MODE3<=2", "MODE3<=3", "MODE3<=4", "MODE3<=5", "MODE3>=0", "MODE3<>6", "MODE3<6", "MODE3<=6")
                
                End If
                
                If MODE3_1 = True Then
                        
                    Accept_Keys3 = Array("MODE3=1", "MODE3<>0", "MODE3>0", "MODE3<>2", "MODE3<2", _
                                "MODE3<>3", "MODE3<3", "MODE3<>4", "MODE3<4", "MODE3<>5", "MODE3<5", _
                                "MODE3>=1", "MODE3>=0", _
                                "MODE3<=1", "MODE3<=2", "MODE3<=3", "MODE3<=4", "MODE3<=5", "MODE3<>6", "MODE3<6", "MODE3<=6")
                
                End If
                
                If MODE3_2 = True Then
                        
                    Accept_Keys3 = Array("MODE3=2", "MODE3<>0", "MODE3>0", "MODE3<>1", "MODE3>1", _
                                "MODE3<>3", "MODE3<3", "MODE3<>4", "MODE3<4", "MODE3<>5", "MODE3<5", _
                                "MODE3>=2", "MODE3>=1", "MODE3>=0", _
                                "MODE3<=2", "MODE3<=3", "MODE3<=4", "MODE3<=5", "MODE3<>6", "MODE3<6", "MODE3<=6")
                
                End If
                
                If MODE3_3 = True Then
                        
                    Accept_Keys3 = Array("MODE3=3", "MODE3<>0", "MODE3>0", "MODE3<>1", "MODE3>1", _
                                "MODE3<>2", "MODE3>2", "MODE3<>4", "MODE3<4", "MODE3<>5", "MODE3<5", _
                                "MODE3>=3", "MODE3>=2", "MODE3>=1", "MODE3>=0", _
                                "MODE3<=3", "MODE3<=4", "MODE3<=5", "MODE3<>6", "MODE3<6", "MODE3<=6")
                
                End If
                
                If MODE3_4 = True Then
                        
                    Accept_Keys3 = Array("MODE3=4", "MODE3<>0", "MODE3>0", "MODE3<>1", "MODE3>1", _
                                "MODE3<>2", "MODE3>2", "MODE3<>3", "MODE3>3", "MODE3<>5", "MODE3<5", _
                                "MODE3>=4", "MODE3>=3", "MODE3>=2", "MODE3>=1", "MODE3>=0", _
                                "MODE3<=4", "MODE3<=5", "MODE3<>6", "MODE3<6", "MODE3<=6")
                
                End If
                
                If MODE3_5 = True Then
                        
                    Accept_Keys3 = Array("MODE3=5", "MODE3<>0", "MODE3>0", "MODE3<>1", "MODE3>1", _
                                "MODE3<>2", "MODE3>2", "MODE3<>3", "MODE3>3", "MODE3<>4", "MODE3>4", _
                                "MODE3>=5", "MODE3>=4", "MODE3>=3", "MODE3>=2", "MODE3>=1", "MODE3>=0", _
                                "MODE3<=5", "MODE3<>6", "MODE3<6", "MODE3<=6")
                
                End If

                If MODE3_6 = True Then
                        
                    Accept_Keys3 = Array("MODE3=6", "MODE3<>0", "MODE3>0", "MODE3<>1", "MODE3>1", _
                                "MODE3<>2", "MODE3>2", "MODE3<>3", "MODE3>3", "MODE3<>4", "MODE3>4", _
                                "MODE3>=5", "MODE3>=4", "MODE3>=3", "MODE3>=2", "MODE3>=1", "MODE3>=0", _
                                "MODE3>5", "MODE3<>5", "MODE3<=6")
                
                End If
            
            End If
            
            '**********************************************************************************
            'MODE4 comparison and accept keys assignment
            If MODE4_ALL = False Then
            
                If MODE4_0 = True Then
                        
                    Accept_Keys4 = Array("MODE4=0", "MODE4<>1", "MODE4<1", "MODE4<>2", "MODE4<2", _
                                "MODE4<>3", "MODE4<3", "MODE4<>4", "MODE4<4", "MODE4<>5", "MODE4<5", _
                                "MODE4<=1", "MODE4<=2", "MODE4<=3", "MODE4<=4", "MODE4<=5", "MODE4>=0", "MODE4<>6", "MODE4<6", "MODE4<=6")
                
                End If
                
                If MODE4_1 = True Then
                        
                    Accept_Keys4 = Array("MODE4=1", "MODE4<>0", "MODE4>0", "MODE4<>2", "MODE4<2", _
                                "MODE4<>3", "MODE4<3", "MODE4<>4", "MODE4<4", "MODE4<>5", "MODE4<5", _
                                "MODE4>=1", "MODE4>=0", _
                                "MODE4<=1", "MODE4<=2", "MODE4<=3", "MODE4<=4", "MODE4<=5", "MODE4<>6", "MODE4<6", "MODE4<=6")
                
                End If
                
                If MODE4_2 = True Then
                        
                    Accept_Keys4 = Array("MODE4=2", "MODE4<>0", "MODE4>0", "MODE4<>1", "MODE4>1", _
                                "MODE4<>3", "MODE4<3", "MODE4<>4", "MODE4<4", "MODE4<>5", "MODE4<5", _
                                "MODE4>=2", "MODE4>=1", "MODE4>=0", _
                                "MODE4<=2", "MODE4<=3", "MODE4<=4", "MODE4<=5", "MODE4<>6", "MODE4<6", "MODE4<=6")
                
                End If
                
                If MODE4_3 = True Then
                        
                    Accept_Keys4 = Array("MODE4=3", "MODE4<>0", "MODE4>0", "MODE4<>1", "MODE4>1", _
                                "MODE4<>2", "MODE4>2", "MODE4<>4", "MODE4<4", "MODE4<>5", "MODE4<5", _
                                "MODE4>=3", "MODE4>=2", "MODE4>=1", "MODE4>=0", _
                                "MODE4<=3", "MODE4<=4", "MODE4<=5", "MODE4<>6", "MODE4<6", "MODE4<=6")
                
                End If
                
                If MODE4_4 = True Then
                        
                    Accept_Keys4 = Array("MODE4=4", "MODE4<>0", "MODE4>0", "MODE4<>1", "MODE4>1", _
                                "MODE4<>2", "MODE4>2", "MODE4<>3", "MODE4>3", "MODE4<>5", "MODE4<5", _
                                "MODE4>=4", "MODE4>=3", "MODE4>=2", "MODE4>=1", "MODE4>=0", _
                                "MODE4<=4", "MODE4<=5", "MODE4<>6", "MODE4<6", "MODE4<=6")
                
                End If
                
                If MODE4_5 = True Then
                        
                    Accept_Keys4 = Array("MODE4=5", "MODE4<>0", "MODE4>0", "MODE4<>1", "MODE4>1", _
                                "MODE4<>2", "MODE4>2", "MODE4<>3", "MODE4>3", "MODE4<>4", "MODE4>4", _
                                "MODE4>=5", "MODE4>=4", "MODE4>=3", "MODE4>=2", "MODE4>=1", "MODE4>=0", _
                                "MODE4<=5", "MODE4<>6", "MODE4<6", "MODE4<=6")
                
                End If
                
                If MODE4_6 = True Then
                        
                    Accept_Keys4 = Array("MODE4=6", "MODE4<>0", "MODE4>0", "MODE4<>1", "MODE4>1", _
                                "MODE4<>2", "MODE4>2", "MODE4<>3", "MODE4>3", "MODE4<>4", "MODE4>4", _
                                "MODE4>=5", "MODE4>=4", "MODE4>=3", "MODE4>=2", "MODE4>=1", "MODE4>=0", _
                                "MODE4>5", "MODE4<>5", "MODE4<=6")
                
                End If
            
            End If
            
            s = InStr(1, strline, "MODE1")
            If s > 0 And s < Len(strline) Then
                If MODE1_ALL = False Then
                    j = 0 'init
                    For Each key In Accept_Keys1
                        t = InStr(1, strline, key)
                        If t > 0 And t < Len(strline) Then
                            j = j + 1
                        End If
                        If j > 0 Then ' accept key found on string
                            'output = strline
                            '1.0.8.7
                            If InStr(1, strline, " GO ") > 0 And InStr(1, strline, " SUB ") > 0 Then
                                goto_line = ""
                                Call get_goto_line(strline, goto_line)
                                If goto_line <> "" Then
                                    Call Unmark_filtered_modes(goto_line, line_array)
                                    Call Load_Subs(strline, line_array) '1.1.4.0
                                End If
                            End If
                            If InStr(1, strline, " THEN ") > 0 And InStr(1, strline, " GO TO ") > 0 And InStr(1, strline, " ON STOP ") = 0 Then '1.1.4.0
                                current_line = Trim(Get_LineNum(strline))
                                Call get_goto_line(strline, goto_line)
                                If IsNumeric(current_line) And IsNumeric(MODE1_LINE) Then
                                    If (CLng(MODE1_LINE)) > (CLng(current_line)) Then LINE_SKIP = False
                                End If
                                If IsNumeric(goto_line) And IsNumeric(current_line) And LINE_SKIP = True Then
                                    'Mark from the mode condition line, up to the line where it would go to (mark all lines that were jumped over).
                                    Call mark_filtered_modes(current_line, line_array, goto_line)
                                    Call Mark_Jumped_Lines(goto_line, line_array)
                                End If
                            End If
                        Else
                            'output = "" 'if key not found, blank the string
                            'added to mark unwanter subs
                            If InStr(1, strline, " GO ") > 0 And InStr(1, strline, " SUB ") > 0 Then
                                goto_line = ""
                                Call get_goto_line(strline, goto_line)
                                If goto_line <> "" Then
                                    Call mark_filtered_modes(goto_line, line_array)
                                End If
                            End If
                        End If
                        If j > 0 Then Exit For '1.1.4.0 no need to loop if accept key was already found
                    Next key
                Else
                    'output = strline
                End If
            End If
            
            s = InStr(1, strline, "MODE2")
            If s > 0 And s < Len(strline) Then
                If MODE2_ALL = False Then
                j = 0 'init
                    For Each key In Accept_Keys2
                        t = InStr(1, strline, key)
                        If t > 0 And t < Len(strline) Then
                            j = j + 1
                        End If
                        If j > 0 Then ' accept key found on string
                            'output = strline
                            '1.0.8.7
                            If InStr(1, strline, " GO ") > 0 And InStr(1, strline, " SUB ") > 0 Then
                                goto_line = ""
                                Call get_goto_line(strline, goto_line)
                                If goto_line <> "" Then
                                    Call Unmark_filtered_modes(goto_line, line_array)
                                    Call Load_Subs(strline, line_array) '1.1.4.0
                                End If
                            End If
                            If InStr(1, strline, " THEN ") > 0 And InStr(1, strline, " GO TO ") > 0 And InStr(1, strline, " ON STOP ") = 0 Then '1.1.4.0
                                current_line = Trim(Get_LineNum(strline))
                                Call get_goto_line(strline, goto_line)
                                If IsNumeric(current_line) And IsNumeric(MODE2_LINE) Then
                                    If (CLng(MODE2_LINE)) > (CLng(current_line)) Then LINE_SKIP = False
                                End If
                                If IsNumeric(goto_line) And IsNumeric(current_line) And LINE_SKIP = True Then
                                    'Mark from the mode condition line, up to the line where it would go to (mark all lines that were jumped over).
                                    Call mark_filtered_modes(current_line, line_array, goto_line)
                                    Call Mark_Jumped_Lines(goto_line, line_array)
                                End If
                            End If
                        Else
                            'output = "" 'if key not found, blank the string
                            'added to mark unwanter subs
                            If InStr(1, strline, " GO ") > 0 And InStr(1, strline, " SUB ") > 0 Then
                                goto_line = ""
                                Call get_goto_line(strline, goto_line)
                                If goto_line <> "" Then
                                    Call mark_filtered_modes(goto_line, line_array)
                                End If
                            End If
                        End If
                        If j > 0 Then Exit For '1.1.4.0 no need to loop if accept key was already found
                    Next key
                Else
                    'output = strline
                End If
            End If
            
            s = InStr(1, strline, "MODE3")
            If s > 0 And s < Len(strline) Then
                If MODE3_ALL = False Then
                    j = 0 'init
                    For Each key In Accept_Keys3
                        t = InStr(1, strline, key)
                        If t > 0 And t < Len(strline) Then
                            j = j + 1
                        End If
                        If j > 0 Then ' accept key found on string
                            'output = strline
                            '1.0.8.7
                            If InStr(1, strline, " GO ") > 0 And InStr(1, strline, " SUB ") > 0 Then
                                goto_line = ""
                                Call get_goto_line(strline, goto_line)
                                If goto_line <> "" Then
                                    Call Unmark_filtered_modes(goto_line, line_array)
                                    Call Load_Subs(strline, line_array) '1.1.4.0
                                End If
                            End If
                            If InStr(1, strline, " THEN ") > 0 And InStr(1, strline, " GO TO ") > 0 And InStr(1, strline, " ON STOP ") = 0 Then '1.1.4.0
                                current_line = Trim(Get_LineNum(strline))
                                Call get_goto_line(strline, goto_line)
                                If IsNumeric(current_line) And IsNumeric(MODE3_LINE) Then
                                    If (CLng(MODE3_LINE)) > (CLng(current_line)) Then LINE_SKIP = False
                                End If
                                If IsNumeric(goto_line) And IsNumeric(current_line) And LINE_SKIP = True Then
                                    'Mark from the mode condition line, up to the line where it would go to (mark all lines that were jumped over).
                                    Call mark_filtered_modes(current_line, line_array, goto_line)
                                    Call Mark_Jumped_Lines(goto_line, line_array)
                                End If
                            End If
                        Else
                            'output = "" 'if key not found, blank the string
                            'added to mark unwanter subs
                            If InStr(1, strline, " GO ") > 0 And InStr(1, strline, " SUB ") > 0 Then
                                goto_line = ""
                                Call get_goto_line(strline, goto_line)
                                If goto_line <> "" Then
                                    Call mark_filtered_modes(goto_line, line_array)
                                End If
                            End If
                        End If
                        If j > 0 Then Exit For '1.1.4.0 no need to loop if accept key was already found
                    Next key
                Else
                    'output = strline
                End If
            End If
            
            s = InStr(1, strline, "MODE4")
            If s > 0 And s < Len(strline) Then
                If MODE4_ALL = False Then
                    j = 0 'init
                    For Each key In Accept_Keys4
                        t = InStr(1, strline, key)
                        If t > 0 And t < Len(strline) Then
                            j = j + 1
                        End If
                        If j > 0 Then ' accept key found on string
                            'output = strline
                            '1.0.8.7
                            If InStr(1, strline, " GO ") > 0 And InStr(1, strline, " SUB ") > 0 Then
                                goto_line = ""
                                Call get_goto_line(strline, goto_line)
                                If goto_line <> "" Then
                                    Call Unmark_filtered_modes(goto_line, line_array)
                                    Call Load_Subs(strline, line_array) '1.1.4.0
                                End If
                            End If
                            If InStr(1, strline, " THEN ") > 0 And InStr(1, strline, " GO TO ") > 0 And InStr(1, strline, " ON STOP ") = 0 Then '1.1.4.0
                                current_line = Trim(Get_LineNum(strline))
                                Call get_goto_line(strline, goto_line)
                                If IsNumeric(current_line) And IsNumeric(MODE4_LINE) Then
                                    If (CLng(MODE4_LINE)) > (CLng(current_line)) Then LINE_SKIP = False
                                End If
                                If IsNumeric(goto_line) And IsNumeric(current_line) And LINE_SKIP = True Then
                                    'Mark from the mode condition line, up to the line where it would go to (mark all lines that were jumped over).
                                    Call mark_filtered_modes(current_line, line_array, goto_line)
                                    Call Mark_Jumped_Lines(goto_line, line_array)
                                End If
                            End If
                        Else
                            'output = "" 'if key not found, blank the string
                            'added to mark unwanter subs
                            If InStr(1, strline, " GO ") > 0 And InStr(1, strline, " SUB ") > 0 Then
                                goto_line = ""
                                Call get_goto_line(strline, goto_line)
                                If goto_line <> "" Then
                                    Call mark_filtered_modes(goto_line, line_array)
                                End If
                            End If
                        End If
                        If j > 0 Then Exit For '1.1.4.0 no need to loop if accept key was already found
                    Next key
                Else
                    'output = strline
                End If
            End If
            
            'if only "MODE" was found, probably this is just a test name
            If InStr(1, strline, "MODE") > 0 And InStr(1, strline, "MODE1") = 0 And _
                InStr(1, strline, "MODE2") = 0 And InStr(1, strline, "MODE3") = 0 And _
                InStr(1, strline, "MODE4") = 0 Then
                'output = strline
            End If
            
        Else
            
            'if no "MODE" found
            'output = strline
        
        End If
    
    End If

    Erase line_array 'remove the contents of the variant array to save memory

End Function

Public Function Custom_Var_Filter(ByVal strline As String, output As String)

    Dim Accept_Keys1 As Variant, Accept_Keys2 As Variant, Accept_Keys3 As Variant, Accept_Keys4 As Variant
    Dim Mode1 As Boolean, Mode2 As Boolean, Mode3 As Boolean, Mode4 As Boolean, goto_line As String
    Dim key As Variant, i As Integer, s As Integer, t As Integer, j As Integer, var_val As Integer
    Dim var_index As Integer
    'On Error Resume Next
    On Error GoTo ErrHandler
    
    s = 0
    t = 0
    output = ""
    'var_s = ""
    'var_val = -1
    
    If SEL_VAR_AUTO_DET = False Then
        VAR_S(0) = UCase(other_options.selector_var1.value)
        VAR_S(1) = UCase(other_options.selector_var2.value)
        VAR_S(2) = UCase(other_options.selector_var3.value)
        
        VAR_S_VAL(0) = other_options.selector_var1_val.value
        VAR_S_VAL(1) = other_options.selector_var2_val.value
        VAR_S_VAL(2) = other_options.selector_var3_val.value
    End If
    
    If VAR_S(0) = "" And VAR_S(1) = "" And VAR_S(2) = "" And _
        VAR_S_VAL(0) = "" And VAR_S_VAL(1) = "" And VAR_S_VAL(2) = "" Then
        output = strline
        Exit Function
    End If
    
    If strline <> "" Then
    
        Call Reduce_Spaces(strline, strline)
        
        'use a tempo variable
        'var_s = other_options.selector_var.value
        'If var_s(0) <> "" And IsNumeric(other_options.selector_var_val.value) = True Then
        '    var_val = CInt(other_options.selector_var_val.value)
        'End If
              
        For var_index = 0 To UBound(VAR_S)
            
            var_val = -1
            If var_index = 0 Then
                If VAR_S(0) <> "" And IsNumeric(VAR_S_VAL(0)) = True Then
                    var_val = CInt(VAR_S_VAL(0))
                End If
            End If
            
            If var_index = 1 Then
                If VAR_S(1) <> "" And IsNumeric(VAR_S_VAL(1)) = True Then
                    var_val = CInt(VAR_S_VAL(1))
                End If
            End If
            
            If var_index = 2 Then
                If VAR_S(2) <> "" And IsNumeric(VAR_S_VAL(2)) = True Then
                    var_val = CInt(VAR_S_VAL(2))
                End If
            End If
              
            'determine if the line has either MODE1/2/3/4 first
            t = InStr(1, strline, " " & VAR_S(var_index) & "=") + InStr(1, strline, " " & VAR_S(var_index) & ">") + InStr(1, strline, " " & VAR_S(var_index) & "<")
            If t > 0 And t < Len(strline) And InStr(1, strline, " IF ") < t And InStr(1, strline, " THEN ") > t And VAR_S(var_index) <> "" Then
            
                '**********************************************************************************
                'MODE1 comparison and accept keys assignment
                
    
                'If VAR_S(var_index) <> "" And var_val <> -1 Then
                If VAR_S(var_index) <> "" And var_val <> -1 And Not (VAR_S(var_index) Like "MODE#") Then '1.1.2.5 - let the MODE_FILTER do this
                
                    If var_val = 0 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=0", VAR_S(var_index) & "<>1", VAR_S(var_index) & "<1", VAR_S(var_index) & "<>2", VAR_S(var_index) & "<2", _
                                    VAR_S(var_index) & "<>3", VAR_S(var_index) & "<3", VAR_S(var_index) & "<>4", VAR_S(var_index) & "<4", VAR_S(var_index) & "<>5", VAR_S(var_index) & "<5", _
                                    VAR_S(var_index) & "<=1", VAR_S(var_index) & "<=2", VAR_S(var_index) & "<=3", VAR_S(var_index) & "<=4", VAR_S(var_index) & "<=5", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & "<6", VAR_S(var_index) & "<>6", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val = 1 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=1", VAR_S(var_index) & "<>0", VAR_S(var_index) & ">0", VAR_S(var_index) & "<>2", VAR_S(var_index) & "<2", _
                                    VAR_S(var_index) & "<>3", VAR_S(var_index) & "<3", VAR_S(var_index) & "<>4", VAR_S(var_index) & "<4", VAR_S(var_index) & "<>5", VAR_S(var_index) & "<5", _
                                    VAR_S(var_index) & ">=1", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & "<=1", VAR_S(var_index) & "<=2", VAR_S(var_index) & "<=3", VAR_S(var_index) & "<=4", VAR_S(var_index) & "<=5", _
                                    VAR_S(var_index) & "<6", VAR_S(var_index) & "<>6", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val = 2 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=2", VAR_S(var_index) & "<>0", VAR_S(var_index) & ">0", VAR_S(var_index) & "<>1", VAR_S(var_index) & ">1", _
                                    VAR_S(var_index) & "<>3", VAR_S(var_index) & "<3", VAR_S(var_index) & "<>4", VAR_S(var_index) & "<4", VAR_S(var_index) & "<>5", VAR_S(var_index) & "<5", _
                                    VAR_S(var_index) & ">=2", VAR_S(var_index) & ">=1", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & "<=2", VAR_S(var_index) & "<=3", VAR_S(var_index) & "<=4", VAR_S(var_index) & "<=5", _
                                    VAR_S(var_index) & "<6", VAR_S(var_index) & "<>6", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val = 3 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=3", VAR_S(var_index) & "<>0", VAR_S(var_index) & ">0", VAR_S(var_index) & "<>1", VAR_S(var_index) & ">1", _
                                    VAR_S(var_index) & "<>2", VAR_S(var_index) & ">2", VAR_S(var_index) & "<>4", VAR_S(var_index) & "<4", VAR_S(var_index) & "<>5", VAR_S(var_index) & "<5", _
                                    VAR_S(var_index) & ">=3", VAR_S(var_index) & ">=2", VAR_S(var_index) & ">=1", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & "<=3", VAR_S(var_index) & "<=4", VAR_S(var_index) & "<=5", VAR_S(var_index) & "<6", VAR_S(var_index) & "<>6", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val = 4 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=4", VAR_S(var_index) & "<>0", VAR_S(var_index) & ">0", VAR_S(var_index) & "<>1", VAR_S(var_index) & ">1", _
                                    VAR_S(var_index) & "<>2", VAR_S(var_index) & ">2", VAR_S(var_index) & "<>3", VAR_S(var_index) & ">3", VAR_S(var_index) & "<>5", VAR_S(var_index) & "<5", _
                                    VAR_S(var_index) & ">=4", VAR_S(var_index) & ">=3", VAR_S(var_index) & ">=2", VAR_S(var_index) & ">=1", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & "<=4", VAR_S(var_index) & "<=5", VAR_S(var_index) & "<6", VAR_S(var_index) & "<>6", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val = 5 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=5", VAR_S(var_index) & "<>0", VAR_S(var_index) & ">0", VAR_S(var_index) & "<>1", VAR_S(var_index) & ">1", _
                                    VAR_S(var_index) & "<>2", VAR_S(var_index) & ">2", VAR_S(var_index) & "<>3", VAR_S(var_index) & ">3", VAR_S(var_index) & "<>4", VAR_S(var_index) & ">4", _
                                    VAR_S(var_index) & ">=5", VAR_S(var_index) & ">=4", VAR_S(var_index) & ">=3", VAR_S(var_index) & ">=2", VAR_S(var_index) & ">=1", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & "<=5", VAR_S(var_index) & "<6", VAR_S(var_index) & "<>6", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val = 6 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=6", VAR_S(var_index) & "<>0", VAR_S(var_index) & ">0", VAR_S(var_index) & "<>1", VAR_S(var_index) & ">1", _
                                    VAR_S(var_index) & "<>2", VAR_S(var_index) & ">2", VAR_S(var_index) & "<>3", VAR_S(var_index) & ">3", VAR_S(var_index) & "<>4", VAR_S(var_index) & ">4", _
                                    VAR_S(var_index) & ">=5", VAR_S(var_index) & ">=4", VAR_S(var_index) & ">=3", VAR_S(var_index) & ">=2", VAR_S(var_index) & ">=1", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & ">5", VAR_S(var_index) & "<>5", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val > 6 Then
                        'Accept_Keys1 = Array("") 'changed on 1.1.2.4
                        Accept_Keys1 = Array(VAR_S(var_index) & "=" & var_val)
                    End If
                    
                    j = 0 'init
                    For Each key In Accept_Keys1
                        t = InStr(1, strline, key)
                        If t > 0 And t < Len(strline) Then
                            j = j + 1
                            If j > 0 Then Exit For 'key found
                        End If
                    Next key
                    If j > 0 Then ' accept key found on string
                        output = strline
                    Else
                        output = ""
                        Exit Function 'if the variable is found on the string and the string is already nulled then no need to search for the next variable
                    End If
                    
                End If '3rd container
                
            Else
                'if no "MODE" found
                output = strline
            End If '2nd container
        
        Next var_index
        
    End If '1st container
    
ErrHandler: ' rev 1.1.8.3

End Function

'Mark line numbers for sublines
Public Function Custom_Var_Filter_Start(ByVal strline As String, ByVal line_array As Variant)

    Dim Accept_Keys1 As Variant, Accept_Keys2 As Variant, Accept_Keys3 As Variant, Accept_Keys4 As Variant
    Dim Mode1 As Boolean, Mode2 As Boolean, Mode3 As Boolean, Mode4 As Boolean, goto_line As String, current_line As String
    Dim key As Variant, i As Integer, s As Integer, t As Integer, j As Integer, var_val As Integer
    Dim var_index As Integer
    On Error Resume Next
    
    s = 0
    t = 0
    'output = ""
    'var_s = ""
    'var_val = -1
    strline = Remarks_Cleaner(strline) '1.1.4.0
    
    If SEL_VAR_AUTO_DET = False Then
        VAR_S(0) = UCase(other_options.selector_var1.value)
        VAR_S(1) = UCase(other_options.selector_var2.value)
        VAR_S(2) = UCase(other_options.selector_var3.value)
        
        VAR_S_VAL(0) = other_options.selector_var1_val.value
        VAR_S_VAL(1) = other_options.selector_var2_val.value
        VAR_S_VAL(2) = other_options.selector_var3_val.value
    End If
    
    If VAR_S(0) = "" And VAR_S(1) = "" And VAR_S(2) = "" And _
        VAR_S_VAL(0) = "" And VAR_S_VAL(1) = "" And VAR_S_VAL(2) = "" Then
        'output = strline
        Exit Function
    End If
    
    If strline <> "" Then
    
        Call Reduce_Spaces(strline, strline)
        
        'use a tempo variable
        'var_s = other_options.selector_var.value
        'If var_s(0) <> "" And IsNumeric(other_options.selector_var_val.value) = True Then
        '    var_val = CInt(other_options.selector_var_val.value)
        'End If
              
        For var_index = 0 To UBound(VAR_S)
            
            'Reset line skipping for every loop so that it is not stuck on false
            If other_options.line_jumping.value = True Then
                LINE_SKIP = True
            Else
                LINE_SKIP = False
            End If
            
            var_val = -1
            If var_index = 0 Then
                If VAR_S(0) <> "" And IsNumeric(VAR_S_VAL(0)) = True Then
                    var_val = CInt(VAR_S_VAL(0))
                End If
            End If
            
            If var_index = 1 Then
                If VAR_S(1) <> "" And IsNumeric(VAR_S_VAL(1)) = True Then
                    var_val = CInt(VAR_S_VAL(1))
                End If
            End If
            
            If var_index = 2 Then
                If VAR_S(2) <> "" And IsNumeric(VAR_S_VAL(2)) = True Then
                    var_val = CInt(VAR_S_VAL(2))
                End If
            End If
              
            'determine if the line has either MODE1/2/3/4 first
            t = InStr(1, strline, " " & VAR_S(var_index) & "=") + InStr(1, strline, " " & VAR_S(var_index) & ">") + InStr(1, strline, " " & VAR_S(var_index) & "<")
            If t > 0 And t < Len(strline) And InStr(1, strline, " IF ") < t And InStr(1, strline, " THEN ") > t And VAR_S(var_index) <> "" Then
            
                '**********************************************************************************
                'MODE1 comparison and accept keys assignment
                
    
                If VAR_S(var_index) <> "" And var_val <> -1 Then
                
                    If var_val = 0 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=0", VAR_S(var_index) & "<>1", VAR_S(var_index) & "<1", VAR_S(var_index) & "<>2", VAR_S(var_index) & "<2", _
                                    VAR_S(var_index) & "<>3", VAR_S(var_index) & "<3", VAR_S(var_index) & "<>4", VAR_S(var_index) & "<4", VAR_S(var_index) & "<>5", VAR_S(var_index) & "<5", _
                                    VAR_S(var_index) & "<=1", VAR_S(var_index) & "<=2", VAR_S(var_index) & "<=3", VAR_S(var_index) & "<=4", VAR_S(var_index) & "<=5", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & "<6", VAR_S(var_index) & "<>6", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val = 1 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=1", VAR_S(var_index) & "<>0", VAR_S(var_index) & ">0", VAR_S(var_index) & "<>2", VAR_S(var_index) & "<2", _
                                    VAR_S(var_index) & "<>3", VAR_S(var_index) & "<3", VAR_S(var_index) & "<>4", VAR_S(var_index) & "<4", VAR_S(var_index) & "<>5", VAR_S(var_index) & "<5", _
                                    VAR_S(var_index) & ">=1", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & "<=1", VAR_S(var_index) & "<=2", VAR_S(var_index) & "<=3", VAR_S(var_index) & "<=4", VAR_S(var_index) & "<=5", _
                                    VAR_S(var_index) & "<6", VAR_S(var_index) & "<>6", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val = 2 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=2", VAR_S(var_index) & "<>0", VAR_S(var_index) & ">0", VAR_S(var_index) & "<>1", VAR_S(var_index) & ">1", _
                                    VAR_S(var_index) & "<>3", VAR_S(var_index) & "<3", VAR_S(var_index) & "<>4", VAR_S(var_index) & "<4", VAR_S(var_index) & "<>5", VAR_S(var_index) & "<5", _
                                    VAR_S(var_index) & ">=2", VAR_S(var_index) & ">=1", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & "<=2", VAR_S(var_index) & "<=3", VAR_S(var_index) & "<=4", VAR_S(var_index) & "<=5", VAR_S(var_index) & "<6", VAR_S(var_index) & "<>6", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val = 3 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=3", VAR_S(var_index) & "<>0", VAR_S(var_index) & ">0", VAR_S(var_index) & "<>1", VAR_S(var_index) & ">1", _
                                    VAR_S(var_index) & "<>2", VAR_S(var_index) & ">2", VAR_S(var_index) & "<>4", VAR_S(var_index) & "<4", VAR_S(var_index) & "<>5", VAR_S(var_index) & "<5", _
                                    VAR_S(var_index) & ">=3", VAR_S(var_index) & ">=2", VAR_S(var_index) & ">=1", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & "<=3", VAR_S(var_index) & "<=4", VAR_S(var_index) & "<=5", VAR_S(var_index) & "<6", VAR_S(var_index) & "<>6", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val = 4 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=4", VAR_S(var_index) & "<>0", VAR_S(var_index) & ">0", VAR_S(var_index) & "<>1", VAR_S(var_index) & ">1", _
                                    VAR_S(var_index) & "<>2", VAR_S(var_index) & ">2", VAR_S(var_index) & "<>3", VAR_S(var_index) & ">3", VAR_S(var_index) & "<>5", VAR_S(var_index) & "<5", _
                                    VAR_S(var_index) & ">=4", VAR_S(var_index) & ">=3", VAR_S(var_index) & ">=2", VAR_S(var_index) & ">=1", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & "<=4", VAR_S(var_index) & "<=5", VAR_S(var_index) & "<6", VAR_S(var_index) & "<>6", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val = 5 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=5", VAR_S(var_index) & "<>0", VAR_S(var_index) & ">0", VAR_S(var_index) & "<>1", VAR_S(var_index) & ">1", _
                                    VAR_S(var_index) & "<>2", VAR_S(var_index) & ">2", VAR_S(var_index) & "<>3", VAR_S(var_index) & ">3", VAR_S(var_index) & "<>4", VAR_S(var_index) & ">4", _
                                    VAR_S(var_index) & ">=5", VAR_S(var_index) & ">=4", VAR_S(var_index) & ">=3", VAR_S(var_index) & ">=2", VAR_S(var_index) & ">=1", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & "<=5", VAR_S(var_index) & "<6", VAR_S(var_index) & "<>6", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val = 6 Then
                            
                        Accept_Keys1 = Array(VAR_S(var_index) & "=6", VAR_S(var_index) & "<>0", VAR_S(var_index) & ">0", VAR_S(var_index) & "<>1", VAR_S(var_index) & ">1", _
                                    VAR_S(var_index) & "<>2", VAR_S(var_index) & ">2", VAR_S(var_index) & "<>3", VAR_S(var_index) & ">3", VAR_S(var_index) & "<>4", VAR_S(var_index) & ">4", _
                                    VAR_S(var_index) & ">=5", VAR_S(var_index) & ">=4", VAR_S(var_index) & ">=3", VAR_S(var_index) & ">=2", VAR_S(var_index) & ">=1", VAR_S(var_index) & ">=0", _
                                    VAR_S(var_index) & ">5", VAR_S(var_index) & "<>5", VAR_S(var_index) & "<=6")
                    
                    End If
                    
                    If var_val > 6 Then
                        'Accept_Keys1 = Array("") 'changed on 1.1.2.4
                        Accept_Keys1 = Array(VAR_S(var_index) & "=" & var_val)
                    End If
                    
                    j = 0 'init
                    For Each key In Accept_Keys1
                        t = InStr(1, strline, key)
                        If t > 0 And t < Len(strline) Then
                            j = j + 1
                        End If
                        If j > 0 Then ' accept key found on string
                            'output = strline
                            '1.0.8.7
                            '1.1.3.2 -  added AND and MODE check to avoid unmarking of already marked lines
                            If InStr(1, strline, " GO ") > 0 And InStr(1, strline, " SUB ") > 0 And (InStr(1, strline, " AND ") = 0 Or InStr(1, strline, " AND ") > InStr(1, strline, " SUB ")) Then
                                goto_line = ""
                                Call get_goto_line(strline, goto_line)
                                If goto_line <> "" Then
                                    Call Unmark_filtered_modes(goto_line, line_array)
                                    Call Load_Subs(strline, line_array) '1.1.4.0
                                End If
                            End If
                            If InStr(1, strline, " THEN ") > 0 And InStr(1, strline, " GO TO ") > 0 And InStr(1, strline, " ON STOP ") = 0 Then '1.1.4.0
                                current_line = Trim(Get_LineNum(strline))
                                Call get_goto_line(strline, goto_line)
                                If IsNumeric(goto_line) And IsNumeric(current_line) And LINE_SKIP = True Then
                                    'Mark from the mode condition line, up to the line where it would go to (mark all lines that were jumped over).
                                    Call mark_filtered_modes(current_line, line_array, goto_line)
                                    Call Mark_Jumped_Lines(goto_line, line_array)
                                End If
                            End If
                        Else
                            'output = ""
                            If InStr(1, strline, " GO ") > 0 And InStr(1, strline, " SUB ") > 0 Then
                                goto_line = ""
                                Call get_goto_line(strline, goto_line)
                                If goto_line <> "" Then
                                    Call mark_filtered_modes(goto_line, line_array)
                                End If
                            End If
                            'Exit Function 'if the variable is found on the string and the string is already nulled then no need to search for the next variable
                        End If
                        If j > 0 Then Exit For '1.1.4.0 no need to loop if accept key was already found
                    Next key
                    
                End If '3rd container
                
            Else
                'if no "MODE" found
                'output = strline
            End If '2nd container
        
        Next var_index
        
    End If '1st container

End Function


