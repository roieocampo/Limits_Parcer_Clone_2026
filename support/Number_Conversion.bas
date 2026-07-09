Attribute VB_Name = "Number_Conversion"
Option Explicit

' from https://www.excelforum.com/excel-programming-vba-macros/676570-convert-floating-point-number-to-hex-representation.html
'   shg 2008-0919
'       2009-0517 minor internal changes
'       2010-0306 added DblMan & DblExp functions
'       2010-0331 added DbltoBin & Byte2Bin functions
'       2010-0814 added IntStr2Bin function

'   Routine             Input                   Output             UDF/VBA
'   --------    -------------------- ---------------------------- -------
'   Byte2Sng    ab(0 To 3)           Single                       VBA
'   Sng2Byte    Single               4-byte array Variant         Both
'   Sng2Hex     Single               Hex String                   Both
'   Hex2Sng     Hex string           Single                       Both
'   Var2Sng     4-byte array Variant Single                       Both

'   Routine            Input                   Output             UDF/VBA
'   --------    -------------------- ---------------------------- -------
'   Byte2Dbl    ab(0 To 7)           Double                       VBA
'   Dbl2Byte    Double               8-byte array Variant         Both
'   Dbl2Hex     Double               Hex string                   Both
'   Dbl2Bin     Double               Signed binary decimal string Both
'   Hex2Dbl     Hex string           Double                       Both
'   Var2Dbl     8-byte array Variant Double                       Both
'   DblMan      Double               Double (mantissa of input)   Both
'   DblExp      Double               Long (exponent of input)     Both
'   IntStr2Bin  Decimal string       64-bit binary string         Both

'   Routine            Input                   Output             UDF/VBA
'   --------    -------------------- ---------------------------- -------
'   Flt2Byte    Single or Double     4- or 8-byte array Variant   VBA
'   Byte2Hex    Byte array           Hex string                   VBA
'   Byte2Bin    Byte array           Binary string                VBA

'===============================================================================
' User-defined data types
' (Necessary because that's the only way LSET works)
'===============================================================================
Type uab4: ab(0 To 3) As Byte: End Type
Type uab8: ab(0 To 7) As Byte: End Type

Type uFlt: f        As Single: End Type
Type uDbl: d        As Double: End Type
Type uCur: C        As Currency: End Type

'===============================================================================
' Functions for Singles (church dances)
'===============================================================================
Function Byte2Sng(ab() As Byte) As Single
    ' Returns the conversion of
    ' the Big-Endian, 0-based, 4-byte array ab to a Single

    ' SNaN will cause overflow (as it should)

    ' VBA function only

    Dim ub          As uab4
    Dim uf          As uFlt

    ' put the bytes in Little-Endian order
    ub.ab(3) = ab(0)
    ub.ab(2) = ab(1)
    ub.ab(1) = ab(2)
    ub.ab(0) = ab(3)

    ' copy the bytes into the float
    LSet uf = ub
    Byte2Sng = uf.f
End Function

Function Sng2Byte(f As Single) As Variant
    ' Returns the conversion of Single f to
    ' a Big-Endian, 0-based, 4-byte array in the variant

    ' UDF or VBA

    Dim ab(0 To 3)  As Byte
    Dim ub          As uab4
    Dim uf          As uFlt
    Dim i           As Long

    uf.f = f

    ' copy the single into the byte array
    LSet ub = uf

    ' put the bytes in Big-Endian order
    For i = 0 To 3
        ab(i) = ub.ab(3 - i)
    Next i

    Sng2Byte = ab
End Function

Function Var2Sng(v As Variant) As Single
    ' Returns the conversion of
    ' the Big-Endian, 1-based, 4-byte array in v to a Single

    ' UDF or VBA

    Dim ub          As uab4
    Dim uf          As uFlt
    Dim i           As Long

    ' put the bytes in Little-Endian order
    For i = 0 To 3
        ub.ab(i) = v(4 - i)
    Next i

    ' copy the bytes into the float
    LSet uf = ub
    Var2Sng = CSng(uf.f)
End Function

Function Sng2Hex(ByVal f As Single, Optional sSep As String = "") As String
    ' Returns the conversion of float f to a hex string

    ' UDF or VBA

    Const sPad      As String = "0"
    Dim uf          As uFlt
    Dim ub          As uab4
    Dim i           As Long

    uf.f = f
    LSet ub = uf

    For i = 0 To 3
        Sng2Hex = Right(sPad & Hex(ub.ab(i)), 2) & sSep & Sng2Hex
    Next i

    Sng2Hex = Left(Sng2Hex, Len(Sng2Hex) - Len(sSep))
End Function

Function Hex2Sng(ByVal s As String) As Single
    ' Converts hex string s to a Single

    ' UDF or VBA

    Const sPad      As String = "00000000"
    Dim i           As Long
    Dim ub          As uab4
    Dim ab(0 To 3)  As Byte

    s = Replace(s, " ", "")
    If Len(s) > 8 Then Exit Function
    If Len(s) < 8 Then s = Right(sPad & s, 8)

    For i = 0 To 3
        ab(i) = CByte("&H" & Mid(s, 2 * i + 1, 2))
    Next i

    Hex2Sng = Byte2Sng(ab)
End Function

'===============================================================================
' Functions for Doubles (swap meets)
'===============================================================================
Function Byte2Dbl(ab() As Byte) As Double
    ' Returns the conversion of
    ' the Big-Endian, 0-based, 8-byte array ab to a Double

    ' VBA function only

    Dim ub          As uab8
    Dim ud          As uDbl
    Dim i           As Long

    ' put the bytes in Little-Endian order
    For i = 0 To 7
        ub.ab(7 - i) = ab(i)
    Next i

    ' copy the bytes into the double
    LSet ud = ub
    Byte2Dbl = ud.d
End Function

Function Var2Dbl(v As Variant) As Double
    ' Returns the conversion of
    ' the Big-Endian, 1-based, 8-byte array in v to a Double

    ' UDF or VBA

    Dim ub          As uab8
    Dim ud          As uDbl
    Dim i           As Long

    ' put the bytes in Little-Endian order
    For i = 1 To 8
        ub.ab(8 - i) = v(i)
    Next i

    ' copy the bytes into the double
    LSet ud = ub
    Var2Dbl = ud.d
End Function

Function Dbl2Byte(d As Double) As Variant
    ' Returns the conversion of Double d to
    ' a Big-Endian, 0-based, 8-byte array in the variant

    ' UDF or VBA

    Dim ab(0 To 7)  As Byte
    Dim ub          As uab8
    Dim ud          As uDbl
    Dim i           As Long

    ud.d = d
    LSet ub = ud

    ' output the bytes in Big-Endian order
    For i = 0 To 7
        ab(i) = ub.ab(7 - i)
    Next i
    Dbl2Byte = ab
End Function

Function Dbl2Bin(d As Double) As String
    ' Converts a normalized Double (which is all that Excel uses)
    ' to a binary decimal string

    ' VBA or UDF

    ' shg 2007
    Dim ab()        As Byte
    Dim sSgn        As String   ' sign
    Dim sMan        As String   ' mantissa
    Dim iExp        As Long     ' exponent

    If d = 0 Then
        Dbl2Bin = "0"
        Exit Function
    End If

    If d < 0 Then sSgn = "-"    ' get the sign

    ' convert to byte array, get the exponent
    ab = Dbl2Byte(d)
    iExp = 16 * (ab(0) And &H7F) + ab(1) \ 16 - 1023

    ' add implicit 1 (assumes normalized), strip sign and exponent
    sMan = IIf(d = 0, "0", "1") & Mid(Byte2Bin(ab, " ", "1"), 13)

    If iExp > 52 Then
        Dbl2Bin = sMan & Space(iExp - 52) & "."
    ElseIf iExp >= 0 Then
        Dbl2Bin = Left(sMan, iExp + 1) & "." & Right(sMan, 52 - iExp)
    Else
        Dbl2Bin = "0." & Space(-iExp - 1) & sMan
    End If

    Dbl2Bin = sSgn & Replace(Trim(Dbl2Bin), " ", "0")
    If Right(Dbl2Bin, 1) = "." Then Dbl2Bin = Left(Dbl2Bin, Len(Dbl2Bin) - 1)
End Function

Function Dbl2Hex(d As Double, Optional sSep As String = "") As String
    ' Returns the conversion of Double d to a hex string

    ' UDF or VBA

    Const sPad      As String = "0"
    Dim ud          As uDbl
    Dim ub          As uab8
    Dim i           As Long

    ud.d = d
    LSet ub = ud

    For i = 0 To 7
        Dbl2Hex = Right(sPad & Hex(ub.ab(i)), 2) & sSep & Dbl2Hex
    Next i

    Dbl2Hex = Left(Dbl2Hex, Len(Dbl2Hex) - Len(sSep))
End Function

Function DblMan(d As Double) As Double
    ' Return the mantissa of d (assumes d is normalized,
    ' because Excel doesn't use denormalized numbers)

    ' Sets the exponent to &H3FF = 1023
    Dim ab()        As Byte

    ab = Dbl2Byte(d)
    ab(0) = (ab(0) And &H80) Or &H3F
    ab(1) = ab(1) Or &HF0
    DblMan = Byte2Dbl(ab)
End Function

Function DblExp(d As Double) As Long
    ' Return the base 2 exponent of d

    Dim ab()        As Byte

    ab = Dbl2Byte(d)
    DblExp = 16 * (ab(0) And &H7F) + ab(1) \ 16 - 1023
End Function

Function Byte2Hex(ab() As Byte, Optional sSep As String = "") As String
    ' Converts ab to a hex string
    ' VBA only

    Dim i           As Long

    For i = LBound(ab) To UBound(ab)
        Byte2Hex = Byte2Hex & Hex(ab(i)) & sSep
    Next i
    Byte2Hex = Left(Byte2Hex, Len(Byte2Hex) - Len(sSep))
End Function

Function Hex2Dbl(ByVal sInp As String) As Double
    ' Converts hex string sInp to a Double
    ' UDF or VBA

    Const sPad      As String = "0000000000000000"
    Dim i           As Long
    Dim ub          As uab8
    Dim ab(0 To 7)  As Byte

    sInp = Replace(sInp, " ", "")
    If Len(sInp) > 16 Then Exit Function
    If Len(sInp) < 16 Then sInp = Right(sPad & sInp, 16)

    For i = 0 To 7
        ab(i) = CByte("&H" & Mid(sInp, 2 * i + 1, 2))
    Next i

    Hex2Dbl = Byte2Dbl(ab)
End Function

'===============================================================================
' Functions for Either (metrosexuals)
'===============================================================================
Function Flt2Byte(flt As Variant) As Variant
    ' Returns the conversion of flt to
    ' a Big-Endian, 0-based, 4- or 8-byte array Variant

    ' VBA function only

    Dim ab8(0 To 7) As Byte
    Dim ub8         As uab8
    Dim ud          As uDbl

    Dim ab4(0 To 3) As Byte
    Dim ub4         As uab4
    Dim uf          As uFlt

    Dim i           As Long

    Select Case VarType(flt)
        Case vbSingle
            uf.f = flt

            ' copy the single into the byte array
            LSet ub4 = uf

            ' put the bytes in Big-Endian order
            For i = 0 To 3
                ab4(i) = ub4.ab(3 - i)
            Next i
            Flt2Byte = ab4

        Case vbDouble
            ud.d = flt

            ' copy the single into the byte array
            LSet ub8 = ud

            ' put the bytes in Big-Endian order
            For i = 0 To 7
                ab8(i) = ub8.ab(7 - i)
            Next i
            Flt2Byte = ab8
        Case Else
            Flt2Byte = CVErr(xlErrValue)
    End Select
End Function

Function Byte2Bin(ab() As Byte, _
                  Optional s0 As String = "0", _
                  Optional s1 As String = "1", _
                  Optional sSep As String = "") As String
    ' shg 2007
    Dim i           As Long
    Dim j           As Long
    Dim k           As Long

    For i = LBound(ab) To UBound(ab)
        k = 256
        For j = 7 To 0 Step -1
            k = k \ 2
            Byte2Bin = Byte2Bin & IIf(k And ab(i), s1, s0)
        Next j
        Byte2Bin = Byte2Bin & sSep
    Next i

    Byte2Bin = Left(Byte2Bin, Len(Byte2Bin) - Len(sSep))
End Function

Function IntStr2Bin(ByVal sInp As String) As Variant
    ' shg 2010
    
    ' Converts a integer decimal string in the range -9,223,372,036,854,775,808 to
    ' +9,223,372,036,854,775,807 to a binary string.

    ' Values outside that range return #VALUE!

    ' Input strings with decimals return #VALUE!

    ' Commas and leading + sign are ignored.
    
    Dim uc          As uCur
    Dim ub          As uab8
    Dim ab(0 To 7)  As Byte
    Dim i           As Long
    Dim sSgn        As String

    If Not IsNumeric(sInp) Or InStr(sInp, ".") Then
        IntStr2Bin = CVErr(xlErrValue)
        Exit Function   ' ----------------------------------------------------->
    ElseIf (Left(sInp, 1) = "-") Then
        sSgn = "-"
        sInp = Mid(sInp, 2)
    ElseIf Left(sInp, 1) = "+" Then
        sInp = Mid(sInp, 2)
    End If

    sInp = sSgn & "0000" & Replace(sInp, ",", "")
    sInp = Left(sInp, Len(sInp) - 4) & "." & Right(sInp, 4)

    On Error Resume Next
    uc.C = CCur(sInp)
    If Err Then
        IntStr2Bin = CVErr(xlErrValue)
    Else
        On Error GoTo 0
        LSet ub = uc
        For i = 0 To 7
            ab(i) = ub.ab(7 - i)
        Next i

        IntStr2Bin = Byte2Bin(ab)
    End If
End Function


