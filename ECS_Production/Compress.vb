Imports Microsoft.VisualBasic

Public Class Compress
    Private Function GetChar(ByVal intNumber As Int16) As String
        Dim rtn As String = ""
        Select Case intNumber
            Case Is = 0
                rtn = "0"
            Case Is = 1
                rtn = "1"
            Case Is = 2
                rtn = "2"
            Case Is = 3
                rtn = "3"
            Case Is = 4
                rtn = "4"
            Case Is = 5
                rtn = "5"
            Case Is = 6
                rtn = "6"
            Case Is = 7
                rtn = "7"
            Case Is = 8
                rtn = "8"
            Case Is = 9
                rtn = "9"
            Case Is = 10
                rtn = "A"
            Case Is = 11
                rtn = "B"
            Case Is = 12
                rtn = "C"
            Case Is = 13
                rtn = "D"
            Case Is = 14
                rtn = "E"
            Case Is = 15
                rtn = "F"
            Case Is = 16
                rtn = "G"
            Case Is = 17
                rtn = "H"
            Case Is = 18
                rtn = "J"
            Case Is = 19
                rtn = "K"
            Case Is = 20
                rtn = "L"
            Case Is = 21
                rtn = "M"
            Case Is = 22
                rtn = "N"
            Case Is = 23
                rtn = "P"
            Case Is = 24
                rtn = "Q"
            Case Is = 25
                rtn = "R"
            Case Is = 26
                rtn = "S"
            Case Is = 27
                rtn = "T"
            Case Is = 28
                rtn = "U"
            Case Is = 29
                rtn = "V"
            Case Is = 30
                rtn = "W"
            Case Is = 31
                rtn = "X"
            Case Is = 32
                rtn = "Y"
            Case Is = 33
                rtn = "Z"
        End Select
        Return rtn
    End Function
    Public Function CompressNum(ByVal dblNumber As Long, ByVal digits As Int16) As String
        Dim dblRemainder As Int32
        Dim tempstr As String = ""
        Dim tfinalstr As String = ""
        dblRemainder = dblNumber Mod (34 ^ digits)
        Do Until digits = 0
            digits = digits - 1
            tempstr = GetChar(dblRemainder \ (34 ^ digits))
            dblRemainder = dblRemainder Mod (34 ^ digits)
            tfinalstr = tfinalstr & tempstr
        Loop
        CompressNum = tfinalstr
    End Function



    '-----------------------------------------------------------------------------------
    Public Function GeneratePIN(ByVal CompanyID As String, ByVal Product_code As String, ByVal Manifest_Num As Long) As String
        Dim PkgNo As String = Nothing
        'Dim x As Int16
        'Dim y As Int16
        PkgNo = Product_code & CompressNum(Val(CompanyID), 4) & CopressDateTime() & CompressNum(Manifest_Num, 1) & CompressYear() ' PCodeLet '& TT_Compress(CStr(strPCodeNum & strWgt), 4) ' & UCase(Mid(Service_Code, 1, 1))
        Return PkgNo
    End Function


    ' <summary>
    ' Compress seconds since midnight,date,month and year
    ' </summary>
    ' <returns></returns>
    ' Compressed number base 34 logic
    ' <remarks></remarks>
    Public Function CopressDateTime() As String
        Dim CompTime As Long, tcks As Long
        Dim Mn As Integer, Dt As String
        'Yr = Val(Right(Yr, 1)) + 10
        Mn = DateTime.Today.Month
        Dt = DateTime.Today.Day.ToString.PadLeft(2, "0")
        tcks = Timer() * 10 'Get seconds since 12:00 midnight multiply by 10
        CompTime = Val(CStr(Mn) & Dt & CStr(tcks))
        Return CompressNum(CompTime, 6)
    End Function
    Public Function CompressYear() As String
        Return CompressNum(Val(Right(DateTime.Today.Year, 1)) + 10, 1)
    End Function


End Class
