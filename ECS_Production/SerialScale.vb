Imports System.IO
Imports System.IO.Ports
Module SerialScale
    Public WithEvents ComPort As SerialPort
    Dim respmsg As String

    Private Sub port_DataReceived(ByVal sender As System.Object, ByVal e As SerialDataReceivedEventArgs)
        'MsgBox("Received event raised")
        Try
            'If ComPort.IsOpen = False Then ComPort.Open()
            'MsgBox("Port open 1: " & ComPort.IsOpen.ToString)
            respmsg = ComPort.ReadLine
            'MsgBox("Response ReadLine 1 : " & respmsg)
            'MsgBox("Response ReadLine 2 : " & ComPort.ReadLine)
            'MsgBox("Response ReadLine 3 : " & ComPort.ReadLine)

            If Trim(respmsg) <> "" Then
                DoDisplay(sender, e)
            Else
                If ComPort.IsOpen = True Then ComPort.Close()
            End If

        Catch ex As Exception
            ComPort.Close()
            'MsgBox("Exception at DataReceived event: " & ex.Message)
        End Try
    End Sub

    Private Sub DisplayData()
        'DGPacking.Invoke(New EventHandler(AddressOf DoDisplay))
    End Sub

    Dim cweight As Double = 0.0
    Dim targetFile As String = ""

    Private Sub DoDisplay(ByVal sender As Object, ByVal e As EventArgs)
        Try
            respmsg = RemoveChars(respmsg)
            'MsgBox("Dodisplay event 1 data is : " & respmsg)
        Catch ex As Exception
            Dim sErrorMsg As String = ""
            sErrorMsg = sErrorMsg & "<WeightResponse>" & vbCrLf
            sErrorMsg = sErrorMsg & "<Error>error at reading weight"
            sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
            sErrorMsg = sErrorMsg & "</WeightResponse>"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & targetFile, True)
            outputFile.Write(sErrorMsg)
            outputFile.close()
        End Try

        Dim weight As Double
        Dim Length As Double
        Dim Girth As Double
        Dim Height As Double

        Try
            weight = CDbl(respmsg.Substring(0, 6))
            Length = CDbl(respmsg.Substring(6, 7))
            Girth = CDbl(respmsg.Substring(13, 6))
            Height = CDbl(respmsg.Substring(19, respmsg.Length - 19))

            Dim sReplyXML As String = ""
            sReplyXML = sReplyXML & "<WeightResponse>" & vbCrLf
            sReplyXML = sReplyXML & "<Weight>"
            sReplyXML = sReplyXML & FormatNumber(weight, 2)
            sReplyXML = sReplyXML & "</Weight>" & vbCrLf
            sReplyXML = sReplyXML & "<Length>"
            sReplyXML = sReplyXML & FormatNumber(Length, 2)
            sReplyXML = sReplyXML & "</Length>" & vbCrLf
            sReplyXML = sReplyXML & "<Girth>"
            sReplyXML = sReplyXML & FormatNumber(Girth, 2)
            sReplyXML = sReplyXML & "</Girth>" & vbCrLf
            sReplyXML = sReplyXML & "<Height>"
            sReplyXML = sReplyXML & FormatNumber(Height, 2)
            sReplyXML = sReplyXML & "</Height>" & vbCrLf
            sReplyXML = sReplyXML & "</WeightResponse>"

            'MsgBox("Dodisplay event 2 xml is : " & sReplyXML)


            Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & targetFile, FileMode.Create, FileAccess.Write)
            Dim s As New StreamWriter(fs)
            s.WriteLine(sReplyXML)
            s.Close()

        Catch ex As Exception
            Dim sErrorMsg As String = ""
            sErrorMsg = sErrorMsg & "<WeightResponse>" & vbCrLf
            sErrorMsg = sErrorMsg & "<Error>Error at converting weight and Actual data received from port is : " & respmsg
            sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
            sErrorMsg = sErrorMsg & "</WeightResponse>"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & targetFile, True)
            outputFile.Write(sErrorMsg)
            outputFile.close()
        End Try

        'MsgBox("Port open 2: " & ComPort.IsOpen.ToString)

        Try
            If ComPort.IsOpen = True Then
                ComPort.Close()
            End If
        Catch ex As Exception
            'MsgBox("Error at closing port in DoDisplay event" & ex.Message)
        End Try
    End Sub

    Function RemoveChars(ByVal Str2clean As String) As String
        Dim A As Long, B As Long, C As String, D As String
        B = Len(Str2clean)
        D = ""
        For A = 1 To B
            C = Mid(Str2clean, A, 1)
            If Char.IsDigit(C) = True Or C = "." Then
                D = D & C
            End If
        Next
        RemoveChars = D
    End Function

    Public Function ScalingWeightXMLWithDimensions(ByVal sXML As String, ByVal tar As String)
        Try
            Dim MyXML As New System.Xml.XmlDocument
            MyXML.LoadXml(sXML)

            targetFile = tar
            Try
                ComPort = New SerialPort
                'first check if the port is already open
                'if its open then close it
                'If ComPort.IsOpen = True Then
                '    ComPort.Close()
                'End If

                'set the properties of our SerialPort Object
                ComPort.BaudRate = Integer.Parse(MyXML.SelectSingleNode("/WeightRequest/BaudRate").InnerText)
                'BaudRate
                ComPort.DataBits = Integer.Parse(MyXML.SelectSingleNode("/WeightRequest/DataBits").InnerText)
                'DataBits
                ComPort.StopBits = DirectCast([Enum].Parse(GetType(StopBits), MyXML.SelectSingleNode("/WeightRequest/StopBits").InnerText), StopBits)
                'StopBits
                ComPort.Parity = DirectCast([Enum].Parse(GetType(Parity), MyXML.SelectSingleNode("/WeightRequest/Parity").InnerText), Parity)
                'Parity
                ComPort.PortName = MyXML.SelectSingleNode("/WeightRequest/ComPort").InnerText
                'PortName
                'now open the port

                If ComPort.IsOpen = False Then ComPort.Open()

                respmsg = ""
                'attaching the event
                AddHandler ComPort.DataReceived, AddressOf port_DataReceived

                'MsgBox("Writing data to port")
                ComPort.Write("R" & Environment.NewLine)

                System.Threading.Thread.Sleep(1000)

                'If ComPort.IsOpen = True Then ComPort.Close()
            Catch ex As Exception
                Dim sErrorMsg As String = ""
                sErrorMsg = sErrorMsg & "<WeightResponse>" & vbCrLf
                sErrorMsg = sErrorMsg & "<Error>" & ex.Message & "</Error>" & vbCrLf
                sErrorMsg = sErrorMsg & "</WeightResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & targetFile, True)
                outputFile.Write(sErrorMsg)
                outputFile.close()
            End Try

        Catch ex As Exception
            Dim sErrorMsg As String = ""
            sErrorMsg = sErrorMsg & "<WeightResponse>" & vbCrLf
            sErrorMsg = sErrorMsg & "<Error>" & ex.Message & "</Error>" & vbCrLf
            sErrorMsg = sErrorMsg & "</WeightResponse>"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & targetFile, True)
            outputFile.Write(sErrorMsg)
            outputFile.close()
        End Try
        Return ""
    End Function
End Module
