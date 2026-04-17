Imports UsbLibrary
Imports System.Windows.Forms
Imports System.io




Public Class USBSCALE


    Public filepath As String = Nothing
    Dim WithEvents usb As UsbHidPort
    Dim vendorid As String
    Sub New(ByVal VID As String, ByVal PID As String, ByVal tar As String)
        filepath = tar
        usb = New UsbHidPort
        vendorid = VID
        AddHandler usb.OnDeviceArrived, AddressOf usb_OnDeviceArrived
        AddHandler usb.OnDeviceRemoved, AddressOf usb_OnDeviceRemoved
        AddHandler usb.OnSpecifiedDeviceArrived, AddressOf usb_OnSpecifiedDeviceArrived
        AddHandler usb.OnSpecifiedDeviceRemoved, AddressOf usb_OnSpecifiedDeviceRemoved
        AddHandler usb.OnDataRecieved, AddressOf usb_OnDataRecieved
        AddHandler usb.OnDataSend, AddressOf usb_OnDataSend

        usb.VendorId = Int32.Parse(VID, System.Globalization.NumberStyles.HexNumber)
        usb.ProductId = Int32.Parse(PID, System.Globalization.NumberStyles.HexNumber)
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "   ASSIGNED VID AND PID TO USB PORT")
            objWriter.Close()
        Catch ex As Exception

        End Try
        usb.CheckDevicePresent()

        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  SEND Weight ECHO Request ")
            objWriter.Close()
        Catch ex As Exception

        End Try
    End Sub

    'Protected Overloads Overrides Sub OnHandleCreated(ByVal e As EventArgs)
    '    Me.OnHandleCreated(e)
    '    usb.RegisterHandle(Handle)
    'End Sub

    'Protected Overloads Overrides Sub WndProc(ByRef m As Message)
    '    usb.ParseMessages(m)
    '    Me.WndProc(m)
    '    ' pass message on to base form
    'End Sub

    Private Sub usb_OnDeviceArrived(ByVal sender As Object, ByVal e As EventArgs)
        ' Console.Out.WriteLine("Found a Device")
    End Sub

    Private Sub usb_OnDeviceRemoved(ByVal sender As Object, ByVal e As EventArgs)

    End Sub

    Private Sub usb_OnSpecifiedDeviceArrived(ByVal sender As Object, ByVal e As EventArgs)

    End Sub

    Private Sub usb_OnSpecifiedDeviceRemoved(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " REMOVED")
            objWriter.Close()
        Catch ex1 As Exception

        End Try
    End Sub

    Private Sub usb_OnDataRecieved(ByVal sender As Object, ByVal args As DataRecievedEventArgs)
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  DATA RECEIVED EVENT STARTED ")
            objWriter.Close()
        Catch ex As Exception

        End Try
        Dim rec_data As String = ""
        Dim whtbyte, whtbyte1 As Double


        Dim scaleunits As String = ""
        Try
            Using sr As New StreamReader(lookupfolder & "Shipping\ecs\scale.txt")
                sr.ReadLine()
                sr.ReadLine()
                sr.ReadLine()
                scaleunits = sr.ReadLine
            End Using
        Catch ex As Exception

        End Try

        'For Each myData As Byte In args.data
        '    If myData.ToString().Length = 1 Then
        '        rec_data += "00"

        '    End If

        '    If myData.ToString().Length = 2 Then
        '        rec_data += "0"
        '    End If

        '    rec_data += myData.ToString() & " "
        '    Dim by As Integer = Convert.ToInt16(myData)
        '    whtbyte = whtbyte + by
        'Next

        'For Each myData As Byte In args.data
        'If args.data.Length = 5 Then
        whtbyte = args.data(4)
        'End If
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Byte1 " & whtbyte)
            objWriter.Close()
        Catch ex As Exception

        End Try

        'If args.data.Length = 6 Then
        whtbyte1 = args.data(5)
        'End If
        'Next

        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Byte2 " & whtbyte1)
            objWriter.Close()
        Catch ex As Exception

        End Try
        Dim weight As String = Nothing
        Try
            If Me.vendorid = "0922" Then
                Try
                    If whtbyte1 = "0" Then


                        weight = (whtbyte / 10)
                        'weight = weight * 0.0625


                    Else
                        weight = (whtbyte + (whtbyte1 * 256))
                        'weight = FormatNumber(weight * 0.00220462262, 2)
                        weight = (weight / 10) * 0.0625
                    End If
                    weight = FormatNumber(weight, 2).ToString
                Catch ex As Exception
                    weight = (whtbyte + (whtbyte1 * 256))
                    weight = FormatNumber(weight * 0.00220462262, 2)
                End Try

            Else
                weight = (whtbyte + (whtbyte1 * 256)) * 0.01
                If Me.vendorid = "1C19" Then
                    weight = weight * 10
                End If
                ' weight = whtbyte1 / 10
            End If




            Try
                If scaleunits.ToUpper.Contains("OZ") Then
                    Try
                        If whtbyte1 = "0" Then


                            weight = (whtbyte / 10)
                            weight = weight * 0.0625


                        Else
                            weight = (whtbyte + (whtbyte1 * 256))
                            'weight = FormatNumber(weight * 0.00220462262, 2)
                            weight = (weight / 10) * 0.0625
                        End If
                        weight = FormatNumber(weight, 2).ToString
                    Catch ex As Exception
                        weight = (whtbyte + (whtbyte1 * 256))
                        weight = FormatNumber(weight * 0.00220462262, 2)
                    End Try
                End If
            Catch ex As Exception

            End Try


            Try
                If filepath = "" Then
                    MsgBox("Weight is: " & weight)
                End If


            Catch ex As Exception

            End Try
            Try
                If File.Exists(lookupfolder & "shipping\ecs\Decimal.txt") Then
                    Dim inde As Integer = 0
                    Dim MulOrSub As String = "SUB"
                    Using str As New StreamReader(lookupfolder & "shipping\ecs\Decimal.txt", True)
                        inde = str.ReadLine()
                        MulOrSub = str.ReadLine()
                        If MulOrSub = "SUB" Then
                            weight = inde \ weight
                        End If
                        If MulOrSub = "MUL" Then
                            weight = inde * weight
                        End If
                    End Using
                End If

            Catch ex As Exception

            End Try

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Totsal Weight " & weight)
                objWriter.Close()
            Catch ex As Exception

            End Try
            'weight = Convert.ToString((whtbyte - 16) / 100)
        Catch ex As Exception
        End Try

        Try
            If weight Is Nothing Then
                Dim sErrorMsg As String = ""
                sErrorMsg = sErrorMsg & "<WeightResponse>" & vbCrLf
                sErrorMsg = sErrorMsg & "<Error>"
                sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                sErrorMsg = sErrorMsg & "</WeightResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & filepath, True)
                outputFile.Write(sErrorMsg)
                outputFile.close()
            Else
                'weight = weight * 10
                Dim sReplyXML As String = ""
                sReplyXML = sReplyXML & "<WeightResponse>" & vbCrLf
                sReplyXML = sReplyXML & "<Weight>"
                sReplyXML = sReplyXML & FormatNumber(weight, 2)
                sReplyXML = sReplyXML & "</Weight>" & vbCrLf
                sReplyXML = sReplyXML & "</WeightResponse>"

                Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & filepath, FileMode.Create, FileAccess.Write)
                Dim s As New StreamWriter(fs)
                s.WriteLine(sReplyXML)
                s.Close()
            End If
        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Response Prepare EXCEPTION  " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception

            End Try
        End Try

        'System.Windows.Forms.MessageBox.Show(Convert.ToString((whtbyte - 16) / 100))

    End Sub

    Private Sub usb_OnDataSend(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  DATA SEND TO USB")
            objWriter.Close()
        Catch ex1 As Exception

        End Try
    End Sub

End Class

