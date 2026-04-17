Public Class Scaling
    Public strScaleType As String = ""


    Public Function SaveConfig1()
        Try

            Try
                If System.IO.File.Exists(lookupfolder & "Shipping\ecs\scale.txt") Then
                    System.IO.File.Delete(lookupfolder & "Shipping\ecs\scale.txt")
                End If
            Catch ex As Exception
            End Try

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\scale.txt", True)
                If cmbScale.Text = "USB" Then
                    If txtVid.Text = "" Then
                        MsgBox("Enter Vendor Id")
                         Return ""

                    End If
                    If txtPid.Text = "" Then
                        MsgBox("Enter Product Id")
                         Return ""

                    End If
                    objWriter.WriteLine(Me.cmbScale.Text)
                    objWriter.WriteLine(Me.txtVid.Text)
                    objWriter.WriteLine(Me.txtPid.Text)
                    Try
                        objWriter.WriteLine(Me.CMBUnits.Text)
                    Catch ex As Exception
                    End Try
                    objWriter.Close()
                    objWriter.Dispose()
                    ' Me.Close()
                ElseIf cmbScale.Text = "Serial" Then
                    If cmbPort.SelectedIndex = 0 Then
                        MsgBox("Select COM Port")
                         Return ""
                    End If
                    If cmbBaudRate.SelectedIndex = 0 Then
                        MsgBox("Select Baud Rate")
                         Return ""
                    End If

                    Try
                        objWriter.WriteLine("COM")
                        'objWriter.WriteLine(Me.cmbScale.Text)
                        objWriter.WriteLine(Me.cmbPort.Text)
                        objWriter.WriteLine(Me.cmbBaudRate.Text)
                        objWriter.WriteLine(Me.cmbParityBits.Text)
                        objWriter.WriteLine(Me.cmbDataBits.Text)

                        objWriter.WriteLine(Me.cmbStopBits.Text)
                        objWriter.WriteLine(Me.txtKey.Text)
                        objWriter.Close()
                        objWriter.Dispose()
                    Catch ex As Exception
                    End Try

                    '  Me.Close()


                ElseIf cmbScale.Text = "Serial-NCI" Then
                    If cmbPort.SelectedIndex = 0 Then
                        MsgBox("Select COM Port")
                         Return ""
                    End If
                    If cmbBaudRate.SelectedIndex = 0 Then
                        MsgBox("Select Baud Rate")
                         Return ""
                    End If

                    Try
                        objWriter.WriteLine("COM-NCI")
                        'objWriter.WriteLine(Me.cmbScale.Text)
                        objWriter.WriteLine(Me.cmbPort.Text)
                        objWriter.WriteLine(Me.cmbBaudRate.Text)
                        objWriter.WriteLine(Me.cmbParityBits.Text)
                        objWriter.WriteLine(Me.cmbDataBits.Text)

                        objWriter.WriteLine(Me.cmbStopBits.Text)
                        objWriter.WriteLine(Me.txtKey.Text)
                        objWriter.Close()
                        objWriter.Dispose()
                    Catch ex As Exception
                    End Try

                    ' Me.Close()

                Else
                    objWriter.Close()
                    objWriter.Dispose()
                    MsgBox("Select Scaling Type")
                     Return ""
                End If

            Catch ex As Exception
            End Try
        Catch ex As Exception

        End Try
        Return ""
    End Function

    Private Sub btnSave_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnSave.Click
        Try

            Dim sfolder As String = lookupfolder
            Try
                If orglookup.StartsWith("%") Then
                    sfolder = "c:\"
                End If
            Catch ex As Exception

            End Try

            Try
                If System.IO.File.Exists(sfolder & "Shipping\ecs\scale.txt") Then
                    System.IO.File.Delete(sfolder & "Shipping\ecs\scale.txt")
                End If
            Catch ex As Exception
            End Try

            Try
                Dim objWriter As New System.IO.StreamWriter(sfolder & "Shipping\ecs\scale.txt", True)
                If cmbScale.Text = "USB" Then
                    If txtVid.Text = "" Then
                        MsgBox("Enter Vendor Id")
                        Exit Sub

                    End If
                    If txtPid.Text = "" Then
                        MsgBox("Enter Product Id")
                        Exit Sub

                    End If
                    objWriter.WriteLine(Me.cmbScale.Text)
                    objWriter.WriteLine(Me.txtVid.Text)
                    objWriter.WriteLine(Me.txtPid.Text)
                    Try
                        objWriter.WriteLine(Me.CMBUnits.Text)
                    Catch ex As Exception
                    End Try
                    objWriter.Close()
                    objWriter.Dispose()
                    Me.Close()
                ElseIf cmbScale.Text = "Serial" Then
                    If cmbPort.SelectedIndex = 0 Then
                        MsgBox("Select COM Port")
                        Exit Sub
                    End If
                    If cmbBaudRate.SelectedIndex = 0 Then
                        MsgBox("Select Baud Rate")
                        Exit Sub
                    End If

                    Try
                        objWriter.WriteLine("COM")
                        'objWriter.WriteLine(Me.cmbScale.Text)
                        objWriter.WriteLine(Me.cmbPort.Text)
                        objWriter.WriteLine(Me.cmbBaudRate.Text)
                        objWriter.WriteLine(Me.cmbParityBits.Text)
                        objWriter.WriteLine(Me.cmbDataBits.Text)

                        objWriter.WriteLine(Me.cmbStopBits.Text)
                        objWriter.WriteLine(Me.txtKey.Text)
                        objWriter.Close()
                        objWriter.Dispose()
                    Catch ex As Exception
                    End Try

                    Me.Close()


                ElseIf cmbScale.Text = "Serial-NCI" Then
                    If cmbPort.SelectedIndex = 0 Then
                        MsgBox("Select COM Port")
                        Exit Sub
                    End If
                    If cmbBaudRate.SelectedIndex = 0 Then
                        MsgBox("Select Baud Rate")
                        Exit Sub
                    End If

                    Try
                        objWriter.WriteLine("COM-NCI")
                        'objWriter.WriteLine(Me.cmbScale.Text)
                        objWriter.WriteLine(Me.cmbPort.Text)
                        objWriter.WriteLine(Me.cmbBaudRate.Text)
                        objWriter.WriteLine(Me.cmbParityBits.Text)
                        objWriter.WriteLine(Me.cmbDataBits.Text)

                        objWriter.WriteLine(Me.cmbStopBits.Text)
                        objWriter.WriteLine(Me.txtKey.Text)
                        objWriter.Close()
                        objWriter.Dispose()
                    Catch ex As Exception
                    End Try

                    Me.Close()

                ElseIf cmbScale.Text = "Serial-Cubic" Then
                    If cmbPort.SelectedIndex = 0 Then
                        MsgBox("Select COM Port")
                        Exit Sub
                    End If
                    If cmbBaudRate.SelectedIndex = 0 Then
                        MsgBox("Select Baud Rate")
                        Exit Sub
                    End If

                    Try
                        objWriter.WriteLine("COM-CUBIC")
                        'objWriter.WriteLine(Me.cmbScale.Text)
                        objWriter.WriteLine(Me.cmbPort.Text)
                        objWriter.WriteLine(Me.cmbBaudRate.Text)
                        objWriter.WriteLine(Me.cmbParityBits.Text)
                        objWriter.WriteLine(Me.cmbDataBits.Text)

                        objWriter.WriteLine(Me.cmbStopBits.Text)
                        objWriter.WriteLine(Me.txtKey.Text)
                        objWriter.Close()
                        objWriter.Dispose()
                    Catch ex As Exception
                    End Try

                    Me.Close()


                Else
                    objWriter.Close()
                    objWriter.Dispose()
                    MsgBox("Select Scaling Type")
                    Exit Sub
                End If

            Catch ex As Exception
            End Try
        Catch ex As Exception

        End Try

    End Sub

    Public Function USBScallingWeightXML(ByVal sXml As String, ByVal tar As String) As String
        Dim finalweight As String = "0.0"
        Dim MyXML As New System.Xml.XmlDocument
        MyXML.LoadXml(sXml)

        Dim vid As String = Nothing
        Dim pid As String = Nothing
        Try
            vid = MyXML.SelectSingleNode("/WeightRequest/Vid").InnerText
            pid = MyXML.SelectSingleNode("/WeightRequest/Pid").InnerText
            Dim usbobj As New USBSCALE(vid, pid, tar)
        Catch ex As Exception
        End Try

        Return finalweight
    End Function

    Private Sub btnTest_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnTest.Click
        SaveConfig1()

        Dim rfile As String = "GWEIGHT_REQUEST" & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".xml"
        Dim weight_request As String = lookupfolder & "shipping\ecs\request\" & rfile
        Try
            Using sw As New System.IO.StreamWriter(weight_request, True)
                sw.Write("")
            End Using
        Catch ex As Exception
        End Try


        Dim count As Integer = 1
        Try
            While True

                If System.IO.File.Exists(lookupfolder & "shipping\ecs\response\" & rfile) Then


                    Dim rxml As New Xml.XmlDocument
                    rxml.Load(lookupfolder & "shipping\ecs\response\" & rfile)

                    MsgBox("Weight : " & rxml.GetElementsByTagName("Weight")(0).InnerText, MsgBoxStyle.Information, "Scaling Weight Informatin")
                    Exit While
                Else
                    System.Threading.Thread.Sleep(1000)
                End If


                count = count + 1

                If count > 8 Then
                    Exit While
                End If
            End While
        Catch ex As Exception

        End Try


        Exit Sub

        'If cmbScale.SelectedIndex = 1 Then
        '    Try
        '        Try


        '            Dim str As String = "<WeightRequest>" & vbCrLf
        '            str = str & "<BaudRate>" & Me.cmbBaudRate.Text & "</BaudRate> " & vbCrLf
        '            str = str & "<DataBits>" & Me.cmbDataBits.Text & "</DataBits> " & vbCrLf
        '            str = str & "<StopBits>" & Me.cmbStopBits.Text & "</StopBits> " & vbCrLf
        '            str = str & "<Parity>" & Me.cmbParityBits.Text & "</Parity> " & vbCrLf
        '            str = str & "<ComPort>" & Me.cmbPort.Text & "</ComPort> " & vbCrLf
        '            str = str & "<Key>" & Me.txtKey.Text & "</Key> " & vbCrLf
        '            str = str & "</WeightRequest>"


        '            Dim rfile As String = "WEIGHT_REQUEST_" & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".xml"
        '            Dim weight_request As String = lookupfolder & "shipping\ecs\request\" & rfile
        '            Try
        '                Dim objWriter1 As New System.IO.StreamWriter(weight_request, True)
        '                objWriter1.WriteLine(str)
        '                objWriter1.Close()
        '                objWriter1.Dispose()
        '            Catch ex As Exception

        '            End Try
        '            Dim p As New System.Diagnostics.ProcessStartInfo
        '            p.FileName = "scaleProcessor.exe"
        '            p.Arguments = rfile
        '            p.WindowStyle = System.Diagnostics.ProcessWindowStyle.Hidden
        '            System.Diagnostics.Process.Start(p)
        '            System.Threading.Thread.Sleep(3000)


        '            Try
        '                Dim respfile As String = lookupfolder & "shipping\ecs\response\" & rfile
        '                If System.IO.File.Exists(respfile) Then
        '                    Dim rxml As New Xml.XmlDocument
        '                    rxml.Load(respfile)

        '                    MsgBox("Weight : " & rxml.GetElementsByTagName("Weight")(0).InnerText, MsgBoxStyle.Information, "Scaling Weight Informatin")

        '                End If
        '            Catch ex As Exception

        '            End Try
        '            Exit Sub
        '        Catch ex As Exception
        '            ' MsgBox(ex.Message)
        '        End Try
        '    Catch ex As Exception

        '    End Try
        'End If





        'If cmbScale.SelectedIndex = 2 Then
        '    Dim str As String = "<WeightRequest>" & vbCrLf
        '    str = str & "<Pid>" & txtPid.Text & "</Pid>" & vbCrLf
        '    str = str & "<Vid>" & txtVid.Text & "</Vid>" & vbCrLf
        '    str = str & "</WeightRequest>"
        '    USBScallingWeightXML(str, "")
        'ElseIf cmbScale.SelectedIndex = 1 Then
        'Else
        '    MsgBox("Select Scale Type !")
        'End If

    End Sub

    Private Sub Scaling_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        Try


            Dim sfolder As String = lookupfolder
            Try
                If orglookup.StartsWith("%") Then
                    sfolder = "c:\"
                End If
            Catch ex As Exception

            End Try


            ' GetColors()
            cmbScale.SelectedIndex = 0
            cmbPort.SelectedIndex = 0
            cmbParityBits.SelectedIndex = 0
            cmbBaudRate.SelectedIndex = 0
            cmbDataBits.SelectedIndex = 0
            cmbStopBits.SelectedIndex = 0
            strScaleType = ""
            Dim objReader As New System.IO.StreamReader(sfolder & "Shipping\ecs\scale.txt")
            Do While objReader.Peek() <> -1
                strScaleType = objReader.ReadLine()
                If strScaleType = "USB" Then
                    cmbScale.SelectedIndex = 4
                    cmbScale_SelectedIndexChanged(sender, e)
                    Me.txtVid.Text = objReader.ReadLine()
                    Me.txtPid.Text = objReader.ReadLine()


                    Try
                        Me.CMBUnits.Text = objReader.ReadLine
                    Catch ex As Exception

                    End Try
                ElseIf strScaleType = "COM" Then
                    cmbScale.SelectedIndex = 1
                    cmbScale_SelectedIndexChanged(sender, e)
                    Me.cmbPort.Text = objReader.ReadLine()
                    Me.cmbBaudRate.Text = objReader.ReadLine()
                    Me.cmbParityBits.Text = objReader.ReadLine()
                    Me.cmbDataBits.Text = objReader.ReadLine()
                    Me.cmbStopBits.Text = objReader.ReadLine()
                    Me.txtKey.Text = objReader.ReadLine()

                ElseIf strScaleType = "COM-NCI" Then
                    cmbScale.SelectedIndex = 2
                    cmbScale_SelectedIndexChanged(sender, e)
                    Me.cmbPort.Text = objReader.ReadLine()
                    Me.cmbBaudRate.Text = objReader.ReadLine()
                    Me.cmbParityBits.Text = objReader.ReadLine()
                    Me.cmbDataBits.Text = objReader.ReadLine()
                    Me.cmbStopBits.Text = objReader.ReadLine()
                    Me.txtKey.Text = objReader.ReadLine()
                ElseIf strScaleType = "COM-CUBIC" Then
                    cmbScale.SelectedIndex = 3
                    cmbScale_SelectedIndexChanged(sender, e)
                    Me.cmbPort.Text = objReader.ReadLine()
                    Me.cmbBaudRate.Text = objReader.ReadLine()
                    Me.cmbParityBits.Text = objReader.ReadLine()
                    Me.cmbDataBits.Text = objReader.ReadLine()
                    Me.cmbStopBits.Text = objReader.ReadLine()
                    Me.txtKey.Text = objReader.ReadLine()

                End If
            Loop
            objReader.Close()
            If strScaleType = "" Then
                GB_Serial.Enabled = False
                GB_USB.Enabled = False
            End If
        Catch ex As Exception
        End Try
    End Sub

    Private Sub cmbScale_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cmbScale.SelectedIndexChanged
        If cmbScale.SelectedIndex = 1 Then
            GB_USB.Enabled = False
            GB_Serial.Enabled = True

        ElseIf cmbScale.SelectedIndex = 2 Then
            GB_USB.Enabled = False
            GB_Serial.Enabled = True


        ElseIf cmbScale.SelectedIndex = 3 Then
            GB_USB.Enabled = False
            GB_Serial.Enabled = True


        ElseIf cmbScale.SelectedIndex = 4 Then
            GB_Serial.Enabled = False
            GB_USB.Enabled = True
        End If
    End Sub
End Class