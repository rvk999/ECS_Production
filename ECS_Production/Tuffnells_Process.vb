Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports System.Drawing.Printing

Public Class Tuffnells_Process
    Public labelpath As String = ""
    Dim printerName As String = ""
    Dim ftpurl As String = ""
    Dim ftpuser As String = ""
    Dim ftppassword As String = ""
    Dim proxyId As String = ""
    Dim portno As Integer = 0
    Dim uploadfilename As String = ""
    Dim tar As String = ""
    Dim labeltext As String = ""

    Public Function RePrintLabel(ByVal sxml As String, ByVal tar As String) As String

        Dim strResponse As String = ""
        Try

            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Try
                Try
                    printerName = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                Catch ex As Exception

                End Try


                For x As Integer = 0 To Myxml.GetElementsByTagName("TrackingNumber").Count - 1

                    Try
                        Using sr As New StreamReader(labelpath & Myxml.GetElementsByTagName("TrackingNumber")(x).InnerText & ".txt")
                            labeltext = sr.ReadToEnd
                            Try
                                If globalprinter <> "" Then
                                    Try
                                        RawPrinterHelper.SendStringToPrinter(globalprinter, labeltext)
                                    Catch ex As Exception

                                    End Try

                                Else
                                    Try
                                        RawPrinterHelper.SendStringToPrinter(printerName, labeltext)
                                    Catch ex As Exception

                                    End Try

                                End If
                                '  Shell("cmd.exe /k copy " & printstr & " " & sPrinterID1 & "", AppWinStyle.Hide, True, 1000)
                            Catch ex As Exception
                            End Try
                        End Using
                    Catch ex As Exception
                        strResponse = "<Response>" & vbCrLf & "<Status>" & x & "Label Not Found. </Status>" & vbCrLf & "</Response>"
                    End Try
                Next

                strResponse = "<Response>" & vbCrLf & "<Status>Label Print Processed Successfully. </Status>" & vbCrLf & "</Response>"



            Catch ex As Exception

                strResponse = "<Response>" & vbCrLf & "<Status>Label Not Found. </Status>" & vbCrLf & "</Response>"

            End Try
        Catch ex As Exception
            strResponse = "<Response>" & vbCrLf & "<Status> 1Label Not Found. </Status>" & vbCrLf & "</Response>"
        End Try
        Try
            If File.Exists(lookupfolder & "Shipping\ecs\response\" & tar) Then
                File.Delete(lookupfolder & "Shipping\ecs\response\" & tar)
            End If
        Catch ex As Exception

        End Try
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
            objWriter.WriteLine(strResponse)
            objWriter.Close()
            Return ""
        Catch ex As Exception

        End Try
        Return ""
    End Function



    Public Function processShipment(ByVal sxml As String, ByVal targetfile As String) As String
        tar = targetfile

        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Try
                printerName = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                ftpurl = Myxml.GetElementsByTagName("FTPURL")(0).InnerText
                ftpuser = Myxml.GetElementsByTagName("FTPID")(0).InnerText
                ftppassword = Myxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText
                uploadfilename = Myxml.GetElementsByTagName("UPLOADFILENAME")(0).InnerText
                proxyId = Myxml.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = Val(Myxml.GetElementsByTagName("PortNo")(0).InnerText)
            Catch ex As Exception
            End Try



            Try
                labeltext = Myxml.GetElementsByTagName("LabelData")(0).InnerText
            Catch ex As Exception

            End Try

            Dim ftpupload As String = ""
            Try
                ftpupload = Myxml.GetElementsByTagName("EODFTPUPLOAD")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                If ftpupload = "" Then
                    Dim shipdata As String = ""
                    For i As Integer = 0 To Myxml.GetElementsByTagName("ShipmentData").Count - 1
                        Try
                            shipdata = shipdata & Myxml.GetElementsByTagName("ShipmentData")(i).InnerText.Replace("*", "") & vbCrLf
                        Catch ex As Exception
                            shipdata = shipdata & Myxml.GetElementsByTagName("ShipmentData")(i).InnerText & vbCrLf
                        End Try

                    Next
                    Using sw As New StreamWriter(labelpath & uploadfilename, True)
                        sw.WriteLine(shipdata)
                    End Using
                    ' UPLOAD PROCESS STARTED
                    Dim fileInf As New FileInfo(labelpath & uploadfilename)
                    Dim uri As String = ftpurl & fileInf.Name
                    Dim reqFTP As FtpWebRequest
                    reqFTP = DirectCast(FtpWebRequest.Create(New Uri(ftpurl & fileInf.Name)), FtpWebRequest)
                    reqFTP.Credentials = New NetworkCredential(ftpuser, ftppassword)
                    reqFTP.KeepAlive = False
                    reqFTP.Method = WebRequestMethods.Ftp.UploadFile
                    reqFTP.UseBinary = True
                    reqFTP.ContentLength = fileInf.Length



                    Dim buffLength As Integer = 2048
                    Dim buff As Byte() = New Byte(buffLength - 1) {}
                    Dim contentLen As Integer
                    Dim fs As FileStream = fileInf.OpenRead()
                    Dim strm As Stream = reqFTP.GetRequestStream()
                    contentLen = fs.Read(buff, 0, buffLength)
                    While contentLen <> 0
                        strm.Write(buff, 0, contentLen)
                        contentLen = fs.Read(buff, 0, buffLength)
                    End While
                    strm.Close()
                    fs.Close()
                End If
            Catch ex As Exception

            End Try


            Try

                Try
                    For x As Integer = 0 To Myxml.GetElementsByTagName("TrackingNumber").Count - 1
                        labeltext = Myxml.GetElementsByTagName("LabelData")(x).InnerText


                        Dim lxml As New XmlDocument
                        lxml.LoadXml("<Z>" & labeltext & "</Z>")

                        labeltext = ""
                        For l As Integer = 0 To lxml.GetElementsByTagName("zc").Count - 1
                            labeltext = labeltext & lxml.GetElementsByTagName("zc")(l).InnerText & vbCrLf
                        Next


                        Try
                            System.IO.File.Delete(labelpath & Myxml.GetElementsByTagName("TrackingNumber")(x).InnerText & ".txt")
                        Catch ex As Exception
                        End Try

                        Try
                            Using sw As New StreamWriter(labelpath & Myxml.GetElementsByTagName("TrackingNumber")(x).InnerText & ".txt", True)
                                sw.Write(labeltext)
                            End Using
                        Catch ex As Exception
                        End Try

                        Try
                            'Dim rp As New RawPrinterHelper
                            'rp.labelpath = Me.labelpath
                            'rp.printgltl(printerName, labeltext, Myxml.GetElementsByTagName("TrackingNumber")(x).InnerText)
                            Try
                                If globalprinter <> "" Then
                                    RawPrinterHelper.SendFileToPrinter(globalprinter, labelpath & Myxml.GetElementsByTagName("TrackingNumber")(x).InnerText & ".txt")
                                Else
                                    RawPrinterHelper.SendFileToPrinter(printerName, labelpath & Myxml.GetElementsByTagName("TrackingNumber")(x).InnerText & ".txt")
                                End If
                                '  Shell("cmd.exe /k copy " & printstr & " " & sPrinterID1 & "", AppWinStyle.Hide, True, 1000)
                            Catch ex As Exception
                            End Try

                            'Using PrintDocument1 As New PrintDocument
                            '    AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                            '    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                            '    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                            '    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                            '    PrintDocument1.PrinterSettings.Copies = 1
                            '    If globalprinter <> "" Then
                            '        PrintDocument1.PrinterSettings.PrinterName = globalprinter
                            '    Else
                            '        PrintDocument1.PrinterSettings.PrinterName = printerName
                            '    End If
                            '    PrintDocument1.Print()
                            'End Using
                        Catch ex As Exception
                        End Try

                    Next
                Catch ex As Exception

                End Try

                Dim responsexml As String = ""
                responsexml = responsexml & "<Response>" & vbCrLf
                responsexml = responsexml & "<MasterTrackingNumber>" & Myxml.GetElementsByTagName("TrackingNumber")(0).InnerText & "</MasterTrackingNumber>" & vbCrLf
                responsexml = responsexml & "<Freight>0.00</Freight>" & vbCrLf
                responsexml = responsexml & "<DiscountFreight>0.00</DiscountFreight>" & vbCrLf
                Try
                    For ci As Integer = 0 To Myxml.GetElementsByTagName("TrackingNumber").Count - 1

                        responsexml = responsexml & "<Package>" & vbCrLf
                        responsexml = responsexml & "<TrackingNumber>" & Myxml.GetElementsByTagName("TrackingNumber")(ci).InnerText & "</TrackingNumber>" & vbCrLf
                        responsexml = responsexml & "<Freight>0.00</Freight>" & vbCrLf
                        responsexml = responsexml & "<DiscountFreight>0.00</DiscountFreight>" & vbCrLf
                        responsexml = responsexml & "</Package>" & vbCrLf
                    Next
                Catch ex As Exception
                End Try

                responsexml = responsexml & "</Response>" & vbCrLf

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter.WriteLine(responsexml)
                    objWriter.Close()
                Catch ex As Exception

                End Try
            Catch ex As Exception
                Dim responsexml As String = "<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>"
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter.WriteLine(responsexml)
                    objWriter.Close()
                Catch ex1 As Exception

                End Try
            End Try


        Catch ex As Exception
            Dim responsexml As String = "<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>"
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                objWriter.WriteLine(responsexml)
                objWriter.Close()
            Catch ex1 As Exception

            End Try
        End Try
        Return ""
    End Function

    Public Function processEOD(ByVal sxml As String, ByVal targetfile As String) As String
        tar = targetfile

        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Try
                printerName = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                ftpurl = Myxml.GetElementsByTagName("FTPURL")(0).InnerText
                ftpuser = Myxml.GetElementsByTagName("FTPID")(0).InnerText
                ftppassword = Myxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText
                uploadfilename = Myxml.GetElementsByTagName("UPLOADFILENAME")(0).InnerText
                proxyId = Myxml.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = Val(Myxml.GetElementsByTagName("PortNo")(0).InnerText)
            Catch ex As Exception
            End Try



            Try
                labeltext = Myxml.GetElementsByTagName("LabelData")(0).InnerText
            Catch ex As Exception

            End Try

            Dim ftpupload As String = ""
            Try
                ftpupload = Myxml.GetElementsByTagName("EODFTPUPLOAD")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                If ftpupload = "TRUE" Then
                    Dim shipdata As String = ""
                    For i As Integer = 0 To Myxml.GetElementsByTagName("ShipmentData").Count - 1
                        Try
                            shipdata = shipdata & Myxml.GetElementsByTagName("ShipmentData")(i).InnerText.Replace("*", "") & vbCrLf
                        Catch ex As Exception
                            shipdata = shipdata & Myxml.GetElementsByTagName("ShipmentData")(i).InnerText & vbCrLf
                        End Try

                    Next
                    Using sw As New StreamWriter(labelpath & uploadfilename, True)
                        sw.WriteLine(shipdata)
                    End Using
                    ' UPLOAD PROCESS STARTED
                    Dim fileInf As New FileInfo(labelpath & uploadfilename)
                    Dim uri As String = ftpurl & fileInf.Name
                    Dim reqFTP As FtpWebRequest
                    reqFTP = DirectCast(FtpWebRequest.Create(New Uri(ftpurl & fileInf.Name)), FtpWebRequest)
                    reqFTP.Credentials = New NetworkCredential(ftpuser, ftppassword)
                    reqFTP.KeepAlive = False
                    reqFTP.Method = WebRequestMethods.Ftp.UploadFile
                    reqFTP.UseBinary = True
                    reqFTP.ContentLength = fileInf.Length



                    Dim buffLength As Integer = 2048
                    Dim buff As Byte() = New Byte(buffLength - 1) {}
                    Dim contentLen As Integer
                    Dim fs As FileStream = fileInf.OpenRead()
                    Dim strm As Stream = reqFTP.GetRequestStream()
                    contentLen = fs.Read(buff, 0, buffLength)
                    While contentLen <> 0
                        strm.Write(buff, 0, contentLen)
                        contentLen = fs.Read(buff, 0, buffLength)
                    End While
                    strm.Close()
                    fs.Close()
                End If
            Catch ex As Exception
                Dim responsexml As String = "<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>"
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter.WriteLine(responsexml)
                    objWriter.Close()
                Catch ex1 As Exception

                End Try
            End Try
            Try
                Dim responsexml As String = ""
                responsexml = responsexml & "<Response>" & vbCrLf
                responsexml = responsexml & "<MasterTrackingNumber>EOD Processed successfully.</MasterTrackingNumber>" & vbCrLf
                responsexml = responsexml & "</Response>" & vbCrLf

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter.WriteLine(responsexml)
                    objWriter.Close()
                Catch ex As Exception

                End Try
            Catch ex As Exception
                Dim responsexml As String = "<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>"
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter.WriteLine(responsexml)
                    objWriter.Close()
                Catch ex1 As Exception

                End Try
            End Try


        Catch ex As Exception
            Dim responsexml As String = "<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>"
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                objWriter.WriteLine(responsexml)
                objWriter.Close()
            Catch ex1 As Exception

            End Try
        End Try
        Return ""
    End Function
    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As System.Drawing.Image
        im = System.Drawing.Image.FromFile(printstr)

        e.Graphics.DrawImage(im, 0, 0, 390, 600)

        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub



    Public Function Upload(ByVal filename As String) As String
        Dim fileInf As New FileInfo(labelpath & uploadfilename)
        'Dim uri As String = ("ftp://" & ftpServerIP & "/") + fileInf.Name
        Dim uri As String = ftpurl & fileInf.Name
        Dim reqFTP As FtpWebRequest

        ' Create FtpWebRequest object from the Uri provided 
        reqFTP = DirectCast(FtpWebRequest.Create(New Uri(ftpurl & fileInf.Name)), FtpWebRequest)

        ' Provide the WebPermission Credintials 
        ' reqFTP.Credentials = New NetworkCredential(ftpUserID, ftpPassword)
        'reqFTP.Credentials = New NetworkCredential("test3", "test0205")

        reqFTP.Credentials = New NetworkCredential(ftpuser, ftppassword)

        ' By default KeepAlive is true, where the control connection is not closed 
        ' after a command is executed. 
        reqFTP.KeepAlive = False

        ' Specify the command to be executed. 
        reqFTP.Method = WebRequestMethods.Ftp.UploadFile

        ' Specify the data transfer type. 
        reqFTP.UseBinary = True

        ' Notify the server about the size of the uploaded file 
        reqFTP.ContentLength = fileInf.Length

        ' The buffer size is set to 2kb 
        Dim buffLength As Integer = 2048
        Dim buff As Byte() = New Byte(buffLength - 1) {}
        Dim contentLen As Integer

        ' Opens a file stream (System.IO.FileStream) to read the file to be uploaded 
        Dim fs As FileStream = fileInf.OpenRead()

        Try
            ' Stream to which the file to be upload is written 
            Dim strm As Stream = reqFTP.GetRequestStream()

            ' Read from the file stream 2kb at a time 
            contentLen = fs.Read(buff, 0, buffLength)

            ' Till Stream content ends 
            While contentLen <> 0
                ' Write Content from the file stream to the FTP Upload Stream 
                strm.Write(buff, 0, contentLen)
                contentLen = fs.Read(buff, 0, buffLength)
            End While

            ' Close the file stream and the Request Stream 
            strm.Close()
            fs.Close()

            Dim sResponse As String = "<UploadResponse>"
            sResponse = sResponse & "<Status>Shipment Processed Sucussfully.</Status>" & vbCrLf
            sResponse = sResponse & "</Response>"

            Return sResponse

        Catch ex As Exception
            Return "<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>"
        End Try
    End Function
End Class