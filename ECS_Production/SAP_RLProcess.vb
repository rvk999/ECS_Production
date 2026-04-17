Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml

Public Class SAP_RLProcess

    Dim SOAPActionURL As String = ""
    Dim StrResult As String = ""
    Public Sub ProcessShipment(ByVal sxml As String, ByVal tar As String)
        Dim serviceLevel As String = ""
        Dim SOAPActionBOL As String = ""
        Dim SOAPActionPDF As String = ""
        Dim BOLurlstring As String = ""
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim RequestUserID As String = ""
        Dim RequestPassword As String = ""
        Dim ContentType As String = ""
        Dim processURLOnly As String = ""
        Dim parameter As String = ""
        Dim autherization As String = ""
        Dim BOLNumber As String = ""
        Dim ProNumber As String = ""
        Dim netCharge As String = ""
        Dim SeviceDays As String = ""
        'Dim GetBillOfLoading As String = ""
        Dim MyXml As New XmlDocument
        Dim SerVelXml As New XmlDocument
        MyXml.LoadXml(sxml)
        Dim BillOfLoading As New XmlDocument
        Dim GetBillOfLoading As New XmlDocument
        Try
            serviceLevel = MyXml.GetElementsByTagName("rlc:ServiceLevel")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
        Catch ex As Exception
        End Try
        Try

            BillOfLoading.LoadXml(MyXml.GetElementsByTagName("BOLRequest")(0).OuterXml)
            'BillOfLoading = MyXml.GetElementsByTagName("BOLRequest")(0).OuterXml
        Catch ex As Exception

        End Try
        Try
            GetBillOfLoading.LoadXml(MyXml.GetElementsByTagName("GetBOL")(0).OuterXml)
            'GetBillOfLoading = MyXml.GetElementsByTagName("GetBOL")(0).OuterXml
        Catch ex As Exception

        End Try
        Dim configXML As New XmlDocument
        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Try
                parameter = configXML.GetElementsByTagName("Parameter")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                autherization = configXML.GetElementsByTagName("Authorization")(0).InnerText
            Catch ex As Exception

            End Try
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            BOLurlstring = configXML.GetElementsByTagName("BOLURL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            ' Taking additional data
            Try
                RequestUserID = configXML.GetElementsByTagName("RequestUserID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                RequestPassword = configXML.GetElementsByTagName("RequestPassword")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SOAPActionBOL = configXML.GetElementsByTagName("SOAPActionBOL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SOAPActionPDF = configXML.GetElementsByTagName("SOAPActionPDF")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                processURLOnly = configXML.GetElementsByTagName("ProcessURLOnly")(0).InnerText
            Catch ex As Exception

            End Try


            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")
            Try
                sxml = parameter & sxml
            Catch ex As Exception

            End Try

            Dim MYxmlDocument1 As New XmlDocument
            'SOAPActionURL = "http://www.rlcarriers.com/GetRateQuote"
            StrResult = RandLWebmethod(sxml, urlstring)
            Dim MYxmlDocument As New XmlDocument
            MYxmlDocument.LoadXml(StrResult)
            If MYxmlDocument.GetElementsByTagName("WasSuccess")(0).InnerText = "true" Then
                sxml = BillOfLoading.OuterXml
                sxml = sxml.Replace("<BOLRequest>", "")
                sxml = sxml.Replace("</BOLRequest>", "")
                Try
                    sxml = parameter & sxml
                Catch ex As Exception

                End Try
                Try
                    Dim title As String = ""
                    SerVelXml.LoadXml(MYxmlDocument.GetElementsByTagName("ServiceLevels")(0).OuterXml)
                    For i As Integer = 0 To SerVelXml.GetElementsByTagName("ServiceLevel").Count - 1
                        Try
                            title = SerVelXml.GetElementsByTagName("Title")(i).InnerText
                            title = title.Replace(" ", "")
                            If serviceLevel = title Then
                                Try
                                    netCharge = SerVelXml.GetElementsByTagName("NetCharge")(i).InnerText
                                Catch ex As Exception
                                    netCharge = "0.00"
                                End Try
                                Try
                                    SeviceDays = SerVelXml.GetElementsByTagName("ServiceDays")(i).InnerText
                                Catch ex As Exception
                                    SeviceDays = "Nill"
                                End Try

                            End If
                        Catch ex As Exception

                        End Try

                    Next
                Catch ex As Exception

                End Try
                SOAPActionURL = SOAPActionBOL
                StrResult = RandLWebmethod(sxml, BOLurlstring)
                MYxmlDocument1.LoadXml(StrResult)
                Try
                    BOLNumber = MYxmlDocument1.GetElementsByTagName("BolID")(0).InnerText
                Catch ex As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(StrResult)
                    End Using
                    Return
                End Try
                Try
                    ProNumber = MYxmlDocument1.GetElementsByTagName("WebProNumber")(0).InnerText
                Catch ex As Exception

                End Try

            Else
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(StrResult)
                End Using
                Return
            End If
            If MYxmlDocument1.GetElementsByTagName("WasSuccess")(0).InnerText = "true" Then
                sxml = GetBillOfLoading.OuterXml
                sxml = sxml.Replace("<GetBOL>", "")
                sxml = sxml.Replace("</GetBOL>", "")
                sxml = sxml.Replace("<rlc:billOfLadingId>XXXXXX</rlc:billOfLadingId>", "<rlc:billOfLadingId>" & BOLNumber & "</rlc:billOfLadingId>")
                Try
                    sxml = parameter & sxml
                Catch ex As Exception

                End Try
                If ProNumber = "" Then
                    ProNumber = BOLNumber
                End If
                SOAPActionURL = SOAPActionPDF
                StrResult = RandLWebmethod(sxml, BOLurlstring)
                Dim MYxmlDocument2 As New XmlDocument
                MYxmlDocument2.LoadXml(StrResult)
                Try
                    Dim imgdata As String = MYxmlDocument2.GetElementsByTagName("PdfDocument")(0).InnerText
                    Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
                    Dim obj As FileStream = File.Create(labelpath & ProNumber & ".pdf")
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()
                    obj.Dispose()
                    Try
                        If tar.ToUpper.Contains("NOPRINT") Then
                        Else
                            printlabel(labelpath & ProNumber & ".pdf", globalLaserPrinter)
                        End If
                    Catch ex As Exception

                    End Try

                Catch ex As Exception

                End Try
                Dim responsemsg As String = ""
                Try
                    responsemsg = responsemsg & "<Response>" & vbCrLf
                    responsemsg = responsemsg & "<Service>" & serviceLevel & "</Service>" & vbCrLf
                    responsemsg = responsemsg & "<MasterTracking>" & ProNumber & "</MasterTracking>" & vbCrLf
                    responsemsg = responsemsg & "<TotalFreight>" & netCharge & "</TotalFreight>" & vbCrLf
                    responsemsg = responsemsg & "<TotalDiscountedFreight>" & netCharge & "</TotalDiscountedFreight>" & vbCrLf
                    responsemsg = responsemsg & "<SeviceDays>" & SeviceDays & "</SeviceDays>" & vbCrLf
                    responsemsg = responsemsg & "</Response>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(responsemsg)
                    End Using
                    Return
                Catch ex As Exception

                End Try

            Else
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(StrResult)
                End Using
                Return

            End If
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(StrResult)
            End Using
            Return
        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(StrResult)
            End Using
        End Try
    End Sub
    Public Function RandLWebmethod(ByVal MyXml As String, ByVal strUrl As String) As String
        Dim resxml As String = "", strRate = "", division1 = ""


        Try
            Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(strUrl), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml"
            Try
                myRequest.Headers.Add("SOAPAction", SOAPActionURL)
            Catch ex As Exception

            End Try

            'Create post stream
            Dim RequestStream As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(MyXml)
            RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream.Close()
            'Send request and get response
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.OK Then
                'Get the stream.
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                'Read the result
                Dim Result As String = readStream.ReadToEnd()
                Return Result
            Else
                Return ""
            End If
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()
                Return dkerror
            End Using
        Catch ex As Exception
            Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>R and L: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg
        End Try
    End Function
    Public Sub printlabel(ByVal strpdfname As String, ByVal printername As String)
        Try

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Calling Run RExecutable Thread")
                objWriter.WriteLine("PDF Path : " & strPdfEXE)
                objWriter.WriteLine("Print Command is  : " & strpdfname & """ """ & printername & """")
                objWriter.Close()
            Catch ex As Exception
            End Try
            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Got Exception @ Runexecutable Thread: " & ex.Message)

                objWriter.Close()
            Catch ex1 As Exception
            End Try
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub

    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New Diagnostics.ProcessStartInfo(executable, arguments)

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Printer process details are : " & executable & "         " & arguments)
                objWriter.Close()
            Catch ex As Exception
            End Try


            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Diagnostics.Process()
            process.StartInfo = starter
            process.Start()

            'System.Threading.Thread.Sleep(20000)
            'Try
            '    process.Kill()
            'Catch ex As Exception

            'End Try

        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Got Exception inside Run Executable: " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
        End Try


        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("Label Print Processed Succussfully.")
            objWriter.Close()
        Catch ex1 As Exception
        End Try

    End Sub
End Class
