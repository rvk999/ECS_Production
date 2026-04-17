Imports System.Xml
Imports System.IO
Imports System.Text
Imports System.Net
Public Class SAP_USPS



    Public Function processRequest(ByVal sXML As String, ByVal tar As String)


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




        Dim sPrinterID As String = ""
        Dim pno As Integer

        Dim isdoc As String = "N"
        Dim materialNumber As String = ""
        Dim serialNumber As String = ""
        Dim labelsize As String = ""

        Dim MyXML As New System.Xml.XmlDocument
        MyXML.LoadXml(sXML)


        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXML.GetElementsByTagName("PWC")(0).OuterXml)
            MyXML.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            sXML = MyXML.OuterXml
            sXML = sXML.Replace("<PWC>", "")
            sXML = sXML.Replace("</PWC>", "")
        Catch ex As Exception

        End Try
        MyXML.LoadXml(sXML)

        Dim imgtype As String = MyXML.SelectSingleNode("/LabelRequest").Attributes("ImageFormat").InnerText
        Try
            labelsize = MyXML.SelectSingleNode("/LabelRequest").Attributes("LabelSize").InnerText
        Catch ex As Exception

        End Try
        carrier = "USPS"
        Dim xnode As XmlNode = MyXML.SelectSingleNode("/LabelRequest")
        sXML = "labelRequestXML=" & MyXML.InnerXml

        Dim myRequest As HttpWebRequest = Nothing
        '"https://www.envmgr.com/LabelService/EwsLabelService.asmx/GetPostageLabelXML"
        myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)

        Try

            If proxyaddress <> "" Then
                ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                pno = Val(portno)
                Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                pry.BypassProxyOnLocal = True
                pry.Credentials = CredentialCache.DefaultCredentials
                WebRequest.DefaultWebProxy = pry
                myRequest.Proxy = pry

                Try
                    If networkid <> "" Then
                        myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                    End If
                Catch ex As Exception
                End Try

            End If
        Catch ex As Exception
        End Try

        myRequest.AllowAutoRedirect = False
        myRequest.Method = "POST"
        myRequest.ContentType = "application/x-www-form-urlencoded"
        'Create post stream
        Dim RequestStream As Stream = myRequest.GetRequestStream()
        Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sXML)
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
            Dim str12 As String
            str12 = Result.Substring(115, 81)
            Result = Result.Replace(str12, "")
            Dim MyXMLDocument As XmlDocument

            MyXMLDocument = New System.Xml.XmlDocument
            MyXMLDocument.LoadXml(Result)

            Dim Error_NodeList As System.Xml.XmlNodeList
            Error_NodeList = MyXMLDocument.SelectNodes("LabelRequestResponse/ErrorMessage")
            If Error_NodeList.Count >= 1 Then
                Dim sErrorMsg As String = ""
                sErrorMsg = sErrorMsg & "<Response>" & vbCrLf
                sErrorMsg = sErrorMsg & "<Error>"
                If Error_NodeList.Count >= 1 Then
                    ' Dim serror As String = MyXMLDocument.SelectSingleNode("/LabelRequestResponse/ErrorMessage").InnerText
                    sErrorMsg = sErrorMsg & MyXMLDocument.SelectSingleNode("/LabelRequestResponse/ErrorMessage").InnerText
                    'Try
                    '    Dim s() As String = serror.Split("\n")
                    '    If s.Length > 0 Then
                    '        For indno As Integer = 0 To s.Length - 1
                    '            sErrorMsg = sErrorMsg & s(indno).Trim
                    '        Next
                    '    End If
                    'Catch ex As Exception
                    'End Try
                End If
                sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                sErrorMsg = sErrorMsg & "</Response>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sErrorMsg)
                outputFile.close()

            Else
                Dim sLabelImg As String = "", sTrackingNo, sFreight, sReplyXML As String
                If xnode.Attributes("LabelType").Value.ToUpper() = "DEFAULT" Then
                    sLabelImg = MyXMLDocument.SelectSingleNode("/LabelRequestResponse/Base64LabelImage").InnerText
                ElseIf xnode.Attributes("LabelType").Value.ToUpper() = "INTERNATIONAL" Then
                    sLabelImg = MyXMLDocument.SelectSingleNode("/LabelRequestResponse/Label/Image").InnerText
                End If
                sTrackingNo = MyXMLDocument.SelectSingleNode("/LabelRequestResponse/TrackingNumber").InnerText
                sFreight = MyXMLDocument.SelectSingleNode("/LabelRequestResponse/FinalPostage").InnerText

                sReplyXML = ""

                sReplyXML = sReplyXML & "<Response>" & vbCrLf
                sReplyXML = sReplyXML & "<MasterTracking>" & sTrackingNo & "</MasterTracking>" & vbCrLf

                sReplyXML = sReplyXML & "<TotalFreight>" & sFreight & "</TotalFreight>" & vbCrLf
                sReplyXML = sReplyXML & "<TotalDiscountedFreight>" & sFreight & "</TotalDiscountedFreight>" & vbCrLf

                sReplyXML = sReplyXML & "<Package>"
                sReplyXML = sReplyXML & "<Tracking>" & sTrackingNo & "</Tracking>" & vbCrLf
                sReplyXML = sReplyXML & "<Freight>" & sFreight & "</Freight>" & vbCrLf
                sReplyXML = sReplyXML & "<DiscountedFreight>" & sFreight & "</DiscountedFreight>" & vbCrLf
                sReplyXML = sReplyXML & "<DeliveryDate></DeliveryDate>" & vbCrLf
                sReplyXML = sReplyXML & "</Package>"
                'If imgtype.ToUpper = "ZPLII" Then
                '    sReplyXML = sReplyXML & "<ZPLCODES>"
                '    Dim base64byte1() As Byte = Convert.FromBase64String(sLabelImg)
                '    sReplyXML = sReplyXML & Encoding.ASCII.GetString(base64byte1)
                '    sReplyXML = sReplyXML & "</ZPLCODES>" & vbCrLf
                'End If
                sReplyXML = sReplyXML & "</Response>"

                Dim base64byte() As Byte = Convert.FromBase64String(sLabelImg)
                printstr = labelpath & sTrackingNo & ".jpeg"


                Dim obj As FileStream = File.Create(printstr)
                obj.Write(base64byte, 0, base64byte.Length)
                obj.Close()




                Try
                    For li As Integer = 0 To MyXMLDocument.GetElementsByTagName("Image").Count - 1
                        Dim imgdata As String = MyXMLDocument.GetElementsByTagName("Image")(li).InnerText
                        Dim imagebase64byte() As Byte = Convert.FromBase64String(imgdata)
                        printstr = labelpath & sTrackingNo & li & ".jpeg"

                        Dim imgobj As FileStream = File.Create(printstr)
                        imgobj.Write(imagebase64byte, 0, imagebase64byte.Length)
                        imgobj.Close()

                        Try
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            Try
                                If globalprinter <> "" Then
                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                Else
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                End If
                            Catch ex As Exception

                            End Try

                            Try
                                If xnode.Attributes("LabelSubtype").Value.ToUpper() = "INTEGRATED" Then
                                    carrier = "USPSINTL"
                                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                                    PrintDocument2.PrinterSettings.PrinterName = oPS.PrinterName
                                Else
                                    carrier = "USPS"
                                End If
                            Catch ex As Exception
                            End Try


                            Try
                                If xnode.Attributes("LabelType").Value.ToUpper = "INTERNATIONAL" Then
                                    carrier = "USPSINTL"
                                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                                    PrintDocument2.PrinterSettings.PrinterName = oPS.PrinterName
                                End If

                            Catch ex As Exception

                            End Try

                            PrintDocument2.Print()


                            'If File.Exists(printstr) Then File.Delete(printstr)
                        Catch ex As Exception
                        End Try

                    Next
                Catch ex As Exception

                End Try



                'Base64LabelImage


                Try
                    For li As Integer = 0 To MyXMLDocument.GetElementsByTagName("Base64LabelImage").Count - 1
                        Dim imgdata As String = MyXMLDocument.GetElementsByTagName("Base64LabelImage")(li).InnerText
                        Dim imagebase64byte() As Byte = Convert.FromBase64String(imgdata)
                        printstr = labelpath & sTrackingNo & li & ".jpeg"

                        Dim imgobj As FileStream = File.Create(printstr)
                        imgobj.Write(imagebase64byte, 0, imagebase64byte.Length)
                        imgobj.Close()

                        Try
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            Try
                                If globalprinter <> "" Then
                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                Else
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If labelsize = "4X6" Then
                                    PrintDocument2.Print()
                                ElseIf xnode.Attributes("LabelType").Value.ToUpper() = "DEFAULT" Then
                                    PrintDocument2.Print()
                                Else
                                    Dim oPS As New System.Drawing.Printing.PrinterSettings
                                    PrintDocument2.PrinterSettings.PrinterName = oPS.PrinterName
                                    PrintDocument2.Print()
                                End If
                            Catch ex As Exception
                                Dim oPS As New System.Drawing.Printing.PrinterSettings
                                PrintDocument2.PrinterSettings.PrinterName = oPS.PrinterName
                                PrintDocument2.Print()
                            End Try



                            'If File.Exists(printstr) Then File.Delete(printstr)
                        Catch ex As Exception
                        End Try

                    Next
                Catch ex As Exception

                End Try




                Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim s As New StreamWriter(fs)
                s.WriteLine(sReplyXML)
                s.Close()
                carrier = "USPS"


                Try

                    If isdoc = "Y" Then
                        Dim doc As New DocLabel
                        doc.imagepath = labelpath
                        doc.imagename = sTrackingNo & ".JPeG"
                        doc.delno = ""
                        doc.meterialnumber = materialNumber
                        doc.serialnumber = serialNumber
                        doc.trackingnumber = sTrackingNo
                        printstr = doc.genrateUSPSDocLabel()

                        carrier = "fedex"
                    End If


                Catch ex As Exception

                End Try

                Try

                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                    Try
                        If globalprinter <> "" Then
                            PrintDocument2.PrinterSettings.PrinterName = globalprinter
                        Else
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                        End If
                    Catch ex As Exception

                    End Try


                    If xnode.Attributes("LabelSubtype").Value.ToUpper() <> "INTEGRATED" Then
                        PrintDocument2.Print()
                    End If



                    'If File.Exists(printstr) Then File.Delete(printstr)
                Catch ex As Exception
                End Try
            End If
        End If
        Return Nothing
    End Function



End Class
