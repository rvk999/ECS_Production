Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing

Public Class SAP_LOOMIS_Process
    Public opt9 As String = ""
    Dim printwidth As Integer = 390
    Dim printHeight As Integer = 590
    Dim printerid As String = ""
    Public labelpath As String = "C:\shipping\"
    Public PrintDocument_UPS As New PrintDocument
    Dim printstr() As String = Nothing
    Public carrier As String = "Loomis"


    Public Function processShipment_ZPL(ByVal sxml As String, ByVal tar As String) As String
        Dim doccarrier As String = ""

        Dim ADDITIONALLABELXML As String = ""
        Dim errorxml As String = ""
        Dim OriginalResponseRequired As String = "0"

        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""

        Dim docxml As New XmlDocument

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)

            Try
                errorxml = configXML.GetElementsByTagName("REQUEST")(0).OuterXml
            Catch ex As Exception
            End Try

            Try
                ADDITIONALLABELXML = MyXml.GetElementsByTagName("ADDITIONALLABEL")(0).OuterXml
            Catch ex As Exception
            End Try
            Try
                docxml.LoadXml(configXML.GetElementsByTagName("DocTabProcess")(0).OuterXml)
                printwidth = docxml.GetElementsByTagName("PrintWidth")(0).InnerText
                printHeight = docxml.GetElementsByTagName("PrintHeight")(0).InnerText
            Catch ex As Exception
            End Try

            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

            Try
                Dim s As String = """"""
                sxml = sxml.Replace("<PWC xmlns=" & s & ">", "")
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try


        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)




            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            Dim myResponse As HttpWebResponse = Nothing
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try

            myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.OK Then

                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                Dim Result As String = readStream.ReadToEnd()
                Dim MyXMLDocument As System.Xml.XmlDocument
                MyXMLDocument = New System.Xml.XmlDocument
                MyXMLDocument.LoadXml(Result)

                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                Catch ex As Exception
                End Try
                If MyXMLDocument.GetElementsByTagName("ax25:error")(0).InnerText <> "" Then
                    'Return "<Response><ErrorCode>00001</ErrorCode><Error>" & MyXMLDocument.GetElementsByTagName("ax25:error")(0).InnerText & "</Error></Response>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using
                    Return ""
                End If

                Dim responsemsg As String = ""
                responsemsg = responsemsg & "<Response>" & vbCrLf


                Dim labelUrl As String = configXML.GetElementsByTagName("LabelURL")(0).InnerText
                Dim labelxml As New XmlDocument
                labelxml.LoadXml(configXML.GetElementsByTagName("LabelRequest")(0).InnerXml)
                labelxml.GetElementsByTagName("xsd:id")(0).InnerText = MyXMLDocument.GetElementsByTagName("ax27:id")(0).InnerText
                Try
                    responsemsg = responsemsg & "<ID>" & MyXMLDocument.GetElementsByTagName("ax27:id")(0).InnerText & "</ID>" & vbCrLf
                Catch ex As Exception

                End Try
                Dim mastertrackingno As String = ""

                Dim res_packagexml As String = ""
                '---------------------  tracking numbers-----------------
                For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ax27:package_info_str").Count - 1
                    res_packagexml = res_packagexml & "<Package>"
                    Try
                        Dim packxml As New XmlDocument
                        packxml.LoadXml(MyXMLDocument.GetElementsByTagName("ax27:package_info_str")(0).OuterXml)

                        res_packagexml = res_packagexml & "<TrackingNumber>" & packxml.GetElementsByTagName("ax27:value")(0).InnerText & "</TrackingNumber>"
                        res_packagexml = res_packagexml & "<Freight>0.00</Freight>"
                        If i = 0 Then
                            mastertrackingno = packxml.GetElementsByTagName("ax27:value")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try
                    res_packagexml = res_packagexml & "</Package>"
                Next
                Dim labelresponse As String = getLabel(labelxml.OuterXml, labelUrl, mastertrackingno)

                Dim totalfreight As String = "0.0"
                '-----------------------read freight ------------------------------
                Try
                    For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ax27:shipment_info_num").Count - 1
                        Dim sinxml As New XmlDocument
                        sinxml.LoadXml(MyXMLDocument.GetElementsByTagName("ax27:shipment_info_num")(i).OuterXml)

                        If sinxml.GetElementsByTagName("ax27:name")(0).InnerText = "TOTAL_CHARGE" Then
                            totalfreight = sinxml.GetElementsByTagName("ax27:value")(0).InnerText
                            Exit For
                        End If
                    Next
                Catch ex As Exception
                End Try


                responsemsg = responsemsg & "<MasterTracking>" & mastertrackingno & "</MasterTracking>"
                responsemsg = responsemsg & "<TotalFreight>" & totalfreight & "</TotalFreight>"
                responsemsg = responsemsg & "<TotalDiscountedFreight>" & totalfreight & "</TotalDiscountedFreight>"
                responsemsg = responsemsg & res_packagexml
                responsemsg = responsemsg & labelresponse
                responsemsg = responsemsg & "</Response>"
                'Return responsemsg
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(responsemsg)
                End Using
                Return ""
            End If


        Catch ex As Exception



        End Try


        Return ""
    End Function

    Public Function getLabel(request As String, labelurl As String, mastertrack As String)
        Dim myRequest As HttpWebRequest
        myRequest = CType(HttpWebRequest.Create(labelurl), HttpWebRequest)

        myRequest.AllowAutoRedirect = False
        myRequest.Method = "POST"
        myRequest.ContentType = "text/xml"
        Dim RequestStream1 As Stream = myRequest.GetRequestStream()
        Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
        Dim SomeBytes() As Byte = encoding.GetBytes(request)
        RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
        RequestStream1.Close()
        Dim myResponse As HttpWebResponse = Nothing
        Try
            ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
        Catch ex As Exception
        End Try

        myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
        If myResponse.StatusCode = HttpStatusCode.OK Then

            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

            Dim readStream As StreamReader = New StreamReader(ReceiveStream)
            Dim Result As String = readStream.ReadToEnd()
            Dim MyXMLDocument As System.Xml.XmlDocument
            MyXMLDocument = New System.Xml.XmlDocument
            MyXMLDocument.LoadXml(Result)
            Try
                ReDim Preserve printstr(MyXMLDocument.GetElementsByTagName("ax25:labels").Count - 1)
            Catch ex As Exception

            End Try

            For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ax25:labels").Count - 1
                Dim str As String = MyXMLDocument.GetElementsByTagName("ax25:labels")(i).InnerText
                Dim base64byte() As Byte = Convert.FromBase64String(str)
                Dim TRN As String = mastertrack
                printstr(i) = labelpath & TRN & "-" & i.ToString() & ".txt"

                Dim obj As FileStream = File.Create(printstr(i))
                obj.Write(base64byte, 0, base64byte.Length)
                obj.Close()
                obj.Dispose()
            Next





            Try
                Dim zpldata As String = ""
                For i As Integer = 0 To printstr.Length - 1
                    Using sr As New StreamReader(printstr(i))
                        zpldata = sr.ReadToEnd
                    End Using
                    Try
                        ' For x As Integer = 1 To 1
                        RawPrinterHelper.printgltl(globalprinter, zpldata)
                        ' Next
                    Catch ex As Exception

                    End Try
                Next


                'Dim robj As New RawPrinterHelper
                'robj.printgltl(printerid, zpldata, mastertrack)
            Catch ex As Exception

            End Try
            'Return "<ZPLImageData>" & str & "</ZPLImageData>" & vbCrLf


        End If



        Return ""
    End Function
    Public Sub ProcessEOD(ByVal sxml As String, ByVal tar As String)
        Dim GetManifetXml As String = ""
        Dim errorxml As String = ""
        Dim OriginalResponseRequired As String = "0"

        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim sErrorMsg As String = ""
        Dim encodestring As String = ""
        Dim SOAPActionURL As String = ""
        Dim SOAPActionManifestURL As String = ""
        Dim docxml As New XmlDocument

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)


            Try
                GetManifetXml = MyXml.GetElementsByTagName("GetManifest")(0).InnerXml
            Catch ex As Exception
            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SOAPActionManifestURL = configXML.GetElementsByTagName("SOAPActionManifestURL")(0).InnerText
            Catch ex As Exception
            End Try

            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

            Try
                Dim s As String = """"""
                sxml = sxml.Replace("<PWC xmlns=" & s & ">", "")
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Dim strResult As String = ""
        strResult = WebRequestECS(urlstring, sxml, SOAPActionURL)
        Dim MyXMLDocument As New XmlDocument
        MyXMLDocument.LoadXml(strResult)
        Try
            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
        Catch ex As Exception
        End Try
        Try
            If MyXMLDocument.GetElementsByTagName("ax25:error")(0).InnerText <> "" Then
                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strResult)
                    End Using
                    Return
                Catch ex As Exception

                End Try
            Else
                Dim ManifestNumber As String = MyXMLDocument.GetElementsByTagName("ax25:manifest_num")(0).InnerText
                sxml = GetManifetXml
                sxml = sxml.Replace("XXXXXX", ManifestNumber)
                strResult = WebRequestECS(urlstring, sxml, SOAPActionManifestURL)
                Dim MyXMLDocument2 As New XmlDocument
                MyXMLDocument2.LoadXml(strResult)
                Try
                    If MyXMLDocument.GetElementsByTagName("ax25:error")(0).InnerText <> "" Then
                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(strResult)
                            End Using
                            Return
                        Catch ex As Exception

                        End Try
                    Else
                        Dim imgdata As String = MyXMLDocument2.GetElementsByTagName("ax25:manifest")(0).InnerText
                        Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
                        Dim obj As FileStream = File.Create(labelpath & ManifestNumber & ".pdf")
                        obj.Write(base64byte, 0, base64byte.Length)
                        obj.Close()
                        obj.Dispose()
                        Try
                            If tar.ToUpper.Contains("NOPRINT") Then
                            Else
                                printlabel(labelpath & ManifestNumber & ".pdf", globalLaserPrinter)
                            End If
                        Catch ex As Exception

                        End Try

                    End If

                Catch ex As Exception

                End Try
            End If
        Catch ex As Exception

        End Try

    End Sub

    Public Function WebRequestECS(ByVal sURL As String, ByVal sXML As String, ByVal soapaction As String) As String
        Try
            Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(sURL), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Headers.Add("SOAPAction", soapaction)
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml; charset=utf-8"
            'Create post stream
            Dim RequestStream As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sXML)
            RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream.Close()
            Dim myResponse As HttpWebResponse = Nothing
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            myResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.OK Then
                'Get the stream.
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                'Read the result
                Dim Result As String = readStream.ReadToEnd()
                Return Result

            End If
        Catch ex As Exception

        End Try
        Return ""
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
