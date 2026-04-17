Imports Microsoft.VisualBasic

Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Imports Spire.Pdf
Imports PdfSharp.Drawing

Public Class DHLBROKER_PROCESS
    'Public labelpath As String = ""


    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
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
        Dim printername As String = ""
        Dim ContentType As String = "application/soap+xml;charset=UTF-8;action=urn:createShipment"

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try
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
        Catch ex As Exception

        End Try


        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)




            myRequest.AllowAutoRedirect = True

            myRequest.Method = "POST"
            Try
                myRequest.ContentType = ContentType
            Catch ex As Exception
                myRequest.ContentType = "application/soap+xml;charset=UTF-8;action=urn:createShipment"
            End Try
            'myRequest.ContentLength = sxml.Length
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            Try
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
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar)
                            sw.Write(Result)
                        End Using
                    Catch ex As Exception
                    End Try
                    Try
                        Using sw As New StreamWriter(labelpath & "ECSLOG.txt", True)
                            sw.WriteLine("Response Received.")
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception

                    End Try


                    'Error handling
                    Try
                        If MyXMLDocument.GetElementsByTagName("StatusCode")(0).InnerText <> "0" Then

                            Dim resp As String = ""
                            For x As Integer = 0 To MyXMLDocument.GetElementsByTagName("StatusMessage").Count - 1
                                resp = "<Error>" & MyXMLDocument.GetElementsByTagName("StatusMessage")(x).InnerText & "</Error>" & resp & vbCrLf
                            Next

                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar)
                                sw.Write("<response>" & vbCrLf & resp & vbCrLf & "</response>")
                            End Using

                        End If

                    Catch ex As Exception
                    End Try



                    'Success processing

                    Try
                        If MyXMLDocument.GetElementsByTagName("StatusCode")(0).InnerText = "0" Then


                            Dim labelurl As String = MyXMLDocument.GetElementsByTagName("Labelurl")(0).InnerText


                            Try
                                Using sw As New StreamWriter(labelpath & "ECSLOG.txt", True)
                                    sw.WriteLine("Label Url: " & labelurl)
                                End Using
                            Catch ex As Exception

                            End Try


                            Dim localfilename As String = labelpath & MyXMLDocument.GetElementsByTagName("PieceNumber")(0).InnerText & ".pdf"
                            ' Download(labelurl, localfilename)
                            Try
                                Using sw As New StreamWriter(labelpath & "ECSLOG.txt", True)
                                    sw.WriteLine("Local File Nama: " & localfilename)
                                End Using
                            Catch ex As Exception

                            End Try


                            Dim Data() As Byte = GetURLDataBin(labelurl)


                            Try
                                Using sw As New StreamWriter(labelpath & "ECSLOG.txt", True)
                                    sw.WriteLine("Got PDF in Bytes " & Data.Length)
                                End Using
                            Catch ex As Exception

                            End Try
                            Dim fstream As Stream = New FileStream(localfilename, FileMode.Create)
                            Dim bw As New BinaryWriter(fstream)
                            bw.Write(Data)
                            bw.Close()
                            fstream.Close()



                            Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(localfilename)

                            If form.Page.Width.ToString.StartsWith("841") Then
                                Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                                doc2.Options.CompressContentStreams = True
                                doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                                doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage

                                For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                                    Try
                                        Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()


                                        page.Width = 400
                                        page.Height = 600
                                        Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                        form.PageNumber = pagenumber

                                        Try





                                            If form.Page.Width.ToString.StartsWith("841") Then
                                                Dim rect1 As New PdfSharp.Drawing.XRect(-60, -10, 1120, 780)
                                                Try
                                                    If configXML.GetElementsByTagName("Reference1").Count > 0 Then
                                                        Dim xf As New PdfSharp.Drawing.XFont("Times New Roman", 10, PdfSharp.Drawing.XFontStyle.Bold)
                                                        graph1.DrawString(configXML.GetElementsByTagName("Reference1")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 330, 150)
                                                    ElseIf configXML.GetElementsByTagName("Reference2").Count > 0 Then
                                                        Dim xf As New PdfSharp.Drawing.XFont("Times New Roman", 10, PdfSharp.Drawing.XFontStyle.Bold)
                                                        graph1.DrawString(configXML.GetElementsByTagName("Reference2")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 190, 310)
                                                    End If
                                                Catch ex As Exception

                                                End Try

                                                graph1.DrawImage(form, rect1)
                                            Else
                                                Dim rect1 As New PdfSharp.Drawing.XRect(1, -10, 1120, 780)
                                                Try
                                                    If configXML.GetElementsByTagName("Reference1").Count > 0 Then
                                                        Dim xf As New PdfSharp.Drawing.XFont("Times New Roman", 10, PdfSharp.Drawing.XFontStyle.Bold)
                                                        Dim rect As New PdfSharp.Drawing.XRect(40, 100, 250, 220)
                                                        graph1.DrawString(configXML.GetElementsByTagName("Reference1")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 10, 200)
                                                    ElseIf configXML.GetElementsByTagName("Reference2").Count > 0 Then
                                                        Dim xf As New PdfSharp.Drawing.XFont("Times New Roman", 10, PdfSharp.Drawing.XFontStyle.Bold)
                                                        Dim rect As New PdfSharp.Drawing.XRect(40, 100, 250, 220)
                                                        graph1.DrawString(configXML.GetElementsByTagName("Reference2")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 10, 200)
                                                    End If
                                                Catch ex As Exception

                                                End Try
                                                graph1.DrawImage(form, rect1)
                                            End If
                                        Catch ex As Exception

                                        End Try

                                        'Dim rect1 As New PdfSharp.Drawing.XRect(1, -10, 1120, 780)
                                        'graph1.DrawImage(form, rect1)
                                    Catch ex As Exception


                                    End Try

                                Next

                                Dim str As String = localfilename
                                doc2.Save(str)
                                Try

                                    If globalprinter <> "" Then
                                        printername = globalprinter
                                    End If
                                Catch ex As Exception

                                End Try
                                printlabel(localfilename, printername)
                            Else

                                Try




                                    Dim parcelcount As Integer = 0
                                    Try
                                        parcelcount = MyXMLDocument.GetElementsByTagName("ns11:licensePlate").Count
                                    Catch ex As Exception
                                        parcelcount = MyXMLDocument.GetElementsByTagName("ns7:licensePlate").Count
                                    End Try
                                    'ns11:licensePlate

                                    Dim exindex As Integer = 1
                                    For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                                        For i As Integer = 0 To 2

                                            Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                                            doc2.Options.CompressContentStreams = True
                                            doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                                            doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage
                                            Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                                            page.Width = 400
                                            page.Height = 600
                                            Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                            form.PageNumber = pagenumber
                                            If i = 0 Then
                                                Dim rect1 As New PdfSharp.Drawing.XRect(-10, -30, 1190, 810)
                                                graph1.DrawImage(form, rect1)
                                                Try
                                                    If configXML.GetElementsByTagName("Reference1").Count > 0 Then
                                                        Dim xf As New PdfSharp.Drawing.XFont("Times New Roman", 10, PdfSharp.Drawing.XFontStyle.Bold)
                                                        Dim rect As New PdfSharp.Drawing.XRect(40, 100, 250, 220)
                                                        graph1.DrawString(configXML.GetElementsByTagName("Reference1")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 300, 140)
                                                        graph1.DrawString(configXML.GetElementsByTagName("Reference2")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 300, 152)
                                                    End If
                                                Catch ex As Exception

                                                End Try
                                                Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("PieceNumber")(0).InnerText & "_" & exindex & ".pdf"
                                                doc2.Save(str)
                                                'RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                            ElseIf i = 1 Then
                                                Dim rect1 As New PdfSharp.Drawing.XRect(-398, -30, 1192, 810)
                                                graph1.DrawImage(form, rect1)
                                                Try
                                                    If configXML.GetElementsByTagName("Reference1").Count > 0 Then
                                                        Dim xf As New PdfSharp.Drawing.XFont("Times New Roman", 10, PdfSharp.Drawing.XFontStyle.Bold)
                                                        Dim rect As New PdfSharp.Drawing.XRect(40, 100, 250, 220)
                                                        graph1.DrawString(configXML.GetElementsByTagName("Reference1")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 300, 140)
                                                        graph1.DrawString(configXML.GetElementsByTagName("Reference2")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 300, 152)
                                                    End If
                                                Catch ex As Exception

                                                End Try
                                                Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("PieceNumber")(0).InnerText & "_" & exindex & ".pdf"
                                                doc2.Save(str)
                                                ' RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")
                                            ElseIf i = 2 Then
                                                Dim rect1 As New PdfSharp.Drawing.XRect(-786, -30, 1190, 800)
                                                graph1.DrawImage(form, rect1)
                                                Try
                                                    If configXML.GetElementsByTagName("Reference1").Count > 0 Then
                                                        Dim xf As New PdfSharp.Drawing.XFont("Times New Roman", 10, PdfSharp.Drawing.XFontStyle.Bold)
                                                        Dim rect As New PdfSharp.Drawing.XRect(40, 100, 250, 220)
                                                        graph1.DrawString(configXML.GetElementsByTagName("Reference1")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 300, 140)
                                                        graph1.DrawString(configXML.GetElementsByTagName("Reference2")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 300, 152)
                                                    End If
                                                Catch ex As Exception

                                                End Try
                                                Dim str As String = labelpath & MyXMLDocument.GetElementsByTagName("PieceNumber")(0).InnerText & "_" & exindex & ".pdf"
                                                doc2.Save(str)
                                                'RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")

                                            End If
                                            exindex = exindex + 1
                                            If exindex = parcelcount + 1 Then Exit For

                                        Next

                                    Next

                                    Try
                                        If globalprinter <> "" Then
                                            printername = globalprinter
                                        End If
                                    Catch ex As Exception
                                    End Try

                                    For li As Integer = 0 To parcelcount - 1
                                        localfilename = labelpath & MyXMLDocument.GetElementsByTagName("PieceNumber")(0).InnerText & "_" & li + 1 & ".pdf"
                                        printlabel(localfilename, printername)
                                    Next


                                Catch ex As Exception

                                End Try
                            End If










                            'Try
                            '    Using sw As New StreamWriter(labelpath & "ECSLOG.txt", True)
                            '        sw.WriteLine("Local file created :  " & localfilename)
                            '        sw.WriteLine("Convert Local File to base 64")
                            '    End Using
                            'Catch ex As Exception

                            'End Try

                            'Dim fs As New FileStream(localfilename, FileMode.Open, FileAccess.Read)
                            'Dim filebytes As Byte() = New Byte(fs.Length - 1) {}
                            'fs.Read(filebytes, 0, Convert.ToInt32(fs.Length))








                            'Dim response As String = "<response>" & vbCrLf

                            'response = response & "<ShipmentNumber>" & MyXMLDocument.GetElementsByTagName("ShipmentNumber")(0).InnerText & "</ShipmentNumber>" & vbCrLf

                            'response = response & "<PieceNumber>" & MyXMLDocument.GetElementsByTagName("PieceNumber")(0).InnerText & "</PieceNumber>" & vbCrLf
                            ''response = response & encodedData
                            ''response = response & "<Carrier>PUROLATOR</Carrier>" & vbCrLf
                            'response = response & "</response>"

                            'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar)
                            '    sw.Write(response)
                            'End Using
                        End If
                    Catch ex As Exception
                    End Try
                    Return Result



                End If
                '


            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim objXML As New XmlDocument
                Dim readStream As StreamReader = New StreamReader(objHTTPRes.GetResponseStream())
                Dim Result As String = readStream.ReadToEnd()

                Try
                    objXML.Load(Result)

                    Dim s As String = Result
                    s.Replace("><", ">" & vbCrLf & "<")

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(s)
                    End Using
                Catch ex1 As Exception



                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response>" & vbCrLf & "<Error>" & Result & "</Error>" & vbCrLf & "</Response>")
                        sw.Dispose()
                    End Using
                End Try

            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try




        Return ""
    End Function


    Public Function removeSplcharactersXML(ByVal strvalue As String) As String
        Dim sshiptophone As String = ""
        sshiptophone = strvalue
        sshiptophone = sshiptophone.Replace("&", "&amp;")
        sshiptophone = sshiptophone.Replace("""", "&quot;")
        sshiptophone = sshiptophone.Replace("'", "&apos;")
        sshiptophone = sshiptophone.Replace("Ä", "&#196;")
        sshiptophone = sshiptophone.Replace("ä", "&#228;")
        sshiptophone = sshiptophone.Replace("É", "&#201;")
        sshiptophone = sshiptophone.Replace("é", "&#233;")
        sshiptophone = sshiptophone.Replace("Ö", "&#214;")
        sshiptophone = sshiptophone.Replace("ö", "&#246;")
        sshiptophone = sshiptophone.Replace("Ü", "&#220;")
        sshiptophone = sshiptophone.Replace("ü", "&#252;")
        sshiptophone = sshiptophone.Replace("ß", "&#223;")
        sshiptophone = sshiptophone.Replace("«", "&#171;")
        sshiptophone = sshiptophone.Replace("»", "&#187;")
        sshiptophone = sshiptophone.Replace("€", "&#128;")
        sshiptophone = sshiptophone.Replace("£", "&#163;")
        sshiptophone = sshiptophone.Replace("°", "&#176;")
        sshiptophone = sshiptophone.Replace("®", "&#174;")
        Return sshiptophone
    End Function

    Public Function processRequest_New(ByVal sxml As String, ByVal tar As String)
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
        Dim printername As String = ""
        Dim ContentType As String = "text/xml;charset=UTF-8"
        Dim SOAPActionURL As String = "http://www.ax4.com/ws/4480/DHL/ShipmentService/"
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)
        Dim userid As String = ""
        Dim pwd As String = ""
        Dim configXML As New XmlDocument
        Dim AX4ShipmentNo As String = ""
        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception
            End Try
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
        Catch ex As Exception

        End Try


        Try

            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            myRequest.Method = "POST"
            Try
                myRequest.ContentType = ContentType
            Catch ex As Exception
                myRequest.ContentType = "text/xml;charset=UTF-8"
            End Try
            myRequest.Headers.Add("SOAPAction", SOAPActionURL)
            Dim upid As String = networkid & ":" & networkpassword
            Dim authBytes As Byte() = Encoding.UTF8.GetBytes(upid.ToCharArray())
            myRequest.Headers("Authorization") = "Basic " & Convert.ToBase64String(authBytes)
            myRequest.AllowAutoRedirect = True
            'myRequest.Connection = "Keep-Alive"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
            '   myRequest.ContentLength = SomeBytes.Length
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            Try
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
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar)
                            sw.Write(Result)
                        End Using
                    Catch ex As Exception
                    End Try

                    'Error handling
                    Try
                        If MyXMLDocument.GetElementsByTagName("Errormessage")(0).InnerText <> "" Then

                            Dim resp As String = ""
                            For x As Integer = 0 To MyXMLDocument.GetElementsByTagName("Errormessage").Count - 1
                                resp = "<Error>" & MyXMLDocument.GetElementsByTagName("Errormessage")(x).InnerText & "</Error>" & resp & vbCrLf
                            Next

                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar)
                                sw.Write("<response>" & vbCrLf & resp & vbCrLf & "</response>")
                            End Using

                        End If

                    Catch ex As Exception
                    End Try



                    'Success processing

                    Try
                        AX4ShipmentNo = MyXMLDocument.GetElementsByTagName("AX4ShipmentNo")(0).InnerText
                    Catch ex As Exception

                    End Try
                    If AX4ShipmentNo <> "" Then

                        Dim strRequest As String = ""
                        Dim ResultUSPS As String = ""
                        Dim mxml As New XmlDocument

                        strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:dhl=""https://www.ax4.com/ws/DHL"">" & vbCrLf
                        strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
                        strRequest = strRequest & "<soapenv:Body>" & vbCrLf
                        strRequest = strRequest & "<dhl:DHL_DocumentsRequest>" & vbCrLf
                        strRequest = strRequest & "<DocumentType>" & vbCrLf
                        '  <!--You have a CHOICE of the next 2 items at this level-->
                        strRequest = strRequest & "<Barcode>" & vbCrLf
                        strRequest = strRequest & "<PageSize>A6</PageSize>" & vbCrLf
                        '<!--1 or more repetitions:-->
                        strRequest = strRequest & "<AX4ShipmentNo>" & AX4ShipmentNo & "</AX4ShipmentNo>" & vbCrLf
                        strRequest = strRequest & "</Barcode>" & vbCrLf
                        strRequest = strRequest & "</DocumentType>" & vbCrLf
                        strRequest = strRequest & "</dhl:DHL_DocumentsRequest>" & vbCrLf
                        strRequest = strRequest & "</soapenv:Body>" & vbCrLf
                        strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf

                        Try
                            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                            myRequest.Method = "POST"
                            Try
                                myRequest.ContentType = ContentType
                            Catch ex As Exception
                                myRequest.ContentType = "text/xml;charset=UTF-8"
                            End Try
                            myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                            Dim authBytes1 As Byte() = Encoding.UTF8.GetBytes(upid.ToCharArray())
                            myRequest.Headers("Authorization") = "Basic " & Convert.ToBase64String(authBytes1)
                            myRequest.AllowAutoRedirect = True
                            'myRequest.Connection = "Keep-Alive"

                            myRequest.ContentLength = strRequest.Length
                            Dim RequestStream2 As Stream = myRequest.GetRequestStream()
                            Dim SomeBytes2() As Byte = Encoding.UTF8.GetBytes(strRequest)
                            RequestStream2.Write(SomeBytes2, 0, SomeBytes2.Length)
                            RequestStream2.Close()

                            Dim MyXMLDocument1 As System.Xml.XmlDocument
                            Try
                                Dim myResponse1 As HttpWebResponse = Nothing
                                Try
                                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                                Catch ex As Exception
                                End Try
                                myResponse1 = CType(myRequest.GetResponse(), HttpWebResponse)
                                If myResponse1.StatusCode = HttpStatusCode.OK Then

                                    Dim ReceiveStream1 As Stream = myResponse1.GetResponseStream()
                                    Dim encode1 As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                                    Dim readStream1 As StreamReader = New StreamReader(ReceiveStream1)
                                    Dim Result1 As String = readStream1.ReadToEnd()
                                    MyXMLDocument1 = New System.Xml.XmlDocument
                                    MyXMLDocument1.LoadXml(Result1)
                                End If

                                Dim labelurl As String = MyXMLDocument1.GetElementsByTagName("Barcodes")(0).InnerText
                                Try
                                    Using sw As New StreamWriter(labelpath & "ECSLOG.txt", True)
                                        sw.WriteLine("Label Url: " & labelurl)
                                    End Using
                                Catch ex As Exception

                                End Try
                                Dim localfilename1 As String = labelpath & "org_" & AX4ShipmentNo & ".pdf"
                                Dim localfilename As String = labelpath & AX4ShipmentNo & ".pdf"
                                Try
                                    Using sw As New StreamWriter(labelpath & "ECSLOG.txt", True)
                                        sw.WriteLine("Local File Nama: " & localfilename)
                                    End Using
                                Catch ex As Exception

                                End Try

                                If urlstring.Contains("32511") Then
                                    Dim base64byte() As Byte = Convert.FromBase64String(labelurl)
                                    Dim obj As FileStream = File.Create(localfilename)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                Else
                                    Dim base64byte() As Byte = Convert.FromBase64String(labelurl)
                                    Dim obj As FileStream = File.Create(localfilename1)
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    Try
                                        Dim graph1 As PdfSharp.Drawing.XGraphics
                                        Dim form1 As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(localfilename1)
                                        Dim box As XRect
                                        Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                                        doc2.Options.CompressContentStreams = True
                                        doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                                        doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage
                                        Dim PAGENO As Integer = 1
                                        For pagenumber As Integer = 1 To MyXMLDocument.GetElementsByTagName("NVE").Count
                                            Dim page As PdfSharp.Pdf.PdfPage = doc2.AddPage()
                                            page.Width = form1.Height
                                            page.Height = form1.Width

                                            'PdfPage page = outputDocument.AddPage();
                                            page.Orientation = PdfSharp.PageOrientation.Portrait

                                            Dim rotate As Integer = page.Elements.GetInteger("/Rotate")
                                            graph1 = XGraphics.FromPdfPage(page)
                                            If pagenumber Mod 2 = 0 Then
                                                Try
                                                    PAGENO = PAGENO + 1
                                                    'Dim page1 As PdfSharp.Pdf.PdfPage = doc2.AddPage()
                                                    'graph1 = XGraphics.FromPdfPage(page1)
                                                    box = New XRect(-10, 120, form1.Page.Width.Value + 10, form1.Page.Height.Value + 10)
                                                    form1.Page.Rotate = 270
                                                    graph1.DrawImage(form1, box)
                                                Catch ex As Exception
                                                End Try
                                                form1.PageNumber = PAGENO
                                            Else
                                                PAGENO = PAGENO + 1
                                                Try
                                                    box = New XRect(-10, 120, form1.Page.Width.Value + 10, form1.Page.Height.Value + 10)
                                                    form1.Page.Rotate = 270
                                                    graph1.DrawImage(form1, box)
                                                Catch ex As Exception

                                                End Try
                                                form1.PageNumber = PAGENO
                                            End If

                                        Next
                                        doc2.Save(localfilename)
                                        doc2.Dispose()

                                        Try
                                            If System.IO.File.Exists(localfilename1) Then System.IO.File.Delete(localfilename1)
                                            writelog("Deleted existing PDF.")
                                        Catch ex As Exception
                                        End Try
                                    Catch ex As Exception

                                    End Try
                                End If
                                Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(localfilename)
                                Try
                                    Dim parcelcount As Integer = 0
                                    Try
                                        parcelcount = MyXMLDocument.GetElementsByTagName("NVE").Count
                                    Catch ex As Exception
                                        parcelcount = 1
                                    End Try
                                    Dim exindex As Integer = 1
                                    For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                                        Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                                        doc2.Options.CompressContentStreams = True
                                        doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                                        doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage
                                        Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                                        page.Width = form.Width
                                        page.Height = form.Height
                                        Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                        form.PageNumber = pagenumber
                                        Dim rect1 As New PdfSharp.Drawing.XRect(0, 0, form.Page.Width.Value, form.Page.Height.Value)
                                        graph1.DrawImage(form, rect1)
                                        Try
                                            If configXML.GetElementsByTagName("Reference1").Count > 0 Then
                                                Dim xf As New PdfSharp.Drawing.XFont("Times New Roman", 10, PdfSharp.Drawing.XFontStyle.Bold)
                                                Dim rect As New PdfSharp.Drawing.XRect(40, 100, 250, 220)
                                                graph1.DrawString(configXML.GetElementsByTagName("Reference1")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 300, 140)
                                                graph1.DrawString(configXML.GetElementsByTagName("Reference2")(0).InnerText, xf, PdfSharp.Drawing.XBrushes.Black, 300, 152)
                                            End If
                                        Catch ex As Exception

                                        End Try
                                        Dim str As String = labelpath & AX4ShipmentNo & "_" & exindex & ".pdf"
                                        doc2.Save(str)
                                        'RunExecutable(strPdfEXE, "/t """ & str & """ """ & printerid & """")

                                        exindex = exindex + 1
                                        If exindex = parcelcount + 1 Then Exit For

                                    Next
                                    Try
                                        If globalprinter <> "" Then
                                            printername = globalprinter
                                        End If
                                    Catch ex As Exception
                                    End Try
                                    For li As Integer = 0 To parcelcount - 1
                                        localfilename = labelpath & AX4ShipmentNo & "_" & li + 1 & ".pdf"
                                        printlabel(localfilename, printername)
                                    Next
                                Catch ex As Exception

                                End Try

                            Catch ex As Exception

                            End Try
                        Catch ex As Exception

                        End Try
                    Else

                    End If
                    Return Result
                End If
            Catch e As WebException
                Dim objHTTPRes As HttpWebResponse = e.Response
                Dim objXML As New XmlDocument
                Dim readStream As StreamReader = New StreamReader(objHTTPRes.GetResponseStream())
                Dim Result As String = readStream.ReadToEnd()

                Try
                    Result = Result.Replace("ns2:", "")
                    Result = Result.Replace("S:", "")
                    Result = Result.Replace("<?xml version='1.0' encoding='UTF-8'?>", "")
                    Result = Result.Replace("<Fault xmlns:ns4=""http://www.w3.org/2003/05/soap-envelope"">", "<Fault>")
                    Result = Result.Replace("<Envelope xmlns:S=""http://schemas.xmlsoap.org/soap/envelope/"">", "<Envelope>")
                    Result = Result.Replace("<DHL_ShipmentReject xmlns:ns2=""https://www.ax4.com/ws/DHL"">", "<DHL_ShipmentReject>")
                    objXML.LoadXml(Result)
                    Dim s As String = Result
                    s.Replace("><", ">" & vbCrLf & "<")
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(s)
                    End Using
                Catch ex1 As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response>" & vbCrLf & "<Error>" & Result & "</Error>" & vbCrLf & "</Response>")
                        sw.Dispose()
                    End Using
                End Try
            Catch ex As Exception
                ex.Message.ToString()
            End Try
            Return ""
        Catch e As WebException

            Dim objHTTPRes As HttpWebResponse = e.Response


            Dim objXML As New XmlDocument
            Dim readStream As StreamReader = New StreamReader(objHTTPRes.GetResponseStream())
            Dim Result As String = readStream.ReadToEnd()

            Try
                objXML.Load(Result)

                Dim s As String = Result
                s.Replace("><", ">" & vbCrLf & "<")

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(s)
                End Using
            Catch ex1 As Exception



                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<Error>" & Result & "</Error>" & vbCrLf & "</Response>")
                    sw.Dispose()
                End Using
            End Try

        Catch ex As Exception
            ex.Message.ToString()
        End Try
        Return ""
    End Function

    Public Function processRequest_EOD(ByVal sxml As String, ByVal tar As String)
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
        Dim printername As String = ""
        Dim ContentType As String = "text/xml;charset=UTF-8"
        Dim SOAPActionURL As String = "http://www.ax4.com/ws/4480/DHL/ShipmentService/"
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)
        Dim userid As String = ""
        Dim pwd As String = ""
        Dim configXML As New XmlDocument
        Dim AX4LoadinglistNo As String = ""
        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception
            End Try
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
        Catch ex As Exception

        End Try


        Try

            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            myRequest.Method = "POST"
            Try
                myRequest.ContentType = ContentType
            Catch ex As Exception
                myRequest.ContentType = "text/xml;charset=UTF-8"
            End Try
            myRequest.Headers.Add("SOAPAction", SOAPActionURL)
            Dim upid As String = networkid & ":" & networkpassword
            Dim authBytes As Byte() = Encoding.UTF8.GetBytes(upid.ToCharArray())
            myRequest.Headers("Authorization") = "Basic " & Convert.ToBase64String(authBytes)
            myRequest.AllowAutoRedirect = True
            'myRequest.Connection = "Keep-Alive"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
            '   myRequest.ContentLength = SomeBytes.Length
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            Try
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
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar)
                            sw.Write(Result)
                        End Using
                    Catch ex As Exception
                    End Try

                    'Error handling
                    Try
                        If MyXMLDocument.GetElementsByTagName("Errormessage")(0).InnerText <> "" Then

                            Dim resp As String = ""
                            For x As Integer = 0 To MyXMLDocument.GetElementsByTagName("Errormessage").Count - 1
                                resp = "<Error>" & MyXMLDocument.GetElementsByTagName("Errormessage")(x).InnerText & "</Error>" & resp & vbCrLf
                            Next

                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar)
                                sw.Write("<response>" & vbCrLf & resp & vbCrLf & "</response>")
                            End Using
                        End If
                    Catch ex As Exception
                    End Try

                    'Success processing

                    Try
                        AX4LoadinglistNo = MyXMLDocument.GetElementsByTagName("AX4ManifestNo")(0).InnerText
                    Catch ex As Exception

                    End Try
                    If AX4LoadinglistNo <> "" Then

                        Dim strRequest As String = ""
                        Dim ResultUSPS As String = ""
                        Dim mxml As New XmlDocument

                        strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:dhl=""https://www.ax4.com/ws/DHL"">" & vbCrLf
                        strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
                        strRequest = strRequest & "<soapenv:Body>" & vbCrLf
                        strRequest = strRequest & "<dhl:DHL_DocumentsRequest>" & vbCrLf
                        strRequest = strRequest & "<DocumentType>" & vbCrLf
                        '  <!--You have a CHOICE of the next 2 items at this level-->
                        strRequest = strRequest & "<Loadinglist>" & vbCrLf
                        strRequest = strRequest & "<Language>en</Language>" & vbCrLf
                        '<!--1 or more repetitions:-->
                        strRequest = strRequest & "<AX4LoadinglistNo>" & AX4LoadinglistNo & "</AX4LoadinglistNo>" & vbCrLf
                        strRequest = strRequest & "</Loadinglist>" & vbCrLf
                        strRequest = strRequest & "</DocumentType>" & vbCrLf
                        strRequest = strRequest & "</dhl:DHL_DocumentsRequest>" & vbCrLf
                        strRequest = strRequest & "</soapenv:Body>" & vbCrLf
                        strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf

                        Try
                            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
                            myRequest.Method = "POST"
                            Try
                                myRequest.ContentType = ContentType
                            Catch ex As Exception
                                myRequest.ContentType = "text/xml;charset=UTF-8"
                            End Try
                            myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                            Dim authBytes1 As Byte() = Encoding.UTF8.GetBytes(upid.ToCharArray())
                            myRequest.Headers("Authorization") = "Basic " & Convert.ToBase64String(authBytes1)
                            myRequest.AllowAutoRedirect = True
                            'myRequest.Connection = "Keep-Alive"

                            myRequest.ContentLength = strRequest.Length
                            Dim RequestStream2 As Stream = myRequest.GetRequestStream()
                            Dim SomeBytes2() As Byte = Encoding.UTF8.GetBytes(strRequest)
                            RequestStream2.Write(SomeBytes2, 0, SomeBytes2.Length)
                            RequestStream2.Close()

                            Dim MyXMLDocument1 As System.Xml.XmlDocument
                            Try
                                Dim myResponse1 As HttpWebResponse = Nothing
                                Try
                                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                                Catch ex As Exception
                                End Try
                                myResponse1 = CType(myRequest.GetResponse(), HttpWebResponse)
                                If myResponse1.StatusCode = HttpStatusCode.OK Then

                                    Dim ReceiveStream1 As Stream = myResponse1.GetResponseStream()
                                    Dim encode1 As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                                    Dim readStream1 As StreamReader = New StreamReader(ReceiveStream1)
                                    Dim Result1 As String = readStream1.ReadToEnd()
                                    MyXMLDocument1 = New System.Xml.XmlDocument
                                    MyXMLDocument1.LoadXml(Result1)
                                End If
                                Dim labelurl As String = MyXMLDocument1.GetElementsByTagName("LoadinglistDocument")(0).InnerText
                                Dim localfilename As String = labelpath & "EOD_" & AX4LoadinglistNo & ".pdf"
                                Dim base64byte() As Byte = Convert.FromBase64String(labelurl)
                                Dim obj As FileStream = File.Create(localfilename)
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()
                            Catch e As WebException
                                Dim objHTTPRes As HttpWebResponse = e.Response
                                Dim objXML As New XmlDocument
                                Dim readStream1 As StreamReader = New StreamReader(objHTTPRes.GetResponseStream())
                                Dim Result1 As String = readStream1.ReadToEnd()
                                Try
                                    objXML.LoadXml(Result1)
                                    Dim s As String = Result1
                                    s.Replace("><", ">" & vbCrLf & "<")
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(s)
                                    End Using
                                Catch ex1 As Exception
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write("<Response>" & vbCrLf & "<Error>" & Result1 & "</Error>" & vbCrLf & "</Response>")
                                        sw.Dispose()
                                    End Using
                                End Try
                            Catch ex As Exception
                                ex.Message.ToString()
                            End Try
                        Catch ex As Exception

                        End Try
                    Else

                    End If
                    Return Result
                End If
            Catch e As WebException
                Dim objHTTPRes As HttpWebResponse = e.Response
                Dim objXML As New XmlDocument
                Dim readStream As StreamReader = New StreamReader(objHTTPRes.GetResponseStream())
                Dim Result As String = readStream.ReadToEnd()

                Try
                    Result = Result.Replace("ns2:", "")
                    Result = Result.Replace("S:", "")
                    Result = Result.Replace("<?xml version='1.0' encoding='UTF-8'?>", "")
                    Result = Result.Replace("<Fault xmlns:ns4=""http://www.w3.org/2003/05/soap-envelope"">", "<Fault>")
                    Result = Result.Replace("<Envelope xmlns:S=""http://schemas.xmlsoap.org/soap/envelope/"">", "<Envelope>")
                    Result = Result.Replace("<DHL_ManifestReject xmlns:ns2=""https://www.ax4.com/ws/DHL"">", "<DHL_ManifestReject>")
                    objXML.LoadXml(Result)
                    Dim s As String = Result
                    s.Replace("><", ">" & vbCrLf & "<")
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(s)
                    End Using
                Catch ex1 As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response>" & vbCrLf & "<Error>" & Result & "</Error>" & vbCrLf & "</Response>")
                        sw.Dispose()
                    End Using
                End Try
            Catch ex As Exception
                ex.Message.ToString()
            End Try
            Return ""
        Catch e As WebException

            Dim objHTTPRes As HttpWebResponse = e.Response


            Dim objXML As New XmlDocument
            Dim readStream As StreamReader = New StreamReader(objHTTPRes.GetResponseStream())
            Dim Result As String = readStream.ReadToEnd()
            Try
                objXML.LoadXml(Result)
                Dim s As String = Result
                s.Replace("><", ">" & vbCrLf & "<")
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(s)
                End Using
            Catch ex1 As Exception
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<Error>" & Result & "</Error>" & vbCrLf & "</Response>")
                    sw.Dispose()
                End Using
            End Try
        Catch ex As Exception
            ex.Message.ToString()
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

            'Dim pdfsleeptime As Integer = 10000

            'Try
            '    Using sr As New StreamReader(lookupfolder & "Shipping\Printers\ADOBEPDF.txt")
            '        pdfsleeptime = sr.ReadLine
            '    End Using
            'Catch ex As Exception

            'End Try
            'System.Threading.Thread.Sleep(pdfsleeptime)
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

    Public Function GetURLDataBin(ByVal URL As String,
        Optional ByRef UserName As String = "",
        Optional ByRef Password As String = "") As Byte()
        Dim Req As HttpWebRequest
        Dim SourceStream As System.IO.Stream
        Dim Response As HttpWebResponse
        Dim TempStream As New MemoryStream
        Try
            'Ignore bad https certificates - expired, untrusted, bad name, etc.   
            'ServicePointManager.CertificatePolicy = New MyAcceptCertificatePolicy

            'create a web request to the URL   
            Req = HttpWebRequest.Create(URL)





            'get a response from web site   
            Response = Req.GetResponse()

            'Source stream with requested document   
            SourceStream = Response.GetResponseStream()

            'SourceStream has no ReadAll, so we must read data block-by-block   
            'Temporary Buffer and block size   
            Dim Buffer(4096) As Byte, BlockSize As Integer

            'Memory stream to store data   

            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0

            'return the document binary data   
            Return TempStream.ToArray()
        Catch ex As Exception

        Finally
            'grrr... Using is great, but the command is not in VB.Net   
            'SourceStream.Close()
            'Response.Close()
        End Try
        Return TempStream.ToArray()
    End Function



    Public Sub Download(ByVal strURLFileandPath As [String], ByVal strFileSaveFileandPath As [String])
        Try
            Dim wr As HttpWebRequest = DirectCast(WebRequest.Create(strURLFileandPath), HttpWebRequest)
            Dim ws As HttpWebResponse = DirectCast(wr.GetResponse(), HttpWebResponse)
            Dim str As Stream = ws.GetResponseStream()
            Dim inBuf As Byte() = New Byte(99999) {}
            Dim bytesToRead As Integer = CInt(inBuf.Length)
            Dim bytesRead As Integer = 0
            While bytesToRead > 0
                Dim n As Integer = str.Read(inBuf, bytesRead, bytesToRead)
                If n = 0 Then
                    Exit While
                End If
                bytesRead += n
                bytesToRead -= n
            End While
            Dim fstr As New FileStream(strFileSaveFileandPath, FileMode.OpenOrCreate, FileAccess.Write)
            fstr.Write(inBuf, 0, bytesRead)
            str.Close()
            fstr.Close()
        Catch ex As Exception
        End Try
    End Sub


End Class
