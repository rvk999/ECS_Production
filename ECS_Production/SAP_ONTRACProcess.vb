Imports System.Net
Imports System.IO
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Imports System.Security.Cryptography.X509Certificates
Imports System.Net.Security
Imports System.Text
Public Class SAP_ONTRACProcess

    Public PrintDocument2 As New PrintDocument
    Public carrier As String = "ONTRAC"
    Public printstr As String = ""
    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Try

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
            Dim SOAPActionURL As String = ""
            Dim ContentType As String = ""
            Dim processURLOnly As String = ""
            Dim parameter As String = ""
            Dim autherization As String = ""
            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)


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
            Catch ex As Exception

            End Try


            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            Try
                If proxyaddress <> "" Then
                    Dim pno As Integer = Val(portno)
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
            End Try 'Creat

            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/x-www-form-urlencoded"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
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
                Try
                    Result = Result.Replace("&#xD;", "")
                Catch ex As Exception

                End Try
                Dim MyXMLDocument As System.Xml.XmlDocument
                MyXMLDocument = New System.Xml.XmlDocument
                MyXMLDocument.LoadXml(Result)


                If MyXMLDocument.GetElementsByTagName("Label").Count > 0 Then
                    If MyXMLDocument.GetElementsByTagName("Label")(0).InnerText <> "" Then
                        If tar.ToUpper.Contains("ZPL") Then
                            Dim rd As New RawPrinterHelper
                            Try
                                If globalprinter <> "" Then
                                    RawPrinterHelper.printgltl(globalprinter, MyXMLDocument.GetElementsByTagName("Label")(0).InnerText)
                                    Using sw As New StreamWriter(labelpath & MyXMLDocument.GetElementsByTagName("Tracking")(0).InnerText & ".txt", True)
                                        sw.WriteLine(MyXMLDocument.GetElementsByTagName("Label")(0).InnerText)
                                    End Using
                                Else

                                    RawPrinterHelper.printgltl(printerid, MyXMLDocument.GetElementsByTagName("Label")(0).InnerText)
                                    Using sw As New StreamWriter(labelpath & MyXMLDocument.GetElementsByTagName("Tracking")(0).InnerText & ".txt", True)
                                        sw.WriteLine(MyXMLDocument.GetElementsByTagName("Label")(0).InnerText)
                                    End Using

                                End If

                            Catch ex As Exception

                            End Try
                        ElseIf tar.ToUpper.Contains("PDF") Then
                            Dim imgdata As String = MyXMLDocument.GetElementsByTagName("Label")(0).InnerText
                            Dim base64byte() As Byte = Convert.FromBase64String(imgdata)
                            Dim obj As FileStream = File.Create(labelpath & "org_" & MyXMLDocument.GetElementsByTagName("Tracking")(0).InnerText & ".pdf")
                            obj.Write(base64byte, 0, base64byte.Length)
                            obj.Close()
                            obj.Dispose()
                            printstr = labelpath & "org_" & MyXMLDocument.GetElementsByTagName("Tracking")(0).InnerText & ".pdf"
                        Else
                            PrintLabels(sxml, Result)
                        End If

                    End If
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar)
                        sw.WriteLine(Result)
                    End Using
                End If

            End If


        Catch e As WebException

            Dim objHTTPRes As HttpWebResponse = e.Response
            Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
            Dim readStream As StreamReader = New StreamReader(ReceiveStream)
            Dim Result As String = readStream.ReadToEnd()
            MsgBox(Result)
        Catch ex As Exception
            MsgBox("EXCEPTION IS : " & ex.Message)
        End Try
        Return ""
    End Function

    Public Function PrintLabels(ByVal req As String, ByVal res As String)
        Try
            AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
        Catch ex As Exception

        End Try
        Dim strPrinterID As String = ""
        Dim strReq As String = req
        Dim strRes As String = res
        Dim reqxml As New XmlDocument
        Dim ResXml As New XmlDocument
        Dim bmpImage As System.Drawing.Bitmap
        Dim imglogo As System.Drawing.Bitmap = Nothing
        Try
            'imglogo = system.Drawing.Bitmap.FromFile(Application.StartupPath & "\CP_RGB_E.jpg") 'DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/images/CP_RGB_E.jpg")), system.Drawing.Bitmap)
            'imglogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\OnTracLogo.jpg")
            imglogo = System.Drawing.Bitmap.FromFile("OnTracLogo.jpg")
        Catch ex As Exception
        End Try
        reqxml.LoadXml(strReq)
        Try
            strPrinterID = reqxml.GetElementsByTagName("PrinterID")(0).InnerText
        Catch ex As Exception

        End Try


        ResXml.LoadXml(strRes)
        Dim myXMLNodeList As XmlNodeList = reqxml.SelectNodes("OntracShipmentRequest/Package")
        For i As Integer = 0 To ResXml.GetElementsByTagName("Tracking").Count - 1
            Dim strExportFile As String = labelpath & ResXml.GetElementsByTagName("Tracking")(i).InnerText.ToString() & ".GIF"
            bmpImage = New System.Drawing.Bitmap(1, 1)
            Dim MySmallFont As New Font("Arial", 21, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 27, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyLargeFont As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFont As New Font("Arial", 39, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFoot As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont As New Font("Tahoma", 30, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyBoldFont As New Font("Tahoma", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyBoldFontTo As New Font("Arial", 30, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyBoldFontToBold As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(1200, 1800))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)

            Dim mypen As New Pen(Color.Black, 2)
            MyGraphics.DrawRectangle(mypen, 5, 5, 1190, 1790)

            Dim logofont1 As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            MyGraphics.DrawString("OnTrac", logofont1, New SolidBrush(Color.Black), 850, 20)
            Dim logofont2 As New Font("Arial", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            MyGraphics.DrawString("800.334.5000", logofont2, New SolidBrush(Color.Black), 814, 90)
            Dim logofont3 As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            MyGraphics.DrawString("ontrac.com", logofont3, New SolidBrush(Color.Black), 860, 140)




            Dim shipperxml As XmlDocument = New XmlDocument()
            shipperxml.LoadXml(reqxml.GetElementsByTagName("shipper")(0).OuterXml.ToString())
            Dim Recievexml As XmlDocument = New XmlDocument()
            Recievexml.LoadXml(reqxml.GetElementsByTagName("consignee")(0).OuterXml.ToString())

            ' MyGraphics.DrawImage(imglogo, 700, 40, 350, 200)
            'MyGraphics.DrawString((i + 1) & " of " & myXMLNodeList.Count, MyHeaderFont, New SolidBrush(Color.Black), 650, 20)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Name")(0).InnerText.ToString().ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 20, 20)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Phone")(0).InnerText.ToString(), MyMediumFont, New SolidBrush(Color.Black), 20, 58)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Addr1")(0).InnerText.ToString().ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 20, 96)
            MyGraphics.DrawString(((shipperxml.GetElementsByTagName("City")(0).InnerText.ToString().ToUpper() + " " + shipperxml.GetElementsByTagName("State")(0).InnerText.ToString().ToUpper() & " ") + shipperxml.GetElementsByTagName("Zip")(0).InnerText.ToString().ToUpper() & " "), MyFont, New SolidBrush(Color.Black), 20, 134)
            '****************************************************************************************** 
            '<BUGFIX 0179 by Hari on 27-02-2009> : Ship To phone number is printing beside of company 


            Dim tofont As New Font("Arial", 39, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim tofont_b As New Font("Arial", 39, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            MyGraphics.DrawString("SHIP TO:", logofont2, New SolidBrush(Color.Black), 20, 250)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Name")(0).InnerText.ToString().ToUpper(), tofont, New SolidBrush(Color.Black), 20, 330)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Contact")(0).InnerText.ToString().ToUpper(), tofont, New SolidBrush(Color.Black), 20, 370)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Addr1")(0).InnerText.ToString(), tofont, New SolidBrush(Color.Black), 20, 410)
            ' MyGraphics.DrawString(Recievexml.GetElementsByTagName("Address")(0).InnerText.ToString(), tofont, New SolidBrush(Color.Black), 20, 360)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("City")(0).InnerText.ToString() & ", " & Recievexml.GetElementsByTagName("State")(0).InnerText.ToString() & " " & Recievexml.GetElementsByTagName("Zip")(0).InnerText.ToString(), tofont_b, New SolidBrush(Color.Black), 20, 470)

            'MyGraphics.FillRectangle(Brushes.Black, 800, 330, 140, 70)
            'MyGraphics.DrawString(ResXml.GetElementsByTagName("SortCode")(i).InnerText.ToString(), MyLargeFont, Brushes.White, 800, 330)

            Dim myBrush As New System.Drawing.SolidBrush(System.Drawing.Color.Black)
            MyGraphics.FillRectangle(myBrush, New Rectangle(5, 670, 1195, 120))


            myBrush = New System.Drawing.SolidBrush(System.Drawing.Color.White)
            MyGraphics.FillRectangle(myBrush, New Rectangle(5, 675, 910, 110))

            MyGraphics.DrawString(GetServiceName(reqxml.GetElementsByTagName("Service")(i).InnerText.ToString()), logofont2, New SolidBrush(Color.Black), 40, 685)


            Dim STOREFONT As New Font("Arial", 75, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            MyGraphics.DrawString(ResXml.GetElementsByTagName("SortCode")(i).InnerText.ToString(), STOREFONT, Brushes.White, 945, 675)



            Dim img As System.Drawing.Bitmap = Nothing
            Dim strTrackno As String = ""

            strTrackno = ResXml.GetElementsByTagName("Tracking")(i).InnerText.ToString()


            Dim b As New BarcodeLib.Barcode.Linear.Linear
            b.ShowText = False
            b.Data = strTrackno
            b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
            b.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Inch
            b.BarWidth = 0.083
            b.BarHeight = 3.2
            'b.Format = System.Drawing.Imaging.ImageFormat.Gif
            Try
                Dim imgPONO1 As System.Drawing.Image
                imgPONO1 = DirectCast(b.drawBarcode(), System.Drawing.Image)
                ';MyGraphics.DrawImage(imgPONO1, 100, 570, 600, 230)


                MyGraphics.DrawImage(imgPONO1, 140, 870)
            Catch ex As Exception
            End Try


            '  img = DirectCast(Code128Rendering.MakeBarcodeImage(strTrackno, 2, True), System.Drawing.Bitmap)
            ' MyGraphics.DrawImage(img, 50, 580, 800, 360)


            Dim sf As New StringFormat
            sf.Alignment = StringAlignment.Center
            MyGraphics.DrawString(ResXml.GetElementsByTagName("Tracking")(i).InnerText.ToString(), MyHeaderFoot, New SolidBrush(Color.Black), New Rectangle(0, 1200, 1200, 40), sf)



            mypen = New Pen(Color.Black, 10)

            MyGraphics.DrawLine(mypen, 5, 1300, 1200, 1300)


            If reqxml.GetElementsByTagName("SaturdayDel")(0).InnerText.ToString() = "true" Then
                MyGraphics.DrawString("SATURDAY", logofont3, Brushes.Black, 40, 1360)
            End If
            If reqxml.GetElementsByTagName("SignatureRequired")(0).InnerText.ToString() = "true" Then
                'MyGraphics.DrawString("SATURDAY", MyBoldFontTo, new SolidBrush(Color.Black), 700, 550);
                MyGraphics.DrawString("SIGNATURE REQUIRED", logofont3, New SolidBrush(Color.Black), 40, 1420)
            End If
            If reqxml.GetElementsByTagName("COD")(0).InnerText.ToString() <> "0" Then
                MyGraphics.DrawString("COD " + reqxml.GetElementsByTagName("COD")(i).InnerText.ToString(), logofont3, New SolidBrush(Color.Black), 40, 1480)
            End If
            MyGraphics.DrawString("LBS: " + reqxml.GetElementsByTagName("Weight")(i).InnerText.ToString(), logofont3, New SolidBrush(Color.Black), 40, 1540)



            MyGraphics.Flush()



            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

            Try
                printstr = strExportFile



                carrier = "ONTRAC"
                Try

                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0


                    Try
                        If globalprinter <> "" Then
                            PrintDocument2.PrinterSettings.PrinterName = globalprinter
                        Else
                            PrintDocument2.PrinterSettings.PrinterName = strPrinterID
                        End If
                    Catch ex As Exception

                    End Try
                    PrintDocument2.Print()

                Catch ex As Exception
                End Try

            Catch ex As Exception

            End Try

        Next


        Return ""
    End Function


    Public Function PrintLabels1(ByVal req As String, ByVal res As String)
        Try
            AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
        Catch ex As Exception

        End Try
        Dim strPrinterID As String
        Dim strReq As String = req
        Dim strRes As String = res
        Dim reqxml As New XmlDocument
        Dim ResXml As New XmlDocument
        Dim bmpImage As System.Drawing.Bitmap
        Dim imglogo As System.Drawing.Bitmap = Nothing
        Try
            'imglogo = system.Drawing.Bitmap.FromFile(Application.StartupPath & "\CP_RGB_E.jpg") 'DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/images/CP_RGB_E.jpg")), system.Drawing.Bitmap)
            imglogo = System.Drawing.Bitmap.FromFile("OnTracLogo.jpg")
        Catch ex As Exception
        End Try
        reqxml.LoadXml(strReq)
        Try
            strPrinterID = reqxml.GetElementsByTagName("PrinterID")(0).InnerText
        Catch ex As Exception

        End Try


        ResXml.LoadXml(strRes)
        Dim myXMLNodeList As XmlNodeList = reqxml.SelectNodes("OntracShipmentRequest/Package")
        For i As Integer = 0 To ResXml.GetElementsByTagName("Tracking").Count - 1
            Dim strExportFile As String = labelpath & ResXml.GetElementsByTagName("Tracking")(i).InnerText.ToString() & ".GIF"
            bmpImage = New System.Drawing.Bitmap(1, 1)
            Dim MySmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyLargeFont As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFont As New Font("Arial", 26, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFoot As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyBoldFontTo As New Font("Arial", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyBoldFontToBold As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)

            Dim mypen As New Pen(Color.Black, 2)
            MyGraphics.DrawRectangle(mypen, 5, 5, 780, 1180)

            Dim logofont1 As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            MyGraphics.DrawString("OnTrac", logofont1, New SolidBrush(Color.Black), 550, 20)
            Dim logofont2 As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            MyGraphics.DrawString("800.334.5000", logofont2, New SolidBrush(Color.Black), 524, 70)
            Dim logofont3 As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            MyGraphics.DrawString("ontrac.com", logofont3, New SolidBrush(Color.Black), 560, 110)



            Dim shipperxml As XmlDocument = New XmlDocument()
            shipperxml.LoadXml(reqxml.GetElementsByTagName("shipper")(0).OuterXml.ToString())
            Dim Recievexml As XmlDocument = New XmlDocument()
            Recievexml.LoadXml(reqxml.GetElementsByTagName("consignee")(0).OuterXml.ToString())
            ' MyGraphics.DrawImage(imglogo, 700, 40, 350, 200)
            'MyGraphics.DrawString((i + 1) & " of " & myXMLNodeList.Count, MyHeaderFont, New SolidBrush(Color.Black), 650, 20)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Name")(0).InnerText.ToString().ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 20, 20)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Phone")(0).InnerText.ToString(), MyMediumFont, New SolidBrush(Color.Black), 20, 48)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Addr1")(0).InnerText.ToString().ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 20, 76)
            Dim fy As Integer = 104
            Try
                If shipperxml.GetElementsByTagName("Addr2")(0).InnerText <> "" Then
                    MyGraphics.DrawString(shipperxml.GetElementsByTagName("Addr2")(0).InnerText.ToString().ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 20, fy)
                    fy = fy + 24
                End If
            Catch ex As Exception

            End Try
            MyGraphics.DrawString(((shipperxml.GetElementsByTagName("City")(0).InnerText.ToString().ToUpper() + " " + shipperxml.GetElementsByTagName("State")(0).InnerText.ToString().ToUpper() & " ") + shipperxml.GetElementsByTagName("Zip")(0).InnerText.ToString().ToUpper() & " "), MyFont, New SolidBrush(Color.Black), 20, fy)
            '****************************************************************************************** 
            '<BUGFIX 0179 by Hari on 27-02-2009> : Ship To phone number is printing beside of company 


            Dim tofont As New Font("Arial", 26, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim tofont_b As New Font("Arial", 26, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            MyGraphics.DrawString("SHIP TO:", logofont2, New SolidBrush(Color.Black), 20, 180)
            Dim ty As Integer = 220 ' 270
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Name")(0).InnerText.ToString().ToUpper(), tofont, New SolidBrush(Color.Black), 20, ty)
            ty = ty + 35
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Contact")(0).InnerText.ToString().ToUpper(), tofont, New SolidBrush(Color.Black), 20, ty)
            ty = ty + 35
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Addr1")(0).InnerText.ToString(), tofont, New SolidBrush(Color.Black), 20, ty)
            ty = ty + 35
            Try
                If Recievexml.GetElementsByTagName("Addr2")(0).InnerText <> "" Then
                    MyGraphics.DrawString(Recievexml.GetElementsByTagName("Addr2")(0).InnerText.ToString().ToUpper(), tofont, New SolidBrush(Color.Black), 20, ty)
                    ty = ty + 35
                End If
            Catch ex As Exception

            End Try
            ' MyGraphics.DrawString(Recievexml.GetElementsByTagName("Address")(0).InnerText.ToString(), tofont, New SolidBrush(Color.Black), 20, 360)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("City")(0).InnerText.ToString() & ", " & Recievexml.GetElementsByTagName("State")(0).InnerText.ToString() & " " & Recievexml.GetElementsByTagName("Zip")(0).InnerText.ToString(), tofont_b, New SolidBrush(Color.Black), 20, ty)

            'MyGraphics.FillRectangle(Brushes.Black, 800, 330, 140, 70)
            'MyGraphics.DrawString(ResXml.GetElementsByTagName("SortCode")(i).InnerText.ToString(), MyLargeFont, Brushes.White, 800, 330)

            Dim myBrush As New System.Drawing.SolidBrush(System.Drawing.Color.Black)
            MyGraphics.FillRectangle(myBrush, New Rectangle(0, 430, 800, 100))


            myBrush = New System.Drawing.SolidBrush(System.Drawing.Color.White)
            MyGraphics.FillRectangle(myBrush, New Rectangle(5, 433, 600, 95))

            MyGraphics.DrawString(GetServiceName(reqxml.GetElementsByTagName("Service")(0).InnerText.ToString()), logofont2, New SolidBrush(Color.Black), 40, 470)


            Dim STOREFONT As New Font("Arial", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            MyGraphics.DrawString(ResXml.GetElementsByTagName("SortCode")(i).InnerText.ToString(), STOREFONT, Brushes.White, 630, 440)



            Dim img As System.Drawing.Bitmap = Nothing
            Dim strTrackno As String = ""

            strTrackno = ResXml.GetElementsByTagName("Tracking")(i).InnerText.ToString()


            Dim barcode As New BarcodeLib.Barcode.Linear.Linear
            barcode.ShowText = True
            barcode.Data = strTrackno
            barcode.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C


            barcode.BarWidth = 1
            barcode.BarHeight = 80
            barcode.LeftMargin = 5
            barcode.TopMargin = 5



            MyGraphics.DrawImage(barcode.drawBarcode(), 100, 580, 600, 200)


            'img = DirectCast(Code128Rendering.MakeBarcodeImage(strTrackno, 2, True), System.Drawing.Bitmap)
            'MyGraphics.DrawImage(img, 100, 580, 600, 200)


            'Dim sf As New StringFormat
            'sf.Alignment = StringAlignment.Center
            'MyGraphics.DrawString(ResXml.GetElementsByTagName("Tracking")(i).InnerText.ToString(), MyHeaderFoot, New SolidBrush(Color.Black), New Rectangle(0, 780, 800, 40), sf)



            mypen = New Pen(Color.Black, 10)

            MyGraphics.DrawLine(mypen, 5, 830, 780, 830)
            'Dim imgzip As System.Drawing.Bitmap = Nothing
            'Dim _TempZip As String = ""
            'If Recievexml.GetElementsByTagName("Zip")(0).InnerText.ToString().Trim().Length <= 5 Then
            '    _TempZip = Recievexml.GetElementsByTagName("Zip")(0).InnerText.ToString() + "-0000"
            'Else
            '    _TempZip = Recievexml.GetElementsByTagName("Zip")(0).InnerText.ToString().ToString()
            'End If
            '' imgzip = createBarcodezip("",_TempZip);
            'imgzip = DirectCast(Code128Rendering.MakeBarcodeImage(_TempZip, 2, True), System.Drawing.Bitmap)



            'MyGraphics.DrawImage(imgzip, 800, 410, 220, 60)

            'MyGraphics.DrawString(_TempZip, MyHeaderFoot, New SolidBrush(Color.Black), 840, 470)

            ' MyGraphics.DrawString(((Recievexml.GetElementsByTagName("City")(0).InnerText.ToString().ToUpper() + " " + Recievexml.GetElementsByTagName("State")(0).InnerText.ToString().ToUpper() & " ") + Recievexml.GetElementsByTagName("Zip")(0).InnerText.ToString().ToUpper() & " "), MyHeaderFont, New SolidBrush(Color.Black), 20, 360)
            '  MyGraphics.DrawString("SAMPLE -1", MyHeaderFont, New SolidBrush(Color.Black), 20, 440)
            '****************************************************************************************** 
            ' MyGraphics.DrawString(GetServiceName(reqxml.GetElementsByTagName("Service")(i).InnerText.ToString()), MyHeaderFont, New SolidBrush(Color.Black), 40, 500)
            Try
                If reqxml.GetElementsByTagName("SaturdayDel")(0).InnerText.ToString() = "true" Then
                    MyGraphics.DrawString("SATURDAY", logofont3, Brushes.Black, 40, 860)
                End If
            Catch ex As Exception
            End Try

            Try
                If reqxml.GetElementsByTagName("SignatureRequired")(0).InnerText.ToString() = "true" Then
                    MyGraphics.DrawString("SIGNATURE REQUIRED", logofont3, New SolidBrush(Color.Black), 40, 900)
                End If
            Catch ex As Exception
            End Try
            Try
                If reqxml.GetElementsByTagName("COD")(0).InnerText.ToString() <> "0" Then
                    MyGraphics.DrawString("COD " + reqxml.GetElementsByTagName("COD")(i).InnerText.ToString(), logofont3, New SolidBrush(Color.Black), 40, 940)
                End If
            Catch ex As Exception
            End Try
            MyGraphics.DrawString("LBS: " + reqxml.GetElementsByTagName("Weight")(i).InnerText.ToString(), logofont3, New SolidBrush(Color.Black), 40, 980)



            MyGraphics.Flush()



            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

            Try
                printstr = strExportFile



                carrier = "ONTRAC"
                Try

                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                    PrintDocument2.PrinterSettings.PrinterName = globalprinter


                    PrintDocument2.Print()

                Catch ex As Exception
                End Try

            Catch ex As Exception

            End Try

        Next


        Return ""
    End Function

    Public Function GetServiceName(ByVal strCode As String)
        If strCode = "S" Then
            Return "SUNRISE"
        ElseIf strCode = "G" Then
            Return "SUNRISE GOLD"
        ElseIf strCode = "C" Then
            Return "CALTRAC"
        ElseIf strCode = "H" Then
            Return "HEAVY WIEGHT"
        End If
        Return ""
    End Function

    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)

        carrier = carrier.ToUpper
        Select Case carrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 10, 390, 590)
                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try


            Case "UPSMI"

                e.Graphics.DrawImage(im, 0, 0, 390, 790)


            Case "ONTRAC"

                e.Graphics.DrawImage(im, 0, 0, 400, 600)



            Case Else
                e.Graphics.DrawImage(im, 0, 0, 405, 610)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub



    Function CertificateValidationCallBack( _
   ByVal sender As Object, _
   ByVal certificate As X509Certificate, _
   ByVal chain As X509Chain, _
   ByVal sslPolicyErrors As SslPolicyErrors _
   ) As Boolean

        Return True
    End Function
End Class

