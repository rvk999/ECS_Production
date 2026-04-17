Imports System.Data.OleDb
Imports System.Threading
Imports System.IO
Imports System.IO.Ports
Imports System.Net
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.Drawing.Printing
Imports System.Drawing
Imports System.Net.Mail
Imports System.Runtime.InteropServices
Imports System
Imports System.Windows.Forms
Imports System.Web.Services.Protocols
Imports System.Web
Imports System.Drawing.Imaging
Imports GenCode128
Public Class OntracProcess
    Public URL As String = Nothing
    Public ftpid As String = Nothing
    Public ftppassword As String = Nothing
    Public strSDAccount As String = Nothing
    Public MyXmlDoc As New XmlDocument
    Public ManifestXml As New XmlDocument

    Public proxyaddress, portno, printername As String



    Public Function processShipment(ByVal sxml As String, ByVal tar As String)
        Dim reqxml As String = sxml
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Try
                proxyaddress = myxml.GetElementsByTagName("ProxyUrl")(0).InnerText
                portno = myxml.GetElementsByTagName("PortNo")(0).InnerText
            Catch ex As Exception
            End Try

            printername = myxml.GetElementsByTagName("PrinterID")(0).InnerText
            Try
                Dim ca, e, pr As XmlElement
                e = myxml.SelectSingleNode("/OntracShipmentRequest/PrinterID")
                e.ParentNode.RemoveChild(e)


                ca = myxml.SelectSingleNode("/OntracShipmentRequest/ProxyUrl")
                ca.ParentNode.RemoveChild(ca)


                pr = myxml.SelectSingleNode("/OntracShipmentRequest/PortNo")
                pr.ParentNode.RemoveChild(pr)

            Catch ex As Exception
            End Try

            sxml = myxml.InnerXml

            Dim result As String = WebRequestOnTrac("http://www.shipontrac.net/ontracapi/shipmentRequest.asmx/Shipment_Request?", sxml)

            Dim resxml As New XmlDocument
            resxml.LoadXml(result)


            If resxml.GetElementsByTagName("Status")(0).InnerText = "0" Then
                Dim errorMsg As String = "<OntracShipResponse>" & vbCrLf

                For ei As Integer = 0 To resxml.GetElementsByTagName("Message").Count - 1
                    errorMsg = errorMsg & "<Error>" & resxml.GetElementsByTagName("Message")(ei).InnerText & "</Error>" & vbCrLf
                Next

                errorMsg = errorMsg & "</OntracShipResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(errorMsg)
                outputFile.close()
            Else

                Try
                    PrintLabels(reqxml, result)
                Catch ex As Exception

                End Try
                Dim resmsg As String = "<OntracShipResponse>" & vbCrLf
                For i As Integer = 0 To resxml.GetElementsByTagName("Package").Count - 1
                    resmsg = resmsg & "<Package" & i + 1 & ">" & vbCrLf
                    resmsg = resmsg & "<TrackingNo>" & resxml.GetElementsByTagName("Tracking")(i).InnerText & "</TrackingNo>" & vbCrLf
                    resmsg = resmsg & "<TransitDays>" & resxml.GetElementsByTagName("TransitDays")(i).InnerText & "</TransitDays>" & vbCrLf
                    Try
                        resmsg = resmsg & "<ServiceCharge>" & resxml.GetElementsByTagName("ServiceCharge")(i).InnerText & "</ServiceCharge>" & vbCrLf
                    Catch ex As Exception
                    End Try
                    Try
                        resmsg = resmsg & "<CODCharge>" & resxml.GetElementsByTagName("CODCharge")(i).InnerText & "</CODCharge>" & vbCrLf
                    Catch ex As Exception
                    End Try
                    Try
                        resmsg = resmsg & "<DeclaredCharge>" & resxml.GetElementsByTagName("DeclaredCharge")(i).InnerText & "</DeclaredCharge>" & vbCrLf
                    Catch ex As Exception
                    End Try
                    Try
                        resmsg = resmsg & "<FuelCharge>" & resxml.GetElementsByTagName("FuelCharge")(i).InnerText & "</FuelCharge>" & vbCrLf
                    Catch ex As Exception
                    End Try
                    Try
                        resmsg = resmsg & "<TotalCharge>" & resxml.GetElementsByTagName("TotalCharge")(i).InnerText & "</TotalCharge>" & vbCrLf
                    Catch ex As Exception
                    End Try
                    resmsg = resmsg & "</Package" & i + 1 & ">" & vbCrLf
                Next

                resmsg = resmsg & "</OntracShipResponse>"
                Dim fso1, outputFile1
                fso1 = CreateObject("Scripting.FileSystemObject")
                outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile1.Write(resmsg)
                outputFile1.close()
            End If




            Try

                If resxml.GetElementsByTagName("Status")(0).InnerText = "1" Then

                End If

            Catch ex As Exception
            End Try


            ' MsgBox(result)
        Catch ex As Exception
        End Try
            Return ""
    End Function

    Public Function WebRequestOnTrac(ByVal sURL As [String], ByVal sXML As [String]) As String
        Try

            ' string uri = "http://www.shipontrac.net/ontracapi/shipmentRequest.asmx/Shipment_Request?";
            Dim uri As String = sURL
            Dim SomeBytes As [Byte]() = Encoding.UTF8.GetBytes(sXML)


            Dim strpost As String = "xmlIN=" + HttpUtility.UrlEncode(SomeBytes)

            Dim mywriter As StreamWriter = Nothing

            Dim objRequest As HttpWebRequest = DirectCast(WebRequest.Create(uri), HttpWebRequest)

            If proxyaddress <> "" Then
                ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                Dim pno As Integer
                pno = Val(portno)
                Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                pry.Credentials = CredentialCache.DefaultCredentials
                pry.BypassProxyOnLocal = True
                WebRequest.DefaultWebProxy = pry
                objRequest.Proxy = pry
            End If
            objRequest.Method = "POST"

            objRequest.ContentLength = strpost.Length

            objRequest.ContentType = "application/x-www-form-urlencoded"

            Try
                mywriter = New StreamWriter(objRequest.GetRequestStream())
                mywriter.Write(strpost)
            Catch er As Exception
                Dim result__1 As String = er.Message
            Finally
                mywriter.Close()
            End Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim objResponse As HttpWebResponse = DirectCast(objRequest.GetResponse(), HttpWebResponse)
            If objResponse.StatusCode = HttpStatusCode.OK Then
                Using sr As New StreamReader(objResponse.GetResponseStream())
                    Dim xmlData As [String] = sr.ReadToEnd()
                    sr.Close()
                    Dim MyXMLDocument As New System.Xml.XmlDocument()
                    MyXMLDocument.LoadXml(xmlData)
                    Dim Error_NodeList As System.Xml.XmlNodeList = Nothing
                    Dim error_nodelist2 As System.Xml.XmlNodeList = Nothing
                    Error_NodeList = MyXMLDocument.SelectNodes("/string")
                    Dim MainData As String = MyXMLDocument.DocumentElement.InnerText
                    Dim Result__2 As [String] = HttpUtility.UrlDecode(MainData)
                    Return Result__2
                End Using
            End If
        Catch ex As Exception
        End Try
        Return ""

    End Function


    Public Function PrintLabels(ByVal req As String, ByVal res As String)
        'Try
        '    AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
        'Catch ex As Exception

        'End Try
        Dim strPrinterID As String = ""
        Dim strReq As String = req
        Dim strRes As String = res
        Dim reqxml As New XmlDocument
        Dim ResXml As New XmlDocument
        Dim bmpImage As System.Drawing.Bitmap
        Dim imglogo As System.Drawing.Bitmap = Nothing
        Try
            'imglogo = system.Drawing.Bitmap.FromFile(Application.StartupPath & "\CP_RGB_E.jpg") 'DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/images/CP_RGB_E.jpg")), system.Drawing.Bitmap)
            imglogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\OnTracLogo.jpg")
        Catch ex As Exception
        End Try
        reqxml.LoadXml(strReq)
        Try
            strPrinterID = reqxml.GetElementsByTagName("PrinterID")(0).InnerText
        Catch ex As Exception

        End Try


        ResXml.LoadXml(strRes)
        Dim myXMLNodeList As XmlNodeList = reqxml.SelectNodes("OntracShipmentRequest/Package")
        For i As Integer = 0 To myXMLNodeList.Count - 1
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
            shipperxml.LoadXml(reqxml.SelectNodes("OntracShipmentRequest/Package/PackageData/ShipperData")(i).OuterXml.ToString())
            Dim Recievexml As XmlDocument = New XmlDocument()
            Recievexml.LoadXml(reqxml.SelectNodes("OntracShipmentRequest/Package/PackageData/DeliveryData")(i).OuterXml.ToString())
            ' MyGraphics.DrawImage(imglogo, 700, 40, 350, 200)
            'MyGraphics.DrawString((i + 1) & " of " & myXMLNodeList.Count, MyHeaderFont, New SolidBrush(Color.Black), 650, 20)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Name")(0).InnerText.ToString().ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 20, 20)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Phone")(0).InnerText.ToString(), MyMediumFont, New SolidBrush(Color.Black), 20, 58)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Address")(0).InnerText.ToString().ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 20, 96)
            MyGraphics.DrawString(((shipperxml.GetElementsByTagName("City")(0).InnerText.ToString().ToUpper() + " " + shipperxml.GetElementsByTagName("State")(0).InnerText.ToString().ToUpper() & " ") + shipperxml.GetElementsByTagName("Zip")(0).InnerText.ToString().ToUpper() & " "), MyFont, New SolidBrush(Color.Black), 20, 134)
            '****************************************************************************************** 
            '<BUGFIX 0179 by Hari on 27-02-2009> : Ship To phone number is printing beside of company 


            Dim tofont As New Font("Arial", 39, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim tofont_b As New Font("Arial", 39, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            MyGraphics.DrawString("SHIP TO:", logofont2, New SolidBrush(Color.Black), 20, 250)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Name")(0).InnerText.ToString().ToUpper(), tofont, New SolidBrush(Color.Black), 20, 330)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Contact")(0).InnerText.ToString().ToUpper(), tofont, New SolidBrush(Color.Black), 20, 370)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Address")(0).InnerText.ToString(), tofont, New SolidBrush(Color.Black), 20, 410)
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


            If reqxml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToString() = "true" Then
                MyGraphics.DrawString("SATURDAY", logofont3, Brushes.Black, 40, 1360)
            End If
            If reqxml.GetElementsByTagName("SignatureRqd")(0).InnerText.ToString() = "true" Then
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
                Dim sPrinterID As String = strPrinterID
                If Not sPrinterID Is Nothing Then


                    carrier = "x"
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
                        PrintDocument2.Print()

                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception

            End Try

        Next


        Return ""
    End Function

    Public Function PrintLabels12(ByVal req As String, ByVal res As String)
        'Try
        '    AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
        'Catch ex As Exception

        'End Try
        Dim strPrinterID As String = ""
        Dim strReq As String = req
        Dim strRes As String = res
        Dim reqxml As New XmlDocument
        Dim ResXml As New XmlDocument
        Dim bmpImage As System.Drawing.Bitmap
        Dim imglogo As System.Drawing.Bitmap = Nothing
        Try
            'imglogo = system.Drawing.Bitmap.FromFile(Application.StartupPath & "\CP_RGB_E.jpg") 'DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/images/CP_RGB_E.jpg")), system.Drawing.Bitmap)
            imglogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\OnTracLogo.jpg")
        Catch ex As Exception
        End Try
        reqxml.LoadXml(strReq)
        Try
            strPrinterID = reqxml.GetElementsByTagName("PrinterID")(0).InnerText
        Catch ex As Exception

        End Try


        ResXml.LoadXml(strRes)
        Dim myXMLNodeList As XmlNodeList = reqxml.SelectNodes("OntracShipmentRequest/Package")
        For i As Integer = 0 To myXMLNodeList.Count - 1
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
            shipperxml.LoadXml(reqxml.SelectNodes("OntracShipmentRequest/Package/PackageData/ShipperData")(i).OuterXml.ToString())
            Dim Recievexml As XmlDocument = New XmlDocument()
            Recievexml.LoadXml(reqxml.SelectNodes("OntracShipmentRequest/Package/PackageData/DeliveryData")(i).OuterXml.ToString())
            ' MyGraphics.DrawImage(imglogo, 700, 40, 350, 200)
            'MyGraphics.DrawString((i + 1) & " of " & myXMLNodeList.Count, MyHeaderFont, New SolidBrush(Color.Black), 650, 20)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Name")(0).InnerText.ToString().ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 20, 20)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Phone")(0).InnerText.ToString(), MyMediumFont, New SolidBrush(Color.Black), 20, 48)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Address")(0).InnerText.ToString().ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 20, 76)
            MyGraphics.DrawString(((shipperxml.GetElementsByTagName("City")(0).InnerText.ToString().ToUpper() + " " + shipperxml.GetElementsByTagName("State")(0).InnerText.ToString().ToUpper() & " ") + shipperxml.GetElementsByTagName("Zip")(0).InnerText.ToString().ToUpper() & " "), MyFont, New SolidBrush(Color.Black), 20, 104)
            '****************************************************************************************** 
            '<BUGFIX 0179 by Hari on 27-02-2009> : Ship To phone number is printing beside of company 


            Dim tofont As New Font("Arial", 26, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim tofont_b As New Font("Arial", 26, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            MyGraphics.DrawString("SHIP TO:", logofont2, New SolidBrush(Color.Black), 20, 200)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Name")(0).InnerText.ToString().ToUpper(), tofont, New SolidBrush(Color.Black), 20, 270)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Contact")(0).InnerText.ToString().ToUpper(), tofont, New SolidBrush(Color.Black), 20, 300)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Address")(0).InnerText.ToString(), tofont, New SolidBrush(Color.Black), 20, 330)
            ' MyGraphics.DrawString(Recievexml.GetElementsByTagName("Address")(0).InnerText.ToString(), tofont, New SolidBrush(Color.Black), 20, 360)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("City")(0).InnerText.ToString() & ", " & Recievexml.GetElementsByTagName("State")(0).InnerText.ToString() & " " & Recievexml.GetElementsByTagName("Zip")(0).InnerText.ToString(), tofont_b, New SolidBrush(Color.Black), 20, 365)

            'MyGraphics.FillRectangle(Brushes.Black, 800, 330, 140, 70)
            'MyGraphics.DrawString(ResXml.GetElementsByTagName("SortCode")(i).InnerText.ToString(), MyLargeFont, Brushes.White, 800, 330)

            Dim myBrush As New System.Drawing.SolidBrush(System.Drawing.Color.Black)
            MyGraphics.FillRectangle(myBrush, New Rectangle(0, 430, 800, 100))


            myBrush = New System.Drawing.SolidBrush(System.Drawing.Color.White)
            MyGraphics.FillRectangle(myBrush, New Rectangle(5, 433, 600, 95))

            MyGraphics.DrawString(GetServiceName(reqxml.GetElementsByTagName("Service")(i).InnerText.ToString()), logofont2, New SolidBrush(Color.Black), 40, 470)


            Dim STOREFONT As New Font("Arial", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            MyGraphics.DrawString(ResXml.GetElementsByTagName("SortCode")(i).InnerText.ToString(), STOREFONT, Brushes.White, 630, 440)



            Dim img As System.Drawing.Bitmap = Nothing
            Dim strTrackno As String = ""

            strTrackno = ResXml.GetElementsByTagName("Tracking")(i).InnerText.ToString()


            Dim b As New BarcodeLib.Barcode.Linear.Linear
            b.ShowText = False
            b.Data = strTrackno
            b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
            b.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Inch
            b.BarWidth = 0.053
            b.BarHeight = 2.4
            'b.Format = System.Drawing.Imaging.ImageFormat.Gif
            Try
                Dim imgPONO1 As System.Drawing.Image
                imgPONO1 = DirectCast(b.drawBarcode(), System.Drawing.Image)
                ';MyGraphics.DrawImage(imgPONO1, 100, 570, 600, 230)


                MyGraphics.DrawImage(imgPONO1, 110, 545)
            Catch ex As Exception
            End Try


            'img = DirectCast(Code128Rendering.MakeBarcodeImage(strTrackno, 2, True), System.Drawing.Bitmap)
            'MyGraphics.DrawImage(img, 50, 580, 700, 200)


            Dim sf As New StringFormat
            sf.Alignment = StringAlignment.Center
            MyGraphics.DrawString(ResXml.GetElementsByTagName("Tracking")(i).InnerText.ToString(), MyHeaderFoot, New SolidBrush(Color.Black), New Rectangle(0, 787, 800, 40), sf)



            mypen = New Pen(Color.Black, 10)

            MyGraphics.DrawLine(mypen, 5, 830, 780, 830)


            If reqxml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToString() = "true" Then
                MyGraphics.DrawString("SATURDAY", logofont3, Brushes.Black, 40, 860)
            End If
            If reqxml.GetElementsByTagName("SignatureRqd")(0).InnerText.ToString() = "true" Then
                'MyGraphics.DrawString("SATURDAY", MyBoldFontTo, new SolidBrush(Color.Black), 700, 550);
                MyGraphics.DrawString("SIGNATURE REQUIRED", logofont3, New SolidBrush(Color.Black), 40, 900)
            End If
            If reqxml.GetElementsByTagName("COD")(0).InnerText.ToString() <> "0" Then
                MyGraphics.DrawString("COD " + reqxml.GetElementsByTagName("COD")(i).InnerText.ToString(), logofont3, New SolidBrush(Color.Black), 40, 940)
            End If
            MyGraphics.DrawString("LBS: " + reqxml.GetElementsByTagName("Weight")(i).InnerText.ToString(), logofont3, New SolidBrush(Color.Black), 40, 980)



            MyGraphics.Flush()



            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

            Try
                printstr = strExportFile
                Dim sPrinterID As String = strPrinterID
                If Not sPrinterID Is Nothing Then


                    carrier = "x"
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
                        PrintDocument2.Print()

                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception

            End Try

        Next


        Return ""
    End Function



    Public Function PrintLabels11(ByVal req As String, ByVal res As String)

        Dim strPrinterID As String = ""
        Dim strReq As String = req
        Dim strRes As String = res
        Dim reqxml As New XmlDocument
        Dim ResXml As New XmlDocument
        Dim bmpImage As System.Drawing.Bitmap
        Dim imglogo As System.Drawing.Bitmap = Nothing
        Try
            'imglogo = system.Drawing.Bitmap.FromFile(Application.StartupPath & "\CP_RGB_E.jpg") 'DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/images/CP_RGB_E.jpg")), system.Drawing.Bitmap)
            imglogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\OnTracLogo.jpg")
        Catch ex As Exception
        End Try
        reqxml.LoadXml(strReq)
        Try
            strPrinterID = reqxml.GetElementsByTagName("PrinterID")(0).InnerText
        Catch ex As Exception

        End Try


        ResXml.LoadXml(strRes)
        Dim myXMLNodeList As XmlNodeList = reqxml.SelectNodes("OntracShipmentRequest/Package")
        For i As Integer = 0 To myXMLNodeList.Count - 1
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
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(1160, 800))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)
            Dim shipperxml As XmlDocument = New XmlDocument()
            shipperxml.LoadXml(reqxml.SelectNodes("OntracShipmentRequest/Package/PackageData/ShipperData")(i).OuterXml.ToString())
            Dim Recievexml As XmlDocument = New XmlDocument()
            Recievexml.LoadXml(reqxml.SelectNodes("OntracShipmentRequest/Package/PackageData/DeliveryData")(i).OuterXml.ToString())
            MyGraphics.DrawImage(imglogo, 700, 40, 350, 200)
            MyGraphics.DrawString((i + 1) & " of " & myXMLNodeList.Count, MyHeaderFont, New SolidBrush(Color.Black), 650, 20)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Name")(0).InnerText.ToString().ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 20, 82)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Phone")(0).InnerText.ToString(), MyMediumFont, New SolidBrush(Color.Black), 20, 110)
            MyGraphics.DrawString(shipperxml.GetElementsByTagName("Address")(0).InnerText.ToString().ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 20, 140)
            MyGraphics.DrawString(((shipperxml.GetElementsByTagName("City")(0).InnerText.ToString().ToUpper() + " " + shipperxml.GetElementsByTagName("State")(0).InnerText.ToString().ToUpper() & " ") + shipperxml.GetElementsByTagName("Zip")(0).InnerText.ToString().ToUpper() & " "), MyFont, New SolidBrush(Color.Black), 20, 170)
            '****************************************************************************************** 
            '<BUGFIX 0179 by Hari on 27-02-2009> : Ship To phone number is printing beside of company 
            MyGraphics.DrawString("ATTN: ", MyHeaderFont, New SolidBrush(Color.Black), 20, 270)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Name")(0).InnerText.ToString().ToUpper(), MyHeaderFont, New SolidBrush(Color.Black), 120, 270)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Address")(0).InnerText.ToString().ToUpper(), MyHeaderFont, New SolidBrush(Color.Black), 20, 300)
            MyGraphics.DrawString(Recievexml.GetElementsByTagName("Phone")(0).InnerText.ToString(), MyHeaderFont, New SolidBrush(Color.Black), 20, 330)

            MyGraphics.FillRectangle(Brushes.Black, 800, 330, 140, 70)
            MyGraphics.DrawString(ResXml.GetElementsByTagName("SortCode")(i).InnerText.ToString(), MyLargeFont, Brushes.White, 800, 330)


            Dim imgzip As System.Drawing.Bitmap = Nothing
            Dim _TempZip As String = ""
            If Recievexml.GetElementsByTagName("Zip")(0).InnerText.ToString().Trim().Length <= 5 Then
                _TempZip = Recievexml.GetElementsByTagName("Zip")(0).InnerText.ToString() + "-0000"
            Else
                _TempZip = Recievexml.GetElementsByTagName("Zip")(0).InnerText.ToString().ToString()
            End If
            ' imgzip = createBarcodezip("",_TempZip);
            imgzip = DirectCast(Code128Rendering.MakeBarcodeImage(_TempZip, 2, True), System.Drawing.Bitmap)



            MyGraphics.DrawImage(imgzip, 800, 410, 220, 60)

            MyGraphics.DrawString(_TempZip, MyHeaderFoot, New SolidBrush(Color.Black), 840, 470)

            MyGraphics.DrawString(((Recievexml.GetElementsByTagName("City")(0).InnerText.ToString().ToUpper() + " " + Recievexml.GetElementsByTagName("State")(0).InnerText.ToString().ToUpper() & " ") + Recievexml.GetElementsByTagName("Zip")(0).InnerText.ToString().ToUpper() & " "), MyHeaderFont, New SolidBrush(Color.Black), 20, 360)
            MyGraphics.DrawString("SAMPLE -1", MyHeaderFont, New SolidBrush(Color.Black), 20, 440)
            '****************************************************************************************** 
            MyGraphics.DrawString(GetServiceName(reqxml.GetElementsByTagName("Service")(i).InnerText.ToString()), MyHeaderFont, New SolidBrush(Color.Black), 40, 500)

            If reqxml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToString() = "true" Then
                MyGraphics.FillRectangle(Brushes.Black, 700, 550, 180, 30)
                MyGraphics.DrawString("SATURDAY", MyBoldFontToBold, Brushes.White, 700, 550)
            End If
            If reqxml.GetElementsByTagName("SignatureRqd")(0).InnerText.ToString() = "true" Then
                'MyGraphics.DrawString("SATURDAY", MyBoldFontTo, new SolidBrush(Color.Black), 700, 550);
                MyGraphics.DrawString("SIGNATURE REQUIRED", MyBoldFontTo, New SolidBrush(Color.Black), 700, 580)
            End If
            If reqxml.GetElementsByTagName("COD")(0).InnerText.ToString() <> "0" Then
                MyGraphics.DrawString("COD " + reqxml.GetElementsByTagName("COD")(i).InnerText.ToString(), MyBoldFontTo, New SolidBrush(Color.Black), 700, 610)
            End If
            MyGraphics.DrawString("Weight : " + reqxml.GetElementsByTagName("Weight")(i).InnerText.ToString() & " LBS", MyBoldFontTo, New SolidBrush(Color.Black), 740, 640)
            Dim img As System.Drawing.Bitmap = Nothing
            Dim strTrackno As String = ""
            strTrackno = ResXml.GetElementsByTagName("Tracking")(i).InnerText.ToString()
            img = DirectCast(Code128Rendering.MakeBarcodeImage(strTrackno, 2, True), System.Drawing.Bitmap)
            'MyGraphics.DrawImage(img, 20, 550, 400, 180)
            MyGraphics.DrawImage(img, 20, 550, 500, 180)
            'MyGraphics.DrawString(ResXml.GetElementsByTagName("Tracking")(i).InnerText.ToString(), MyHeaderFoot, New SolidBrush(Color.Black), 40, 670)
            MyGraphics.DrawString(ResXml.GetElementsByTagName("Tracking")(i).InnerText.ToString(), MyHeaderFoot, New SolidBrush(Color.Black), 60, 730)


            MyGraphics.Flush()



            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

            Try
                printstr = strExportFile
                Dim sPrinterID As String = strPrinterID
                If Not sPrinterID Is Nothing Then


                    carrier = "ONTRAC"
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
                        PrintDocument2.Print()

                    Catch ex As Exception
                    End Try
                End If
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


    Public Function Manifest(ByVal strShipxml As String, ByVal tar As String) As String
        Dim destFile As String
        Try
            ManifestXml = New System.Xml.XmlDocument()
            Dim strResponse As String = ""
            ManifestXml.LoadXml(strShipxml)
            Dim myXMLNodeList As XmlNodeList = ManifestXml.SelectNodes("Manifest/ShipmentData/Shipment")
            Dim result As String = ""
            Dim printstr As String
            printstr = lookupfolder & "shipping\" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".TXT"
            Dim strExportFile As String = printstr
            destFile = lookupfolder & "shipping\" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".TXT"

            For i As Integer = 0 To myXMLNodeList.Count - 1
                result = result & Format(CDate(ManifestXml.GetElementsByTagName("ShipDate")(i).InnerText), "MM/dd/yyyy").ToString() & "~"
                result = result & ManifestXml.GetElementsByTagName("AccountNumber")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("shipFromCompany")(i).InnerText & "~"
                result = result & "" & "~"
                result = result & ManifestXml.GetElementsByTagName("shipFromAddressLine1")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("shipFromAddressLine2")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("shipFromCity")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("shipFromZipCode")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("shipFromContact")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("shipFromPhone")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("Company")(i).InnerText & "~"
                result = result & "" & "~"
                result = result & ManifestXml.GetElementsByTagName("AddressLine1")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("AddressLine2")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("City")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("ZipCode")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("ReferenceNo")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("ServiceCode")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("ShippingInstructions")(i).InnerText & "~"
                result = result & "" & "~"
                result = result & ManifestXml.GetElementsByTagName("TotalWeight")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("PackageCount")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("Letter")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("CODAmount")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("DeclareValue")(i).InnerText & "~"
                If ManifestXml.GetElementsByTagName("SignatureRequired")(i).InnerText = "Y" Then
                    result = result & "1" & "~"
                Else
                    result = result & "0" & "~"
                End If
                If ManifestXml.GetElementsByTagName("SaturdayDelivery")(i).InnerText = "Y" Then
                    result = result & "1" & "~"
                Else
                    result = result & "0" & "~"
                End If
                result = result & ManifestXml.GetElementsByTagName("TrackingNo")(i).InnerText & "~"
                result = result & ManifestXml.GetElementsByTagName("Phone")(i).InnerText & "~"
                result = result & "" & "~"
                result = result & ManifestXml.GetElementsByTagName("CODType")(i).InnerText & "~" & vbCrLf
            Next

            Try
                ' strSDAccount = ManifestXml.GetElementsByTagName("AccountNumber")(0).InnerText
                URL = ManifestXml.GetElementsByTagName("FTPURL")(0).InnerText
                ftpid = ManifestXml.GetElementsByTagName("FTPID")(0).InnerText
                ftppassword = ManifestXml.GetElementsByTagName("FTPPassword")(0).InnerText
            Catch ex As Exception
            End Try

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(destFile, True)
            outputFile.Write(result)
            outputFile.close()

            'Dim fs As New FileStream(spath + DReference & ".204", FileMode.Create, FileAccess.Write)
            'flatfilename = fs.Name
            'Dim s As New StreamWriter(fs)
            's.WriteLine(result)
            's.Close()
            Upload(destFile)
            'Return ""
        Catch ex As Exception
            Dim resmsg As String = "<OnTracManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
            resmsg = resmsg & "</OnTracManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try
        Try
            Dim resmsg As String = "<OnTracManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</OnTracManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        Catch ex As Exception

        End Try
        Return ""
    End Function
    Private Sub Upload(ByVal filename As String)
        Dim fileInf As New FileInfo(filename)
        'Dim uri As String = ("ftp://" & ftpServerIP & "/") + fileInf.Name
        Dim uri As String = (URL) + fileInf.Name
        Dim reqFTP As FtpWebRequest

        ' Create FtpWebRequest object from the Uri provided 
        reqFTP = DirectCast(FtpWebRequest.Create(New Uri((URL) + fileInf.Name)), FtpWebRequest)

        ' Provide the WebPermission Credintials 
        ' reqFTP.Credentials = New NetworkCredential(ftpUserID, ftpPassword)
        'reqFTP.Credentials = New NetworkCredential("test3", "test0205")

        reqFTP.Credentials = New NetworkCredential(ftpid, ftppassword)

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
        Catch ex As Exception
            'MessageBox.Show(ex.Message, "Upload Error")
        End Try
    End Sub
    Private Function RemovesplCharacters(ByVal pstrDate As String) As String
        Dim str As String = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function

   End Class
