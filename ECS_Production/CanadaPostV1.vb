Imports System
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Threading
Imports System.IO
Imports System.IO.Ports
Imports System.Net
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.Drawing.Printing
Imports GenCode128
Imports System.Net.Sockets
Public Class CanadaPostV1
    Dim MyXML As New System.Xml.XmlDocument
    Dim ReqXML As New System.Xml.XmlDocument
    Dim ResXML As New System.Xml.XmlDocument
    Public strRate As String

    Public url As String
    Public portno As String
    Public sPrinterID As String
    Public Service As String
    Public TrackingNo() As String
    Public shipcost As String
    Public validservices As String = ""

    Public shipfromcompany As String
    Public shipfromaddress1 As String
    Public shipfromaddress2 As String
    Public shipfromcity As String
    Public shipfromstate As String
    Public shipfromcountry As String
    Public shipfrompostalcode As String


    Public shiptocompany As String
    Public shiptoaddress1 As String
    Public shiptoaddress2 As String
    Public shiptocity As String
    Public shiptostate As String
    Public shiptocountry As String
    Public shiptopostalcode As String

    Public errormessage As String = ""


    Public Sub SendCanadaPostRateRequest(ByVal strxml As String)

        ReqXML.LoadXml(strxml)
        Try
            ReDim Preserve TrackingNo(ReqXML.GetElementsByTagName("quantity").Count - 1)
        Catch ex As Exception

        End Try


        Try
            shipfromcompany = ReqXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
            shipfromaddress1 = ReqXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText
            shipfromaddress2 = ReqXML.GetElementsByTagName("ShipFromAddress2")(0).InnerText
            shipfromcity = ReqXML.GetElementsByTagName("ShipFromCity")(0).InnerText
            shipfromstate = ReqXML.GetElementsByTagName("ShipFromState")(0).InnerText
            shipfromcountry = ReqXML.GetElementsByTagName("ShipFromCountry")(0).InnerText
            shipfrompostalcode = ReqXML.GetElementsByTagName("fromPostalCode")(0).InnerText


            shiptocompany = ReqXML.GetElementsByTagName("Company")(0).InnerText
            shiptoaddress1 = ReqXML.GetElementsByTagName("Address1")(0).InnerText
            shiptoaddress2 = ReqXML.GetElementsByTagName("Address2")(0).InnerText
            shiptocity = ReqXML.GetElementsByTagName("city")(0).InnerText
            shiptostate = ReqXML.GetElementsByTagName("provOrState")(0).InnerText
            shiptocountry = ReqXML.GetElementsByTagName("country")(0).InnerText
            shiptopostalcode = ReqXML.GetElementsByTagName("postalCode")(0).InnerText

        Catch ex As Exception

        End Try
        Dim e, pr, prn, ser As XmlElement
        Service = ReqXML.GetElementsByTagName("Service")(0).InnerText
        Try
            sPrinterID = ReqXML.GetElementsByTagName("PrinterID")(0).InnerText
            e = ReqXML.SelectSingleNode("/eparcel/PrinterID")
            e.ParentNode.RemoveChild(e)
        Catch ex As Exception
        End Try



        Try
            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/ShipFromCompany")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/ShipFromAddress1")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/ShipFromAddress2")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/ShipFromCity")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/ShipFromState")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/ShipFromCountry")
            e.ParentNode.RemoveChild(e)
            ' from address removed
            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/Company")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/Address1")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/Address2")
            e.ParentNode.RemoveChild(e)

        
        Catch ex As Exception

        End Try
        ser = ReqXML.SelectSingleNode("/eparcel/Service")
        ser.ParentNode.RemoveChild(ser)
        url = ReqXML.SelectSingleNode("/eparcel/Url").InnerText

        portno = ReqXML.SelectSingleNode("/eparcel/PortNumber").InnerText

        pr = ReqXML.SelectSingleNode("/eparcel/Url")
        pr.ParentNode.RemoveChild(pr)

        prn = ReqXML.SelectSingleNode("/eparcel/PortNumber")
        prn.ParentNode.RemoveChild(prn)
        Dim str As String = ReqXML.InnerXml
        Try
            For j As Integer = 0 To ReqXML.GetElementsByTagName("TrackingNumber").Count - 1
                TrackingNo(j) = ReqXML.GetElementsByTagName("TrackingNumber")(j).InnerText
            Next


            For k As Integer = 0 To ReqXML.GetElementsByTagName("TrackingNumber").Count - 1
                str = str.Replace("<TrackingNumber>" & TrackingNo(k) & "</TrackingNumber>", "")
            Next
        Catch ex As Exception

        End Try


        Dim strReq As String = str


        'Dim strReq As String = ""
        'strReq = strReq & "<?xml version='1.0'?>"
        'strReq = strReq & "<eparcel><language>en</language><ratesAndServicesRequest><merchantCPCID>CPC_DEMO_XML</merchantCPCID>"
        'strReq = strReq & "<fromPostalCode>" & ReqXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText & "</fromPostalCode>"
        'strReq = strReq & "<turnAroundTime>24</turnAroundTime>"
        'strReq = strReq & "<itemsPrice>0.00</itemsPrice>"
        'strReq = strReq & "<lineItems>"
        'For i As Integer = 0 To ReqXML.GetElementsByTagName("PACKAGE").Count - 1
        '    strReq = strReq & "<item>"
        '    strReq = strReq & "<quantity>1</quantity>"
        '    strReq = strReq & "<weight>" & ReqXML.GetElementsByTagName("WEIGHT")(i).InnerText & "</weight>"
        '    strReq = strReq & "<length>" & ReqXML.GetElementsByTagName("LENGTH")(i).InnerText & "</length>"
        '    strReq = strReq & "<width>" & ReqXML.GetElementsByTagName("WIDTH")(i).InnerText & "</width>"
        '    strReq = strReq & "<height>" & ReqXML.GetElementsByTagName("HEIGHT")(i).InnerText & "</height>"
        '    strReq = strReq & "<description>KAO Diskettes</description>"
        '    strReq = strReq & "</item>"

        'Next

        'strReq = strReq & "</lineItems>"
        'strReq = strReq & "<city>" & ReqXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & "</city>"
        'strReq = strReq & "<provOrState>" & ReqXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & "</provOrState>"
        'strReq = strReq & "<country>" & ReqXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText & "</country>"
        'strReq = strReq & "<postalCode>" & ReqXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText & "</postalCode>"
        'strReq = strReq & "</ratesAndServicesRequest>"
        'strReq = strReq & "</eparcel>"

        Dim strResult As String = ""
        Dim strtemp As String = ""
        strResult = WebRequest("sellonline.canadapost.ca", strReq)
        'strResult = WebRequest("http://sellonline.canadapost.ca:30000?", strReq)
        'ResXML.LoadXml(strResult)
        Dim sindex As Integer
        Try

            strResult = strResult.Trim()
            sindex = strResult.IndexOf("]")
            strResult = strResult.Remove(0, sindex + 3)
            strResult = strResult.Replace("<!--END_OF_EPARCEL-->", " ")

            ' sindex = strResult.IndexOf("<eparcel>")
            'strResult = strResult.Remove(0, sindex + 3)
            'strResult = strResult.Replace("<!--END_OF_EPARCEL-->", " ")




            Dim s1index As Integer = strResult.IndexOf("<eparcel>")
            Dim s2index As Integer = strResult.IndexOf("</eparcel>")
            strtemp = strResult.Substring(s1index, s2index + 10)
        Catch ex As Exception

        End Try
        strtemp = "<?xml version='1.0'?>" & strtemp
        strtemp = strtemp.Replace("<!--END_OF_EPARCEL-->", "")

        Dim doc As New System.Xml.XmlDocument
        Try

            doc.LoadXml(strtemp)


            If doc.GetElementsByTagName("rate").Count = 0 Then
                errormessage = doc.GetElementsByTagName("statusMessage")(0).InnerText
            End If

            For r As Integer = 0 To doc.GetElementsByTagName("rate").Count - 1
                validservices = validservices & "<ValidService>" & doc.GetElementsByTagName("name")(r).InnerText & "</ValidService>" & vbCrLf
                If doc.GetElementsByTagName("name")(r).InnerText = Service Then
                    shipcost = doc.GetElementsByTagName("rate")(r).InnerText
                    strRate = shipcost
                    Exit For
                End If
            Next

        Catch ex As Exception

        End Try

     
    End Sub


    Public Function WebRequest(ByVal surl As String, ByVal sXML As String) As String
        Try
            Dim myTcpClient As New TcpClient()
            Dim myNetworkStream As NetworkStream
            'Thread.Sleep(5000)
            Try
                myTcpClient.Connect(surl, 30000)
                Thread.Sleep(5000)
                myNetworkStream = myTcpClient.GetStream()

            Catch ex As ArgumentOutOfRangeException
                'Console.WriteLine(ex.Message)
            Catch ex As SocketException
                ' Console.WriteLine(ex.Message)
            End Try
            ' Thread.Sleep(5000)
            Dim myBytes() As Byte = Encoding.ASCII.GetBytes(sXML)
            ' Thread.Sleep(5000)
            myNetworkStream = myTcpClient.GetStream()

            myNetworkStream.Write(myBytes, 0, myBytes.Length)
            Thread.Sleep(10000)
            Dim bufferSize As Integer = myTcpClient.ReceiveBufferSize
            Dim myBufferBytes(bufferSize) As Byte
            Thread.Sleep(5000)

            Dim strResult As String = ""
            'While Not strResult.Contains("<!--END_OF_EPARCEL-->")
            myNetworkStream.Read(myBufferBytes, 0, bufferSize)
            strResult = strResult & Encoding.ASCII.GetString(myBufferBytes, 0, bufferSize)
            'System.Threading.Thread.Sleep(500)
            ' MsgBox(strResult)
            ' End While




            'If Trim(strResult).EndsWith("<!--END_OF_EPARCEL-->") Thend
            '    Exit While
            'End If
            'End While
            '' myNetworkStream.Read(myBufferBytes, 0, bufferSize)
            ''Console.WriteLine(Encoding.ASCII.GetString(myBufferBytes, 0, bufferSize))
            'MessageBox.Show(Encoding.ASCII.GetString(myBufferBytes, 0, bufferSize))

            ' strResult = Encoding.ASCII.GetString(myBufferBytes, 0, bufferSize)
            Return strResult
        Catch ex As Exception

        End Try
        Return ""
    End Function

    Public Sub rateRequestProcess(ByVal strxml As String, ByVal tar As String)

        ReqXML.LoadXml(strxml)
        Try
            ReDim Preserve TrackingNo(ReqXML.GetElementsByTagName("quantity").Count - 1)
        Catch ex As Exception

        End Try


        Try
            shipfromcompany = ReqXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
            shipfromaddress1 = ReqXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText
            shipfromaddress2 = ReqXML.GetElementsByTagName("ShipFromAddress2")(0).InnerText
            shipfromcity = ReqXML.GetElementsByTagName("ShipFromCity")(0).InnerText
            shipfromstate = ReqXML.GetElementsByTagName("ShipFromState")(0).InnerText
            shipfromcountry = ReqXML.GetElementsByTagName("ShipFromCountry")(0).InnerText
            shipfrompostalcode = ReqXML.GetElementsByTagName("fromPostalCode")(0).InnerText


            shiptocompany = ReqXML.GetElementsByTagName("Company")(0).InnerText
            shiptoaddress1 = ReqXML.GetElementsByTagName("Address1")(0).InnerText
            shiptoaddress2 = ReqXML.GetElementsByTagName("Address2")(0).InnerText
            shiptocity = ReqXML.GetElementsByTagName("city")(0).InnerText
            shiptostate = ReqXML.GetElementsByTagName("provOrState")(0).InnerText
            shiptocountry = ReqXML.GetElementsByTagName("country")(0).InnerText
            shiptopostalcode = ReqXML.GetElementsByTagName("postalCode")(0).InnerText

        Catch ex As Exception

        End Try
        Dim e, pr, prn, ser As XmlElement
        Service = ReqXML.GetElementsByTagName("Service")(0).InnerText
        Try
            sPrinterID = ReqXML.GetElementsByTagName("PrinterID")(0).InnerText
            e = ReqXML.SelectSingleNode("/eparcel/PrinterID")
            e.ParentNode.RemoveChild(e)
        Catch ex As Exception
        End Try



        Try
            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/ShipFromCompany")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/ShipFromAddress1")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/ShipFromAddress2")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/ShipFromCity")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/ShipFromState")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/ShipFromCountry")
            e.ParentNode.RemoveChild(e)
            ' from address removed
            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/Company")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/Address1")
            e.ParentNode.RemoveChild(e)

            e = ReqXML.SelectSingleNode("/eparcel/ratesAndServicesRequest/Address2")
            e.ParentNode.RemoveChild(e)


        Catch ex As Exception

        End Try
        ser = ReqXML.SelectSingleNode("/eparcel/Service")
        ser.ParentNode.RemoveChild(ser)
        url = ReqXML.SelectSingleNode("/eparcel/Url").InnerText

        portno = ReqXML.SelectSingleNode("/eparcel/PortNumber").InnerText

        pr = ReqXML.SelectSingleNode("/eparcel/Url")
        pr.ParentNode.RemoveChild(pr)

        prn = ReqXML.SelectSingleNode("/eparcel/PortNumber")
        prn.ParentNode.RemoveChild(prn)
        Dim str As String = ReqXML.InnerXml
        Try
            For j As Integer = 0 To ReqXML.GetElementsByTagName("TrackingNumber").Count - 1
                TrackingNo(j) = ReqXML.GetElementsByTagName("TrackingNumber")(j).InnerText
            Next


            For k As Integer = 0 To ReqXML.GetElementsByTagName("TrackingNumber").Count - 1
                str = str.Replace("<TrackingNumber>" & TrackingNo(k) & "</TrackingNumber>", "")
            Next
        Catch ex As Exception

        End Try


        Dim strReq As String = str


   
        Dim strResult As String = ""
        Dim strtemp As String = ""
        strResult = WebRequest("sellonline.canadapost.ca", strReq)
        'strResult = WebRequest("http://sellonline.canadapost.ca:30000?", strReq)
        'ResXML.LoadXml(strResult)
        Dim sindex As Integer
        Try

            strResult = strResult.Trim()
            sindex = strResult.IndexOf("]")
            strResult = strResult.Remove(0, sindex + 3)
            strResult = strResult.Replace("<!--END_OF_EPARCEL-->", " ")

            ' sindex = strResult.IndexOf("<eparcel>")
            'strResult = strResult.Remove(0, sindex + 3)
            'strResult = strResult.Replace("<!--END_OF_EPARCEL-->", " ")




            Dim s1index As Integer = strResult.IndexOf("<eparcel>")
            Dim s2index As Integer = strResult.IndexOf("</eparcel>")
            strtemp = strResult.Substring(s1index, s2index + 10)
        Catch ex As Exception

        End Try
        strtemp = "<?xml version='1.0'?>" & strtemp
        strtemp = strtemp.Replace("<!--END_OF_EPARCEL-->", "")

        Dim doc As New System.Xml.XmlDocument
        Try

            doc.LoadXml(strtemp)
            Dim responsexml As String = "<CanadaPostRateResponse>" & vbCrLf

            If doc.GetElementsByTagName("rate").Count = 0 Then
                responsexml = responsexml & "<Error>" & doc.GetElementsByTagName("statusMessage")(0).InnerText & "</Error>" & vbCrLf
                ' errormessage = doc.GetElementsByTagName("statusMessage")(0).InnerText
            End If

            For r As Integer = 0 To doc.GetElementsByTagName("rate").Count - 1

                responsexml = responsexml & "<Service>" & vbCrLf
                responsexml = responsexml & "<Name>" & doc.GetElementsByTagName("name")(r).InnerText & "</Name>" & vbCrLf
                responsexml = responsexml & "<Rate>" & doc.GetElementsByTagName("rate")(r).InnerText & "</Rate>" & vbCrLf
                Try
                    responsexml = responsexml & "<ShipDate>" & doc.GetElementsByTagName("shippingDate")(r).InnerText & "</ShipDate>" & vbCrLf
                    responsexml = responsexml & "<DeliveryDate>" & doc.GetElementsByTagName("deliveryDate")(r).InnerText & "</DeliveryDate>" & vbCrLf
                Catch ex As Exception
                End Try
                responsexml = responsexml & "</Service>" & vbCrLf
                'If doc.GetElementsByTagName("name")(r).InnerText = Service Then
                '    shipcost = doc.GetElementsByTagName("rate")(r).InnerText
                '    strRate = shipcost
                '    Exit For
                'End If
            Next
            responsexml = responsexml & "</CanadaPostRateResponse>"


            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(responsexml)
            outputFile.close()

        Catch ex As Exception

        End Try



    End Sub
    Public Sub PrintGenLabel(ByVal strxml As String, ByVal tar As String)

        Try
            SendCanadaPostRateRequest(strxml)
            If errormessage <> "" Then 'Or strRate = Nothing Or strRate = "" Then
                Dim sReplyXML As String
                sReplyXML = "<CanaPostReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Error>" & errormessage & "</Error>" & vbCrLf
                sReplyXML = sReplyXML & "</CanaPostReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()
                Exit Sub
            End If

            If strRate = Nothing Or strRate = "" Then
                Dim sReplyXML As String
                sReplyXML = "<CanaPostReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Error>Invalid Service</Error>" & vbCrLf
                If validservices <> "" Then
                    sReplyXML = sReplyXML & validservices
                End If
                sReplyXML = sReplyXML & "</CanaPostReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()
                Exit Sub
            End If
        Catch ex As Exception
            Dim sReplyXML As String
            sReplyXML = "<CanaPostReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
            sReplyXML = sReplyXML & "</CanaPostReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
            Exit Sub
        End Try

        Try
            Dim response As String = "Shipment Processed Successfully"
            MyXML.LoadXml(strxml)
            Dim bmpImage As System.Drawing.Bitmap = Nothing
            Dim imglogo As System.Drawing.Bitmap = Nothing
            Try
                imglogo = system.Drawing.Bitmap.FromFile(Application.StartupPath & "\CP_RGB_E.jpg") 'DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/images/CP_RGB_E.jpg")), system.Drawing.Bitmap)
            Catch ex As Exception
            End Try
            For i As Integer = 0 To MyXML.GetElementsByTagName("TrackingNumber").Count - 1
                bmpImage = New system.Drawing.Bitmap(1, 1)
                'Create the Font object for the image text drawing. 
                Dim MySmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim myNormalFont As New Font("Arial", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFont As New Font("Arial", 26, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFoot As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFontTo As New Font("Arial", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFontToBold As New Font("Arial", 35, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Graphics(MyGraphics = Graphics.FromImage(bmpImage)) 
                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                'Create the bmpImage again with the correct size for the text and font. 
                bmpImage = New system.Drawing.Bitmap(bmpImage, New Size(800, 1000))
                'Add the colors to the new system.Drawing.Bitmap. 
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)
                'MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1159)) 
                'MyGraphics.DrawImage(imglogo, 20, 20, 400, 120) 
                MyGraphics.DrawString("XPRESSPOST", MyBoldFontToBold, New SolidBrush(Color.Black), 200, 25)
                Dim myBrush As New SolidBrush(Color.Black)
                Dim myPen As New Pen(myBrush, 6)

                ' MyGraphics.DrawRectangle(myPen, 10, 10, 780, 980)
                MyGraphics.FillRectangle(Brushes.Black, 680, 15, 100, 80)
                ' MyGraphics.DrawLine(Pens.Black, );
                MyGraphics.DrawLine(Pens.Black, 20, 100, 780, 100)
                MyGraphics.DrawString("1", MyBoldFontToBold, New SolidBrush(Color.White), 710, 20)
                MyGraphics.DrawString("FROM", MySmallFont, New SolidBrush(Color.Black), 20, 120)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("Service")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 350, 120)
                'MyGraphics.DrawString(
                Try
                    MyGraphics.DrawImage(imglogo, 550, 150, 220, 40)
                Catch ex As Exception

                End Try

                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText.ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 25, 180)
                'MyGraphics.DrawString((MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText.ToUpper() & " , ") + MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText.ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 25, 205)
                'MyGraphics.DrawString(((MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " ") + MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " ") + MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 25, 230)
                MyGraphics.DrawString(shipfromcompany.ToUpper, MyMediumFont, New SolidBrush(Color.Black), 25, 180)
                MyGraphics.DrawString(shipfromaddress1.ToUpper & " , " & shipfromaddress2.ToUpper, MyMediumFont, New SolidBrush(Color.Black), 25, 205)
                MyGraphics.DrawString(shipfromcity.ToUpper & " " & shipfromstate.ToUpper & " " & shipfrompostalcode & " " & shipfromcountry.ToUpper, MyMediumFont, New SolidBrush(Color.Black), 25, 230)

                MyGraphics.DrawLine(Pens.Black, 20, 280, 780, 280)

                MyGraphics.DrawString("TO", MySmallFont, New SolidBrush(Color.Black), 20, 290)
                MyGraphics.DrawString("DESTINATION", MySmallFont, New SolidBrush(Color.Black), 350, 290)

                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText.ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 25, 315)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 25, 340)
                'MyGraphics.DrawString((MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText.ToUpper() & " ") + MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText.ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 25, 365)
                'MyGraphics.DrawString(((MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText.ToUpper() & " ") + MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText.ToUpper() & " ") + MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 25, 390)


                MyGraphics.DrawString(shiptocompany.ToUpper, MyMediumFont, New SolidBrush(Color.Black), 25, 315)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 25, 340)
                MyGraphics.DrawString(shiptoaddress1.ToUpper & " " & shiptoaddress2.ToUpper, MyMediumFont, New SolidBrush(Color.Black), 25, 365)
                MyGraphics.DrawString(shiptocity.ToUpper & " " & shiptostate.ToUpper & " " & shiptopostalcode & " " & shiptocountry.ToUpper, MyMediumFont, New SolidBrush(Color.Black), 25, 390)


                MyGraphics.DrawLine(Pens.Black, 20, 800, 780, 800)

                MyGraphics.DrawString("ATTENTION", MyBoldFontTo, New SolidBrush(Color.Black), 350, 810)
                MyGraphics.DrawRectangle(Pens.Black, 20, 845, 340, 50)
                MyGraphics.DrawString("PICK UP @ POST OFFICE", MySmallFont, New SolidBrush(Color.Black), 22, 850)
                MyGraphics.DrawString("RAMASSAGE AU BUREAU DE POSTE", MySmallFont, New SolidBrush(Color.Black), 22, 870)

                MyGraphics.DrawString("SIGNATURE ON DELIVERY", MyMediumFont, New SolidBrush(Color.Black), 370, 850)
                MyGraphics.DrawString("SIGNATURE A LA LIVRAISON", MyMediumFont, New SolidBrush(Color.Black), 370, 870)

                MyGraphics.FillRectangle(Brushes.Black, 680, 850, 80, 80)
                MyGraphics.FillRectangle(Brushes.White, 700, 865, 40, 40)

                MyGraphics.DrawString("Sender Warrants that this Item does not contain dangerous goods", MyMediumFont, New SolidBrush(Color.Black), 22, 910)
                MyGraphics.DrawString("L'expenditeur garantit que cet envoi ne contient pas de matiercs dangereuses", MyMediumFont, New SolidBrush(Color.Black), 22, 930)


                Dim imgzip As system.Drawing.Bitmap = Nothing

                Dim img As system.Drawing.Bitmap = Nothing
                Dim strTrack As String = TrackingNo(i)
                Dim _TempZip As String = ""
                Dim str As String = shiptopostalcode
                If str.Trim().Length <= 5 Then
                    _TempZip = "txtpostc" & "-0000"
                Else
                    _TempZip = str.ToString()
                End If


                imgzip = Code128Rendering.MakeBarcodeImage(_TempZip, 2, True)
                MyGraphics.DrawString(_TempZip, myNormalFont, New SolidBrush(Color.Black), 280, 550)
                MyGraphics.DrawImage(imgzip, 50, 425, 500, 125)


                imgzip = Code128Rendering.MakeBarcodeImage(strTrack, 2, True)
                MyGraphics.DrawString(strTrack, myNormalFont, New SolidBrush(Color.Black), 340, 600)
                MyGraphics.DrawImage(imgzip, 50, 630, 600, 125)

                MyGraphics.Flush()

                'Return bmpImage 
                Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TrackingNumber")(i).InnerText.ToString() & i.ToString() & Now.Hour.ToString() & Now.Minute.ToString() & Now.Millisecond.ToString() & ".gif"
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

                Try
                    printstr = strExportFile
                    Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                    If Not sPrinterID Is Nothing Then


                        carrier = "CANADAPOST"

                        Try
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            PrintDocument2.Print()
                            'If File.Exists(printstr) Then
                            '    File.Delete(printstr)
                            'End If
                        Catch ex As Exception
                        End Try

                    End If
                Catch ex As Exception

                End Try

            Next
            Try
                Dim sReplyXML As String
                sReplyXML = "<CanaPostReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
                sReplyXML = sReplyXML & "<Rate>" & strRate & "</Rate>" & vbCrLf
                sReplyXML = sReplyXML & "</CanaPostReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
    End Sub

End Class
