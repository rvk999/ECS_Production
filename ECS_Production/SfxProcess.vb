Imports System.Net
Imports System.IO
Imports System.Text
Imports GenCode128
Imports BarcodeLib
Imports System.Xml
Imports System.Data.SqlClient
Imports System.Drawing
Imports System.Drawing.Imaging
Imports System.Windows.Forms

Public Class SfxProcess
    Public packingrdlc As String
    Public rdlcpath As String
    Public reportpath As String
    Public strConnection As String
    Private sqlCon As SqlConnection
    Public totalFreight As Double = 0
    Public strtotfright As String
    Public MyXml As New System.Xml.XmlDocument
    Public MyXmlDocDoc As New XmlDocument
    Public MyXMLDocument As New System.Xml.XmlDocument
    Public reqXml As New System.Xml.XmlDocument
    Public canXml As New System.Xml.XmlDocument
    Public errormsg As String
    Public successmsg As String
    Public strResult As String
    Public strShipResult As String
    Public errormessage As String
    Dim sFxResult As String
    Dim sReplyXML As String = ""
    Dim FileName As String = ""
    Dim sBOLno As [String] = ""
    Public prono As String = ""
    'Carrier Services
    Public servicesLevel As String
    Public servicesCode As String
    Dim trackingno As String
    Public imageData As String
    Dim strXCarrierId As String = ""
    Dim trackingno1() As String
    Dim weight() As String
    Dim cargo() As String
    Dim cargoQty() As String
    Dim expType As String = "电商特惠"
    Dim strshipDirectoryPath As String
    Public PrintDocument1 As New Printing.PrintDocument
    Public Function sFxWebmethod(ByVal MyXml As String, ByVal strUrl As String) As String
        Dim resxml As String = "", strRate = "", division1 = ""
        Try

            Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(strUrl), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/x-www-form-urlencoded; charset=UTF-8"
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
                'Result = Result.Replace("soap:", "")
                'Result = Result.Replace("xsi:", "")
                'Result = Result.Replace("<Envelope xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"">", "")
                'Result = Result.Replace("</Envelope>", "")
                'Result = Result.Replace("<Body>", "")
                'Result = Result.Replace("</Body>", "")
                'Result = Result.Replace("<GetRate2Response xmlns=""http:=""//dayrossgroup.com/web/public/webservices/shipmentServices"">", "")
                'Result = Result.Replace("</GetRate2Response>", "")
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
            sErrorMsg = sErrorMsg & "<ErrorMessage>DayandRoss: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg
        End Try
    End Function
    Public Function SfxCreateShipment(ByVal strxml As String, ByVal tar As String) As String
        Try

            'DoDayandRossShipment method
            sFxResult = sFxWebmethod(strxml, "http://bsp-test.sf-express.com:9090/bsp-ois/ws/expressService")
            strxml = strxml.Replace("soapenv:", "")
            strxml = strxml.Replace("<Envelope xmlns:ser=""http://service.expressservice.integration.sf.com/"" xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"">", "")
            strxml = strxml.Replace("</Envelope>", "")
            strxml = strxml.Replace("<Header />", "")
            strxml = strxml.Replace("<Body>", "")
            strxml = strxml.Replace("</Body>", "")
            strxml = strxml.Replace("ser:", "")
            strxml = strxml.Replace("<sfexpressService>", "")
            strxml = strxml.Replace("</sfexpressService>", "")
            strxml = strxml.Replace("<![CDATA[", "").Replace("]]>", "")
            strxml = strxml.Replace("<Request service='OrderService' lang='zh-CN'>", "").Replace("</Request>", "")
            'strxml = strxml.Replace("<Head>", "").Replace("</Head>", "")
            reqXml.LoadXml(strxml)
            sFxResult = sFxResult.Replace("soap:", "")
            sFxResult = sFxResult.Replace("<Envelope xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"">", "").Replace("</Envelope>", "")
            sFxResult = sFxResult.Replace("<Body>", "")
            sFxResult = sFxResult.Replace("</Body>", "")
            sFxResult = sFxResult.Replace("ns1:", "")
            sFxResult = sFxResult.Replace("<sfexpressServiceResponse xmlns:ns1=""http://service.expressservice.integration.sf.com/"">", "").Replace("</sfexpressServiceResponse>", "")
            'sFxResult = sFxResult.Replace("<?xml version='1.0' encoding='UTF-8'?>", "")
            'sFxResult = sFxResult.Replace("<Response service=""OrderService"">", "<Response>")
            sFxResult = sFxResult.Replace("<return>", "")
            sFxResult = sFxResult.Replace("</return>", "")
            sFxResult = sFxResult.Replace("&lt;", "<")
            sFxResult = sFxResult.Replace("&gt;", ">")
            sFxResult = sFxResult.Replace("&quot;", "'")
            sFxResult = sFxResult.Replace("<Response service='OrderService'>", "<Response>")
            sFxResult = sFxResult.Replace("<Head>", "")
            sFxResult = sFxResult.Replace("</Head>", "")
            MyXMLDocument.LoadXml(sFxResult)
        Catch ex As Exception
            Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>SFExpress: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg

        End Try

        Try
            Dim item1 As Integer = 0
            Dim item2 As Integer = 0
            Dim item3 As Integer = 0
            Dim nodeListwt As XmlNodeList = reqXml.SelectNodes("//arg0/Order/OrderOption")
            Dim wt1 As String = nodeListwt(0).Attributes.GetNamedItem("cargo_weight").InnerText
            Dim itemCount As String = nodeListwt(0).Attributes.GetNamedItem("cargo_count").InnerText
            Dim itemDes As String = nodeListwt(0).Attributes.GetNamedItem("cargo").InnerText
            Dim wt() As String = wt1.Split(","c)

            Dim Crg() As String = itemDes.Split(","c)
            Dim CrgQty As String() = itemCount.Split(","c)
            weight = New [String](wt.Length - 1) {}
            cargo = New [String](Crg.Length - 1) {}
            cargoQty = New [String](CrgQty.Length - 1) {}
            For Each word As String In wt
                weight(item1) = word
                item1 += 1
            Next
            For Each word As String In Crg
                cargo(item2) = word
                item2 += 1
            Next
            For Each word As String In CrgQty
                cargoQty(item3) = word
                item3 += 1
            Next

            Dim nodeList As XmlNodeList = reqXml.SelectNodes("//arg0/Order")
            Dim resXmlNode As XmlNodeList = MyXMLDocument.SelectNodes("//Response/Body/OrderResponse")
            trackingno = resXmlNode(0).Attributes.GetNamedItem("mailno").InnerText
            'Create Genaric Label 
            Dim words As String() = trackingno.Split(","c)
            trackingno1 = New [String](words.Length - 1) {}
            Dim item As Integer = 0
            For Each word As String In words
                PrintPalletLabel(word, item, words.Length, weight(item).ToString(), cargo(item), cargoQty(item), strshipDirectoryPath)
                trackingno1(item) = word
                item += 1
            Next
            Dim packageCount As Integer = 0
            Dim iTrack As Integer = 0
            'Dim Items As XmlNodeList = reqXml.SelectNodes("CreateShipment/shipment/Items/ShipmentItem")
            'Dim Count As Integer = 0
            'For item As Integer = 0 To words.Length 
            '    PrintPalletLabel(trackingno, item, Count, sBOLno, strshipDirectoryPath)
            'Next
        Catch ex As Exception
            Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>SFExpress: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg
        End Try
        Try


            strShipResult = "<ShipResult>" & vbCrLf
            strShipResult = strShipResult & "<Status>SUCCESS</Status>" & vbCrLf

            For iTrack As Integer = 0 To trackingno1.Length - 1
                strShipResult = strShipResult & "<TrackingNo>" & trackingno1(iTrack).ToString() & "</TrackingNo>" & vbCrLf

            Next
            strShipResult = strShipResult & "<Freight>" & totalFreight.ToString() & "</Freight>" & vbCrLf
            strShipResult = strShipResult & "</ShipResult>"


            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strShipResult)
            End Using
            Return ""
        Catch ex As Exception
            Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>SFExpress: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg
        End Try


    End Function
    Private Sub PrintPalletLabel(ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer, ByVal Weight_1 As [String], ByVal cargo_1 As [String], ByVal cargoQty_1 As [String], ByVal strshipDirectoryPath As [String])

        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try
        Dim spath As [String]
        'create path  lookupfolder & "myxCarrier\ShippingLabels\SFExpress\SFExpress"
        strshipDirectoryPath = labelpath
        spath = ""
        Dim MyGraphics As Graphics
        Dim strExportFile As String = (labelpath & sTrackNo & "_" + Palletno.ToString() & ".JPG")

        Dim img As System.Drawing.Bitmap
        ' img = createBarcode(sTrackNo)
        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)
        Dim bmpImage As New System.Drawing.Bitmap(1, 1)

        Dim MySmallFont As New Font("Zurich LtCn BT", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyMediumFont As New Font("Zurich LtCn BT", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyHeaderFont As New Font("Zurich LtCn BT", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyHeaderFontTop As New Font("Zurich LtCn BT", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyFont As New Font("Zurich LtCn BT", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyHeaderFontDG As New Font("Zurich LtCn BT", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

        MyGraphics = Graphics.FromImage(bmpImage)
        'chary
        Dim MySmallFontCh As New Font("Arial", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyLargeFontCh As New Font("Arial", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        ' Create image. 
        Dim newImage As System.Drawing.Image = System.Drawing.Image.FromFile(Application.StartupPath & "\logo.jpg")

        Dim destRect As New Rectangle(5, 5, 260, 140)
        Dim current = New Rectangle(250, 0, 500, 100)
        Dim current1 = New Rectangle(0, 400, 300, 100)
        'chary

        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim mypen1 As Pen = New System.Drawing.Pen(Color.Black, 5)
        MyGraphics = Graphics.FromImage(bmpImage)
        ' // Create the bmpImage again with the correct size for the text and font.
        bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
        ' // Add the colors to the new bitmap. 
        Try
            MyGraphics = Graphics.FromImage(bmpImage)

        Catch ex As Exception

        End Try
        Dim nodeList As XmlNodeList = reqXml.SelectNodes("//arg0/Order")
        Dim nodeList2 As XmlNodeList = reqXml.SelectNodes("//arg0/Order/OrderOption")
        Dim reNodeList As XmlNodeList = MyXMLDocument.SelectNodes("//Response/Body/OrderResponse")
        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 800, 1196))

        MyGraphics.DrawImage(newImage, destRect)
        MyGraphics.DrawLine(mypen, 0, 150, 800, 150)
        'Shipper
        MyGraphics.DrawString("寄件方信息", MySmallFont, New SolidBrush(Color.Black), 10, 160)
        'company Name
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("j_company").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 10, 190)
        'Contact Name
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("j_contact").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 200, 190)
        'Phone Number
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("j_tel").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 350, 190)
        ' MyGraphics.DrawString("Customer Reference : " + Req["TxtPono"], MyMediumFont, new SolidBrush(Color.Black), 500, 190);
        'From Address
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("j_address").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 10, 220)
        'From city state pin country
        MyGraphics.DrawString((nodeList(0).Attributes.GetNamedItem("j_city").InnerText + (" " + ("北京市" + ("" + (nodeList(0).Attributes.GetNamedItem("j_province").InnerText + (" " + "中國")))))), MySmallFontCh, New SolidBrush(Color.Black), 10, 250)
        'Origin
        MyGraphics.DrawString("原寄地", MySmallFont, New SolidBrush(Color.Black), 501, 160)
        'Origin NUMBER
        MyGraphics.DrawString(reNodeList(0).Attributes.GetNamedItem("origincode").InnerText, MyLargeFontCh, New SolidBrush(Color.Black), 580, 180)
        'Ship To Address
        MyGraphics.DrawLine(mypen, 0, 280, 800, 280)
        MyGraphics.DrawRectangle(mypen, New Rectangle(500, 150, 300, 350))
        'Receiver
        MyGraphics.DrawString("收件方信息", MySmallFont, New SolidBrush(Color.Black), 10, 290)
        'company Name
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("d_company").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 10, 320)
        'Cantact Name
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("d_contact").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 200, 320)
        'phone number
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("d_tel").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 350, 320)
        'Address
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("d_address").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 10, 350)
        'to city state pin country
        MyGraphics.DrawString((nodeList(0).Attributes.GetNamedItem("d_city").InnerText + (" " + (nodeList(0).Attributes.GetNamedItem("d_province").InnerText + (" " + ("" + (" " + "中國")))))), MySmallFontCh, New SolidBrush(Color.Black), 10, 380)
        'Destination
        MyGraphics.DrawString("目的地", MySmallFont, New SolidBrush(Color.Black), 501, 290)
        MyGraphics.DrawString(reNodeList(0).Attributes.GetNamedItem("destcode").InnerText, MyLargeFontCh, New SolidBrush(Color.Black), 580, 330)

        MyGraphics.DrawLine(mypen, 0, 420, 800, 420)
        'Cargo
        MyGraphics.DrawString("托寄物信息 :", MySmallFont, New SolidBrush(Color.Black), 10, 430)
        'Mobile
        MyGraphics.DrawString(cargo_1, MySmallFont, New SolidBrush(Color.Black), 160, 430)
        'Express type
        MyGraphics.DrawString("快递类型", MySmallFont, New SolidBrush(Color.Black), 501, 430)
        'Express type
        If nodeList(0).Attributes.GetNamedItem("express_type").InnerText = "1" Then
            expType = "标准快递"
        ElseIf nodeList(0).Attributes.GetNamedItem("express_type").InnerText = "2" Then
            expType = "顺丰特惠"
        ElseIf nodeList(0).Attributes.GetNamedItem("express_type").InnerText = "3" Then
            expType = "电商特惠"
        End If
        MyGraphics.DrawString(expType, MySmallFont, New SolidBrush(Color.Black), 650, 430)
        ' MyGraphics.DrawString("", MyFont, new SolidBrush(Color.Black), 20, 570);
        MyGraphics.DrawLine(mypen, 0, 500, 800, 500)
        'parcel Quntity
        MyGraphics.DrawString("件数", MySmallFont, New SolidBrush(Color.Black), 10, 505)
        MyGraphics.DrawString(cargoQty_1, MySmallFont, New SolidBrush(Color.Black), 20, 560)
        MyGraphics.DrawRectangle(mypen, New Rectangle(160, 500, 160, 100))
        'Cargo Weight
        MyGraphics.DrawString("实际重量", MySmallFont, New SolidBrush(Color.Black), 161, 505)
        MyGraphics.DrawString(Weight_1, MySmallFont, New SolidBrush(Color.Black), 161, 560)
        MyGraphics.DrawRectangle(mypen, New Rectangle(320, 500, 160, 100))
        'cargo total weight
        MyGraphics.DrawString("计费重量", MySmallFont, New SolidBrush(Color.Black), 321, 505)
        MyGraphics.DrawString(Weight_1, MySmallFont, New SolidBrush(Color.Black), 321, 560)
        MyGraphics.DrawRectangle(mypen, New Rectangle(480, 500, 140, 100))
        'Charhe
        MyGraphics.DrawString("费用", MySmallFont, New SolidBrush(Color.Black), 480, 505)
        MyGraphics.DrawRectangle(mypen, New Rectangle(620, 500, 180, 100))
        'total charge
        MyGraphics.DrawString("费用合计", MySmallFont, New SolidBrush(Color.Black), 621, 505)

        'MyGraphics.DrawString("Bill of Lading :", MyHeaderFont, new SolidBrush(Color.Black), 50, 670);
        'MyGraphics.DrawString(sBolNo, MyHeaderFont, new SolidBrush(Color.Black), 200, 670);
        MyGraphics.DrawLine(mypen, 0, 550, 800, 550)

        MyGraphics.DrawLine(mypen, 0, 600, 800, 600)
        'Payment
        Dim payType As String = ""
        MyGraphics.DrawString("付款方式:", MySmallFont, New SolidBrush(Color.Black), 10, 602)
        If nodeList(0).Attributes.GetNamedItem("pay_method").InnerText = "1" Then
            payType = "寄方付"
        ElseIf nodeList(0).Attributes.GetNamedItem("pay_method").InnerText = "2" Then
            payType = "收方 付"
        ElseIf nodeList(0).Attributes.GetNamedItem("pay_method").InnerText = "3" Then
            payType = "第三方"
        End If
        'Payment TYPE
        MyGraphics.DrawString(payType, MySmallFont, New SolidBrush(Color.Black), 150, 602)
        'Monthly Payment A/C No
        MyGraphics.DrawString("月结账号:", MySmallFont, New SolidBrush(Color.Black), 10, 635)
        'Monthly Payment A/C No
        MyGraphics.DrawString(nodeList2(0).Attributes.GetNamedItem("custid").InnerText, MySmallFont, New SolidBrush(Color.Black), 200, 635)
        'Shipper's Signture pm
        'MyGraphics.DrawString("寄方签名 :", MySmallFont, New SolidBrush(Color.Black), 10, 670)
        MyGraphics.DrawRectangle(mypen, New Rectangle(400, 600, 400, 250))
        'Shipper's Signture 
        MyGraphics.DrawString("寄方签名", MySmallFont, New SolidBrush(Color.Black), 401, 605)
        MyGraphics.DrawRectangle(mypen, New Rectangle(400, 600, 400, 70))
        'SF Receiver's number
        MyGraphics.DrawString("收件员", MySmallFont, New SolidBrush(Color.Black), 621, 605)
        MyGraphics.DrawRectangle(mypen, New Rectangle(620, 600, 180, 70))
        'SF Distributer's number
        MyGraphics.DrawString("派件员", MySmallFont, New SolidBrush(Color.Black), 600, 705)
        MyGraphics.DrawLine(mypen, 0, 700, 800, 700)
        'Value Added Service
        MyGraphics.DrawString("附加服务:", MySmallFont, New SolidBrush(Color.Black), 10, 710)
        Try
            Dim adNodeList As XmlNodeList = reqXml.SelectNodes("//arg0/Order/OrderOption/AddedService")
            If adNodeList.Count > 0 AndAlso adNodeList.Count <= 1 Then
                MyGraphics.DrawString(("货到付款:" + (" " + (adNodeList(0).Attributes.GetNamedItem("value1").InnerText))), MySmallFontCh, New SolidBrush(Color.Black), 10, 745)
            ElseIf adNodeList.Count > 1 AndAlso adNodeList.Count <= 2 Then
                MyGraphics.DrawString(("货到付款:" + (" " + (adNodeList(0).Attributes.GetNamedItem("value1").InnerText))), MySmallFontCh, New SolidBrush(Color.Black), 10, 745)
                MyGraphics.DrawString(("保险服务:" + (" " + (adNodeList(1).Attributes.GetNamedItem("value").InnerText))), MySmallFontCh, New SolidBrush(Color.Black), 10, 775)

            End If
            'COD

            'INSURE

        Catch ex As Exception

        End Try
        MyGraphics.DrawRectangle(mypen, New Rectangle(400, 700, 400, 120))
        'Ship Date
        MyGraphics.DrawString("寄件日期", MySmallFont, New SolidBrush(Color.Black), 401, 675)
        'Receiver's Signature
        MyGraphics.DrawString("收方签名", MySmallFont, New SolidBrush(Color.Black), 401, 710)
        MyGraphics.DrawRectangle(mypen, New Rectangle(400, 700, 400, 80))
        'receive date
        MyGraphics.DrawString("派件日期", MySmallFont, New SolidBrush(Color.Black), 401, 785)
        MyGraphics.DrawRectangle(mypen, New Rectangle(400, 700, 200, 80))
        'Remarks
        MyGraphics.DrawString("备注", MySmallFont, New SolidBrush(Color.Black), 401, 820)
        'Remarks Text
        MyGraphics.DrawString(nodeList2(0).Attributes.GetNamedItem("remark").InnerText, MySmallFont, New SolidBrush(Color.Black), 480, 820)

        MyGraphics.DrawLine(mypen1, 0, 850, 800, 850)
        MyGraphics.DrawLine(mypen1, 0, 855, 800, 855)
        'SF 
        MyGraphics.DrawString("顺丰速运", MySmallFont, New SolidBrush(Color.Black), 10, 860)
        'SF No
        MyGraphics.DrawString("4008111111", MySmallFont, New SolidBrush(Color.Black), 150, 860)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 855, 350, 45))
        'waybill number
        MyGraphics.DrawString("运单号码 ", MySmallFont, New SolidBrush(Color.Black), 351, 860)
        'Tracking Number number
        MyGraphics.DrawString(sTrackNo, MySmallFont, New SolidBrush(Color.Black), 480, 860)
        MyGraphics.DrawLine(mypen, 0, 900, 800, 900)
        ''Shipper
        MyGraphics.DrawString("寄件方信息", MySmallFont, New SolidBrush(Color.Black), 10, 910)
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("j_company").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 10, 940)
        'Contact Name
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("j_contact").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 200, 940)
        'Phone Number
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("j_tel").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 350, 940)
        ' MyGraphics.DrawString("Customer Reference : " + Req["TxtPono"], MyMediumFont, new SolidBrush(Color.Black), 500, 190);
        'From Address
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("j_address").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 10, 940)
        'From city state pin country
        MyGraphics.DrawString((nodeList(0).Attributes.GetNamedItem("j_city").InnerText + (" " + ("北京市" + ("" + (nodeList(0).Attributes.GetNamedItem("j_province").InnerText + (" " + "中國")))))), MySmallFontCh, New SolidBrush(Color.Black), 10, 970)
        'Origin
        MyGraphics.DrawRectangle(mypen, New Rectangle(500, 900, 300, 300))
        'Cargo
        MyGraphics.DrawString("托寄物信息", MySmallFont, New SolidBrush(Color.Black), 501, 910)
        MyGraphics.DrawLine(mypen, 0, 1050, 800, 1050)
        'Receiver
        MyGraphics.DrawString("收件方信息", MySmallFont, New SolidBrush(Color.Black), 10, 1060)
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("d_company").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 10, 1090)
        'Cantact Name
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("d_contact").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 200, 1090)
        'phone number
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("d_tel").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 350, 1090)
        'Address
        MyGraphics.DrawString(nodeList(0).Attributes.GetNamedItem("d_address").InnerText, MySmallFontCh, New SolidBrush(Color.Black), 10, 1120)
        'to city state pin country
        MyGraphics.DrawString((nodeList(0).Attributes.GetNamedItem("d_city").InnerText + (" " + (nodeList(0).Attributes.GetNamedItem("d_province").InnerText + (" " + ("" + (" " + "中國")))))), MySmallFontCh, New SolidBrush(Color.Black), 10, 1150)
        'Destination
        'Total Charge
        MyGraphics.DrawString("费用合计", MySmallFont, New SolidBrush(Color.Black), 501, 1060)
        MyGraphics.DrawRectangle(mypen, New Rectangle(500, 1050, 300, 50))
        'payment
        MyGraphics.DrawString("付款方式", MySmallFont, New SolidBrush(Color.Black), 501, 1120)
        'payment....
        MyGraphics.DrawString(payType, MySmallFont, New SolidBrush(Color.Black), 621, 1120)

        If sTrackNo.Length < 10 Then
            '  MyGraphics.DrawString(sTrackNo, MyHeaderFont, new SolidBrush(Color.Black), 240, 870);
            MyGraphics.DrawImage(img, 280, 5, 520, 145)
        Else
            '   MyGraphics.DrawString(sTrackNo, MyHeaderFont, new SolidBrush(Color.Black), 240, 870);
            MyGraphics.DrawImage(img, 280, 5, 520, 145)
        End If




        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(700, 1100, Nothing, System.IntPtr.Zero)
        thimg.Save(strExportFile, ImageFormat.Jpeg)

        Dim strThrumbPath As String = ""
        strThrumbPath = labelpath & sTrackNo & "_" & Palletno.ToString + ".gif"



        '  Dim imgThumb As System.Drawing.Image

        Try
            bmpImage.Save(strThrumbPath, Imaging.ImageFormat.Gif)

            'imgThumb = System.Drawing.Image.FromFile(strThrumbPath)
            'img.Save(strThrumbPath, System.Drawing.Imaging.ImageFormat.Jpeg)


            printstr = strThrumbPath

            PrintDocument1.DefaultPageSettings.Margins.Top = 0
            PrintDocument1.DefaultPageSettings.Margins.Left = 0
            PrintDocument1.DefaultPageSettings.Margins.Right = 0
            PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
            PrintDocument1.PrinterSettings.PrinterName = globalprinter

            PrintDocument1.Print()

        Catch ex As Exception
        End Try

        Try

            MyGraphics.Dispose()
        Catch ex As Exception

        End Try

    End Sub




    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        e.Graphics.DrawImage(im, 0, 0, 405, 610)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub


End Class
