Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.Net
Imports System.IO
Imports System.Drawing
Imports GenCode128
Imports System.Drawing.Imaging
Imports iTextSharp.text.pdf

Imports System.Drawing.Printing
Imports System.Xml.Linq
Imports System.Text
Imports System.Linq
Imports System.Web
Imports System.Diagnostics

Public Class FedExFreight
    Public printstr As String = ""
    Dim carrier As String = ""
    Dim labellength As Integer = 580
    Public PrintDocument1 As New PrintDocument
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public BOLDisable As String = ""
    Public configXML1 As New XmlDocument
    Dim docxmldoc As New XmlDocument
    Public xlabelurl() As String = Nothing
    Public xlabelurl1 As String = ""
    Public Imagedata_Tags As String = ""
    Public label_image_byte_code As String = ""

    Public NoGenericLabel As String = ""
    Public NoGenericBol As String = ""
    Public Org_bol As String = "TRUE"
    Public Org_label As String = "YES"
    Public ShipURL As String = ""
    Public RateURL As String = ""
    Public PickupURL As String = ""
    Public ProductionFlag As String = ""

    Dim htmlbolurl As String = Nothing
    Public PickupReqNum As String = ""
    Public DeliveryNumner As String = ""
    Public ShipmentGenericFlag As String = ""
    Public PickupFlag As String = ""
    Public CustomRateFlag As String = ""
    Public ECSLOG As String = "NO"

    Public palletcount As Integer = 1
    Dim prntstr As String = ""
    Dim NumberOflabelsPrint As Integer = 0

    Public Sub New()
        Try
            ECSLOG = System.Configuration.ConfigurationManager.AppSettings("ECSLOG").ToUpper
        Catch ex As Exception

        End Try
    End Sub





    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            process.Start()
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("**************Printing started")
                objWriter.Close()
            Catch ex1 As Exception
            End Try
            Dim wtime As Integer = 3000
            Try
                Using sr As New StreamReader(lookupfolder & "shipping\ecs\PDFwaittime.txt")
                    wtime = sr.ReadLine
                End Using
            Catch ex As Exception

            End Try
            System.Threading.Thread.Sleep(wtime)
            Try
                process.Kill()
            Catch ex As Exception

            End Try

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub



    Public Function ProcessOpenAPI_Request(ByVal sxml As String, ByVal tar As String) As String
        Dim strPaymentType As String = ""
        Dim BOLurl As String = ""
        Dim Labelurl As String = ""
        Dim LTLPICKUP As String = ""
        Dim Imagedata_Tags As String = ""
        Dim CSPKey As String = "", CSPPassword As String = ""
        Dim strSurResponse As String = ""
        Dim strCurrency As String = "USD"
        Dim reqXML As New XmlDocument
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception
        End Try
        reqXML.LoadXml(sxml) 'Sender
        Try
            palletcount = reqXML.GetElementsByTagName("PackageCount")(0).InnerText
        Catch ex As Exception
        End Try
        Try
            ReDim Preserve xlabelurl(palletcount - 1)
        Catch ex As Exception
        End Try
        Dim trackingno As [String]() = New [String](Integer.Parse(reqXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Try
            If reqXML.GetElementsByTagName("PWLOG_DELIVERYNO").Count > 0 Then
                DeliveryNumner = reqXML.GetElementsByTagName("PWLOG_DELIVERYNO")(0).InnerText
            End If
            If DeliveryNumner = "" Then
                DeliveryNumner = System.DateTime.Now.ToString("yyyyMMddTHHmmssff")
            End If
        Catch ex As Exception

        End Try
        ''**************CheckingShipmentGenericFlag******************************************
        'Try
        '    ShipmentGenericFlag = reqXML.GetElementsByTagName("ShipmentGenericFlag")(0).InnerText.ToString()
        'Catch ex As Exception
        'End Try
        'Try
        '    If ShipmentGenericFlag.Trim().ToUpper() = "TRUE" Then
        '        Dim ResultXML As String = ProcessGenericRequest(sxml, tar)
        '        Return ResultXML
        '    End If
        'Catch ex As Exception
        'End Try
        '*******************************************************************************
        Try
            If reqXML.GetElementsByTagName("ShipURL").Count > 0 Then
                ShipURL = reqXML.GetElementsByTagName("ShipURL")(0).InnerText
            Else
                ShipURL = reqXML.GetElementsByTagName("URL")(0).InnerText
            End If
        Catch ex As Exception
        End Try


        If ShipURL = "" Or ShipURL Is Nothing Then
            ShipURL = "https://wsbeta.fedex.com:443/web-services/openship"
        End If

        Try
            PickupURL = reqXML.GetElementsByTagName("PickupURL")(0).InnerText
        Catch ex As Exception
        End Try

        If PickupURL = "" Or PickupURL Is Nothing Then
            PickupURL = "https://wsbeta.fedex.com:443/web-services/pickup"
        End If
        Try
            ProductionFlag = reqXML.GetElementsByTagName("ProductionFlag")(0).InnerText
        Catch ex As Exception
        End Try

        Try
            LTLPICKUP = System.Configuration.ConfigurationManager.AppSettings("LTLPICKUP").ToUpper
        Catch ex As Exception
        End Try

        If LTLPICKUP = "" Or LTLPICKUP Is Nothing Then
            LTLPICKUP = "NO"
        End If

        If reqXML.GetElementsByTagName("Org_label").Count > 0 Then
            Org_label = reqXML.GetElementsByTagName("Org_label")(0).InnerText
        End If


        If reqXML.GetElementsByTagName("Org_bol").Count > 0 Then
            Org_bol = reqXML.GetElementsByTagName("Org_bol")(0).InnerText
        End If



        Try
            NoGenericLabel = System.Configuration.ConfigurationManager.AppSettings("NoGenericLabel")
        Catch ex As Exception

        End Try
        If NoGenericLabel = "" Or NoGenericLabel = Nothing Then
            NoGenericLabel = ""
        End If
        Try
            NoGenericBol = System.Configuration.ConfigurationManager.AppSettings("NoGenericBol")
        Catch ex As Exception

        End Try
        If NoGenericBol = "" Or NoGenericBol = Nothing Then
            NoGenericBol = ""
        End If

        Try
            configXML1.LoadXml(reqXML.GetElementsByTagName("PWC")(0).OuterXml)

            docxmldoc = configXML1
        Catch ex As Exception

        End Try
        Dim Sender As New XmlDocument
        Sender.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml) 'Sender
        Dim Origin As New XmlDocument
        Origin.LoadXml(reqXML.GetElementsByTagName("Origin")(0).OuterXml) 'Sender
        Dim Recipient As New XmlDocument
        Recipient.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml) 'Recipient
        Dim SoldTo As New XmlDocument
        SoldTo.LoadXml(reqXML.GetElementsByTagName("SoldTo")(0).OuterXml) 'Recipient
        Dim PayXml As New XmlDocument
        PayXml.LoadXml(reqXML.GetElementsByTagName("Paymentinformation")(0).OuterXml) 'Paymentinformation
        Dim FreightShip As New XmlDocument
        FreightShip.LoadXml(reqXML.GetElementsByTagName("FreightShipmentDetail")(0).OuterXml) 'FreightShipmentDetail
        Dim SpService As New XmlDocument
        SpService.LoadXml(reqXML.GetElementsByTagName("SpecialServices")(0).OuterXml) 'SpecialServices
        Dim IntDtls As New XmlDocument
        Try
            IntDtls.LoadXml(reqXML.GetElementsByTagName("InternationalDetail")(0).OuterXml) 'InternationalDetail
        Catch ex As Exception
        End Try

        Dim AlternateBilling As String = ""
        Try
            AlternateBilling = reqXML.GetElementsByTagName("AlternateBilling")(0).InnerText.ToUpper
        Catch ex As Exception

        End Try

        Try
            strPaymentType = PayXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper
        Catch ex As Exception

        End Try

        If AlternateBilling = "TRUE" Then
            strPaymentType = "SENDER"
        End If
        Try
            CSPKey = reqXML.GetElementsByTagName("CspKey")(0).InnerText
        Catch ex As Exception
        End Try
        Try
            CSPPassword = reqXML.GetElementsByTagName("CspPassword")(0).InnerText
        Catch ex As Exception
        End Try

        If CSPKey = "" Or CSPKey Is Nothing Then
            CSPKey = "XxjJ4Q6Oq7LDKAKI"
        End If

        If CSPPassword = "" Or CSPPassword Is Nothing Then
            CSPPassword = "WxN0qZC4qD5u7RKi8TYyCpxDF"
        End If

        Dim strRequest As String = ""
        strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" >" & vbCrLf
        strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
        strRequest = strRequest & "<soapenv:Body>" & vbCrLf
        strRequest = strRequest & "<CreateOpenShipmentRequest xmlns=""http://fedex.com/ws/openship/v17"">" & vbCrLf
        strRequest = strRequest & "<WebAuthenticationDetail>" & vbCrLf

        strRequest = strRequest & "<ParentCredential>" & vbCrLf
        strRequest = strRequest & "<Key>" & CSPKey & "</Key>" & vbCrLf
        strRequest = strRequest & "<Password>" & CSPPassword & "</Password>" & vbCrLf
        strRequest = strRequest & "</ParentCredential>" & vbCrLf
        strRequest = strRequest & "<UserCredential>" & vbCrLf
        strRequest = strRequest & "<Key>" & reqXML.GetElementsByTagName("UserID")(0).InnerText & "</Key>" & vbCrLf
        strRequest = strRequest & "<Password>" & reqXML.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbCrLf
        strRequest = strRequest & "</UserCredential>" & vbCrLf
        strRequest = strRequest & "</WebAuthenticationDetail>" & vbCrLf
        strRequest = strRequest & "<ClientDetail>" & vbCrLf
        strRequest = strRequest & "<AccountNumber>" & reqXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
        strRequest = strRequest & "<MeterNumber>" & reqXML.GetElementsByTagName("MeterNumber")(0).InnerText & "</MeterNumber>" & vbCrLf

        strRequest = strRequest & "<IntegratorId>CGCS</IntegratorId>" & vbCrLf


        strRequest = strRequest & "</ClientDetail>" & vbCrLf

        strRequest = strRequest & "<TransactionDetail>" & vbCrLf

        strRequest = strRequest & "<CustomerTransactionId>" & reqXML.GetElementsByTagName("CustomerTransactionId")(0).InnerText & "</CustomerTransactionId>" & vbCrLf

        strRequest = strRequest & "</TransactionDetail>" & vbCrLf
        strRequest = strRequest & "<Version>" & vbCrLf
        strRequest = strRequest & "<ServiceId>ship</ServiceId>" & vbCrLf
        strRequest = strRequest & "<Major>17</Major>" & vbCrLf
        strRequest = strRequest & "<Intermediate>0</Intermediate>" & vbCrLf
        strRequest = strRequest & "<Minor>0</Minor>" & vbCrLf
        strRequest = strRequest & "</Version>" & vbCrLf
        strRequest = strRequest & "<Actions>CONFIRM</Actions>" & vbCrLf
        strRequest = strRequest & "<RequestedShipment>" & vbCrLf
        Dim dt As DateTime = Convert.ToDateTime(reqXML.GetElementsByTagName("ShipDate")(0).InnerText)
        strRequest = strRequest & "<ShipTimestamp>" & dt.ToString("yyyy-MM-ddThh:mm:ss") & "</ShipTimestamp>" & vbCrLf
        strRequest = strRequest & "<DropoffType>REGULAR_PICKUP</DropoffType>" & vbCrLf
        strRequest = strRequest & "<ServiceType>" & reqXML.GetElementsByTagName("ServiceType")(0).InnerText & "</ServiceType>" & vbCrLf
        strRequest = strRequest & "<PackagingType>YOUR_PACKAGING</PackagingType>" & vbCrLf


        strRequest = strRequest & "<TotalWeight>" & vbCrLf
        strRequest = strRequest & "<Units>" & reqXML.GetElementsByTagName("WeightUnits")(0).InnerText & "</Units>" & vbCrLf
        strRequest = strRequest & "<Value>" & reqXML.GetElementsByTagName("TotalWeight")(0).InnerText & "</Value>" & vbCrLf
        strRequest = strRequest & "</TotalWeight>" & vbCrLf


        Try
            strRequest = strRequest & "<PreferredCurrency>" & reqXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</PreferredCurrency>" & vbCrLf
        Catch ex As Exception
            strRequest = strRequest & "<PreferredCurrency>USD</PreferredCurrency>" & vbCrLf
        End Try

        strRequest = strRequest & "<Shipper>" & vbCrLf

        strRequest = strRequest & "<AccountNumber>" & reqXML.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf


        strRequest = strRequest & "<Contact>" & vbCrLf

        strRequest = strRequest & "<ContactId></ContactId>" & vbCrLf

        strRequest = strRequest & "<PersonName>" & removeSplcharactersXML(Sender.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf

        strRequest = strRequest & "<Title></Title>" & vbCrLf

        strRequest = strRequest & "<CompanyName>" & removeSplcharactersXML(Sender.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf

        'strRequest = strRequest & "<PhoneNumber>" & removeSplcharactersXML(Sender.GetElementsByTagName("Phone")(0).InnerText) & "</PhoneNumber>" & vbCrLf

        'strRequest = strRequest & "<PhoneExtension>0000</PhoneExtension>" & vbCrLf
        Dim strSPhoneNo As String = removeSplcharactersXML(Sender.GetElementsByTagName("Phone")(0).InnerText)
        Try

            If strSPhoneNo.Length > 10 Then
                strRequest = strRequest & "<PhoneNumber>" & strSPhoneNo.Substring(0, 10) & "</PhoneNumber>" & vbCrLf
                strRequest = strRequest & "<PhoneExtension>" & strSPhoneNo.Substring(10, strSPhoneNo.Length - 10) & "</PhoneExtension>" & vbCrLf
            Else
                strRequest = strRequest & "<PhoneNumber>" & strSPhoneNo & "</PhoneNumber>" & vbCrLf
                strRequest = strRequest & "<PhoneExtension></PhoneExtension>" & vbCrLf
            End If
        Catch ex As Exception
            strRequest = strRequest & "<PhoneNumber>" & strSPhoneNo & "</PhoneNumber>" & vbCrLf
            strRequest = strRequest & "<PhoneExtension></PhoneExtension>" & vbCrLf
        End Try

        strRequest = strRequest & "<TollFreePhoneNumber>0000000000</TollFreePhoneNumber>" & vbCrLf

        strRequest = strRequest & "<PagerNumber>0000000000</PagerNumber>" & vbCrLf

        strRequest = strRequest & "<FaxNumber>00000000000</FaxNumber>" & vbCrLf

        strRequest = strRequest & "<EMailAddress>" & removeSplcharactersXML(Sender.GetElementsByTagName("Email")(0).InnerText) & "</EMailAddress>" & vbCrLf
        strRequest = strRequest & "</Contact>" & vbCrLf

        strRequest = strRequest & "<Address>" & vbCrLf

        strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(Sender.GetElementsByTagName("StreetLine1")(0).InnerText) & "</StreetLines>" & vbCrLf

        If Sender.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
            strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(Sender.GetElementsByTagName("StreetLine2")(0).InnerText) & "</StreetLines>" & vbCrLf
        End If
        Try
            If Sender.GetElementsByTagName("StreetLine3")(0).InnerText <> "" Then
                strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(Sender.GetElementsByTagName("StreetLine3")(0).InnerText) & "</StreetLines>" & vbCrLf
            End If
        Catch ex As Exception

        End Try
        strRequest = strRequest & "<City>" & removeSplcharactersXML(Sender.GetElementsByTagName("City")(0).InnerText) & "</City>" & vbCrLf

        strRequest = strRequest & "<StateOrProvinceCode>" & removeSplcharactersXML(Sender.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</StateOrProvinceCode>" & vbCrLf

        strRequest = strRequest & "<PostalCode>" & removeSplcharactersXML(Sender.GetElementsByTagName("PostalCode")(0).InnerText) & "</PostalCode>" & vbCrLf

        strRequest = strRequest & "<UrbanizationCode></UrbanizationCode>" & vbCrLf

        strRequest = strRequest & "<CountryCode>" & removeSplcharactersXML(Sender.GetElementsByTagName("CountryCode")(0).InnerText) & "</CountryCode>" & vbCrLf


        strRequest = strRequest & "</Address>" & vbCrLf
        strRequest = strRequest & "</Shipper>" & vbCrLf

        strRequest = strRequest & "<Recipient>" & vbCrLf


        strRequest = strRequest & "<Contact>" & vbCrLf

        strRequest = strRequest & "<ContactId></ContactId>" & vbCrLf

        strRequest = strRequest & "<PersonName>" & removeSplcharactersXML(Recipient.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf

        strRequest = strRequest & "<Title></Title>" & vbCrLf

        strRequest = strRequest & "<CompanyName>" & removeSplcharactersXML(Recipient.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf

        'strRequest = strRequest & "<PhoneNumber>" & removeSplcharactersXML(Recipient.GetElementsByTagName("Phone")(0).InnerText) & "</PhoneNumber>" & vbCrLf

        'strRequest = strRequest & "<PhoneExtension>0000</PhoneExtension>" & vbCrLf
        Dim strRPhoneNo As String = removeSplcharactersXML(Recipient.GetElementsByTagName("Phone")(0).InnerText)
        Try
            If strRPhoneNo.Length > 10 Then
                strRequest = strRequest & "<PhoneNumber>" & strRPhoneNo.Substring(0, 10) & "</PhoneNumber>" & vbCrLf
                strRequest = strRequest & "<PhoneExtension>" & strRPhoneNo.Substring(10, strRPhoneNo.Length - 10) & "</PhoneExtension>" & vbCrLf
            Else
                strRequest = strRequest & "<PhoneNumber>" & strRPhoneNo & "</PhoneNumber>" & vbCrLf
                strRequest = strRequest & "<PhoneExtension></PhoneExtension>" & vbCrLf
            End If
        Catch ex As Exception
            strRequest = strRequest & "<PhoneNumber>" & strRPhoneNo & "</PhoneNumber>" & vbCrLf
            strRequest = strRequest & "<PhoneExtension></PhoneExtension>" & vbCrLf
        End Try
        strRequest = strRequest & "<TollFreePhoneNumber>0000000000</TollFreePhoneNumber>" & vbCrLf

        strRequest = strRequest & "<PagerNumber>0000000000</PagerNumber>" & vbCrLf

        strRequest = strRequest & "<FaxNumber>00000000000</FaxNumber>" & vbCrLf

        strRequest = strRequest & "<EMailAddress>" & removeSplcharactersXML(Recipient.GetElementsByTagName("Email")(0).InnerText) & "</EMailAddress>" & vbCrLf
        strRequest = strRequest & "</Contact>" & vbCrLf

        strRequest = strRequest & "<Address>" & vbCrLf

        strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(Recipient.GetElementsByTagName("StreetLine1")(0).InnerText) & "</StreetLines>" & vbCrLf

        If Recipient.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
            strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(Recipient.GetElementsByTagName("StreetLine2")(0).InnerText) & "</StreetLines>" & vbCrLf
        End If
        Try
            If Recipient.GetElementsByTagName("StreetLine3")(0).InnerText <> "" Then
                strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(Recipient.GetElementsByTagName("StreetLine3")(0).InnerText) & "</StreetLines>" & vbCrLf
            End If
        Catch ex As Exception

        End Try
        strRequest = strRequest & "<City>" & removeSplcharactersXML(Recipient.GetElementsByTagName("City")(0).InnerText) & "</City>" & vbCrLf

        strRequest = strRequest & "<StateOrProvinceCode>" & removeSplcharactersXML(Recipient.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</StateOrProvinceCode>" & vbCrLf

        strRequest = strRequest & "<PostalCode>" & removeSplcharactersXML(Recipient.GetElementsByTagName("PostalCode")(0).InnerText) & "</PostalCode>" & vbCrLf

        strRequest = strRequest & "<UrbanizationCode></UrbanizationCode>" & vbCrLf

        strRequest = strRequest & "<CountryCode>" & removeSplcharactersXML(Recipient.GetElementsByTagName("CountryCode")(0).InnerText) & "</CountryCode>" & vbCrLf
        Try
            If SpService.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper = "TRUE" Then
                strRequest = strRequest & "<Residential>true</Residential>" & vbCrLf
            Else
                strRequest = strRequest & "<Residential>false</Residential>" & vbCrLf
            End If
        Catch ex As Exception
            strRequest = strRequest & "<Residential>false</Residential>" & vbCrLf
        End Try
        strRequest = strRequest & "</Address>" & vbCrLf
        strRequest = strRequest & "</Recipient>" & vbCrLf


        strRequest = strRequest & "<Origin>" & vbCrLf

        strRequest = strRequest & "<Contact>" & vbCrLf

        strRequest = strRequest & "<ContactId></ContactId>" & vbCrLf

        strRequest = strRequest & "<PersonName>" & removeSplcharactersXML(Origin.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf

        strRequest = strRequest & "<Title></Title>" & vbCrLf

        strRequest = strRequest & "<CompanyName>" & removeSplcharactersXML(Origin.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf

        strRequest = strRequest & "<PhoneNumber>" & removeSplcharactersXML(Origin.GetElementsByTagName("Phone")(0).InnerText) & "</PhoneNumber>" & vbCrLf

        strRequest = strRequest & "<PhoneExtension>0000</PhoneExtension>" & vbCrLf

        strRequest = strRequest & "<TollFreePhoneNumber>0000000000</TollFreePhoneNumber>" & vbCrLf

        strRequest = strRequest & "<PagerNumber>0000000000</PagerNumber>" & vbCrLf

        strRequest = strRequest & "<FaxNumber>00000000000</FaxNumber>" & vbCrLf

        strRequest = strRequest & "<EMailAddress>" & removeSplcharactersXML(Origin.GetElementsByTagName("Email")(0).InnerText) & "</EMailAddress>" & vbCrLf
        strRequest = strRequest & "</Contact>" & vbCrLf

        strRequest = strRequest & "<Address>" & vbCrLf

        strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(Origin.GetElementsByTagName("StreetLine1")(0).InnerText) & "</StreetLines>" & vbCrLf

        If Origin.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
            strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(Origin.GetElementsByTagName("StreetLine2")(0).InnerText) & "</StreetLines>" & vbCrLf
        End If
        Try
            If Origin.GetElementsByTagName("StreetLine3")(0).InnerText <> "" Then
                strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(Origin.GetElementsByTagName("StreetLine3")(0).InnerText) & "</StreetLines>" & vbCrLf
            End If
        Catch ex As Exception

        End Try
        strRequest = strRequest & "<City>" & removeSplcharactersXML(Origin.GetElementsByTagName("City")(0).InnerText) & "</City>" & vbCrLf

        strRequest = strRequest & "<StateOrProvinceCode>" & removeSplcharactersXML(Origin.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</StateOrProvinceCode>" & vbCrLf

        strRequest = strRequest & "<PostalCode>" & removeSplcharactersXML(Origin.GetElementsByTagName("PostalCode")(0).InnerText) & "</PostalCode>" & vbCrLf

        strRequest = strRequest & "<UrbanizationCode></UrbanizationCode>" & vbCrLf

        strRequest = strRequest & "<CountryCode>" & removeSplcharactersXML(Origin.GetElementsByTagName("CountryCode")(0).InnerText) & "</CountryCode>" & vbCrLf



        strRequest = strRequest & "<Residential>false</Residential>" & vbCrLf
        strRequest = strRequest & "</Address>" & vbCrLf
        strRequest = strRequest & "</Origin>" & vbCrLf

        strRequest = strRequest & "<SoldTo>" & vbCrLf


        strRequest = strRequest & "<Contact>" & vbCrLf

        strRequest = strRequest & "<ContactId></ContactId>" & vbCrLf

        strRequest = strRequest & "<PersonName>" & removeSplcharactersXML(SoldTo.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf

        strRequest = strRequest & "<Title></Title>" & vbCrLf

        strRequest = strRequest & "<CompanyName>" & removeSplcharactersXML(SoldTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf

        strRequest = strRequest & "<PhoneNumber>" & removeSplcharactersXML(SoldTo.GetElementsByTagName("Phone")(0).InnerText) & "</PhoneNumber>" & vbCrLf

        strRequest = strRequest & "<PhoneExtension>0000</PhoneExtension>" & vbCrLf

        strRequest = strRequest & "<TollFreePhoneNumber>0000000000</TollFreePhoneNumber>" & vbCrLf

        strRequest = strRequest & "<PagerNumber>0000000000</PagerNumber>" & vbCrLf

        strRequest = strRequest & "<FaxNumber>00000000000</FaxNumber>" & vbCrLf

        strRequest = strRequest & "<EMailAddress>" & removeSplcharactersXML(SoldTo.GetElementsByTagName("Email")(0).InnerText) & "</EMailAddress>" & vbCrLf
        strRequest = strRequest & "</Contact>" & vbCrLf

        strRequest = strRequest & "<Address>" & vbCrLf

        strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(SoldTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "</StreetLines>" & vbCrLf

        If SoldTo.GetElementsByTagName("StreetLine2")(0).InnerText <> "" Then
            strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(SoldTo.GetElementsByTagName("StreetLine2")(0).InnerText) & "</StreetLines>" & vbCrLf
        End If
        Try
            If SoldTo.GetElementsByTagName("StreetLine3")(0).InnerText <> "" Then
                strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(SoldTo.GetElementsByTagName("StreetLine3")(0).InnerText) & "</StreetLines>" & vbCrLf
            End If
        Catch ex As Exception

        End Try
        strRequest = strRequest & "<City>" & removeSplcharactersXML(SoldTo.GetElementsByTagName("City")(0).InnerText) & "</City>" & vbCrLf

        strRequest = strRequest & "<StateOrProvinceCode>" & removeSplcharactersXML(SoldTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</StateOrProvinceCode>" & vbCrLf

        strRequest = strRequest & "<PostalCode>" & removeSplcharactersXML(SoldTo.GetElementsByTagName("PostalCode")(0).InnerText) & "</PostalCode>" & vbCrLf

        strRequest = strRequest & "<UrbanizationCode></UrbanizationCode>" & vbCrLf

        strRequest = strRequest & "<CountryCode>" & removeSplcharactersXML(SoldTo.GetElementsByTagName("CountryCode")(0).InnerText) & "</CountryCode>" & vbCrLf


        strRequest = strRequest & "<Residential>false</Residential>" & vbCrLf
        strRequest = strRequest & "</Address>" & vbCrLf
        strRequest = strRequest & "</SoldTo>" & vbCrLf

        strRequest = strRequest & "<ShippingChargesPayment>" & vbCrLf
        If strPaymentType.Contains("THIRD") Or strPaymentType.Contains("3RD") Then
            strRequest = strRequest & "<PaymentType>THIRD_PARTY</PaymentType>" & vbCrLf
        ElseIf strPaymentType.Contains("COLLECT") Or strPaymentType.Contains("RECIPIENT") Then
            strRequest = strRequest & "<PaymentType>RECIPIENT</PaymentType>" & vbCrLf
        ElseIf strPaymentType.Contains("PREPAID") Or strPaymentType.Contains("SENDER") Then
            strRequest = strRequest & "<PaymentType>SENDER</PaymentType>" & vbCrLf
        Else
            strRequest = strRequest & "<PaymentType>" & strPaymentType & "</PaymentType>" & vbCrLf
        End If


        strRequest = strRequest & "<Payor>" & vbCrLf

        strRequest = strRequest & "<ResponsibleParty>" & vbCrLf
        If strPaymentType = "SENDER" Or strPaymentType = "PREPAID" Then
            strRequest = strRequest & "<AccountNumber>" + FreightShip.GetElementsByTagName("FreightAccountNumber")(0).InnerText + "</AccountNumber>" & vbCrLf
        Else
            strRequest = strRequest & "<AccountNumber>" + PayXml.GetElementsByTagName("PayerAccountNumber")(0).InnerText + "</AccountNumber>" & vbCrLf
        End If
        'strRequest = strRequest & "<AccountNumber>" & PayXml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf

        strRequest = strRequest & "<Contact>" & vbCrLf


        strRequest = strRequest & "<PersonName>" & removeSplcharactersXML(PayXml.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf

        strRequest = strRequest & "<Title></Title>" & vbCrLf

        strRequest = strRequest & "<CompanyName>" & removeSplcharactersXML(PayXml.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf

        strRequest = strRequest & "<PhoneNumber>" & removeSplcharactersXML(PayXml.GetElementsByTagName("Phone")(0).InnerText) & "</PhoneNumber>" & vbCrLf

        strRequest = strRequest & "<PhoneExtension>0000</PhoneExtension>" & vbCrLf


        strRequest = strRequest & "<EMailAddress>" & removeSplcharactersXML(PayXml.GetElementsByTagName("Email")(0).InnerText) & "</EMailAddress>" & vbCrLf
        strRequest = strRequest & "</Contact>" & vbCrLf

        strRequest = strRequest & "<Address>" & vbCrLf

        strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(PayXml.GetElementsByTagName("StreetLine1")(0).InnerText) & "</StreetLines>" & vbCrLf

        strRequest = strRequest & "<City>" & removeSplcharactersXML(PayXml.GetElementsByTagName("City")(0).InnerText) & "</City>" & vbCrLf

        strRequest = strRequest & "<StateOrProvinceCode>" & removeSplcharactersXML(PayXml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</StateOrProvinceCode>" & vbCrLf

        strRequest = strRequest & "<PostalCode>" & removeSplcharactersXML(PayXml.GetElementsByTagName("PostalCode")(0).InnerText) & "</PostalCode>" & vbCrLf


        strRequest = strRequest & "<CountryCode>" & removeSplcharactersXML(PayXml.GetElementsByTagName("CountryCode")(0).InnerText) & "</CountryCode>" & vbCrLf
        strRequest = strRequest & "</Address>" & vbCrLf
        strRequest = strRequest & "</ResponsibleParty>" & vbCrLf
        strRequest = strRequest & "</Payor>" & vbCrLf
        strRequest = strRequest & "</ShippingChargesPayment>" & vbCrLf

        strRequest = strRequest & "<SpecialServicesRequested>" & vbCrLf


        Try
            If SpService.GetElementsByTagName("DONOTBREAKDOWNPALLETS")(0).InnerText.ToUpper = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>DO_NOT_BREAK_DOWN_PALLETS</SpecialServiceTypes>" & vbCrLf
            End If
        Catch ex As Exception

        End Try
        Try
            If SpService.GetElementsByTagName("DONOTSTACKPALLETS")(0).InnerText.ToUpper = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>DO_NOT_STACK_PALLETS</SpecialServiceTypes>" & vbCrLf
            End If
        Catch ex As Exception

        End Try

        Try
            If SpService.GetElementsByTagName("GuaranteedService")(0).InnerText.ToUpper = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>FREIGHT_GUARANTEE</SpecialServiceTypes>" & vbCrLf
            End If
        Catch ex As Exception

        End Try
        'If SpService.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper = "TRUE" Then
        '    strRequest = strRequest & "<SpecialServiceTypes>INSIDE_PICKUP</SpecialServiceTypes>" & vbCrLf
        'End If

        'If SpService.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper = "TRUE" Then
        '    strRequest = strRequest & "<SpecialServiceTypes>INSIDE_DELIVERY</SpecialServiceTypes>" & vbCrLf
        'End If

        'If SpService.GetElementsByTagName("LiftGatePickup")(0).InnerText.ToUpper = "TRUE" Then
        '    strRequest = strRequest & "<SpecialServiceTypes>LIFTGATE_PICKUP</SpecialServiceTypes>" & vbCrLf
        'End If

        'If SpService.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper = "TRUE" Then
        '    strRequest = strRequest & "<SpecialServiceTypes>LIFTGATE_DELIVERY</SpecialServiceTypes>" & vbCrLf
        'End If
        'If SpService.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper = "TRUE" Then
        '    strRequest = strRequest & "<SpecialServiceTypes>RESIDENTIAL_PICKUP</SpecialServiceTypes>" & vbCrLf
        'End If
        'If SpService.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper = "TRUE" Then
        '    strRequest = strRequest & "<SpecialServiceTypes>RESIDENTIAL_DELIVERY</SpecialServiceTypes>" & vbCrLf
        'End If
        'If SpService.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper = "TRUE" Then
        '    strRequest = strRequest & "<SpecialServiceTypes>LIMITED_ACCESS_PICKUP</SpecialServiceTypes>" & vbCrLf
        'End If
        'If SpService.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper = "TRUE" Then
        '    strRequest = strRequest & "<SpecialServiceTypes>LIMITED_ACCESS_DELIVERY</SpecialServiceTypes>" & vbCrLf
        'End If
        'If SpService.GetElementsByTagName("TradeShowPickup")(0).InnerText.ToUpper = "TRUE" Then
        '    strRequest = strRequest & "<SpecialServiceTypes>TRADE_SHOW_PICKUP</SpecialServiceTypes>" & vbCrLf
        'End If
        'If SpService.GetElementsByTagName("TradeShowDelivery")(0).InnerText.ToUpper = "TRUE" Then
        '    strRequest = strRequest & "<SpecialServiceTypes>TRADE_SHOW_DELIVERY</SpecialServiceTypes>" & vbCrLf
        'End If

        Try
            If SpService.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>INSIDE_PICKUP</SpecialServiceTypes>" & vbCrLf
            End If
        Catch ex As Exception
        End Try
        Try
            If reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y") Or reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("T") Then
                strRequest = strRequest & "<SpecialServiceTypes>DANGEROUS_GOODS</SpecialServiceTypes>" & vbCrLf
            End If
        Catch ex As Exception

        End Try
        Try
            If SpService.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>INSIDE_DELIVERY</SpecialServiceTypes>" & vbCrLf
            End If
        Catch ex As Exception
        End Try
        Try
            If SpService.GetElementsByTagName("LiftGatePickup")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>LIFTGATE_PICKUP</SpecialServiceTypes>" & vbCrLf
            End If
        Catch ex As Exception
        End Try
        Try
            If SpService.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>LIFTGATE_DELIVERY</SpecialServiceTypes>" & vbCrLf
            End If
        Catch ex As Exception
        End Try
        Try
            If SpService.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>LIMITED_ACCESS_PICKUP</SpecialServiceTypes>" & vbCrLf
            End If
        Catch ex As Exception
        End Try
        Try
            If SpService.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>LIMITED_ACCESS_DELIVERY</SpecialServiceTypes>" & vbCrLf
            End If
        Catch ex As Exception
        End Try
        Try
            If SpService.GetElementsByTagName("CallbeforeDelivery")(0).InnerText.ToString().ToUpper() = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>CALL_BEFORE_DELIVERY</SpecialServiceTypes>" + Environment.NewLine
            End If
        Catch ex As Exception

        End Try

        'Try
        '    If SpService.GetElementsByTagName("Oversize")(0).InnerText.ToUpper = "TRUE" Then
        '        strRequest = strRequest & "<SpecialServiceTypes>EXTREME_LENGTH</SpecialServiceTypes>" & vbCrLf
        '    End If
        'Catch ex As Exception

        'End Try


        'Dim dblDim As [Double] = 0.0
        'Try
        '    Dim packnodelist1 As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
        '    dblDim = Convert.ToDouble(packnodelist1(0).SelectSingleNode("Length").InnerText.ToString().Trim()) ' * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Width").InnerText.ToString().Trim()) * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Height").InnerText.ToString().Trim())
        '    dblDim = dblDim / 12
        '    dblDim = Math.Ceiling(dblDim).ToString()
        'Catch ex As Exception

        'End Try

        Dim Noofitems As Integer = 1
        Dim dblTDim As [Double] = 1
        Try
            Dim packnodelist1 As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
            If reqXML.GetElementsByTagName("OverLength")(0).InnerText.ToUpper.ToString() = "TRUE" Then
                For i As Integer = 0 To packnodelist1.Count - 1
                    'Noofitems = packnodelist1(i).SelectSingleNode("NumberOfBoxes").InnerText
                    Dim dblDim As [Double] = 0.0
                    dblDim = Convert.ToDouble(packnodelist1(i).SelectSingleNode("Length").InnerText.ToString().Trim()) ' * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Width").InnerText.ToString().Trim()) * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Height").InnerText.ToString().Trim())
                    dblDim = dblDim / 12
                    dblDim = Noofitems * (dblDim)
                    dblDim = CInt(dblDim)

                    Try
                        If dblDim >= dblTDim Then
                            dblTDim = dblDim
                            '  Exit For
                        End If
                    Catch ex As Exception

                    End Try
                Next
            End If

        Catch ex As Exception

        End Try
        Try
            If SpService.GetElementsByTagName("OverLength")(0).InnerText.ToUpper = "TRUE" Then
                If dblTDim >= 8 And dblTDim < 12 Then
                    strRequest = strRequest & "<SpecialServiceTypes>OVER_LENGTH</SpecialServiceTypes>" & vbCrLf
                ElseIf dblTDim >= 12 Then
                    strRequest = strRequest & "<SpecialServiceTypes>EXTREME_LENGTH</SpecialServiceTypes>" & vbCrLf
                End If
            End If
        Catch ex As Exception

        End Try




        Try
            If SpService.GetElementsByTagName("Extremesize")(0).InnerText.ToUpper = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>EXTREME_LENGTH</SpecialServiceTypes>" & vbCrLf
            End If
        Catch ex As Exception

        End Try

        Dim overd As String = ""
        'Try
        '    overd = SpService.GetElementsByTagName("OverLength")(0).InnerText.ToUpper()
        'Catch ex As Exception
        'End Try
        Try
            If overd.Trim() = "" Then
                overd = SpService.GetElementsByTagName("Oversize")(0).InnerText.ToUpper()
            End If
        Catch ex As Exception
        End Try

        Try
            If overd = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>EXTREME_LENGTH</SpecialServiceTypes>" & vbCrLf
            End If
        Catch ex As Exception

        End Try

        Try
            If reqXML.GetElementsByTagName("EmailNotification")(0).InnerText.ToUpper() = "TRUE" Then
                strRequest = strRequest & "<SpecialServiceTypes>EVENT_NOTIFICATION</SpecialServiceTypes>" & vbCrLf
                strRequest = strRequest & "<EventNotificationDetail>"

                strRequest = strRequest & "<EventNotifications>"
                strRequest = strRequest & "<Role>SHIPPER</Role>"
                strRequest = strRequest & "<Events>ON_SHIPMENT</Events>"
                strRequest = strRequest & "<NotificationDetail>"
                strRequest = strRequest & "<NotificationType>EMAIL</NotificationType>"
                strRequest = strRequest & "<EmailDetail>"
                strRequest = strRequest & "<EmailAddress>" & Sender.GetElementsByTagName("Email")(0).InnerText & "</EmailAddress>"
                strRequest = strRequest & "<Name/>"
                strRequest = strRequest & "</EmailDetail>"
                strRequest = strRequest & "<Localization>"
                strRequest = strRequest & "<LanguageCode>EN</LanguageCode>"
                strRequest = strRequest & "<LocaleCode/>"
                strRequest = strRequest & "</Localization>"
                strRequest = strRequest & "</NotificationDetail>"
                strRequest = strRequest & "<FormatSpecification>"
                strRequest = strRequest & "<Type>HTML</Type>"
                strRequest = strRequest & "</FormatSpecification>"
                strRequest = strRequest & "</EventNotifications>"

                strRequest = strRequest & "<EventNotifications>"
                strRequest = strRequest & "<Role>RECIPIENT</Role>"
                strRequest = strRequest & "<Events>ON_SHIPMENT</Events>"
                strRequest = strRequest & "<NotificationDetail>"
                strRequest = strRequest & "<NotificationType>EMAIL</NotificationType>"
                strRequest = strRequest & "<EmailDetail>"
                strRequest = strRequest & "<EmailAddress>" & SoldTo.GetElementsByTagName("Email")(0).InnerText & "</EmailAddress>"
                strRequest = strRequest & "<Name/>"
                strRequest = strRequest & "</EmailDetail>"
                strRequest = strRequest & "<Localization>"
                strRequest = strRequest & "<LanguageCode>EN</LanguageCode>"
                strRequest = strRequest & "<LocaleCode/>"
                strRequest = strRequest & "</Localization>"
                strRequest = strRequest & "</NotificationDetail>"
                strRequest = strRequest & "<FormatSpecification>"
                strRequest = strRequest & "<Type>HTML</Type>"
                strRequest = strRequest & "</FormatSpecification>"
                strRequest = strRequest & "</EventNotifications>"

                strRequest = strRequest & "<EventNotifications>"
                strRequest = strRequest & "<Role>SHIPPER</Role>"
                strRequest = strRequest & "<Events>ON_EXCEPTION</Events>"
                strRequest = strRequest & "<NotificationDetail>"
                strRequest = strRequest & "<NotificationType>EMAIL</NotificationType>"
                strRequest = strRequest & "<EmailDetail>"
                strRequest = strRequest & "<EmailAddress>" & Sender.GetElementsByTagName("Email")(0).InnerText & "</EmailAddress>"
                strRequest = strRequest & "<Name/>"
                strRequest = strRequest & "</EmailDetail>"
                strRequest = strRequest & "<Localization>"
                strRequest = strRequest & "<LanguageCode>EN</LanguageCode>"
                strRequest = strRequest & "<LocaleCode/>"
                strRequest = strRequest & "</Localization>"
                strRequest = strRequest & "</NotificationDetail>"
                strRequest = strRequest & "<FormatSpecification>"
                strRequest = strRequest & "<Type>HTML</Type>"
                strRequest = strRequest & "</FormatSpecification>"
                strRequest = strRequest & "</EventNotifications>"

                strRequest = strRequest & "<EventNotifications>"
                strRequest = strRequest & "<Role>RECIPIENT</Role>"
                strRequest = strRequest & "<Events>ON_EXCEPTION</Events>"
                strRequest = strRequest & "<NotificationDetail>"
                strRequest = strRequest & "<NotificationType>EMAIL</NotificationType>"
                strRequest = strRequest & "<EmailDetail>"
                strRequest = strRequest & "<EmailAddress>" & SoldTo.GetElementsByTagName("Email")(0).InnerText & "</EmailAddress>"
                strRequest = strRequest & "<Name/>"
                strRequest = strRequest & "</EmailDetail>"
                strRequest = strRequest & "<Localization>"
                strRequest = strRequest & "<LanguageCode>EN</LanguageCode>"
                strRequest = strRequest & "<LocaleCode/>"
                strRequest = strRequest & "</Localization>"
                strRequest = strRequest & "</NotificationDetail>"
                strRequest = strRequest & "<FormatSpecification>"
                strRequest = strRequest & "<Type>HTML</Type>"
                strRequest = strRequest & "</FormatSpecification>"
                strRequest = strRequest & "</EventNotifications>"

                strRequest = strRequest & "<EventNotifications>"
                strRequest = strRequest & "<Role>SHIPPER</Role>"
                strRequest = strRequest & "<Events>ON_DELIVERY</Events>"
                strRequest = strRequest & "<NotificationDetail>"
                strRequest = strRequest & "<NotificationType>EMAIL</NotificationType>"
                strRequest = strRequest & "<EmailDetail>"
                strRequest = strRequest & "<EmailAddress>" & Sender.GetElementsByTagName("Email")(0).InnerText & "</EmailAddress>"
                strRequest = strRequest & "<Name/>"
                strRequest = strRequest & "</EmailDetail>"
                strRequest = strRequest & "<Localization>"
                strRequest = strRequest & "<LanguageCode>EN</LanguageCode>"
                strRequest = strRequest & "<LocaleCode/>"
                strRequest = strRequest & "</Localization>"
                strRequest = strRequest & "</NotificationDetail>"
                strRequest = strRequest & "<FormatSpecification>"
                strRequest = strRequest & "<Type>HTML</Type>"
                strRequest = strRequest & "</FormatSpecification>"
                strRequest = strRequest & "</EventNotifications>"

                strRequest = strRequest & "<EventNotifications>"
                strRequest = strRequest & "<Role>RECIPIENT</Role>"
                strRequest = strRequest & "<Events>ON_DELIVERY</Events>"
                strRequest = strRequest & "<NotificationDetail>"
                strRequest = strRequest & "<NotificationType>EMAIL</NotificationType>"
                strRequest = strRequest & "<EmailDetail>"
                strRequest = strRequest & "<EmailAddress>" & SoldTo.GetElementsByTagName("Email")(0).InnerText & "</EmailAddress>"
                strRequest = strRequest & "<Name/>"
                strRequest = strRequest & "</EmailDetail>"
                strRequest = strRequest & "<Localization>"
                strRequest = strRequest & "<LanguageCode>EN</LanguageCode>"
                strRequest = strRequest & "<LocaleCode/>"
                strRequest = strRequest & "</Localization>"
                strRequest = strRequest & "</NotificationDetail>"
                strRequest = strRequest & "<FormatSpecification>"
                strRequest = strRequest & "<Type>HTML</Type>"
                strRequest = strRequest & "</FormatSpecification>"
                strRequest = strRequest & "</EventNotifications>"

                strRequest = strRequest & "</EventNotificationDetail>"


            End If

        Catch ex As Exception

        End Try
        Try
            If reqXML.GetElementsByTagName("GuaranteedService")(0).InnerText.Trim.ToUpper = "TRUE" Then
                strRequest = strRequest & "<FreightGuaranteeDetail>" & vbCrLf
                If reqXML.GetElementsByTagName("GuaranteedService")(0).InnerText.ToUpper.Contains("MORNING") Then
                    strRequest = strRequest & "<Type>GUARANTEED_MORNING</Type>" & vbCrLf
                Else
                    strRequest = strRequest & "<Type>GUARANTEED_DATE</Type>" & vbCrLf
                End If
                'strRequest = strRequest & "<Date></Date>" & vbCrLf
                strRequest = strRequest & "</FreightGuaranteeDetail>" & vbCrLf
            End If


        Catch ex As Exception

        End Try
        strRequest = strRequest & "</SpecialServicesRequested>" & vbCrLf



        strRequest = strRequest & "<FreightShipmentDetail>" & vbCrLf
        If AlternateBilling.ToUpper().Trim() = "TRUE" Then
            Try


                strRequest = strRequest & "<AlternateBilling>" & vbCrLf
                strRequest = strRequest & "<AccountNumber>" & FreightShip.GetElementsByTagName("FreightAccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf
                strRequest = strRequest & "<Contact>" & vbCrLf


                strRequest = strRequest & "<PersonName>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf

                strRequest = strRequest & "<Title></Title>" & vbCrLf

                strRequest = strRequest & "<CompanyName>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf

                strRequest = strRequest & "<PhoneNumber>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("Phone")(0).InnerText) & "</PhoneNumber>" & vbCrLf


                strRequest = strRequest & "<EMailAddress>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("Email")(0).InnerText) & "</EMailAddress>" & vbCrLf
                strRequest = strRequest & "</Contact>" & vbCrLf

                strRequest = strRequest & "<Address>" & vbCrLf

                strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("StreetLine1")(0).InnerText) & "</StreetLines>" & vbCrLf

                strRequest = strRequest & "<City>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("City")(0).InnerText) & "</City>" & vbCrLf

                strRequest = strRequest & "<StateOrProvinceCode>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</StateOrProvinceCode>" & vbCrLf

                strRequest = strRequest & "<PostalCode>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("PostalCode")(0).InnerText) & "</PostalCode>" & vbCrLf



                strRequest = strRequest & "<CountryCode>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("CountryCode")(0).InnerText) & "</CountryCode>" & vbCrLf


                strRequest = strRequest & "<Residential>false</Residential>" & vbCrLf
                strRequest = strRequest & "</Address>" & vbCrLf
                strRequest = strRequest & "</AlternateBilling>" & vbCrLf

            Catch ex As Exception

            End Try
        Else
            Try
                strRequest = strRequest & "<FedExFreightAccountNumber>" & FreightShip.GetElementsByTagName("FreightAccountNumber")(0).InnerText & "</FedExFreightAccountNumber>" & vbCrLf

                strRequest = strRequest & "<FedExFreightBillingContactAndAddress>" & vbCrLf

                strRequest = strRequest & "<Contact>" & vbCrLf


                strRequest = strRequest & "<PersonName>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("Contact")(0).InnerText) & "</PersonName>" & vbCrLf

                strRequest = strRequest & "<Title></Title>" & vbCrLf

                strRequest = strRequest & "<CompanyName>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("CompanyName")(0).InnerText) & "</CompanyName>" & vbCrLf

                strRequest = strRequest & "<PhoneNumber>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("Phone")(0).InnerText) & "</PhoneNumber>" & vbCrLf


                strRequest = strRequest & "<EMailAddress>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("Email")(0).InnerText) & "</EMailAddress>" & vbCrLf
                strRequest = strRequest & "</Contact>" & vbCrLf

                strRequest = strRequest & "<Address>" & vbCrLf

                strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("StreetLine1")(0).InnerText) & "</StreetLines>" & vbCrLf

                strRequest = strRequest & "<City>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("City")(0).InnerText) & "</City>" & vbCrLf

                strRequest = strRequest & "<StateOrProvinceCode>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</StateOrProvinceCode>" & vbCrLf

                strRequest = strRequest & "<PostalCode>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("PostalCode")(0).InnerText) & "</PostalCode>" & vbCrLf



                strRequest = strRequest & "<CountryCode>" & removeSplcharactersXML(FreightShip.GetElementsByTagName("CountryCode")(0).InnerText) & "</CountryCode>" & vbCrLf


                strRequest = strRequest & "<Residential>false</Residential>" & vbCrLf
                strRequest = strRequest & "</Address>" & vbCrLf
                strRequest = strRequest & "</FedExFreightBillingContactAndAddress>" & vbCrLf

            Catch ex As Exception

            End Try
        End If


        For i As Integer = 0 To 0
            Try
                If reqXML.GetElementsByTagName("InvoiceNumber")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<PrintedReferences>" & vbCrLf

                    strRequest = strRequest & "<Type>SHIPPER_ID_NUMBER</Type>" & vbCrLf

                    strRequest = strRequest & "<Value>" & removeSplcharactersXML(reqXML.GetElementsByTagName("InvoiceNumber")(0).InnerText) & "</Value>" & vbCrLf
                    strRequest = strRequest & "</PrintedReferences>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            Try
                If reqXML.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText <> "" Then
                    strRequest = strRequest & "<PrintedReferences>" & vbCrLf

                    strRequest = strRequest & "<Type>BILL_OF_LADING</Type>" & vbCrLf

                    strRequest = strRequest & "<Value>" & removeSplcharactersXML(reqXML.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText) & "</Value>" & vbCrLf
                    strRequest = strRequest & "</PrintedReferences>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            Try
                If reqXML.GetElementsByTagName("CustomerRefOrderNum")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<PrintedReferences>" & vbCrLf

                    strRequest = strRequest & "<Type>CONSIGNEE_ID_NUMBER</Type>" & vbCrLf

                    strRequest = strRequest & "<Value>" & removeSplcharactersXML(reqXML.GetElementsByTagName("CustomerRefOrderNum")(0).InnerText) & "</Value>" & vbCrLf
                    strRequest = strRequest & "</PrintedReferences>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
        Next



        strRequest = strRequest & "<Role>SHIPPER</Role>" & vbCrLf

        ' strRequest = strRequest & "<CollectTermsType>STANDARD</CollectTermsType>" & vbCrLf
        Try
            If strPaymentType.Contains("RECIPIENT") Or strPaymentType.Contains("COLLECT") Then
                strRequest = strRequest & "<CollectTermsType>STANDARD</CollectTermsType>" & vbCrLf
            End If
        Catch ex As Exception

        End Try



        'strRequest = strRequest & "<LiabilityCoverageDetail>" & vbCrLf

        'strRequest = strRequest & "<CoverageType>USED_OR_RECONDITIONED</CoverageType>" & vbCrLf

        'strRequest = strRequest & "<CoverageAmount>" & vbCrLf
        'Try
        '    strRequest = strRequest & "<Currency>" & reqXML.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
        'Catch ex As Exception
        '    strRequest = strRequest & "<Currency>USD</Currency>" & vbCrLf
        'End Try

        'strRequest = strRequest & "<Amount>0.00</Amount>" & vbCrLf
        'strRequest = strRequest & "</CoverageAmount>" & vbCrLf
        'strRequest = strRequest & "</LiabilityCoverageDetail>" & vbCrLf

        strRequest = strRequest & "<TotalHandlingUnits>" & reqXML.GetElementsByTagName("PackageCount")(0).InnerText & "</TotalHandlingUnits>" & vbCrLf


        strRequest = strRequest & "<PalletWeight>" & vbCrLf
        strRequest = strRequest & "<Units>" & reqXML.GetElementsByTagName("WeightUnits")(0).InnerText & "</Units>" & vbCrLf
        strRequest = strRequest & "<Value>" & reqXML.GetElementsByTagName("PackageCount")(0).InnerText & "</Value>" & vbCrLf
        strRequest = strRequest & "</PalletWeight>" & vbCrLf


        Try
            If reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y") Or reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("TRUE") Then
                If reqXML.GetElementsByTagName("EmergencyContactNumber").Count > 0 Then
                    strRequest = strRequest & "<HazardousMaterialsEmergencyContactNumber>" & removeSplcharactersXML(reqXML.GetElementsByTagName("EmergencyContactNumber")(0).InnerText) & "</HazardousMaterialsEmergencyContactNumber>" & vbCrLf
                Else
                    strRequest = strRequest & "<HazardousMaterialsEmergencyContactNumber>" & removeSplcharactersXML(reqXML.GetElementsByTagName("Phone")(0).InnerText) & "</HazardousMaterialsEmergencyContactNumber>" & vbCrLf
                End If


                strRequest = strRequest & "<HazardousMaterialsOfferor>" & removeSplcharactersXML(reqXML.GetElementsByTagName("CompanyName")(0).InnerText) & "</HazardousMaterialsOfferor>" & vbCrLf
            End If
        Catch ex As Exception

        End Try
        Dim HandlingUnitsValue As String = ""
        For i As Integer = 0 To reqXML.GetElementsByTagName("Packagedetails").Count - 1

            Dim packxml As New XmlDocument
            packxml.LoadXml(reqXML.GetElementsByTagName("Packagedetails")(i).OuterXml)

            strRequest = strRequest & "<LineItems>" & vbCrLf
            strRequest = strRequest & "<Id>" + (i + 1).ToString() + "</Id>" & vbCrLf
            'strRequest = strRequest & "<FreightClass>CLASS_0" & packxml.GetElementsByTagName("Class")(0).InnerText & "</FreightClass>" & vbCrLf
            Try
                If packxml.GetElementsByTagName("Class")(0).InnerText <> "" Then
                    If packxml.GetElementsByTagName("Class")(0).InnerText.Length < 3 Then
                        strRequest = strRequest & "<FreightClass>CLASS_0" & packxml.GetElementsByTagName("Class")(0).InnerText & "</FreightClass>" & vbCrLf
                    ElseIf packxml.GetElementsByTagName("Class")(0).InnerText.Contains(".") Then
                        strRequest = strRequest & "<FreightClass>CLASS_0" & packxml.GetElementsByTagName("Class")(0).InnerText.Trim().Replace(".", "_") & "</FreightClass>" & vbCrLf
                    Else
                        strRequest = strRequest & "<FreightClass>CLASS_" & packxml.GetElementsByTagName("Class")(0).InnerText & "</FreightClass>" & vbCrLf
                    End If
                End If

            Catch ex As Exception
                'strRequest = strRequest & "<FreightClass>CLASS_0" & packxml.GetElementsByTagName("Class")(0).InnerText & "</FreightClass>" & vbCrLf
            End Try
            Try
                Try
                    HandlingUnitsValue = packxml.GetElementsByTagName("HandlingUnitsValue")(0).InnerText
                Catch ex As Exception
                    HandlingUnitsValue = "1"
                End Try
                Try
                    If Integer.Parse(HandlingUnitsValue) > 0 Then
                    Else
                        HandlingUnitsValue = "1"
                    End If
                Catch ex As Exception
                End Try
                strRequest = strRequest & "<HandlingUnits>" + HandlingUnitsValue + "</HandlingUnits>" & vbCrLf
            Catch ex As Exception
            End Try

            strRequest = strRequest & "<Packaging>" & packxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper & "</Packaging>" & vbCrLf
            Try
                strRequest = strRequest & "<Pieces>" & packxml.GetElementsByTagName("NumberOfBoxes")(0).InnerText & "</Pieces>" & vbCrLf
            Catch ex As Exception
                strRequest = strRequest & "<Pieces>1</Pieces>" & vbCrLf
            End Try
            Try
                strRequest = strRequest & "<NmfcCode>" & packxml.GetElementsByTagName("NMFCCode")(0).InnerText & "</NmfcCode>" & vbCrLf
            Catch ex As Exception

            End Try

            Try
                If reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y") Or reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("T") Then
                    strRequest = strRequest & "<HazardousMaterials>HAZARDOUS_MATERIALS</HazardousMaterials>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            Try
                If packxml.GetElementsByTagName("PoNumber")(0).InnerText.Trim() <> "" Then
                    strRequest = strRequest & "<PurchaseOrderNumber>" & removeSplcharactersXML(packxml.GetElementsByTagName("PoNumber")(0).InnerText) & "</PurchaseOrderNumber>" & vbCrLf
                End If
            Catch ex As Exception

            End Try


            strRequest = strRequest & "<Description>" & removeSplcharactersXML(packxml.GetElementsByTagName("Description")(0).InnerText) & "</Description>" & vbCrLf

            strRequest = strRequest & "<Weight>" & vbCrLf

            If packxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.Trim.Contains("LB") Then
                strRequest = strRequest & "<Units>LB</Units>" & vbCrLf
            Else
                strRequest = strRequest & "<Units>KG</Units>" & vbCrLf
            End If

            strRequest = strRequest & "<Value>" & packxml.GetElementsByTagName("WeightValue")(0).InnerText & "</Value>" & vbCrLf

            strRequest = strRequest & "</Weight>" & vbCrLf

            If packxml.GetElementsByTagName("Length")(0).InnerText <> "" And packxml.GetElementsByTagName("Width")(0).InnerText <> "" Then
                strRequest = strRequest & "<Dimensions>" & vbCrLf
                strRequest = strRequest & "<Length>" & packxml.GetElementsByTagName("Length")(0).InnerText & "</Length>" & vbCrLf
                strRequest = strRequest & "<Width>" & packxml.GetElementsByTagName("Width")(0).InnerText & "</Width>" & vbCrLf
                strRequest = strRequest & "<Height>" & packxml.GetElementsByTagName("Height")(0).InnerText & "</Height>" & vbCrLf
                strRequest = strRequest & "<Units>" & packxml.GetElementsByTagName("DimensionUnit")(0).InnerText & "</Units>" & vbCrLf
                strRequest = strRequest & "</Dimensions>" & vbCrLf
            End If



            strRequest = strRequest & "</LineItems>" & vbCrLf

        Next


        strRequest = strRequest & "</FreightShipmentDetail>" & vbCrLf
        Try
            strRequest = strRequest & "<DeliveryInstructions>" + removeSplcharactersXML(reqXML.GetElementsByTagName("SpecialInstructions")(0).InnerText) + "</DeliveryInstructions>" & vbCrLf
        Catch ex As Exception

        End Try


        If Sender.GetElementsByTagName("CountryCode")(0).InnerText <> Recipient.GetElementsByTagName("CountryCode")(0).InnerText Then
            strRequest = strRequest & "<CustomsClearanceDetail>" & vbCrLf

            Try
                Dim Brokerlist As XmlNodeList = IntDtls.SelectNodes("InternationalDetail/Broker")
                If Brokerlist.Count > 0 Then
                    strRequest = strRequest & "<Brokers>" & vbCrLf

                    strRequest = strRequest & "<Type>" & IntDtls.GetElementsByTagName("Type")(0).InnerText & "</Type>" & vbCrLf

                    For k As Integer = 0 To Brokerlist.Count - 1
                        strRequest = strRequest & "<Broker>" & vbCrLf

                        strRequest = strRequest & "<AccountNumber>" & Brokerlist(k).SelectSingleNode("AccountNumber").InnerText & "</AccountNumber>" & vbCrLf

                        strRequest = strRequest & "<Tins>" & vbCrLf
                        strRequest = strRequest & "<TinType>" & Brokerlist(k).SelectSingleNode("TINType").InnerText & "</TinType>" & vbCrLf
                        strRequest = strRequest & "<Number>" & Brokerlist(k).SelectSingleNode("TINNumber").InnerText & "</Number>" & vbCrLf

                        Try
                            strRequest = strRequest & "<Usage>" & Brokerlist(k).SelectSingleNode("Usage").InnerText & "</Usage>" & vbCrLf

                            strRequest = strRequest & "<EffectiveDate>" & Brokerlist(k).SelectSingleNode("EffectiveDate").InnerText & "</EffectiveDate>" & vbCrLf

                            strRequest = strRequest & "<ExpirationDate>" & Brokerlist(k).SelectSingleNode("ExpirationDate").InnerText & "</ExpirationDate>" & vbCrLf
                        Catch ex As Exception
                        End Try

                        strRequest = strRequest & "</Tins>" & vbCrLf

                        strRequest = strRequest & "<Contact>" & vbCrLf

                        strRequest = strRequest & "<ContactId>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("ContactID").InnerText) & "</ContactId>" & vbCrLf

                        strRequest = strRequest & "<PersonName>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("Contact").InnerText) & "</PersonName>" & vbCrLf

                        strRequest = strRequest & "<Title>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("ContactTitle").InnerText) & "</Title>" & vbCrLf

                        strRequest = strRequest & "<CompanyName>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("CompanyName").InnerText) & "</CompanyName>" & vbCrLf

                        strRequest = strRequest & "<PhoneNumber>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("PhoneNumber").InnerText) & "</PhoneNumber>" & vbCrLf

                        strRequest = strRequest & "<PhoneExtension>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("PhoneExtension").InnerText) & "</PhoneExtension>" & vbCrLf

                        Try
                            strRequest = strRequest & "<TollFreePhoneNumber>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("TollFreePhoneNumber").InnerText) & "</TollFreePhoneNumber>" & vbCrLf

                            strRequest = strRequest & "<PagerNumber>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("PagerNumber").InnerText) & "</PagerNumber>" & vbCrLf

                        Catch ex As Exception
                        End Try

                        strRequest = strRequest & "<FaxNumber>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("FaxNumber").InnerText) & "</FaxNumber>" & vbCrLf

                        strRequest = strRequest & "<EMailAddress>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("EMailAddress").InnerText) & "</EMailAddress>" & vbCrLf
                        strRequest = strRequest & "</Contact>" & vbCrLf

                        strRequest = strRequest & "<Address>" & vbCrLf

                        strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("StreetLine1").InnerText) & "</StreetLines>" & vbCrLf

                        strRequest = strRequest & "<City>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("City").InnerText) & "</City>" & vbCrLf

                        strRequest = strRequest & "<StateOrProvinceCode>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("StateOrProvinceCode").InnerText) & "</StateOrProvinceCode>" & vbCrLf

                        strRequest = strRequest & "<PostalCode>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("PostalCode").InnerText) & "</PostalCode>" & vbCrLf

                        Try
                            strRequest = strRequest & "<UrbanizationCode>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("UrbanizationCode").InnerText) & "</UrbanizationCode>" & vbCrLf
                        Catch ex As Exception
                        End Try

                        strRequest = strRequest & "<CountryCode>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("CountryCode").InnerText) & "</CountryCode>" & vbCrLf

                        Try
                            strRequest = strRequest & "<CountryName>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("CountryName").InnerText) & "</CountryName>" & vbCrLf

                            strRequest = strRequest & "<Residential>" & removeSplcharactersXML(Brokerlist(k).SelectSingleNode("Residential").InnerText) & "</Residential>" & vbCrLf
                        Catch ex As Exception
                        End Try
                        strRequest = strRequest & "</Address>" & vbCrLf
                        strRequest = strRequest & "</Broker>" & vbCrLf
                    Next
                    strRequest = strRequest & "</Brokers>" & vbCrLf
                    strRequest = strRequest & "<ClearanceBrokerage>" & Brokerlist(0).SelectSingleNode("ClearanceBrokerage").InnerText & "</ClearanceBrokerage>" & vbCrLf
                End If
            Catch ex As Exception
            End Try



            strRequest = strRequest & "<CustomsOptions>" & vbCrLf
            Try


                strRequest = strRequest & "<Type>" & IntDtls.SelectSingleNode("/InternationalDetail/CustomsOptionsDetail/Type").InnerText & "</Type>" & vbCrLf

                strRequest = strRequest & "<Description>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/CustomsOptionsDetail/Description").InnerText) & "</Description>" & vbCrLf

            Catch ex As Exception
            End Try
            strRequest = strRequest & "</CustomsOptions>" & vbCrLf

            Try
                If (IntDtls.GetElementsByTagName("ImporterOfRecord").Count > 0) Then
                    strRequest = strRequest & "<ImporterOfRecord>" & vbCrLf

                    strRequest = strRequest & "<AccountNumber>" & IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/AccountNumber").InnerText & "</AccountNumber>" & vbCrLf

                    strRequest = strRequest & "<Tins>" & vbCrLf
                    strRequest = strRequest & "<TinType>" & IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/TINType").InnerText & "</TinType>" & vbCrLf
                    strRequest = strRequest & "<Number>" & IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/TINNumber").InnerText & "</Number>" & vbCrLf

                    Try
                        strRequest = strRequest & "<Usage>" & IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/Usage").InnerText & "</Usage>" & vbCrLf

                        strRequest = strRequest & "<EffectiveDate>" & IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/EffectiveDate").InnerText & "</EffectiveDate>" & vbCrLf

                        strRequest = strRequest & "<ExpirationDate>" & IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/ExpirationDate").InnerText & "</ExpirationDate>" & vbCrLf
                    Catch ex As Exception
                    End Try
                    strRequest = strRequest & "</Tins>" & vbCrLf

                    strRequest = strRequest & "<Contact>" & vbCrLf

                    strRequest = strRequest & "<ContactId>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/ImporterContactName").InnerText) & "</ContactId>" & vbCrLf

                    strRequest = strRequest & "<PersonName>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/ImporterContactName").InnerText) & "</PersonName>" & vbCrLf

                    strRequest = strRequest & "<Title></Title>" & vbCrLf

                    strRequest = strRequest & "<CompanyName>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/ImporterCompanyName").InnerText) & "<CompanyName>" & vbCrLf

                    strRequest = strRequest & "<PhoneNumber>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/ImporterPhoneNumber").InnerText) & "</PhoneNumber>" & vbCrLf

                    strRequest = strRequest & "<PhoneExtension></PhoneExtension>" & vbCrLf

                    strRequest = strRequest & "<TollFreePhoneNumber></TollFreePhoneNumber>" & vbCrLf

                    strRequest = strRequest & "<PagerNumber></PagerNumber>" & vbCrLf

                    strRequest = strRequest & "<FaxNumber></FaxNumber>" & vbCrLf

                    strRequest = strRequest & "<EMailAddress></EMailAddress>" & vbCrLf
                    strRequest = strRequest & "</Contact>" & vbCrLf

                    strRequest = strRequest & "<Address>" & vbCrLf

                    strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/ImporterAddress1").InnerText) & "</StreetLines>" & vbCrLf

                    strRequest = strRequest & "<City>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/ImporterCity").InnerText) & "</City>" & vbCrLf

                    strRequest = strRequest & "<StateOrProvinceCode>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/ImporterState").InnerText) & "</StateOrProvinceCode>" & vbCrLf

                    strRequest = strRequest & "<PostalCode>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/ImporterPostalCode").InnerText) & "</PostalCode>" & vbCrLf

                    strRequest = strRequest & "<UrbanizationCode></UrbanizationCode>" & vbCrLf

                    strRequest = strRequest & "<CountryCode>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/ImporterOfRecord/ImporterCountry").InnerText) & "</CountryCode>" & vbCrLf

                    strRequest = strRequest & "<CountryName></CountryName>" & vbCrLf

                    strRequest = strRequest & "<Residential></Residential>" & vbCrLf
                    strRequest = strRequest & "</Address>" & vbCrLf
                    strRequest = strRequest & "</ImporterOfRecord>" & vbCrLf
                End If
            Catch ex As Exception
            End Try

            Try
                If (IntDtls.GetElementsByTagName("RecipientCustomsId").Count > 0) Then
                    strRequest = strRequest & "<RecipientCustomsId>" & vbCrLf

                    strRequest = strRequest & "<Type>" & IntDtls.SelectSingleNode("/InternationalDetail/RecipientCustomsId/Type").InnerText & "</Type>" & vbCrLf

                    strRequest = strRequest & "<Value>" & IntDtls.SelectSingleNode("/InternationalDetail/RecipientCustomsId/Value").InnerText & "</Value>" & vbCrLf
                    strRequest = strRequest & "</RecipientCustomsId>" & vbCrLf
                End If
            Catch ex As Exception
            End Try


            Try
                If (IntDtls.GetElementsByTagName("DutiesPayment").Count > 0) Then
                    strRequest = strRequest & "<DutiesPayment>" & vbCrLf
                    strRequest = strRequest & "<PaymentType>" & IntDtls.SelectSingleNode("/InternationalDetail/DutiesPayment/PaymentType")(0).InnerText & "</PaymentType>" & vbCrLf

                    strRequest = strRequest & "<Payor>" & vbCrLf

                    strRequest = strRequest & "<ResponsibleParty>" & vbCrLf

                    strRequest = strRequest & "<AccountNumber>" & IntDtls.SelectSingleNode("/InternationalDetail/DutiesPayment/PayorAccountNumber")(0).InnerText & "</AccountNumber>" & vbCrLf

                    Try
                        If (IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/TINType").InnerText <> "") Then
                            strRequest = strRequest & "<Tins>" & vbCrLf
                            strRequest = strRequest & "<TinType>" & IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/TINType").InnerText & "</TinType>" & vbCrLf
                            strRequest = strRequest & "<Number>" & IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/TINNumber").InnerText & "</Number>" & vbCrLf

                            Try
                                strRequest = strRequest & "<Usage>" & IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/Usage").InnerText & "</Usage>" & vbCrLf

                                strRequest = strRequest & "<EffectiveDate>" & IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/EffectiveDate").InnerText & "</EffectiveDate>" & vbCrLf

                                strRequest = strRequest & "<ExpirationDate>" & IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/ExpirationDate").InnerText & "</ExpirationDate>" & vbCrLf
                            Catch ex As Exception
                            End Try
                            strRequest = strRequest & "</Tins>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try


                    If (IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/CompanyName").InnerText <> "") Then
                        strRequest = strRequest & "<Contact>" & vbCrLf

                        strRequest = strRequest & "<ContactId>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/ContactId").InnerText) & "</ContactId>" & vbCrLf

                        strRequest = strRequest & "<PersonName>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/PersonName").InnerText) & "</PersonName>" & vbCrLf

                        strRequest = strRequest & "<Title>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/Title").InnerText) & "</Title>" & vbCrLf

                        strRequest = strRequest & "<CompanyName>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/CompanyName").InnerText) & "</CompanyName>" & vbCrLf

                        strRequest = strRequest & "<PhoneNumber>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/PhoneNumber").InnerText) & "</PhoneNumber>" & vbCrLf

                        strRequest = strRequest & "<PhoneExtension>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/PhoneExtension").InnerText) & "</PhoneExtension>" & vbCrLf

                        strRequest = strRequest & "<TollFreePhoneNumber>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/TollFreePhoneNumber").InnerText) & "</TollFreePhoneNumber>" & vbCrLf

                        strRequest = strRequest & "<PagerNumber>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/PagerNumber").InnerText) & "</PagerNumber>" & vbCrLf

                        strRequest = strRequest & "<FaxNumber>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/FaxNumber").InnerText) & "</FaxNumber>" & vbCrLf

                        strRequest = strRequest & "<EMailAddress>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/EMailAddress").InnerText) & "</EMailAddress>" & vbCrLf
                        strRequest = strRequest & "</Contact>" & vbCrLf

                        strRequest = strRequest & "<Address>" & vbCrLf

                        strRequest = strRequest & "<StreetLines>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/PayorAddress1").InnerText) & "</StreetLines>" & vbCrLf

                        strRequest = strRequest & "<City>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/PayorCity").InnerText) & "</City>" & vbCrLf

                        strRequest = strRequest & "<StateOrProvinceCode>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/PayorState").InnerText) & "</StateOrProvinceCode>" & vbCrLf

                        strRequest = strRequest & "<PostalCode>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/PayorPostalCode").InnerText) & "</PostalCode>" & vbCrLf

                        strRequest = strRequest & "<UrbanizationCode></UrbanizationCode>" & vbCrLf

                        strRequest = strRequest & "<CountryCode>" & removeSplcharactersXML(IntDtls.SelectSingleNode("InternationalDetail/DutiesPaymentType/PayorCountryCode").InnerText) & "</CountryCode>" & vbCrLf

                        strRequest = strRequest & "<CountryName></CountryName>" & vbCrLf

                        strRequest = strRequest & "<Residential></Residential>" & vbCrLf
                        strRequest = strRequest & "</Address>" & vbCrLf
                    End If
                    strRequest = strRequest & "</ResponsibleParty>" & vbCrLf
                    strRequest = strRequest & "</Payor>" & vbCrLf
                    strRequest = strRequest & "</DutiesPayment>" & vbCrLf
                    strRequest = strRequest & "<DocumentContent>" & IntDtls.SelectSingleNode("/InternationalDetail/DocumentContent").InnerText & "</DocumentContent>" & vbCrLf
                End If
            Catch ex As Exception
            End Try




            Dim customevalue As Double = 0.0
            For j As Integer = 0 To IntDtls.GetElementsByTagName("Commodities").Count - 1
                customevalue = customevalue + Convert.ToDouble(IntDtls.GetElementsByTagName("UnitPrice")(j).InnerText)
            Next
            strRequest = strRequest & "<CustomsValue>" & vbCrLf
            strRequest = strRequest & "<Currency>" & IntDtls.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
            strRequest = strRequest & "<Amount>" & customevalue.ToString("#0.00") & "</Amount>" & vbCrLf
            strRequest = strRequest & "</CustomsValue>" & vbCrLf

            Try
                strRequest = strRequest & "<FreightOnValue>" & IntDtls.SelectSingleNode("/InternationalDetail/FreightOnValue").InnerText & "</FreightOnValue>" & vbCrLf


                If (IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/InsuranceCharges").InnerText <> "") Then
                    strRequest = strRequest & "<InsuranceCharges>" & vbCrLf
                    strRequest = strRequest & "<Currency>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/InsuranceChargesCurrency").InnerText & "</Currency>" & vbCrLf
                    strRequest = strRequest & "<Amount>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/InsuranceCharges").InnerText.ToString("#0.00") & "</Amount>" & vbCrLf
                    strRequest = strRequest & "</InsuranceCharges>" & vbCrLf
                End If


                strRequest = strRequest & "<PartiesToTransactionAreRelated>" & IntDtls.SelectSingleNode("/InternationalDetail/PartiesToTransactionAreRelated").InnerText & "</PartiesToTransactionAreRelated>" & vbCrLf

                strRequest = strRequest & "<CommercialInvoice>" & vbCrLf

                strRequest = strRequest & "<Comments>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/Comments").InnerText) & "</Comments>" & vbCrLf

                If (IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/FreightCharge").InnerText <> "") Then
                    strRequest = strRequest & "<FreightCharge>" & vbCrLf
                    strRequest = strRequest & "<Currency>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/FreightChargeCurrency").InnerText & "</Currency>" & vbCrLf
                    strRequest = strRequest & "<Amount>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/FreightCharge").InnerText.ToString("#0.00") & "</Amount>" & vbCrLf
                    strRequest = strRequest & "</FreightCharge>" & vbCrLf
                End If

                If (IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge").InnerText <> "") Then
                    strRequest = strRequest & "<TaxesOrMiscellaneousCharge>" & vbCrLf
                    strRequest = strRequest & "<Currency>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousChargeCurrency").InnerText & "</Currency>" & vbCrLf
                    strRequest = strRequest & "<Amount>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousCharge").InnerText.ToString("#0.00") & "</Amount>" & vbCrLf
                    strRequest = strRequest & "</TaxesOrMiscellaneousCharge>" & vbCrLf


                    strRequest = strRequest & "<TaxesOrMiscellaneousChargeType>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/TaxesOrMiscellaneousChargeType").InnerText & "</TaxesOrMiscellaneousChargeType>" & vbCrLf
                End If



                If (IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/PackingCosts").InnerText <> "") Then
                    strRequest = strRequest & "<PackingCosts>" & vbCrLf
                    strRequest = strRequest & "<Currency>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/PackingCostsCurrency").InnerText.ToString("#0.00") & "</Currency>" & vbCrLf
                    strRequest = strRequest & "<Amount>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/PackingCosts").InnerText & "</Amount>" & vbCrLf
                    strRequest = strRequest & "</PackingCosts>" & vbCrLf
                End If

                If (IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/HandlingCosts").InnerText <> "") Then
                    strRequest = strRequest & "<HandlingCosts>" & vbCrLf
                    strRequest = strRequest & "<Currency>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/HandlingCostsCurrency").InnerText & "</Currency>" & vbCrLf
                    strRequest = strRequest & "<Amount>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/HandlingCosts").InnerText & "</Amount>" & vbCrLf
                    strRequest = strRequest & "</HandlingCosts>" & vbCrLf
                End If

                Try
                    strRequest = strRequest & "<SpecialInstructions>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/SpecialInstructions").InnerText) & "</SpecialInstructions>" & vbCrLf

                    strRequest = strRequest & "<DeclarationStatement>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/DeclarationStatement").InnerText) & "</DeclarationStatement>" & vbCrLf

                    strRequest = strRequest & "<PaymentTerms>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/PaymentTerms").InnerText & "</PaymentTerms>" & vbCrLf

                Catch ex As Exception
                End Try
                strRequest = strRequest & "<Purpose>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/Purpose").InnerText) & "</Purpose>" & vbCrLf

                If (IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/CustomerReferences").InnerText <> "") Then
                    strRequest = strRequest & "<CustomerReferences>" & vbCrLf
                    strRequest = strRequest & "<CustomerReferenceType>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/CustomerReferences/CustomerReferenceType").InnerText & "</CustomerReferenceType>" & vbCrLf
                    strRequest = strRequest & "<Value>" & removeSplcharactersXML(IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/CustomerReferences/Value").InnerText) & "</Value>" & vbCrLf
                    strRequest = strRequest & "</CustomerReferences>" & vbCrLf
                End If

                strRequest = strRequest & "<OriginatorName></OriginatorName>" & vbCrLf

                strRequest = strRequest & "<TermsOfSale>" & IntDtls.SelectSingleNode("/InternationalDetail/CommercialInvoice/TermsOfSale").InnerText & "</TermsOfSale>" & vbCrLf
                strRequest = strRequest & "</CommercialInvoice>" & vbCrLf
            Catch ex As Exception
            End Try

            Dim commilist As XmlNodeList = IntDtls.SelectNodes("InternationalDetail/Commodities")
            For j As Integer = 0 To commilist.Count - 1
                strRequest = strRequest & "<Commodities>" & vbCrLf

                strRequest = strRequest & "<Name>" & removeSplcharactersXML(commilist(j).SelectSingleNode("Description").InnerText) & "</Name>" & vbCrLf
                Try
                    strRequest = strRequest & "<NumberOfPieces>" & commilist(j).SelectSingleNode("NumberOfBoxes").InnerText & "</NumberOfPieces>" & vbCrLf
                Catch ex As Exception
                    strRequest = strRequest & "<NumberOfPieces>1</NumberOfPieces>" & vbCrLf
                End Try


                strRequest = strRequest & "<Description>" & removeSplcharactersXML(commilist(j).SelectSingleNode("Description").InnerText) & "</Description>" & vbCrLf
                strRequest = strRequest & "<CountryOfManufacture>" & commilist(j).SelectSingleNode("CountryOfManufacture").InnerText & "</CountryOfManufacture>" & vbCrLf

                strRequest = strRequest & "<HarmonizedCode>" & commilist(j).SelectSingleNode("HarmonizedCode").InnerText & "</HarmonizedCode>" & vbCrLf

                strRequest = strRequest & "<Weight>" & vbCrLf
                Try
                    strRequest = strRequest & "<Units>" & reqXML.GetElementsByTagName("WeightUnits")(0).InnerText & "</Units>" & vbCrLf
                    Try
                        If commilist(j).SelectSingleNode("Weight").InnerText <> "" Then
                            strRequest = strRequest & "<Value>" & commilist(j).SelectSingleNode("Weight").InnerText & "</Value>" & vbCrLf
                        Else
                            strRequest = strRequest & "<Value>0</Value>" & vbCrLf
                        End If
                    Catch ex As Exception
                        strRequest = strRequest & "<Value>0</Value>" & vbCrLf
                    End Try
                    'strRequest = strRequest & "<Value>" & commilist(j).SelectSingleNode("Quantity").InnerText & "</Value>" & vbCrLf

                Catch ex As Exception
                End Try
                strRequest = strRequest & "</Weight>" & vbCrLf

                strRequest = strRequest & "<Quantity>" & commilist(j).SelectSingleNode("Quantity").InnerText & "</Quantity>" & vbCrLf

                Try
                    strRequest = strRequest & "<QuantityUnits>" & commilist(j).SelectSingleNode("QuantityUnits").InnerText & "</QuantityUnits>" & vbCrLf
                Catch ex As Exception
                    strRequest = strRequest & "<QuantityUnits>EA</QuantityUnits>" & vbCrLf
                End Try

                strRequest = strRequest & "<AdditionalMeasures>" & vbCrLf
                Try

                    strRequest = strRequest & "<Quantity>" & commilist(j).SelectSingleNode("/AdditionalMeasures/Quantity").InnerText & "</Quantity>" & vbCrLf

                    strRequest = strRequest & "<Units>" & commilist(j).SelectSingleNode("/AdditionalMeasures/Units").InnerText & "</Units>" & vbCrLf

                Catch ex As Exception
                End Try
                strRequest = strRequest & "</AdditionalMeasures>" & vbCrLf

                strRequest = strRequest & "<UnitPrice>" & vbCrLf
                strRequest = strRequest & "<Currency>" & IntDtls.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
                strRequest = strRequest & "<Amount>" & commilist(j).SelectSingleNode("UnitPrice").InnerText & "</Amount>" & vbCrLf
                strRequest = strRequest & "</UnitPrice>" & vbCrLf

                strRequest = strRequest & "<CustomsValue>" & vbCrLf
                Try
                    strRequest = strRequest & "<Currency>" & IntDtls.GetElementsByTagName("CurrencyCode")(0).InnerText & "</Currency>" & vbCrLf
                    strRequest = strRequest & "<Amount>" & commilist(j)("UnitPrice").InnerText & "</Amount>" & vbCrLf
                Catch ex As Exception
                End Try
                strRequest = strRequest & "</CustomsValue>" & vbCrLf


                Try
                    If (commilist(j).SelectSingleNode("CIMarksAndNumbers").InnerText <> "") Then
                        strRequest = strRequest & "<ExciseConditions>" & vbCrLf
                        Try

                            strRequest = strRequest & "<Category>" & commilist(j).SelectSingleNode("/CIMarksAndNumbers/Category").InnerText & "</Category>" & vbCrLf

                            strRequest = strRequest & "<Value>" & commilist(j).SelectSingleNode("/CIMarksAndNumbers/Value").InnerText & "</Value>" & vbCrLf
                        Catch ex As Exception
                        End Try
                        strRequest = strRequest & "</ExciseConditions>" & vbCrLf
                    End If

                    If (commilist(j).SelectSingleNode("ExportLicenseNumber").InnerText <> "") Then
                        strRequest = strRequest & "<ExportLicenseNumber>" & commilist(j).SelectSingleNode("ExportLicenseNumber").InnerText & "</ExportLicenseNumber>" & vbCrLf

                        strRequest = strRequest & "<ExportLicenseExpirationDate>" & commilist(j).SelectSingleNode("ExportLicenseExpirationDate").InnerText & "</ExportLicenseExpirationDate>" & vbCrLf
                    End If

                    strRequest = strRequest & "<CIMarksAndNumbers>" & commilist(j).SelectSingleNode("CIMarksAndNumbers").InnerText & "</CIMarksAndNumbers>" & vbCrLf

                    Try
                        strRequest = strRequest & "<PartNumber>" & commilist(j).SelectSingleNode("PartNumber").InnerText & "</PartNumber>" & vbCrLf
                    Catch ex As Exception
                    End Try

                    If (commilist(j).SelectSingleNode("NaftaDetail").InnerText <> "") Then
                        strRequest = strRequest & "<NaftaDetail>" & vbCrLf

                        strRequest = strRequest & "<PreferenceCriterion>" & commilist(j).SelectSingleNode("/NaftaDetail/PreferenceCriterion").InnerText & "</PreferenceCriterion>" & vbCrLf

                        strRequest = strRequest & "<ProducerDetermination>" & commilist(j).SelectSingleNode("/NaftaDetail/ProducerDetermination").InnerText & "</ProducerDetermination>" & vbCrLf

                        strRequest = strRequest & "<ProducerId>" & commilist(j).SelectSingleNode("/NaftaDetail/ProducerId").InnerText & "</ProducerId>" & vbCrLf

                        strRequest = strRequest & "<NetCostMethod>" & commilist(j).SelectSingleNode("/NaftaDetail/NetCostMethod").InnerText & "</NetCostMethod>" & vbCrLf

                        If (commilist(j).SelectSingleNode("/NaftaDetail/NetCostDateRange").InnerText <> "") Then
                            strRequest = strRequest & "<NetCostDateRange>" & vbCrLf

                            strRequest = strRequest & "<Begins>" & Date.Parse(commilist(j).SelectSingleNode("/NaftaDetail/NetCostDateRange/NetCostDateRangeBegin").InnerText) & "</Begins>" & vbCrLf

                            strRequest = strRequest & "<Ends>" & Date.Parse(commilist(j).SelectSingleNode("/NaftaDetail/NetCostDateRange/NetCostDateRangeEnd").InnerText) & "</Ends>" & vbCrLf
                            strRequest = strRequest & "</NetCostDateRange>" & vbCrLf
                        End If
                        strRequest = strRequest & "</NaftaDetail>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                strRequest = strRequest & "</Commodities>" & vbCrLf
            Next

            Try
                If (IntDtls.SelectSingleNode("/InternationalDetail/ExportDetail").InnerText <> "") Then
                    strRequest = strRequest & "<ExportDetail>" & vbCrLf

                    Try
                        strRequest = strRequest & "<B13AFilingOption>" & IntDtls.SelectSingleNode("/InternationalDetail/ExportDetail/B13AFilingOption").InnerText & "</B13AFilingOption>" & vbCrLf

                        strRequest = strRequest & "<ExportComplianceStatement>" & IntDtls.SelectSingleNode("/InternationalDetail/ExportDetail/ExportComplianceStatement").InnerText & "</ExportComplianceStatement>" & vbCrLf

                        strRequest = strRequest & "<PermitNumber>" & IntDtls.SelectSingleNode("/InternationalDetail/ExportDetail").InnerText & "</PermitNumber>" & vbCrLf

                        If (IntDtls.SelectSingleNode("/InternationalDetail/ExportDetail/DestinationControlDetail").InnerText <> "") Then
                            strRequest = strRequest & "<DestinationControlDetail>" & vbCrLf

                            strRequest = strRequest & "<StatementTypes>" & IntDtls.SelectSingleNode("/InternationalDetail/ExportDetail/DestinationControlDetail/StatementTypes").InnerText & "</StatementTypes>" & vbCrLf

                            strRequest = strRequest & "<DestinationCountries>" & IntDtls.SelectSingleNode("/InternationalDetail/ExportDetail/DestinationControlDetail/DestinationCountries").InnerText & "</DestinationCountries>" & vbCrLf

                            strRequest = strRequest & "<EndUser>" & IntDtls.SelectSingleNode("/InternationalDetail/ExportDetail/DestinationControlDetail/EndUser").InnerText & "</EndUser>" & vbCrLf
                            strRequest = strRequest & "</DestinationControlDetail>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    strRequest = strRequest & "</ExportDetail>" & vbCrLf
                End If

                If (IntDtls.SelectSingleNode("/InternationalDetail/RegulatoryControls").InnerText <> "") Then
                    strRequest = strRequest & "<RegulatoryControls>" & IntDtls.SelectSingleNode("/InternationalDetail/RegulatoryControls").InnerText & "</RegulatoryControls>" & vbCrLf

                End If

                If (IntDtls.SelectSingleNode("/InternationalDetail/DeclarationStatementDetails/DeclarationStatementDetailType").InnerText <> "") Then
                    strRequest = strRequest & "<DeclarationStatementDetail>" & vbCrLf
                    Try

                        strRequest = strRequest & "<Types>" & IntDtls.SelectSingleNode("/InternationalDetail/DeclarationStatementDetailType").InnerText & "</Types>" & vbCrLf

                        If (IntDtls.SelectSingleNode("/InternationalDetail/DeclarationStatementDetails/NaftaLowValueStatementDetail/Role").InnerText <> "") Then
                            strRequest = strRequest & "<NaftaLowValueStatementDetail>" & vbCrLf

                            strRequest = strRequest & "<Role>" & IntDtls.SelectSingleNode("/InternationalDetail/DeclarationStatementDetails/NaftaLowValueStatementDetail/Role").InnerText & "</Role>" & vbCrLf
                            strRequest = strRequest & "</NaftaLowValueStatementDetail>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    strRequest = strRequest & "</DeclarationStatementDetail>" & vbCrLf
                End If
            Catch ex As Exception
            End Try
            strRequest = strRequest & "</CustomsClearanceDetail>" & vbCrLf
        End If





        strRequest = strRequest & "<LabelSpecification>" & vbCrLf

        strRequest = strRequest & "<LabelFormatType>COMMON2D</LabelFormatType>" & vbCrLf


        If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
            strRequest = strRequest & "<ImageType>PNG</ImageType>" & vbCrLf
            strRequest = strRequest & "<LabelStockType>PAPER_4X6</LabelStockType>" & vbCrLf 'PAPER_LETTER
        ElseIf tar.ToUpper().Contains("PNG") Then

            strRequest = strRequest & "<ImageType>PNG</ImageType>" & vbCrLf
            strRequest = strRequest & "<LabelStockType>PAPER_4X6</LabelStockType>" & vbCrLf 'PAPER_LETTER
        Else
            strRequest = strRequest & "<ImageType>PDF</ImageType>" & vbCrLf
            strRequest = strRequest & "<LabelStockType>STOCK_4X6</LabelStockType>" & vbCrLf 'PAPER_LETTER
        End If


        strRequest = strRequest & "</LabelSpecification>" & vbCrLf

        strRequest = strRequest & "<ShippingDocumentSpecification>" & vbCrLf
        strRequest = strRequest & "<ShippingDocumentTypes>FEDEX_FREIGHT_STRAIGHT_BILL_OF_LADING</ShippingDocumentTypes>" & vbCrLf
        strRequest = strRequest & "<FreightBillOfLadingDetail>" & vbCrLf
        strRequest = strRequest & "<Format>" & vbCrLf
        strRequest = strRequest & "<Dispositions>" & vbCrLf
        strRequest = strRequest & "<DispositionType>RETURNED</DispositionType>" & vbCrLf
        strRequest = strRequest & "</Dispositions>" & vbCrLf
        strRequest = strRequest & "<ImageType>PDF</ImageType>" & vbCrLf
        strRequest = strRequest & "<StockType>PAPER_LETTER</StockType>" & vbCrLf
        strRequest = strRequest & "</Format>" & vbCrLf
        strRequest = strRequest & "</FreightBillOfLadingDetail>" & vbCrLf
        strRequest = strRequest & "</ShippingDocumentSpecification>" & vbCrLf

        strRequest = strRequest & "<RateRequestTypes>LIST</RateRequestTypes>" & vbCrLf


        strRequest = strRequest & "<PackageCount>" & reqXML.GetElementsByTagName("PackageCount")(0).InnerText & "</PackageCount>" & vbCrLf
        For i As Integer = 0 To reqXML.GetElementsByTagName("Packagedetails").Count - 1
            Dim packxml As New XmlDocument
            packxml.LoadXml(reqXML.GetElementsByTagName("Packagedetails")(i).OuterXml)
            Try
                strRequest = strRequest & "<RequestedPackageLineItems>" & vbCrLf
                strRequest = strRequest & "<SequenceNumber>" + (i + 1).ToString() + "</SequenceNumber>" & vbCrLf
                strRequest = strRequest & "<Weight>" & vbCrLf
                strRequest = strRequest & "<Units>" + reqXML.GetElementsByTagName("WeightUnits")(0).InnerText + "</Units>" & vbCrLf
                strRequest = strRequest & "<Value>" + packxml.GetElementsByTagName("WeightValue")(0).InnerText + "</Value>" & vbCrLf
                strRequest = strRequest & "</Weight>" & vbCrLf
                strRequest = strRequest & "<PhysicalPackaging>CRATE</PhysicalPackaging>" & vbCrLf
                strRequest = strRequest & "<AssociatedFreightLineItems>" & vbCrLf
                strRequest = strRequest & "<Id>" + (i + 1).ToString() + "</Id>" & vbCrLf
                strRequest = strRequest & "</AssociatedFreightLineItems>" & vbCrLf
                strRequest = strRequest & "</RequestedPackageLineItems>" & vbCrLf
            Catch ex As Exception
            End Try
        Next



        'strRequest = strRequest & "<RequestedPackageLineItems>" & vbCrLf
        'strRequest = strRequest & "</RequestedPackageLineItems>" & vbCrLf





        strRequest = strRequest & "</RequestedShipment>" & vbCrLf
        strRequest = strRequest & "</CreateOpenShipmentRequest>" & vbCrLf
        strRequest = strRequest & "</soapenv:Body>" & vbCrLf
        strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf
        Dim MyXMLDocument As System.Xml.XmlDocument
        'Try
        '    objLog.ECSLog(strRequest, "FedExFreight_Ship_Request_" & DeliveryNumner + ".xml")
        'Catch ex As Exception

        'End Try


        Dim rresponse As String = ""
        Try

            rresponse = WebRequest(strRequest, ShipURL)
            Try
                rresponse = rresponse.Replace("", "")
            Catch ex As Exception

            End Try
            rresponse = RemoveAllNamespaces(rresponse)
            MyXMLDocument = New System.Xml.XmlDocument
            MyXMLDocument.LoadXml(rresponse)
        Catch ex As Exception

        End Try
        'Try
        '    objLog.ECSLog(rresponse, "FedExFreight_Ship_Response_" & DeliveryNumner + ".xml")
        'Catch ex As Exception

        'End Try
        'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
        '    sw.Write(rresponse)
        'End Using
        'Return ""
        Dim dq As String = """"
        rresponse = RemoveAllNamespaces(rresponse)
        rresponse = rresponse.Replace("xmlns:v25=" & dq & "http://fedex.com/ws/ship/v25" & dq, "")
        MyXMLDocument.LoadXml(rresponse)
        Try
            If rresponse.Contains("SchemaError") Then
                Dim sErrorMsg As String = ""
                sErrorMsg = sErrorMsg & "<Error>" & vbCrLf
                sErrorMsg = sErrorMsg & "<ErrorMessage>"
                sErrorMsg = sErrorMsg & MyXMLDocument.GetElementsByTagName("desc")(0).InnerXml
                sErrorMsg = sErrorMsg & "</ErrorMessage>" & vbCrLf
                sErrorMsg = sErrorMsg & "</Error>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(sErrorMsg)
                End Using
                Return ""
                'Return sErrorMsg
            Else
                Dim severiaty As String = ""
                Dim xmlnode1 As XmlNodeList = Nothing
                xmlnode1 = MyXMLDocument.GetElementsByTagName("Severity")
                severiaty = xmlnode1(0).InnerText
                If severiaty = "FAILURE" Then
                    Dim sErrorMsg As String = ""
                    sErrorMsg = sErrorMsg & "<Error>" & vbCrLf
                    sErrorMsg = sErrorMsg & "<ErrorMessage>"
                    sErrorMsg = sErrorMsg & "Temporarily FedEx Freight services are down, please try after sometime"

                    sErrorMsg = sErrorMsg & "</ErrorMessage>" & vbCrLf
                    sErrorMsg = sErrorMsg & "</Error>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(sErrorMsg)
                    End Using
                    Return ""
                    '  Return sErrorMsg

                End If
                If severiaty = "ERROR" Then
                    Dim sErrorMsg As String = ""
                    sErrorMsg = sErrorMsg & "<Error>" & vbCrLf

                    Dim xmlnode2 As XmlNodeList = Nothing
                    xmlnode2 = MyXMLDocument.GetElementsByTagName("Notifications")

                    Dim Fedex_packages_NodeList As System.Xml.XmlNodeList
                    Fedex_packages_NodeList = MyXMLDocument.SelectNodes("/Envelope/Body/ProcessShipmentReply/Notifications")

                    For errorindex As Integer = 0 To xmlnode2.Count - 1
                        Dim xmlnode3 As XmlNodeList
                        xmlnode3 = MyXMLDocument.GetElementsByTagName("Message")
                        Dim errormessage As String = xmlnode3(errorindex).InnerText

                        sErrorMsg = sErrorMsg & "<ErrorMessage>"
                        sErrorMsg = sErrorMsg & errormessage

                        sErrorMsg = sErrorMsg & "</ErrorMessage>" & vbCrLf

                    Next
                    sErrorMsg = sErrorMsg & "</Error>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(sErrorMsg)
                    End Using
                    Return ""
                    ' Return sErrorMsg
                End If
            End If


        Catch ex As Exception

        End Try
        Dim filename As String = ""
        Dim trimfilename As String = ""
        Dim bolfilename As String = ""


        Try
            'For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ShipmentDocuments").Count - 1

            Dim dxmlBOL As New XmlDocument
            dxmlBOL.LoadXml(MyXMLDocument.GetElementsByTagName("ShipmentDocuments")(0).OuterXml)


            Try
                For k As Integer = 0 To MyXMLDocument.GetElementsByTagName("CompletedPackageDetails").Count - 1
                    Try
                        Dim PackDetails As New XmlDocument
                        PackDetails.LoadXml(MyXMLDocument.GetElementsByTagName("CompletedPackageDetails")(k).OuterXml)

                        Dim dxmlLabel As New XmlDocument
                        dxmlLabel.LoadXml(PackDetails.GetElementsByTagName("Label")(0).OuterXml)
                        Try
                            trackingno(k) = PackDetails.GetElementsByTagName("TrackingNumber")(0).InnerText
                        Catch ex As Exception
                        End Try
                        If dxmlLabel.GetElementsByTagName("Type")(0).InnerText = "OUTBOUND_LABEL" Then
                            'If Org_label.ToUpper = "" Or Org_label.ToUpper = "YES" Then
                            If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Or tar.ToUpper().Contains("PNG") Then
                                filename = labelpath & PackDetails.GetElementsByTagName("TrackingNumber")(0).InnerText & ".png"
                                'trimfilename = labelpath & "ORG_TLABEL_" & MyXMLDocument.GetElementsByTagName("TrackingNumber")(0).InnerText & ".pdf"
                                Labelurl = htmlpath & PackDetails.GetElementsByTagName("TrackingNumber")(0).InnerText & ".png"
                                printstr = filename
                                Dim base64byte() As Byte = Convert.FromBase64String(dxmlLabel.GetElementsByTagName("Image")(0).InnerText)
                                Dim obj As FileStream = File.Create(filename)
                                'Dim objt As FileStream = File.Create(trimfilename)
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()
                                obj.Dispose()
                                Imagedata_Tags = Imagedata_Tags & "<ImageData>" & dxmlLabel.GetElementsByTagName("Image")(0).InnerText & "</ImageData>" & vbCrLf

                                Dim printername As String = ""
                                Try
                                    If globalprinter <> "" Then
                                        printername = globalprinter
                                    Else
                                        printername = reqXML.GetElementsByTagName("PrinterID")(0).InnerText
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If reqXML.GetElementsByTagName("ECSPrinterID")(0).InnerText.Trim() <> "" Then
                                        printername = reqXML.GetElementsByTagName("ECSPrinterID")(0).InnerText
                                    End If
                                Catch ex As Exception
                                End Try
                                If Not printername Is Nothing Then
                                    carrier = "fedex"
                                    Try
                                        PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                        PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                        PrintDocument1.PrinterSettings.PrinterName = printername

                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : " & printername & "                      " & printstr)
                                            objWriter.Close()
                                        Catch ex As Exception

                                        End Try
                                        PrintDocument1.Print()


                                    Catch ex As Exception
                                        Try
                                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printing Exception :  " & ex.Message)
                                            objWriter.Close()
                                        Catch ex1 As Exception
                                            'MsgBox(ex.Message & "             " & FileName)
                                        End Try

                                    End Try
                                End If
                            Else
                                filename = labelpath & "LABEL_" & PackDetails.GetElementsByTagName("TrackingNumber")(0).InnerText & ".pdf"
                                trimfilename = labelpath & "TLABEL_" & PackDetails.GetElementsByTagName("TrackingNumber")(0).InnerText & ".pdf"
                                Labelurl = htmlpath & "LABEL_" & PackDetails.GetElementsByTagName("TrackingNumber")(0).InnerText & ".pdf"
                                Dim base64byte() As Byte = Convert.FromBase64String(dxmlLabel.GetElementsByTagName("Image")(0).InnerText)
                                Dim obj As FileStream = File.Create(filename)
                                Dim objt As FileStream = File.Create(trimfilename)
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()
                                objt.Write(base64byte, 0, base64byte.Length)
                                objt.Close()
                                Try
                                    obj.Dispose()
                                Catch ex As Exception
                                End Try
                                Imagedata_Tags = Imagedata_Tags & "<PDFImageData>" & dxmlLabel.GetElementsByTagName("Image")(0).InnerText & "</PDFImageData>" & vbCrLf
                                Dim printername As String = ""
                                Try
                                    If globalprinter <> "" Then
                                        printername = globalprinter
                                    Else
                                        printername = reqXML.GetElementsByTagName("PrinterID")(0).InnerText
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    If reqXML.GetElementsByTagName("ECSPrinterID")(0).InnerText.Trim() <> "" Then
                                        printername = reqXML.GetElementsByTagName("ECSPrinterID")(0).InnerText
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    RunExecutable(strPdfEXE, "/t """ & trimfilename & """ """ & printername & """")
                                Catch ex As Exception
                                End Try
                            End If

                            Try


                                ' Standard Doctab

                                If docxmldoc.GetElementsByTagName("DocTabProcess").Count > 0 Then
                                    Dim D5XML As New XmlDocument
                                    D5XML.LoadXml(docxmldoc.GetElementsByTagName("DocTabProcess")(0).OuterXml)

                                    If Not Labelurl.ToUpper.EndsWith(".PDF") Then
                                        If Not Labelurl.Contains("-") Then
                                            Dim doc As New DocLabel
                                            doc.imagepath = labelpath
                                            doc.imagename = PackDetails.GetElementsByTagName("TrackingNumber")(0).InnerText & ".png"
                                            doc.trackingnumber = PackDetails.GetElementsByTagName("TrackingNumber")(0).InnerText
                                            'doc.ListFreight = totalCharge
                                            'doc.Freight = totalDiscountCharge
                                            doc.packagenumber = 1
                                            doc.orglabel = filename
                                            Dim hudocxml As New XmlDocument
                                            hudocxml.LoadXml(D5XML.GetElementsByTagName("DocLayout")(0).OuterXml)
                                            printstr = doc.generate_StandardDOCTob(hudocxml.OuterXml, 0, 1)
                                            Labelurl = printstr.Replace(labelpath, htmlpath)
                                        End If

                                    End If


                                End If
                            Catch ex As Exception

                            End Try
                            '......................Printing Documents.................................
                            'Try
                            '    objLog.Log("Printing started ")
                            '    If reqXML.GetElementsByTagName("PrinterID")(0).InnerText.Trim() <> "" Then
                            '        If File.Exists(filename) Then
                            '            objLog.Log("Printing File Exist and printer name  " & reqXML.GetElementsByTagName("PrinterID")(0).InnerText & "  " & filename)
                            '            If filename.ToUpper.EndsWith(".PDF") Then
                            '                '***********Spiral PDF printing Started****************
                            '                Try
                            '                    Dim NoSprialPDFprint As String = ""
                            '                    Try
                            '                        NoSprialPDFprint = System.Configuration.ConfigurationManager.AppSettings("NOSPRIALPDFPRINT")
                            '                    Catch ex As Exception
                            '                    End Try
                            '                    If NoSprialPDFprint = "" Or NoSprialPDFprint Is Nothing Then
                            '                        NoSprialPDFprint = ""
                            '                    End If
                            '                    If NoSprialPDFprint.ToUpper.Trim() = "TRUE" Then
                            '                    Else
                            '                        Dim ObjSpirePDF As New Spirepdf_Printprocess()
                            '                        ObjSpirePDF.PrinterName = reqXML.GetElementsByTagName("PrinterID")(0).InnerText.Trim()
                            '                        ObjSpirePDF.Filepath = filename
                            '                        ObjSpirePDF.Print_Documents()
                            '                        objLog.Log("Printing sucess ")
                            '                    End If
                            '                Catch ex As Exception
                            '                    objLog.Log("Printing exception " & ex.Message.ToString())
                            '                End Try
                            '                '***********Spiral PDF printing Ended****************
                            '            Else
                            '                Try
                            '                    printstr = filename
                            '                    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                            '                    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                            '                    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                            '                    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                            '                    PrintDocument1.PrinterSettings.PrinterName = reqXML.GetElementsByTagName("PrinterID")(0).InnerText.Trim()
                            '                    Try
                            '                        PrintDocument1.DocumentName = printstr
                            '                        PrintDocument1.Print()
                            '                    Catch ex As Exception

                            '                    End Try
                            '                Catch ex As Exception

                            '                End Try
                            '            End If
                            '        End If
                            '    End If
                            'Catch ex As Exception
                            'End Try
                            Try
                                xlabelurl(k) = filename.Replace(labelpath, htmlpath)
                            Catch ex As Exception
                            End Try

                            '***************************************************************************
                            Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & Labelurl & "</LabelUrl>" & vbCrLf

                            'End If
                        End If
                    Catch ex As Exception
                    End Try
                Next

            Catch ex As Exception

            End Try
            Try
                If dxmlBOL.GetElementsByTagName("Type")(0).InnerText = "FEDEX_FREIGHT_STRAIGHT_BILL_OF_LADING" Then
                    'If BOLDisable.ToUpper() = "YES" Then
                    'ElseIf Org_bol = "YES" Then
                    bolfilename = labelpath & "BOL_" & MyXMLDocument.GetElementsByTagName("TrackingNumber")(0).InnerText & ".pdf"
                    BOLurl = htmlpath & "BOL_" & MyXMLDocument.GetElementsByTagName("TrackingNumber")(0).InnerText & ".pdf"
                    Dim base64byte() As Byte = Convert.FromBase64String(dxmlBOL.GetElementsByTagName("Image")(0).InnerText)
                    Dim obj As FileStream = File.Create(bolfilename)
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()
                    Imagedata_Tags = Imagedata_Tags & "<PDFImageData>" & dxmlBOL.GetElementsByTagName("Image")(0).InnerText & "</PDFImageData>" & vbCrLf
                    Imagedata_Tags = Imagedata_Tags & "<BOLUrl>" & BOLurl & "</BOLUrl>" & vbCrLf

                    Dim printername As String = ""
                    Try
                        If globalLaserPrinter <> "" Then
                            printername = globalLaserPrinter
                        Else
                            printername = reqXML.GetElementsByTagName("PrinterID")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If reqXML.GetElementsByTagName("ECSPrinterID")(0).InnerText.Trim() <> "" Then
                            printername = reqXML.GetElementsByTagName("ECSPrinterID")(0).InnerText
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        RunExecutable(strPdfEXE, "/t """ & bolfilename & """ """ & printername & """")
                    Catch ex As Exception
                    End Try
                    'End If
                End If
            Catch ex As Exception

            End Try
            ' Next
        Catch ex As Exception
        End Try


        Try
            strCurrency = MyXMLDocument.GetElementsByTagName("Currency")(0).InnerText
        Catch ex1 As Exception

        End Try
        Try
            Dim totalCharge As String = ""
            Dim totalDiscountCharge As String = ""
            Dim ShiDetalis As System.Xml.XmlDocument
            Dim RateDetalis As System.Xml.XmlDocument
            Try
                For i As Integer = 0 To MyXMLDocument.GetElementsByTagName("ShipmentRateDetails").Count - 1
                    ShiDetalis = New System.Xml.XmlDocument
                    ShiDetalis.LoadXml(MyXMLDocument.GetElementsByTagName("ShipmentRateDetails")(i).OuterXml)
                    Try
                        If ShiDetalis.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_LIST_SHIPMENT" Or ShiDetalis.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_LIST_PACKAGE" Then
                            RateDetalis = New System.Xml.XmlDocument
                            RateDetalis.LoadXml(ShiDetalis.GetElementsByTagName("TotalNetCharge")(0).OuterXml)
                            totalCharge = RateDetalis.GetElementsByTagName("Amount")(0).InnerText


                            Dim SurRateDetalis As System.Xml.XmlDocument
                            SurRateDetalis = New System.Xml.XmlDocument
                            Dim InsideDelivery As String = "", InsidePickup As String = "", SaturdayDelivery As String = "", OverLength As String = "", Hazmat As String = ""
                            Dim ResidentialDelivery As String = "", ResidentialPickup As String = "", LiftGateDelivery As String = "", LiftGatePickup As String = "", FreezeProtection As String = "", LimitedAccessDelivery As String = ""
                            Dim AppointmentDelivery As String = "", Fuel As String = "", Cod As String = "", LimitedAccessPickup As String = "", DeliveryNotification As String = ""

                            Try
                                Try
                                    For spl As Integer = 0 To ShiDetalis.GetElementsByTagName("Surcharges").Count - 1
                                        SurRateDetalis.LoadXml(ShiDetalis.GetElementsByTagName("Surcharges")(spl).OuterXml)
                                        If (SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText = "FUEL") Then
                                            Fuel = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If (SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText = "LIFTGATE_DELIVERY") Then
                                            LiftGateDelivery = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If (SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText = "LIFTGATE_PICKUP") Then
                                            LiftGatePickup = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If (SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText = "HAZMAT") Then
                                            Hazmat = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If (SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText = "INSIDE_DELIVERY") Then
                                            InsideDelivery = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If (SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText = "INSIDE_PICKUP") Then
                                            InsidePickup = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If (SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText = "LIMITED_ACCESS_DELIVERY") Then
                                            LimitedAccessDelivery = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If (SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText = "LIMITED_ACCESS_PICKUP") Then
                                            LimitedAccessPickup = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If (SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText = "RESIDENTIAL_DELIVERY") Then
                                            ResidentialDelivery = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If (SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText = "RESIDENTIAL_PICKUP") Then
                                            ResidentialPickup = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If (SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText = "PROTECTION_FROM_FREEZING") Then
                                            FreezeProtection = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText.ToUpper.Contains("EXTREME_LENGTH") Then
                                            OverLength = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText.ToUpper.Contains("PRE_DELIVERY_NOTIFICATION") Then
                                            DeliveryNotification = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText.ToUpper.Contains("APPOINTMENT_DELIVERY") Then
                                            AppointmentDelivery = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                        If SurRateDetalis.GetElementsByTagName("SurchargeType")(0).InnerText.ToUpper.Contains("COD") Then
                                            Cod = SurRateDetalis.GetElementsByTagName("Amount")(0).InnerText
                                        End If
                                    Next
                                Catch ex As Exception

                                End Try
                                strSurResponse = strSurResponse & "<SurCharges>" & vbCrLf
                                strSurResponse = strSurResponse & "<Fuel>" & Fuel & "</Fuel>" & vbCrLf
                                strSurResponse = strSurResponse & "<OverLength>" & OverLength & "</OverLength>" & vbCrLf
                                strSurResponse = strSurResponse & "<InsideDelivery>" & InsideDelivery & "</InsideDelivery>" & vbCrLf
                                strSurResponse = strSurResponse & "<InsidePickup>" & InsidePickup & "</InsidePickup>" & vbCrLf

                                strSurResponse = strSurResponse & "<ResidentialPickup>" & ResidentialPickup & "</ResidentialPickup>" & vbCrLf
                                strSurResponse = strSurResponse & "<ResidentialDelivery>" & ResidentialDelivery & "</ResidentialDelivery>" & vbCrLf

                                strSurResponse = strSurResponse & "<LiftGateDelivery>" & LiftGateDelivery & "</LiftGateDelivery>" & vbCrLf
                                strSurResponse = strSurResponse & "<LiftGatePickup>" & LiftGatePickup & "</LiftGatePickup>" & vbCrLf

                                strSurResponse = strSurResponse & "<LimitedAccessPickup>" & LimitedAccessPickup & "</LimitedAccessPickup>" & vbCrLf
                                strSurResponse = strSurResponse & "<LimitedAccessDelivery>" & LimitedAccessDelivery & "</LimitedAccessDelivery>" & vbCrLf
                                strSurResponse = strSurResponse & "<OverLength>" & OverLength & "</OverLength>" & vbCrLf
                                strSurResponse = strSurResponse & "<COD>" & Cod & "</COD>" & vbCrLf
                                strSurResponse = strSurResponse & "<Hazmat>" & Hazmat & "</Hazmat>" & vbCrLf
                                strSurResponse = strSurResponse & "<AppointmentDelivery>" & AppointmentDelivery & "</AppointmentDelivery>" & vbCrLf
                                strSurResponse = strSurResponse & "<DeliveryNotification>" & DeliveryNotification & "</DeliveryNotification>" & vbCrLf
                                strSurResponse = strSurResponse & "</SurCharges>" & vbCrLf

                            Catch ex As Exception

                            End Try


                        End If
                    Catch ex As Exception

                    End Try

                    If ShiDetalis.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_SHIPMENT" Or ShiDetalis.GetElementsByTagName("RateType")(0).InnerText = "PAYOR_ACCOUNT_PACKAGE" Then
                        RateDetalis = New System.Xml.XmlDocument
                        '  RateDetalis.LoadXml(MyXMLDocument.GetElementsByTagName("TotalNetCharge")(0).OuterXml)
                        RateDetalis.LoadXml(ShiDetalis.GetElementsByTagName("TotalNetCharge")(0).OuterXml)
                        totalDiscountCharge = RateDetalis.GetElementsByTagName("Amount")(0).InnerText
                    End If
                Next
            Catch ex As Exception

            End Try





            Dim FreightCost As String = ""
            '***************************CustomRateFlag checking*********************************


            '*************************************************************************************************
            Dim strResponse As String = "<Response>"
            strResponse = strResponse & "<SIN>" & MyXMLDocument.GetElementsByTagName("TrackingNumber")(0).InnerText & "</SIN>" & vbCrLf
            strResponse = strResponse & "<TotalFreight>" & totalCharge & "</TotalFreight>" & vbCrLf
            strResponse = strResponse & "<TotalDiscountedFreight>" & totalDiscountCharge & "</TotalDiscountedFreight>" & vbCrLf
            Try
                strResponse = strResponse & strSurResponse.Replace(strCurrency, "") & vbCrLf
            Catch ex As Exception

            End Try
            Try
                strResponse = strResponse & "<HighestSeverity>" & MyXMLDocument.GetElementsByTagName("HighestSeverity")(0).InnerText & "</HighestSeverity>" & vbCrLf
            Catch ex As Exception
                strResponse = strResponse & "<HighestSeverity></HighestSeverity>" & vbCrLf
            End Try
            Try
                strResponse = strResponse & "<LocalizedMessage>" & MyXMLDocument.GetElementsByTagName("LocalizedMessage")(0).InnerText & "</LocalizedMessage>" & vbCrLf
            Catch ex As Exception
                strResponse = strResponse & "<LocalizedMessage></LocalizedMessage>" & vbCrLf
            End Try

            For i As Integer = 0 To reqXML.GetElementsByTagName("Packagedetails").Count - 1
                strResponse = strResponse & "<Package>" & vbCrLf
                strResponse = strResponse & "<TrackingNumber>" & trackingno(i) & "</TrackingNumber>" & vbCrLf
                strResponse = strResponse & "<Freight>" & totalCharge & "</Freight>" & vbCrLf
                strResponse = strResponse & "<DiscountedFreight>" & totalDiscountCharge & "</DiscountedFreight>" & vbCrLf
                strResponse = strResponse & "</Package>" & vbCrLf
            Next
            Dim Result As String = MyXMLDocument.OuterXml

            Dim root As XDocument = XDocument.Parse(Result)
            Dim RateChargesResponseXML As New StringBuilder



            Try
                Dim RateType As String = root.Descendants("ShipmentRateDetails").First().Element("RateType")
                If RateType = "PAYOR_ACCOUNT_SHIPMENT" OrElse RateType = "PAYOR_ACCOUNT_PACKAGE" Then



                    RateChargesResponseXML.Append("<ShippingChargers>")
                    For Each titleNode As XElement In root.Descendants("ShipmentRateDetails").First().Elements()


                        Dim childRoot As New XmlDocument
                        childRoot.LoadXml("<A>" & titleNode.ToString & "</A>")
                        If titleNode.ToString.StartsWith("<TotalBaseCharge>") Then
                            If childRoot.GetElementsByTagName("Amount")(childRoot.GetElementsByTagName("Amount").Count - 1).InnerText <> "0.0" Then
                                RateChargesResponseXML.Append("<FreightCharge>")
                                RateChargesResponseXML.Append("<TYPE>BASECHARGE</TYPE>")
                                RateChargesResponseXML.Append("<CURRENCY>" & childRoot.GetElementsByTagName("Currency")(childRoot.GetElementsByTagName("Currency").Count - 1).InnerText & "</CURRENCY>")
                                RateChargesResponseXML.Append("<AMOUNT>" & childRoot.GetElementsByTagName("Amount")(childRoot.GetElementsByTagName("Amount").Count - 1).InnerText & "</AMOUNT>")
                                RateChargesResponseXML.Append("</FreightCharge>")
                            End If


                        ElseIf titleNode.ToString.StartsWith("<TotalTaxes>") Then
                            If childRoot.GetElementsByTagName("Amount")(childRoot.GetElementsByTagName("Amount").Count - 1).InnerText <> "0.0" Then
                                RateChargesResponseXML.Append("<FreightCharge>")
                                RateChargesResponseXML.Append("<TYPE>TAXES</TYPE>")
                                RateChargesResponseXML.Append("<CURRENCY>" & childRoot.GetElementsByTagName("Currency")(childRoot.GetElementsByTagName("Currency").Count - 1).InnerText & "</CURRENCY>")
                                RateChargesResponseXML.Append("<AMOUNT>" & childRoot.GetElementsByTagName("Amount")(childRoot.GetElementsByTagName("Amount").Count - 1).InnerText & "</AMOUNT>")
                                RateChargesResponseXML.Append("</FreightCharge>")
                            End If


                        ElseIf titleNode.ToString.StartsWith("<TotalSurcharges>") Then
                            If childRoot.GetElementsByTagName("Amount")(childRoot.GetElementsByTagName("Amount").Count - 1).InnerText <> "0.0" Then
                                RateChargesResponseXML.Append("<FreightCharge>")
                                RateChargesResponseXML.Append("<TYPE>TOTALSURCHARGES</TYPE>")
                                RateChargesResponseXML.Append("<CURRENCY>" & childRoot.GetElementsByTagName("Currency")(childRoot.GetElementsByTagName("Currency").Count - 1).InnerText & "</CURRENCY>")
                                RateChargesResponseXML.Append("<AMOUNT>" & childRoot.GetElementsByTagName("Amount")(childRoot.GetElementsByTagName("Amount").Count - 1).InnerText & "</AMOUNT>")
                                RateChargesResponseXML.Append("</FreightCharge>")
                            End If
                        ElseIf titleNode.ToString.StartsWith("<Surcharges>") Then
                            If childRoot.GetElementsByTagName("Amount")(childRoot.GetElementsByTagName("Amount").Count - 1).InnerText <> "0.0" Then
                                RateChargesResponseXML.Append("<FreightCharge>")
                                RateChargesResponseXML.Append("<TYPE>" & childRoot.GetElementsByTagName("SurchargeType")(childRoot.GetElementsByTagName("SurchargeType").Count - 1).InnerText & "</TYPE>")
                                RateChargesResponseXML.Append("<CURRENCY>" & childRoot.GetElementsByTagName("Currency")(childRoot.GetElementsByTagName("Currency").Count - 1).InnerText & "</CURRENCY>")
                                RateChargesResponseXML.Append("<AMOUNT>" & childRoot.GetElementsByTagName("Amount")(childRoot.GetElementsByTagName("Amount").Count - 1).InnerText & "</AMOUNT>")
                                RateChargesResponseXML.Append("</FreightCharge>")

                            End If
                        End If


                    Next

                    RateChargesResponseXML.Append("</ShippingChargers>")

                End If

            Catch e As Exception
            End Try




            strResponse = strResponse & vbCrLf & RateChargesResponseXML.ToString
            Try
                Dim xfromsanddata As String = ""

                If tar.ToUpper.Contains("XCARRIER") Then
                    xfromsanddata = xfromsanddata & "<XFORMSANDLABELS>"
                    Try
                        If Org_label = "YES" Or Org_label = "TRUE" Then
                            xfromsanddata = xfromsanddata & "<DOCUMENT>"
                            xfromsanddata = xfromsanddata & "<PROVIDER>FedEx</PROVIDER>"
                            xfromsanddata = xfromsanddata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                            xfromsanddata = xfromsanddata & "<DOCUMENTDESCRIPTION>FedEx Freight Label</DOCUMENTDESCRIPTION>"
                            xfromsanddata = xfromsanddata & "<NUMBEROFDOCUMENTS>" & palletcount & "</NUMBEROFDOCUMENTS>"
                            Try
                                For x As Integer = 0 To palletcount - 1
                                    xfromsanddata = xfromsanddata & "<DOCUMENTURL>" & xlabelurl(x).ToString() & "</DOCUMENTURL>"
                                Next
                            Catch ex As Exception
                                xfromsanddata = xfromsanddata & "<DOCUMENTURL>" & Labelurl & "</DOCUMENTURL>"
                            End Try
                            xfromsanddata = xfromsanddata & "</DOCUMENT>"
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If Org_bol = "YES" Or Org_bol = "TRUE" Then
                            xfromsanddata = xfromsanddata & "<DOCUMENT>"
                            xfromsanddata = xfromsanddata & "<PROVIDER>FedEx</PROVIDER>"
                            xfromsanddata = xfromsanddata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                            xfromsanddata = xfromsanddata & "<DOCUMENTDESCRIPTION>BOL</DOCUMENTDESCRIPTION>"
                            xfromsanddata = xfromsanddata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                            xfromsanddata = xfromsanddata & "<DOCUMENTURL>" & BOLurl & "</DOCUMENTURL>"
                            xfromsanddata = xfromsanddata & "</DOCUMENT>"
                        ElseIf NoGenericBol = "FALSE" Or NoGenericBol = "NO" Then
                            xfromsanddata = xfromsanddata & "<DOCUMENT>"
                            xfromsanddata = xfromsanddata & "<PROVIDER>GENERIC</PROVIDER>"
                            xfromsanddata = xfromsanddata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                            xfromsanddata = xfromsanddata & "<DOCUMENTDESCRIPTION>BOL</DOCUMENTDESCRIPTION>"
                            xfromsanddata = xfromsanddata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                            xfromsanddata = xfromsanddata & "<DOCUMENTURL>" & htmlbolurl & "</DOCUMENTURL>"
                            xfromsanddata = xfromsanddata & "</DOCUMENT>"
                        End If
                    Catch ex As Exception

                    End Try
                    xfromsanddata = xfromsanddata & "</XFORMSANDLABELS>"
                    strResponse = strResponse & vbCrLf & xfromsanddata
                Else
                    strResponse = strResponse & Imagedata_Tags & vbCrLf
                End If
            Catch ex As Exception

            End Try

            Dim Pickupresult As String = ""
            Dim PickupReqNum As String = ""
            '****************************PickupFlag******************************************
            Try
                PickupFlag = reqXML.GetElementsByTagName("PickupFlag")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                If PickupFlag.Trim().ToUpper() = "TRUE" Then
                    LTLPICKUP = "YES"
                End If
            Catch ex As Exception
            End Try
            '*********************************************************************************

            'Try
            '    If tar.ToUpper.Contains("PROD") And LTLPICKUP = "YES" Then
            '        Dim obj As New FedExPickupRequest
            '        Pickupresult = obj.pickupRequest(sxml, tar)
            '        PickupReqNum = obj.PickupReqNum
            '    Else
            '        Pickupresult = Pickupresult & "<PickupStatus>TEST</PickupStatus>"
            '    End If
            'Catch ex As Exception
            'End Try
            strResponse = strResponse & "<PICKUPNO>" & PickupReqNum & "</PICKUPNO>"
            '  strResponse = strResponse & "<PickupResponse>" & Pickupresult & "</PickupResponse>" & vbCrLf

            strResponse = strResponse & "</Response>" & vbCrLf
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strResponse)
            End Using
            Return ""
            ' Return strResponse
        Catch ex As Exception
            ' Return "<Error>" & ex.Message & "</Error>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ex.Message)
            End Using
            Return ""
        End Try
    End Function





    Public Function PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer) As String



        Dim spath As [String]
        Dim MyXml As New XmlDocument

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        spath = labelpath
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".png"
        Dim strExportFile As String = (spath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".png")

        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception

        End Try
        Dim img As Bitmap

        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

        Dim bmpImage As New Bitmap(1, 1)
        Dim MySmallFontBold As New Font("Arial", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

        Dim MySmallFont As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFontTop As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(800, 1000))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try
        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 799, 999))
        MyGraphics.DrawString("Shipper:", MySmallFontBold, New SolidBrush(Color.Black), 20, 20)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 40, 45)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 40, 70)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 40, 95)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("City")(0).InnerText & " " & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & " " & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 40, 140)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 40, 170)
        MyGraphics.DrawLine(mypen, 0, 200, 800, 200)

        MyGraphics.DrawString("Consignee:", MyMediumFont, New SolidBrush(Color.Black), 20, 210)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 40, 240)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 40, 270)

        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 40, 300)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText & " " & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & " " & shipTo.GetElementsByTagName("PostalCode")(0).InnerText, MyMediumFontTop, New SolidBrush(Color.Black), 40, 350)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 390, 210)
        MyGraphics.DrawLine(mypen, 0, 420, 800, 420)
        Dim newImage As New Bitmap(1, 1)
        Try
            newImage = DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/Images/FedEx_Freight1.png")), Bitmap)
        Catch ex As Exception
        End Try
        Dim destRect As New Rectangle(590, 250, 140, 50)
        '(Left, top, ImageWidth, ImageHeight)
        MyGraphics.DrawImage(newImage, destRect)
        Dim mypen1 As Pen = New System.Drawing.Pen(Color.Black, 14)
        MyGraphics.DrawString("(" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & ")", MyMediumFontTop, New SolidBrush(Color.Black), 520, 350)
        MyGraphics.DrawRectangle(mypen1, New Rectangle(600, 315, 90, 95))
        MyGraphics.DrawString("F", New Font("Arial", 74, FontStyle.Bold, System.Drawing.GraphicsUnit.Point), New SolidBrush(Color.Black), 595, 308)
        Dim VerticalFont As New Font("Arial", 11, FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
        Dim myText As String = "J19101901070626"
        Try
            myText = "J19101901070626"
        Catch ex As Exception

        End Try
        Dim PointF1 = New PointF(-300, 650)
        Dim SolidBrush = New SolidBrush(Color.Black)
        MyGraphics.TranslateTransform(CSng(100), CSng(100))
        MyGraphics.RotateTransform("270")
        MyGraphics.DrawString(myText, VerticalFont, SolidBrush, PointF1)
        MyGraphics.ResetTransform()
        MyGraphics.DrawString("PRO: " & sTrackNo, MyMediumFontTop, New SolidBrush(Color.Black), 40, 430)
        MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, MyMediumFontTop, New SolidBrush(Color.Black), 380, 430)
        MyGraphics.DrawImage(img, 80, 490, 650, 160)
        Try
            MyGraphics.DrawString("BOL:" & removeSplcharactersXML(MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText), MyMediumFontTop, New SolidBrush(Color.Black), 40, 670)
        Catch ex As Exception
            MyGraphics.DrawString("BOL:", MyMediumFontTop, New SolidBrush(Color.Black), 40, 670)

        End Try
        Try
            MyGraphics.DrawString("PO:" & removeSplcharactersXML(MyXml.GetElementsByTagName("PoNumber")(0).InnerText), MyMediumFontTop, New SolidBrush(Color.Black), 40, 700)
        Catch ex As Exception
            MyGraphics.DrawString("PO:", MyMediumFontTop, New SolidBrush(Color.Black), 40, 700)
        End Try
        MyGraphics.DrawLine(mypen, 0, 760, 800, 760)

        MyGraphics.DrawString("Handling Units:  " & MyXml.GetElementsByTagName("PackageCount")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 40, 960)
        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(700, 1100, Nothing, System.IntPtr.Zero)
        thimg.Save(strExportFile, ImageFormat.Png)
        thimg.Dispose()
        Try
            xlabelurl(Palletno) = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception

        End Try
        Try
            xlabelurl1 = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception

        End Try
        Try

            Dim bm As Image = Image.FromFile(strExportFile)
            Dim ms_Final As New MemoryStream
            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Png)
            Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
            Dim finalImageBytes() As Byte = ms_Final.ToArray
            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
            label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
            bm.Dispose()
            ms_Final.Dispose()
        Catch ex As Exception

        End Try
        Try
            Try
                bmpImage.Dispose()
            Catch ex As Exception
            End Try
            Return label_image_byte_code
        Catch ex As Exception

        End Try



        Return ""

    End Function

    Private Function WebRequest(ByVal sxml As String, xurl As String) As String
        Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(xurl), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml;charset=UTF-8"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try
                RequestStream1.Dispose()
            Catch ex As Exception

            End Try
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
                    Return Result
                End If

            Catch ex As System.Net.WebException
                Try
                    Dim objHTTPRes As HttpWebResponse = ex.Response

                    Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_FEDEXSHIP_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex1 As Exception
                    End Try
                    Dim objXML As New XmlDocument
                    objXML.LoadXml(Result)
                    Return objXML.OuterXml
                Catch ex2 As Exception
                End Try

                If ex.Message.Contains("The remote name could not be resolved") Then
                    Return "<Response><ErrorCode>5000</ErrorCode><Error>" & ex.Message & "</Error></Response>"
                Else
                    Return "<Response><Error>" & ex.Message & "</Error></Response>"
                End If

            End Try
        Catch ex As Exception

        End Try

        Return ""
    End Function
    Public Function removeSplcharactersXML(ByVal strvalue As String) As String
        Dim strdata As String = ""
        strdata = strvalue
        strdata = strdata.Replace("&", "&amp;")
        strdata = strdata.Replace("<", "&lt;")
        strdata = strdata.Replace(">", "&gt;")
        strdata = strdata.Replace("""", "&quot;")
        strdata = strdata.Replace("'", "&apos;")
        strdata = strdata.Replace("\", "")
        strdata = strdata.Replace("/", "")
        Return strdata
    End Function
    Public Function removeSplcharactersXMLPhone(ByVal strvalue As String) As String
        Dim strdata As String = ""
        strdata = strvalue
        Try
            strdata = strdata.Replace("-", "")
            strdata = strdata.Replace(" ", "")
        Catch ex As Exception
        End Try
        Return strdata
    End Function
    Public Shared Function RemoveAllNamespaces(xmlDocument As String) As String
        Dim xmlDocumentWithoutNs As XElement = RemoveAllNamespaces(XElement.Parse(xmlDocument))
        Return xmlDocumentWithoutNs.ToString()
    End Function

    Private Shared Function RemoveAllNamespaces(xmlDocument As XElement) As XElement
        If Not xmlDocument.HasElements Then
            Dim xElement As New XElement(xmlDocument.Name.LocalName)
            xElement.Value = xmlDocument.Value
            For Each attribute As XAttribute In xmlDocument.Attributes()
                xElement.Add(attribute)
            Next
            Return xElement
        End If
        Return New XElement(xmlDocument.Name.LocalName, xmlDocument.Elements().[Select](Function(el) RemoveAllNamespaces(el)))
    End Function
    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        ' objLog.ECSLog("PrintDocument call stsrt", "PrintServerTest.txt")
        Dim im As Image
        im = Image.FromFile(printstr)

        carrier = carrier.ToUpper
        Select Case carrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 390, 590)

                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try
            Case "FEDEX"

                Dim lfedg As Integer = 0
                Dim tpedg As Integer = 5
                Dim wid As Integer = 390
                If labellength <> 550 Then
                    'e.Graphics.DrawImage(im, 0, 5, 390, labellength)
                    'e.Graphics.DrawImage(im, 0, 10, 390, labellength)

                    e.Graphics.DrawImage(im, lfedg, tpedg, wid, labellength)
                Else
                    'e.Graphics.DrawImage(im, 0, 5, 390, 600)
                    e.Graphics.DrawImage(im, 0, 10, 390, 600)
                End If


            Case Else
                e.Graphics.DrawImage(im, 0, 0, 405, 610)

        End Select
        'objLog.ECSLog("PrintDocument in printer que", "PrintServerTest.txt")
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
End Class
