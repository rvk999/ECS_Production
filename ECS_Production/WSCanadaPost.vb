Imports System.Drawing
Imports System.Drawing.Imaging
Imports System.Xml
Imports GenCode128
Imports System.IO
Imports System.Text
Imports System.Net
Imports System.Net.Security
Imports System.Xml.Serialization
Imports System
Imports System.Collections.Generic
Imports System.Configuration
Imports ECS_Production.CanadaPostShipment
Imports System.Diagnostics

Public Class WSCanadaPost
    Dim MyXML As New XmlDocument
    Dim packcount As Integer
    Dim strExportFile As String
    Dim strFreight As String = ""
    Dim strTrackingno As String = ""
    'Dim labelpath As String = lookupfolder & "Shipping\"
    Public ShipmentWeight() As String
    Public ShipTrack() As String
    Public Freight() As String
    Public ShipmentNumber() As String
    Public BFlag As Boolean = False
    Public Function CanadaPostShipment(ByVal sXML As String, ByVal tar As String)
        Try

            MyXML.LoadXml(sXML)
            packcount = CInt(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText)

            Dim OptionCode_NodeList As System.Xml.XmlNodeList
            OptionCode_NodeList = MyXML.SelectNodes("/CanadaPostRequest/OptionCode")

            ReDim Preserve Me.ShipmentWeight(Val(packcount) - 1)
            ReDim Preserve Me.ShipTrack(Val(packcount) - 1)
            ReDim Preserve Me.Freight(Val(packcount) - 1)
            ReDim Preserve Me.ShipmentNumber(Val(packcount) - 1)


            For i As Integer = 0 To Val(packcount) - 1
                Dim username = MyXML.GetElementsByTagName("Username")(0).InnerText
                Dim password = MyXML.GetElementsByTagName("Password")(0).InnerText
                Dim mailedBy = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
                Dim mobo = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
                Dim url As String = MyXML.GetElementsByTagName("ShipURL")(0).InnerText

                url = url & Convert.ToString(mailedBy) & "/" & Convert.ToString(mobo) & "/shipment"
                ' REST URL
                Dim method = "POST"
                ' HTTP Method
                Dim responseAsString = ""

                ' Create shipment object to contain xml request
                Dim shipment As New ShipmentType()

                shipment.deliveryspec = New DeliverySpecType()
                shipment.deliveryspec.sender = New SenderType()
                shipment.deliveryspec.sender.addressdetails = New AddressDetailsType()
                shipment.deliveryspec.destination = New DestinationType()


                shipment.deliveryspec.destination.addressdetails = New DestinationAddressDetailsType()
                'shipment.deliveryspec.options = New OptionType(0) {}
                shipment.deliveryspec.options(0) = New OptionType()
                shipment.deliveryspec.parcelcharacteristics = New ParcelCharacteristicsType()
                shipment.deliveryspec.parcelcharacteristics.dimensions = New ParcelCharacteristicsTypeDimensions()
                shipment.deliveryspec.notification = New NotificationType()
                shipment.deliveryspec.printpreferences = New PrintPreferencesType()
                shipment.deliveryspec.preferences = New PreferencesType()
                shipment.deliveryspec.settlementinfo = New SettlementInfoType()

                If (OptionCode_NodeList.Count > 0) Then
                    For op As Integer = 0 To OptionCode_NodeList.Count - 1
                        shipment.deliveryspec.options(op) = New OptionType()
                    Next
                End If

                ' shipment.deliveryspec.customs = New CustomsType()

                ' Populate shipment object
                shipment.groupid = CanadaPostGetGroupID(sXML, tar)
                'shipment.groupid = "123456"
                shipment.requestedshippingpoint = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText.Trim
                shipment.expectedmailingdate = DateTime.Parse(MyXML.GetElementsByTagName("ShipDate")(0).InnerText)
                shipment.deliveryspec.sender.addressdetails.addressline1 = MyXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText
                shipment.deliveryspec.sender.addressdetails.city = MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText
                shipment.deliveryspec.sender.addressdetails.provstate = MyXML.GetElementsByTagName("ShipFromState")(0).InnerText
                shipment.deliveryspec.sender.addressdetails.countrycode = MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText
                shipment.deliveryspec.sender.addressdetails.postalzipcode = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText.Trim
                shipment.deliveryspec.sender.name = MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText
                shipment.deliveryspec.sender.company = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
                shipment.deliveryspec.sender.contactphone = MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText
                shipment.deliveryspec.destination.addressdetails.addressline1 = MyXML.GetElementsByTagName("ShipToAddress1")(0).InnerText
                shipment.deliveryspec.destination.addressdetails.city = MyXML.GetElementsByTagName("ShipToCity")(0).InnerText
                shipment.deliveryspec.destination.addressdetails.provstate = MyXML.GetElementsByTagName("ShipToState")(0).InnerText
                shipment.deliveryspec.destination.addressdetails.countrycode = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText
                shipment.deliveryspec.destination.addressdetails.postalzipcode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText.Trim
                shipment.deliveryspec.destination.name = MyXML.GetElementsByTagName("ShipToContact")(0).InnerText
                shipment.deliveryspec.destination.company = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
                shipment.deliveryspec.options(0).optioncode = MyXML.GetElementsByTagName("OptionCode")(0).InnerText

                If (OptionCode_NodeList.Count > 0) Then
                    For op As Integer = 0 To OptionCode_NodeList.Count - 1
                        shipment.deliveryspec.options(op).optioncode = MyXML.GetElementsByTagName("OptionCode")(op).InnerText
                    Next
                End If


                Try
                    If MyXML.GetElementsByTagName("Height")(i).InnerText = "" And MyXML.GetElementsByTagName("Length")(i).InnerText = "" And MyXML.GetElementsByTagName("Width")(i).InnerText = "" Then
                        Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                        resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                        resmsg = resmsg & "<Message>Please enter the Dimensions/Message>" & vbCrLf
                        resmsg = resmsg & "</CanadaPostResponse>"

                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(resmsg)
                        outputFile.close()
                         Return ""
                    Else
                        shipment.deliveryspec.parcelcharacteristics.dimensions.height = MyXML.GetElementsByTagName("Height")(i).InnerText
                        shipment.deliveryspec.parcelcharacteristics.dimensions.length = MyXML.GetElementsByTagName("Length")(i).InnerText
                        shipment.deliveryspec.parcelcharacteristics.dimensions.width = MyXML.GetElementsByTagName("Width")(i).InnerText
                    End If

                Catch ex As Exception

                End Try

                shipment.deliveryspec.parcelcharacteristics.weight = MyXML.GetElementsByTagName("Weight")(i).InnerText
                shipment.deliveryspec.notification.email = MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText
                Try
                    If MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText.Trim = "" Then
                        Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                        resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                        resmsg = resmsg & "<Message>Ship To email id is required</Message>" & vbCrLf
                        resmsg = resmsg & "</CanadaPostResponse>"

                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(resmsg)
                        outputFile.close()
                         Return ""
                    End If
                Catch ex As Exception
                End Try

                shipment.deliveryspec.notification.ondelivery = True
                shipment.deliveryspec.notification.onexception = False
                shipment.deliveryspec.notification.onshipment = True
                shipment.deliveryspec.printpreferences.outputformat = PrintPreferencesTypeOutputformat.Item85x11
                shipment.deliveryspec.preferences.showinsuredvalue = True
                shipment.deliveryspec.preferences.showpackinginstructions = True
                shipment.deliveryspec.preferences.showpostagerate = True

                shipment.deliveryspec.settlementinfo.contractid = MyXML.GetElementsByTagName("ContractID")(0).InnerText '"0040662521"
                shipment.deliveryspec.settlementinfo.intendedmethodofpayment = "Account" ' MyXML.GetElementsByTagName("PaymentMethod")(0).InnerText 'CreditCard "Account"



                shipment.deliveryspec.servicecode = MyXML.GetElementsByTagName("ServiceCode")(0).InnerText

                '' For International shipment process

                Try

                    If MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText <> MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText Then
                        Dim customs As New CustomsType()
                        customs.currency = NodeValue("CurrencyCode", 0)
                        ' Can not create object of type System.Decimal because it does not have a default ctor
                        'customs.conversionfromcad = "100"
                        customs.conversionfromcadSpecified = False
                        customs.reasonforexport = NodeValue("ReasonforExport", 0)
                        '  customs.otherreason = ""
                        ' customs.additionalcustomsinfo = ""
                        Dim skulist As SkuType() = New SkuType(0) {}
                        Dim skulist_0 As New SkuType()
                        skulist_0.customsnumberofunits = 1
                        If NodeValue("ReasonforExport", 0) = "DOC" Then
                            skulist_0.customsdescription = "Document"
                        Else
                            skulist_0.customsdescription = NodeValue("ItemDescription", 0)
                        End If
                        'skulist_0.sku = "HS10"
                        ' skulist_0.hstariffcode = "2208600000"
                        ' Can not create object of type System.Decimal because it does not have a default ctor
                        skulist_0.unitweight = 0.01
                        ' Can not create object of type System.Decimal because it does not have a default ctor
                        skulist_0.customsvalueperunit = 0.01
                        ' skulist_0.countryoforigin = "CA"
                        ' skulist_0.provinceoforigin = "Ontario"
                        skulist(0) = skulist_0
                        customs.skulist = skulist
                        shipment.deliveryspec.customs = customs

                    End If
                Catch ex As Exception

                End Try

                Try

                    ' Serialize shipment object to String
                    Dim shipmentSb As New StringBuilder()
                    Dim shipmentXml As XmlWriter = XmlWriter.Create(shipmentSb)

                    shipmentXml.WriteProcessingInstruction("xml", "version='1.0' encoding='UTF-8'")
                    Dim serializerRequest As New XmlSerializer(GetType(ShipmentType))
                    serializerRequest.Serialize(shipmentXml, shipment)


                    ' Create REST Request
                    Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                    request.Method = method

                    ' Set Basic Authentication Header using username and password variables
                    Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
                    request.Headers = New WebHeaderCollection()
                    request.Headers.Add("Authorization", auth)


                    ' Write Post Data to Request
                    Dim encoding__1 As New UTF8Encoding()
                    Dim buffer As Byte() = encoding__1.GetBytes(shipmentSb.ToString())
                    request.ContentLength = buffer.Length
                    request.Headers.Add("Accept-Language", "en-CA")
                    request.Accept = "application/vnd.cpc.shipment-v2+xml"
                    request.ContentType = "application/vnd.cpc.shipment-v2+xml"

                    Try
                        Dim proxyaddress As String = MyXML.GetElementsByTagName("ProxyUrl")(0).InnerText
                        Dim portno As Integer = MyXML.GetElementsByTagName("ProxyPortNumber")(0).InnerText
                        If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                            ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                            'pno = Val(portno)
                            Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                            pry.Credentials = CredentialCache.DefaultCredentials
                            pry.BypassProxyOnLocal = True


                            Try
                                If MyXML.GetElementsByTagName("NetworkID")(0).InnerText <> "" Then
                                    pry.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("NetworkID")(0).InnerText, MyXML.GetElementsByTagName("NetworkPassword")(0).InnerText)
                                End If

                            Catch ex As Exception
                            End Try
                            WebRequest.DefaultWebProxy = pry
                            request.Proxy = pry
                        End If
                    Catch ex As Exception
                    End Try
                    Try

                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try
                    Dim PostData As Stream = request.GetRequestStream()
                    PostData.Write(buffer, 0, buffer.Length)
                    PostData.Close()



                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try

                    ' Execute REST Request
                    Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                    responseAsString += " " & CInt(response.StatusCode)

                    ' Deserialize response to shipmentInfo object
                    Dim serializer As New XmlSerializer(GetType(ShipmentInfoType))
                    Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                    Dim shipmentInfo As ShipmentInfoType = DirectCast(serializer.Deserialize(reader), ShipmentInfoType)

                    ' Retrieve values from shipmentInfo object


                    strTrackingno = shipmentInfo.shipmentid.ToString()
                    Try
                        ShipmentNumber(i) = shipmentInfo.shipmentid.ToString()
                        ShipTrack(i) = shipmentInfo.trackingpin.ToString()
                    Catch ex As Exception

                    End Try



                    Dim artifactsID() As String
                    Dim strLinks() As String

                    ReDim strLinks(shipmentInfo.links.Length)

                    Dim rc As Integer = 0
                    For Each link As Object In shipmentInfo.links
                        strLinks(rc) = link.href
                        rc = rc + 1
                    Next
                    'Get Freight Cost
                    Try
                        strFreight = CanadaPostGetRates(sXML, tar)

                    Catch ex As Exception

                    End Try
                    'Generate the Artifact Canadapost PDF label
                    Try
                        artifactsID = strLinks(4).Split("/")
                        CanadaPostGetLabels(sXML, tar, artifactsID(6).ToString(), i)
                    Catch ex As Exception

                    End Try

                Catch webEx As WebException
                    Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                    If response IsNot Nothing Then
                        responseAsString += " " + webEx.Message & " "

                        ' Retrieve errors from messages object
                        Try

                            ' Deserialize xml response to messages object
                            Dim serializer As New XmlSerializer(GetType(messages))
                            Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                            Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                            If myMessages.message IsNot Nothing Then
                                For Each item As Object In myMessages.message
                                    responseAsString += "Error Code: " & Convert.ToString(item.code) & " "
                                    responseAsString += "Error Msg: " & Convert.ToString(item.description) & " "
                                Next
                            End If
                        Catch ex As Exception
                            ' Misc Exception
                            responseAsString += "ERROR: " + ex.Message
                        End Try
                    Else
                        ' Invalid Request
                        responseAsString += "ERROR: " + webEx.Message

                    End If
                    Try

                        Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                        resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                        resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                        resmsg = resmsg & "</CanadaPostResponse>"

                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(resmsg)
                        outputFile.close()
                    Catch ex As Exception

                    End Try
                Catch ex As Exception
                    ' Misc Exception
                    responseAsString += "ERROR: " + ex.Message
                    Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                    resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                    resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                    resmsg = resmsg & "</CanadaPostResponse>"

                    Dim fso, outputFile
                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(resmsg)
                    outputFile.close()
                End Try

            Next
            'Print document

            Try
                For rc As Integer = 0 To packcount - 1
                    printstr = labelpath & ShipTrack(rc) & ".pdf"
                    Dim sPrinterID As String = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
                    If Not sPrinterID Is Nothing Then
                        printlabel(printstr, sPrinterID)
                    End If
                Next
            Catch ex As Exception

            End Try
            Try
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
                For rc As Integer = 0 To packcount - 1
                    resmsg = resmsg & "<ShipmentNumber>" & ShipmentNumber(rc) & "</ShipmentNumber>" & vbCrLf
                Next
                For rc As Integer = 0 To packcount - 1
                    resmsg = resmsg & "<TrackingNumber>" & ShipTrack(rc) & "</TrackingNumber>" & vbCrLf
                Next
                resmsg = resmsg & "<FreightCost>" & strFreight & "</FreightCost>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception
            End Try
        Catch ex As Exception

        End Try
        Return ""
    End Function
    Private Shared Function InlineAssignHelper(Of T)(ByRef target As T, ByVal value As T) As T
        target = value
        Return value
    End Function


    Public Function CanadaPostGetLabels(ByVal sXML As String, ByVal tar As String, ByVal HUID As String, ByVal pack As Integer)
        Try
            Dim username = MyXML.GetElementsByTagName("Username")(0).InnerText
            Dim password = MyXML.GetElementsByTagName("Password")(0).InnerText

            Dim url = MyXML.GetElementsByTagName("LabelURL")(0).InnerText & Convert.ToString(username) & "/" & HUID & "/0" '21238/0"
            ' REST URL
            Dim method = "GET"
            ' HTTP Method
            Dim responseAsString As [String] = ""

            Try
                ' Create REST Request
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                request.Method = method

                ' Set Basic Authentication Header using username and password variables
                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
                request.Headers = New WebHeaderCollection()
                request.Headers.Add("Authorization", auth)
                request.Headers.Add("Accept-Language", "en-CA")
                request.Accept = "application/pdf"
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Try
                    Dim proxyaddress As String = MyXML.GetElementsByTagName("ProxyUrl")(0).InnerText
                    Dim portno As Integer = MyXML.GetElementsByTagName("ProxyPortNumber")(0).InnerText
                    If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                        ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                        'pno = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                        pry.Credentials = CredentialCache.DefaultCredentials
                        pry.BypassProxyOnLocal = True


                        Try
                            If MyXML.GetElementsByTagName("NetworkID")(0).InnerText <> "" Then
                                pry.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("NetworkID")(0).InnerText, MyXML.GetElementsByTagName("NetworkPassword")(0).InnerText)
                            End If

                        Catch ex As Exception
                        End Try
                        WebRequest.DefaultWebProxy = pry
                        request.Proxy = pry
                    End If
                Catch ex As Exception
                End Try
                ' Execute REST Request
                Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                responseAsString += " " & CInt(response.StatusCode) & " "

                ' Write Artifact to file
                Dim mediaStr = response.ContentType
                Try
                    ' ShipTrack(pack) = HUID & DateTime.Now.ToString("hhmmssff")
                Catch ex As Exception

                End Try
                Dim fileName As [String] = labelpath & ShipTrack(pack) & ".pdf"

                Dim fileStream As FileStream = File.Create(fileName)

                ' Create a 4K buffer to chunk the file  
                Dim buffer As Byte() = New Byte(4095) {}


                Dim BytesRead As Integer
                responseAsString += " "

                ' Read the chunk of the web response into the buffer
                While 0 < (InlineAssignHelper(BytesRead, response.GetResponseStream().Read(buffer, 0, buffer.Length)))
                    ' Write the chunk from the buffer to the file  
                    fileStream.Write(buffer, 0, BytesRead)
                End While
                fileStream.Close()




            Catch webEx As WebException
                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += " " + webEx.Message & vbCr & vbLf

                    ' Retrieve errors from messages object
                    Try

                        ' Deserialize xml response to messages object
                        Dim serializer As New XmlSerializer(GetType(messages))
                        Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                        Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                        If myMessages.message IsNot Nothing Then
                            For Each item As Object In myMessages.message
                                responseAsString += "Error Code: " & Convert.ToString(item.code) & " "
                                responseAsString += "Error Msg: " & Convert.ToString(item.description) & " "
                            Next
                        End If
                    Catch ex As Exception
                        ' Misc Exception
                        responseAsString += "ERROR: " + ex.Message
                    End Try
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception
                ' Misc Exception
                responseAsString += "ERROR: " + ex.Message
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            End Try

        Catch ex As Exception

        End Try
        Return ""
    End Function

    Public Function CanadaPostGetGroupID(ByVal sXML As String, ByVal tar As String)
        Try
            Dim username = MyXML.GetElementsByTagName("Username")(0).InnerText
            Dim password = MyXML.GetElementsByTagName("Password")(0).InnerText
            Dim mailedBy = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
            Dim mobo = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText

            ' REST URI
            Dim url = MyXML.GetElementsByTagName("ShipURL")(0).InnerText & Convert.ToString(mailedBy) & "/" & Convert.ToString(mobo) & "/group"

            Dim method = "GET"
            ' HTTP Method
            Dim responseAsString As [String] = ""

            Try
                ' Create REST Request
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                request.Method = method

                ' Set Basic Authentication Header using username and password variables
                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
                request.Headers = New WebHeaderCollection()
                request.Headers.Add("Authorization", auth)
                request.Headers.Add("Accept-Language", "en-CA")
                request.Accept = "application/vnd.cpc.shipment-v2+xml"
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try

                Try
                    Dim proxyaddress As String = MyXML.GetElementsByTagName("ProxyUrl")(0).InnerText
                    Dim portno As Integer = MyXML.GetElementsByTagName("ProxyPortNumber")(0).InnerText
                    If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                        ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                        'pno = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                        pry.Credentials = CredentialCache.DefaultCredentials
                        pry.BypassProxyOnLocal = True

                        Try
                            If MyXML.GetElementsByTagName("NetworkID")(0).InnerText <> "" Then
                                pry.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("NetworkID")(0).InnerText, MyXML.GetElementsByTagName("NetworkPassword")(0).InnerText)
                            End If

                        Catch ex As Exception
                        End Try
                        WebRequest.DefaultWebProxy = pry
                        request.Proxy = pry
                    End If
                Catch ex As Exception
                End Try

                ' Execute REST Request
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                responseAsString += CInt(response.StatusCode) & vbCr & vbLf & vbCr & vbLf

                ' Deserialize xml response to GroupType object
                Dim serializer As New XmlSerializer(GetType(GroupsType))
                Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                Dim groups As GroupsType = DirectCast(serializer.Deserialize(reader), GroupsType)

                ' Retrieve values from GroupType object
                'groups.group
                'groups.groupid.ToString()
                If groups.group IsNot Nothing Then
                    For Each group As GroupType In groups.group
                        Return group.groupid.ToString()
                    Next
                    ' responseAsString += group.link.rel + ":  " + group.link.href & vbCr & vbLf
                Else
                    Return ""
                End If
            Catch webEx As WebException
                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += " " & webEx.Message & " "

                    ' Retrieve errors from messages object
                    Try

                        ' Deserialize xml response to messages object
                        Dim serializer As New XmlSerializer(GetType(messages))
                        Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                        Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                        If myMessages.message IsNot Nothing Then
                            For Each item As Object In myMessages.message
                                responseAsString += "Error Code: " & Convert.ToString(item.code) & " "
                                responseAsString += "Error Msg: " & Convert.ToString(item.description) & " "
                            Next
                        End If
                    Catch ex As Exception
                        ' Misc Exception
                        responseAsString += "ERROR: " + ex.Message
                    End Try
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
            Catch ex As Exception
                ' Misc Exception
                responseAsString += "ERROR: " + ex.Message
            End Try
            Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
            resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
            resmsg = resmsg & "</CanadaPostResponse>"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
            Return ""
        Catch ex As Exception

        End Try
        Return ""
    End Function

    Public Function CanadaPostGetRates(ByVal sXML As String, ByVal tar As String)
        Try
            Dim username = MyXML.GetElementsByTagName("Username")(0).InnerText
            Dim password = MyXML.GetElementsByTagName("Password")(0).InnerText
            Dim mailedBy = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText

            Dim url = MyXML.GetElementsByTagName("RateURL")(0).InnerText
            ' REST URL
            Dim method = "POST"
            ' HTTP Method
            Dim responseAsString As [String] = ""

            ' Create mailingScenario object to contain xml request
            Dim mailingScenario As New mailingscenario()
            mailingScenario.parcelcharacteristics = New mailingscenarioParcelcharacteristics()
            mailingScenario.destination = New mailingscenarioDestination()

            ' Dim destDom As New mailingscenarioDestinationDomestic()
            'mailingScenario.destination.Item = destDom

            Dim dShipWeight As Double = 0.0
            Try
                For i As Integer = 0 To packcount - 1
                    ShipmentWeight(i) = MyXML.GetElementsByTagName("Weight")(i).InnerText
                    dShipWeight = dShipWeight + Double.Parse(MyXML.GetElementsByTagName("Weight")(i).InnerText)
                Next
            Catch ex As Exception

            End Try


            If MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText = "CA" And MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText = "CA" Then
                'if shipment is domestic
                Dim destDom As New mailingscenarioDestinationDomestic()
                destDom.postalcode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText.Trim.Replace(" ", "")
                mailingScenario.destination.Item = destDom

            ElseIf MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText = "US" Then
                'if  ship to United States

                Dim destUS As New mailingscenarioDestinationUnitedstates()
                destUS.zipcode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText.Trim.Replace(" ", "")
                mailingScenario.destination.Item = destUS

            ElseIf MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText <> MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText Then
                'if shipment is International  Shipto not equal to United States
                Dim destIntl As New mailingscenarioDestinationInternational()
                destIntl.countrycode = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText
                mailingScenario.destination.Item = destIntl

            End If




            ' Populate mailingScenario object
            mailingScenario.customernumber = mailedBy
            mailingScenario.parcelcharacteristics.weight = dShipWeight 'MyXML.GetElementsByTagName("Weight")(0).InnerText
            mailingScenario.originpostalcode = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText.Replace(" ", "")

            'destDom.postalcode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText.Trim.Replace(" ", "")

            Dim services As String() = New String(0) {}
            Try
                services(0) = MyXML.GetElementsByTagName("ServiceCode")(0).InnerText
                mailingScenario.services = services
            Catch ex As Exception
            End Try



            Try

                ' Serialize mailingScenario object to String
                Dim mailingScenarioSb As New StringBuilder()
                Dim mailingScenarioXml As XmlWriter = XmlWriter.Create(mailingScenarioSb)
                mailingScenarioXml.WriteProcessingInstruction("xml", "version=""1.0"" encoding=""UTF-8""")
                Dim serializerRequest As New XmlSerializer(GetType(mailingscenario))
                serializerRequest.Serialize(mailingScenarioXml, mailingScenario)

                ' Create REST Request
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                request.Method = method


                Try
                    Dim proxyaddress As String = MyXML.GetElementsByTagName("ProxyUrl")(0).InnerText
                    Dim portno As Integer = MyXML.GetElementsByTagName("ProxyPortNumber")(0).InnerText
                    If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                        ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                        'pno = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                        pry.Credentials = CredentialCache.DefaultCredentials
                        pry.BypassProxyOnLocal = True


                        Try
                            If MyXML.GetElementsByTagName("NetworkID")(0).InnerText <> "" Then
                                pry.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("NetworkID")(0).InnerText, MyXML.GetElementsByTagName("NetworkPassword")(0).InnerText)
                            End If

                        Catch ex As Exception
                        End Try
                        WebRequest.DefaultWebProxy = pry
                        request.Proxy = pry
                    End If
                Catch ex As Exception
                End Try


                ' Set Basic Authentication Header using username and password variables
                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
                request.Headers = New WebHeaderCollection()
                request.Headers.Add("Authorization", auth)

                ' Write Post Data to Request
                Dim encoding__1 As New UTF8Encoding()
                Dim buffer As Byte() = encoding__1.GetBytes(mailingScenarioSb.ToString())
                request.ContentLength = buffer.Length
                request.Headers.Add("Accept-Language", "en-CA")
                request.Accept = "application/vnd.cpc.ship.rate+xml"
                request.ContentType = "application/vnd.cpc.ship.rate+xml"
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                Dim PostData As Stream = request.GetRequestStream()
                PostData.Write(buffer, 0, buffer.Length)
                PostData.Close()



                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try

                ' Execute REST Request
                Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                ' Deserialize response to pricequotes object
                Dim serializer As New XmlSerializer(GetType(pricequotes))
                Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                Dim priceQuotes As pricequotes = DirectCast(serializer.Deserialize(reader), pricequotes)

                ' Retrieve values from pricequotes object
                For Each priceQuote As Object In priceQuotes.pricequote
                    responseAsString += "Service Name: " & Convert.ToString(priceQuote.servicename) & " "
                    responseAsString += "Price Name: $" & Convert.ToString(priceQuote.pricedetails.due) & " "
                    Return Convert.ToString(priceQuote.pricedetails.due)
                Next
            Catch webEx As WebException
                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += " " + webEx.Message & " "

                    ' Retrieve errors from messages object
                    Try
                        ' Deserialize xml response to messages object
                        Dim serializer As New XmlSerializer(GetType(messages))
                        Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                        Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                        If myMessages.message IsNot Nothing Then
                            For Each item As Object In myMessages.message
                                responseAsString += "Error Code: " & Convert.ToString(item.code) & " "
                                responseAsString += "Error Msg: " & Convert.ToString(item.description) & " "
                            Next
                        End If
                    Catch ex As Exception
                        ' Misc Exception
                        responseAsString += "ERROR: " + ex.Message
                    End Try
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
                Try
                    Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                    resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                    resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                    resmsg = resmsg & "</CanadaPostResponse>"

                    Dim fso, outputFile
                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(resmsg)
                    outputFile.close()
                    Return ""
                Catch ex As Exception

                End Try
            Catch ex As Exception
                ' Misc Exception
                responseAsString += "ERROR: " + ex.Message
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
                 Return ""
            End Try

        Catch ex As Exception

        End Try
        Return ""
    End Function

    Public Function CanadaPostVoid(ByVal sXML As String, ByVal tar As String)
        Dim responseAsString As [String] = ""
        Try
            MyXML.LoadXml(sXML)
            Dim Shipno_NodeList As System.Xml.XmlNodeList
            Shipno_NodeList = MyXML.SelectNodes("/CanadaPostVoidRequest/ShipmentNumber")
            For rc As Integer = 0 To Shipno_NodeList.Count - 1
                ' Your username, password and customer number are imported from the following file
                Dim username = MyXML.GetElementsByTagName("Username")(0).InnerText
                Dim password = MyXML.GetElementsByTagName("Password")(0).InnerText
                Dim mailedBy = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
                Dim mobo = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText

                Dim url = MyXML.GetElementsByTagName("VoidURL")(0).InnerText & Convert.ToString(mailedBy) & "/" & Convert.ToString(mobo) & "/shipment/" & MyXML.GetElementsByTagName("ShipmentNumber")(rc).InnerText
                ' REST URL
                Dim method = "DELETE"
                ' HTTP Method

                Try
                    ' Create REST Request
                    Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                    request.Method = method

                    ' Set Basic Authentication Header using username and password variables
                    Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
                    request.Headers = New WebHeaderCollection()
                    request.Headers.Add("Authorization", auth)
                    Try

                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try
                    Try
                        Dim proxyaddress As String = MyXML.GetElementsByTagName("ProxyUrl")(0).InnerText
                        Dim portno As Integer = MyXML.GetElementsByTagName("ProxyPortNumber")(0).InnerText
                        If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                            ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                            'pno = Val(portno)
                            Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                            pry.Credentials = CredentialCache.DefaultCredentials
                            pry.BypassProxyOnLocal = True

                            Try
                                If MyXML.GetElementsByTagName("NetworkID")(0).InnerText <> "" Then
                                    pry.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("NetworkID")(0).InnerText, MyXML.GetElementsByTagName("NetworkPassword")(0).InnerText)
                                End If

                            Catch ex As Exception
                            End Try
                            WebRequest.DefaultWebProxy = pry
                            request.Proxy = pry
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    ' Execute REST Request
                    Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                    responseAsString += ""

                    If CInt(response.StatusCode) = 204 Then
                        BFlag = True

                    Else
                        responseAsString += "Unable to process the delete request." & vbCr & vbLf
                        Dim resmsg As String = "<CanadaPostVoidResponse>" & vbCrLf
                        resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                        resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                        resmsg = resmsg & "</CanadaPostVoidResponse>"

                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(resmsg)
                        outputFile.close()
                        Return ""
                    End If

                Catch webEx As WebException
                    Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                    If response IsNot Nothing Then
                        responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf

                        ' Retrieve errors from messages object
                        Try
                            ' Deserialize xml response to messages object
                            Dim serializer As New XmlSerializer(GetType(messages))
                            Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                            Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                            If myMessages.message IsNot Nothing Then
                                For Each item As Object In myMessages.message
                                    responseAsString += "Error Code: " & Convert.ToString(item.code) & vbCr & vbLf
                                    responseAsString += "Error Msg: " & Convert.ToString(item.description) & vbCr & vbLf
                                Next
                            End If
                        Catch ex As Exception
                            ' Misc Exception
                            responseAsString += "ERROR: " + ex.Message
                        End Try
                        responseAsString += "Unable to process the delete request." & vbCr & vbLf
                        Dim resmsg As String = "<CanadaPostVoidResponse>" & vbCrLf
                        resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                        resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                        resmsg = resmsg & "</CanadaPostVoidResponse>"

                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(resmsg)
                        outputFile.close()
                        Return ""
                    Else
                        ' Invalid Request
                        responseAsString += "Unable to process the delete request." & vbCr & vbLf
                        Dim resmsg As String = "<CanadaPostVoidResponse>" & vbCrLf
                        resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                        resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                        resmsg = resmsg & "</CanadaPostVoidResponse>"

                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(resmsg)
                        outputFile.close()
                        Return ""
                    End If
                Catch ex As Exception
                    ' Misc Exception
                    responseAsString += "ERROR: " + ex.Message
                    Dim resmsg As String = "<CanadaPostVoidResponse>" & vbCrLf
                    resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                    resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                    resmsg = resmsg & "</CanadaPostVoidResponse>"

                    Dim fso, outputFile
                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(resmsg)
                    outputFile.close()
                    Return ""
                End Try
            Next
            If BFlag = True Then
                responseAsString = "Shipment successfully deleted." & vbCr & vbLf
                Dim resmsg As String = "<CanadaPostVoidResponse>" & vbCrLf
                resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostVoidResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            End If


        Catch ex As Exception
            ' Misc Exception
            Dim resmsg As String = "<CanadaPostVoidResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
            resmsg = resmsg & "<Message>" & ex.Message.ToString & "</Message>" & vbCrLf
            resmsg = resmsg & "</CanadaPostVoidResponse>"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()

        End Try
        Return ""

    End Function

    Public Function GetManifest(ByVal xml As String, ByVal tar As String)
        Try
            MyXML.LoadXml(xml)
            Try
                System.IO.File.Delete(lookupfolder & "shipping\ecs\request\processed\" & tar)
            Catch ex As Exception

            End Try
            Dim File = New FileInfo(lookupfolder & "shipping\ecs\request\" & tar)

            File.MoveTo(lookupfolder & "shipping\ecs\request\processed\" & File.Name)
            Dim sfilepath As String = ""
            sfilepath = lookupfolder & "shipping\ecs\request\processed\" & File.Name

            Dim strGroupID As String = CanadaPostGetGroupID(xml, tar)
            Dim obj As New TransmitShipments.TransmitShipments
            Dim strResult As String = obj.ProcessManifest(sfilepath, strGroupID, strPdfEXE)

        Catch ex As Exception

        End Try

        Return ""
    End Function

    Public Sub printlabel(ByVal strpdfname As String, ByVal printername As String)
        Try
            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub
    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Dim starter As New ProcessStartInfo(executable, arguments)
        starter.CreateNoWindow = True
        starter.RedirectStandardOutput = True
        starter.UseShellExecute = False
        Dim process As New Process()
        process.StartInfo = starter
        process.Start()

        System.Threading.Thread.Sleep(5000)
        Try
            process.Kill()
        Catch ex As Exception

        End Try


    End Sub

    Function NodeValue(ByVal sNode As String, ByVal rc As Integer) As String
        Try
            Return MyXML.GetElementsByTagName(sNode)(rc).InnerText
        Catch ex As Exception
            Return ""
        End Try
    End Function

End Class
