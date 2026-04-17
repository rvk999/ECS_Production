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
Imports iTextSharp.text.pdf

Public Class WSCanadaPost123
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

        Dim finalfreight As Double = 0.0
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
                Dim method = "POST"
                Dim responseAsString = ""
                Dim shipment As New ShipmentType()

                shipment.deliveryspec = New DeliverySpecType()
                shipment.deliveryspec.sender = New SenderType()
                shipment.deliveryspec.sender.addressdetails = New AddressDetailsType()
                shipment.deliveryspec.destination = New DestinationType()
                shipment.deliveryspec.destination.addressdetails = New DestinationAddressDetailsType()
                shipment.deliveryspec.options = New OptionType(OptionCode_NodeList.Count - 1) {}
                'shipment.deliveryspec.options(0) = New OptionType()
                shipment.deliveryspec.parcelcharacteristics = New ParcelCharacteristicsType()
                shipment.deliveryspec.parcelcharacteristics.dimensions = New ParcelCharacteristicsTypeDimensions()


                shipment.deliveryspec.printpreferences = New PrintPreferencesType()
                shipment.deliveryspec.preferences = New PreferencesType()
                shipment.deliveryspec.settlementinfo = New SettlementInfoType()

                If (OptionCode_NodeList.Count > 0) Then
                    For op As Integer = 0 To OptionCode_NodeList.Count - 1
                        shipment.deliveryspec.options(op) = New OptionType()
                    Next
                End If


                ' Populate shipment object
                Dim _SAPGroupID As String = ""
                Try
                    _SAPGroupID = MyXML.GetElementsByTagName("GroupID")(0).InnerText
                Catch ex As Exception

                End Try


                If _SAPGroupID.Trim <> "" Then
                    shipment.groupid = _SAPGroupID
                Else


                    ' Populate shipment object
                    Dim _sgroupid As String = CanadaPostGetGroupID(sXML, tar)
                    If _sgroupid.Trim <> "" Then
                        shipment.groupid = _sgroupid
                    Else
                        shipment.groupid = "123456"
                    End If

                End If
                'shipment.groupid = "123456"
                shipment.requestedshippingpoint = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText.Trim
                Try
                    shipment.expectedmailingdate = DateTime.Parse(MyXML.GetElementsByTagName("ShipDate")(0).InnerText)
                Catch ex As Exception
                    Try
                        shipment.expectedmailingdate = MyXML.GetElementsByTagName("ShipDate")(0).InnerText
                    Catch ex1 As Exception

                    End Try

                End Try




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

                shipment.deliveryspec.destination.clientvoicenumber = MyXML.GetElementsByTagName("ShipToPhoneNumber")(0).InnerText.ToString()

                shipment.deliveryspec.options(0).optioncode = MyXML.GetElementsByTagName("OptionCode")(0).InnerText


                'If (OptionCode_NodeList.Count > 0) Then
                '    For op As Integer = 0 To OptionCode_NodeList.Count - 1
                '        shipment.deliveryspec.options(op).optioncode = MyXML.GetElementsByTagName("OptionCode")(op).InnerText
                '    Next
                'End If

                If (OptionCode_NodeList.Count > 0) Then
                    For op As Integer = 0 To OptionCode_NodeList.Count - 1
                        Try
                            If MyXML.GetElementsByTagName("OptionCode")(op).InnerText = "D2PO" Then
                                shipment.deliveryspec.options(op).optioncode = "D2PO"

                                If MyXML.GetElementsByTagName("PostOfficeID")(0).InnerText.Trim = "" Then
                                    Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                                    resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                                    resmsg = resmsg & "<Message>Please enter the PostOffice ID/Message>" & vbCrLf
                                    resmsg = resmsg & "</CanadaPostResponse>"

                                    Dim fso, outputFile
                                    fso = CreateObject("Scripting.FileSystemObject")
                                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    outputFile.Write(resmsg)
                                    outputFile.close()

                                    Return ""
                                End If

                                shipment.deliveryspec.options(op).optionqualifier2 = MyXML.GetElementsByTagName("PostOfficeID")(0).InnerText  'PostOfficeID = 0000062480   '0000062480    ‘’’’ This Line

                            End If
                        Catch ex As Exception

                        End Try

                        shipment.deliveryspec.options(op).optioncode = MyXML.GetElementsByTagName("OptionCode")(op).InnerText

                    Next
                End If


                Try
                    Dim p As New PrintPreferencesType
                    p.outputformat = PrintPreferencesTypeOutputformat.Item4x6
                    p.outputformatSpecified = True
                    shipment.deliveryspec.printpreferences = p
                Catch ex As Exception

                End Try
                Try
                    If MyXML.GetElementsByTagName("Height")(i).InnerText = "" And MyXML.GetElementsByTagName("Length")(i).InnerText = "" And MyXML.GetElementsByTagName("Width")(i).InnerText Then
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
                Try
                    'shipment.deliveryspec.notification.email = MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText
                    If MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText.Trim <> "" Then
                        shipment.deliveryspec.notification = New NotificationType()
                    End If
                Catch ex As Exception

                End Try

                'Try
                '    If MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText.Trim = "" Then
                '        Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                '        resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                '        resmsg = resmsg & "<Message>Ship To email id is required</Message>" & vbCrLf
                '        resmsg = resmsg & "</CanadaPostResponse>"

                '        Dim fso, outputFile
                '        fso = CreateObject("Scripting.FileSystemObject")
                '        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                '        outputFile.Write(resmsg)
                '        outputFile.close()

                '        Return ""
                '    End If
                'Catch ex As Exception
                'End Try
                Try
                    If MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText.Trim <> "" Then
                        shipment.deliveryspec.notification.email = MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText
                        shipment.deliveryspec.notification.ondelivery = True
                        shipment.deliveryspec.notification.onexception = False
                        shipment.deliveryspec.notification.onshipment = True
                    End If
                Catch ex As Exception

                End Try


                Try
                    If MyXML.GetElementsByTagName("LabelType")(0).InnerText = "85X11" Then
                        shipment.deliveryspec.printpreferences.outputformat = PrintPreferencesTypeOutputformat.Item85x11
                    Else
                        shipment.deliveryspec.printpreferences.outputformat = PrintPreferencesTypeOutputformat.Item4x6
                    End If
                Catch ex As Exception
                    shipment.deliveryspec.printpreferences.outputformat = PrintPreferencesTypeOutputformat.Item4x6
                End Try

                shipment.deliveryspec.preferences.showinsuredvalue = True
                shipment.deliveryspec.preferences.showpackinginstructions = True
                shipment.deliveryspec.preferences.showpostagerate = True
                shipment.deliveryspec.settlementinfo.contractid = MyXML.GetElementsByTagName("ContractID")(0).InnerText '"0040662521"
                Try
                    shipment.deliveryspec.settlementinfo.paidbycustomer = MyXML.GetElementsByTagName("PaidByCustomer")(0).InnerText
                Catch ex As Exception

                End Try

                shipment.deliveryspec.settlementinfo.intendedmethodofpayment = "Account" ' MyXML.GetElementsByTagName("PaymentMethod")(0).InnerText 'CreditCard "Account"
                shipment.deliveryspec.servicecode = MyXML.GetElementsByTagName("ServiceCode")(0).InnerText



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

                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\xml\cp1.xml", True)
                            sw.WriteLine(shipmentSb.ToString())
                        End Using
                    Catch ex As Exception

                    End Try
                    ' Write Post Data to Request
                    Dim encoding__1 As New UTF8Encoding()
                    Dim buffer As Byte() = encoding__1.GetBytes(shipmentSb.ToString())
                    request.ContentLength = buffer.Length
                    request.Headers.Add("Accept-Language", "en-CA")
                    request.Accept = "application/vnd.cpc.shipment-v2+xml"
                    request.ContentType = "application/vnd.cpc.shipment-v2+xml"

                    Try

                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try

                    Try
                        Dim proxyaddress As String = MyXML.GetElementsByTagName("ProxyUrl")(0).InnerText
                        Dim portno As Integer = MyXML.GetElementsByTagName("ProxyPortNumber")(0).InnerText

                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine(" proxy  : " & proxyaddress & "         " & portno)
                            objWriter.Close()
                        Catch ex1 As Exception
                        End Try
                        If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                            ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                            'pno = Val(portno)
                            Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                            pry.Credentials = CredentialCache.DefaultCredentials
                            pry.BypassProxyOnLocal = True

                            Try
                                If MyXML.GetElementsByTagName("NetworkID")(0).InnerText <> "" Then
                                    pry.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("NetworkID")(0).InnerText, MyXML.GetElementsByTagName("NetworkPassword")(0).InnerText)

                                    Try
                                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                                        objWriter.WriteLine("Assigned  network Credentials : " & MyXML.GetElementsByTagName("NetworkID")(0).InnerText & "            " & MyXML.GetElementsByTagName("NetworkPassword")(0).InnerText)
                                        objWriter.Close()
                                    Catch ex1 As Exception
                                    End Try
                                End If

                            Catch ex As Exception
                            End Try
                            WebRequest.DefaultWebProxy = pry
                            request.Proxy = pry
                        End If
                    Catch ex As Exception



                    End Try

                    Dim PostData As Stream = request.GetRequestStream()
                    PostData.Write(buffer, 0, buffer.Length)
                    PostData.Close()


                    ' Execute REST Request
                    Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                    responseAsString += ""

                    ' Deserialize response to shipmentInfo object
                    Dim serializer As New XmlSerializer(GetType(ShipmentInfoType))
                    Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                    Dim shipmentInfo As ShipmentInfoType = DirectCast(serializer.Deserialize(reader), ShipmentInfoType)
                    response.Close()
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
                        'strFreight = CanadaPostGetRates(sXML, tar, MyXML.GetElementsByTagName("Weight")(i).InnerText)
                        strFreight = CanadaPostGetRates(sXML, tar, MyXML.GetElementsByTagName("Weight")(i).InnerText, MyXML.GetElementsByTagName("Height")(i).InnerText, MyXML.GetElementsByTagName("Length")(i).InnerText, MyXML.GetElementsByTagName("Width")(i).InnerText)
                        If strFreight = "" Then
                            Return ""
                        Else
                            finalfreight = finalfreight + strFreight
                        End If
                    Catch ex As Exception
                    End Try
                    'Generate the Artifact Canadapost PDF label
                    Try
                        artifactsID = strLinks(4).Split("/")
                        CanadaPostGetLabels(sXML, tar, artifactsID(6).ToString(), i)
                        System.Threading.Thread.Sleep(200)
                    Catch ex As Exception

                    End Try

                Catch webEx As WebException

                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("Got Web Exception  :" & webEx.Message & vbCrLf & webEx.InnerException.ToString)
                        objWriter.Close()
                    Catch ex1 As Exception
                    End Try

                    Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)



                    If response IsNot Nothing Then

                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : " & Str(i))
                            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                            objWriter.Close()

                        Catch ex As Exception

                        End Try
                        ' Retrieve errors from messages object
                        Try

                            ' Deserialize xml response to messages object
                            Dim serializer As New XmlSerializer(GetType(messages))
                            Dim reader As TextReader = New StreamReader(response.GetResponseStream())
                            Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)

                            responseAsString = ""
                            If myMessages.message IsNot Nothing Then
                                For Each item As Object In myMessages.message
                                    responseAsString &= "<Message>"
                                    'responseAsString &= Convert.ToString(item.code)
                                    responseAsString &= Convert.ToString(item.description)
                                    responseAsString &= "</Message>" & vbCr & vbLf
                                Next
                            End If
                            Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                            resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                            'resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                            resmsg = resmsg & responseAsString & vbCrLf
                            resmsg = resmsg & "</CanadaPostResponse>"

                            Dim fso, outputFile
                            fso = CreateObject("Scripting.FileSystemObject")
                            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile.Write(resmsg)
                            outputFile.close()
                            Return ""
                        Catch ex As Exception
                            ' Misc Exception

                        End Try
                    Else
                        ' Invalid Request

                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine("Error Message  :" & responseAsString)
                            objWriter.Close()
                        Catch ex1 As Exception
                        End Try
                    End If
                    Try

                        Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                        resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                        resmsg = resmsg & "<Message>" & webEx.Message.ToString() & "</Message>" & vbCrLf
                        resmsg = resmsg & "</CanadaPostResponse>"

                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(resmsg)
                        outputFile.close()


                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine("Response  Message  created  :" & resmsg)
                            objWriter.Close()
                        Catch ex1 As Exception
                        End Try
                        Return ""
                    Catch ex As Exception

                    End Try
                Catch ex As Exception
                    ' Misc Exception

                    Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                    resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                    resmsg = resmsg & "<Message>" & ex.Message.ToString & "</Message>" & vbCrLf
                    resmsg = resmsg & "</CanadaPostResponse>"

                    Dim fso, outputFile
                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(resmsg)
                    outputFile.close()
                    Return ""

                End Try

            Next



            Try
                For rc As Integer = 0 To packcount - 1
                    printstr = labelpath & ShipTrack(rc) & ".pdf"
                    Dim sPrinterID As String = ""
                    Try
                        sPrinterID = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
                    Catch ex As Exception
                    End Try
                    printlabel(printstr, sPrinterID)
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
                Try
                    resmsg = resmsg & "<FreightCost>" & CDbl(finalfreight) & "</FreightCost>" & vbCrLf
                Catch ex As Exception
                    resmsg = resmsg & "<FreightCost>" & finalfreight & "</FreightCost>" & vbCrLf
                End Try

                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception

            End Try
        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("GOT EXCEPTION : " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
        End Try
        Return ""
    End Function
    Private Function InlineAssignHelper(Of T)(ByRef target As T, ByVal value As T) As T
        target = value
        Return value
    End Function





    Public Function CanadaPostGetLabels_New(ByVal sXML As String, ByVal tar As String, ByVal HUID As String, ByVal pack As Integer)


        Dim Data() As Byte = GetURLDataBin(sXML)

        Dim fileName As String = labelpath & ShipTrack(pack) & ".pdf"
        Dim fstream As Stream = New FileStream(labelpath & ShipTrack(pack) & ".pdf", FileMode.Create)
        Dim bw As New BinaryWriter(fstream)
        bw.Write(Data)
        bw.Close()
        fstream.Close()
        System.Threading.Thread.Sleep(1000)
        Dim printstr As String = labelpath & ShipTrack(pack) & ".pdf"


        System.Threading.Thread.Sleep(1000)

        Try
            printstr = fileName
            Dim sPrinterID As String = ""
            Try
                sPrinterID = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception
            End Try
            printlabel(printstr, sPrinterID)
        Catch ex As Exception

        End Try




        Return ""
    End Function

    Public Function CanadaPostReGetLabels(ByVal sXML As String, ByVal tar As String, ByVal HUID As String, ByVal pack As Integer)
        System.Threading.Thread.Sleep(100)
        Try
            Dim username = MyXML.GetElementsByTagName("Username")(0).InnerText
            Dim password = MyXML.GetElementsByTagName("Password")(0).InnerText

            Dim url = MyXML.GetElementsByTagName("LabelURL")(0).InnerText & Convert.ToString(username) & "/" & HUID & "/0" '21238/0"
            Dim method = "GET"
            Dim responseAsString As [String] = ""
            Try
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                request.Method = method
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
                responseAsString += "HTTP Response Status: " & CInt(response.StatusCode) & vbCr & vbLf & vbCr & vbLf
                Dim mediaStr = response.ContentType
                Dim fileName As [String] = labelpath & ShipTrack(pack) & ".pdf"


                Dim buffer As Byte() = New Byte(4096) {}
                Dim BytesRead As Integer
                Dim fs As FileStream = File.Create(fileName)
                While 0 < (InlineAssignHelper(BytesRead, response.GetResponseStream().Read(buffer, 0, buffer.Length)))
                    fs.Write(buffer, 0, BytesRead)
                End While
                Try
                    fs.Close()
                Catch ex As Exception
                End Try
                Try
                    fs.Dispose()
                Catch ex As Exception
                End Try

                System.Threading.Thread.Sleep(100)



                'CHECKING LABEL CREATED IN CORRECT FORMAT OR NOT
                Try
                    Dim FI As New FileInfo(fileName)
                    Dim fileSize As Long = FI.Length

                    If fileSize < 1 Then

                        Try
                            System.IO.File.Delete(fileName)
                        Catch ex As Exception

                        End Try

                        CanadaPostReGetLabels_2(sXML, tar, HUID, pack)
                        Return ""
                    End If

                Catch ex As Exception
                End Try


                Try
                    printstr = fileName
                    Dim sPrinterID As String = ""
                    Try
                        sPrinterID = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
                    Catch ex As Exception
                    End Try
                    ' printlabel(printstr, sPrinterID)
                Catch ex As Exception

                End Try

                ' System.Threading.Thread.Sleep(1000)


            Catch webEx As WebException
                MsgBox(webEx.Message)
                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                    objWriter.Close()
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
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message & vbCr & vbLf)
                objWriter.Close()
            End Try

        Catch ex As Exception
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
        Return ""
    End Function

    Public Function CanadaPostReGetLabels_2(ByVal sXML As String, ByVal tar As String, ByVal HUID As String, ByVal pack As Integer)
        System.Threading.Thread.Sleep(1000)
        Try
            Dim username = MyXML.GetElementsByTagName("Username")(0).InnerText
            Dim password = MyXML.GetElementsByTagName("Password")(0).InnerText

            Dim url = MyXML.GetElementsByTagName("LabelURL")(0).InnerText & Convert.ToString(username) & "/" & HUID & "/0" '21238/0"
            Dim method = "GET"
            Dim responseAsString As [String] = ""
            Try
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                request.Method = method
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
                responseAsString += "HTTP Response Status: " & CInt(response.StatusCode) & vbCr & vbLf & vbCr & vbLf
                Dim mediaStr = response.ContentType
                Dim fileName As [String] = labelpath & ShipTrack(pack) & ".pdf"


                Dim buffer As Byte() = New Byte(4096) {}
                Dim BytesRead As Integer
                Dim fs As FileStream = File.Create(fileName)
                While 0 < (InlineAssignHelper(BytesRead, response.GetResponseStream().Read(buffer, 0, buffer.Length)))
                    fs.Write(buffer, 0, BytesRead)
                End While
                Try
                    fs.Close()
                Catch ex As Exception
                End Try
                Try
                    fs.Dispose()
                Catch ex As Exception
                End Try

                System.Threading.Thread.Sleep(100)

                Try
                    printstr = fileName
                    Dim sPrinterID As String = ""
                    Try
                        sPrinterID = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
                    Catch ex As Exception
                    End Try
                    'printlabel(printstr, sPrinterID)
                Catch ex As Exception

                End Try




            Catch webEx As WebException
                MsgBox(webEx.Message)
                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                    objWriter.Close()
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
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message & vbCr & vbLf)
                objWriter.Close()
            End Try

        Catch ex As Exception
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
        Return ""
    End Function


    Public Function CanadaPostGetLabels(ByVal sXML As String, ByVal tar As String, ByVal HUID As String, ByVal pack As Integer)
        Try
            Dim username = MyXML.GetElementsByTagName("Username")(0).InnerText
            Dim password = MyXML.GetElementsByTagName("Password")(0).InnerText

            Dim url = MyXML.GetElementsByTagName("LabelURL")(0).InnerText & Convert.ToString(username) & "/" & HUID & "/0" '21238/0"
            Dim method = "GET"
            Dim responseAsString As [String] = ""
            Try
                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                request.Method = method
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
                responseAsString += "HTTP Response Status: " & CInt(response.StatusCode) & vbCr & vbLf & vbCr & vbLf
                Dim mediaStr = response.ContentType
                Dim fileName As [String] = labelpath & ShipTrack(pack) & ".pdf"


                Dim buffer As Byte() = New Byte(4096) {}

                'Dim buffer As Byte() = New Byte(response.ContentLength) {}
                Dim BytesRead As Integer
                Dim fs As FileStream = File.Create(fileName)

                'While 0 < (InlineAssignHelper(BytesRead, response.GetResponseStream().Read(buffer, 0, buffer.Length)))
                '    fs.Write(buffer, 0, BytesRead)
                'End While
                Do
                    BytesRead = response.GetResponseStream().Read(buffer, 0, buffer.Length)
                    If BytesRead > 0 Then
                        fs.Write(buffer, 0, BytesRead)
                    End If

                Loop While BytesRead > 0

                Try
                    fs.Close()
                Catch ex As Exception
                End Try
                Try
                    fs.Dispose()
                Catch ex As Exception
                End Try

                System.Threading.Thread.Sleep(300)
                'CHECKING LABEL CREATED IN CORRECT FORMAT OR NOT
                Try
                    Dim FI As New FileInfo(fileName)
                    Dim fileSize As Long = FI.Length

                    If fileSize < 1 Then

                        Try
                            System.IO.File.Delete(fileName)
                        Catch ex As Exception

                        End Try

                        CanadaPostReGetLabels(sXML, tar, HUID, pack)
                        Return ""
                    End If

                Catch ex As Exception
                End Try

                Try
                    printstr = fileName
                    Dim sPrinterID As String = ""
                    Try
                        sPrinterID = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
                    Catch ex As Exception
                    End Try
                    '  printlabel(printstr, sPrinterID)
                Catch ex As Exception

                End Try

                ' System.Threading.Thread.Sleep(1000)


            Catch webEx As WebException
                MsgBox(webEx.Message)
                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                    objWriter.Close()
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
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message & vbCr & vbLf)
                objWriter.Close()
            End Try

        Catch ex As Exception
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
        Return ""
    End Function
    Public Function GetURLDataBin(ByVal sXML) As Byte()

        Dim SourceStream As System.IO.Stream

        Dim TempStream As New MemoryStream


        Dim username = MyXML.GetElementsByTagName("Username")(0).InnerText
        Dim password = MyXML.GetElementsByTagName("Password")(0).InnerText
        Dim mailedBy = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
        Dim mobo = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText

        ' REST URI
        Dim url = MyXML.GetElementsByTagName("ShipURL")(0).InnerText & Convert.ToString(mailedBy) & "/" & Convert.ToString(mobo) & "/g"
        Try

            Dim Req As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
            Dim method = "GET"
            Req.Method = method
            Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(username) & ":" & Convert.ToString(password)))
            Req.Headers = New WebHeaderCollection()
            Req.Headers.Add("Authorization", auth)
            Req.Headers.Add("Accept-Language", "en-CA")
            Req.Accept = "application/pdf"

            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            Try
                Dim proxyaddress As String = MyXML.GetElementsByTagName("ProxyUrl")(0).InnerText
                Dim portno As Integer = MyXML.GetElementsByTagName("ProxyPortNumber")(0).InnerText
                If Not proxyaddress Is Nothing And proxyaddress <> "" Then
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
                    Req.Proxy = pry
                End If
            Catch ex As Exception
            End Try


            Dim Response As HttpWebResponse = DirectCast(Req.GetResponse(), HttpWebResponse)
            SourceStream = Response.GetResponseStream()
            Dim Buffer(4096) As Byte, BlockSize As Integer
            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0
            Return TempStream.ToArray()
        Catch ex As Exception
        Finally
        End Try
        Return TempStream.ToArray()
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
                Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)

                responseAsString += "HTTP Response Status: " & CInt(response.StatusCode) & vbCr & vbLf & vbCr & vbLf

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
                    Return "123456"
                End If
            Catch webEx As WebException
                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                    objWriter.Close()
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

            'Dim fso, outputFile
            'fso = CreateObject("Scripting.FileSystemObject")
            'outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            'outputFile.Write(resmsg)
            'outputFile.close()
            Return ""
        Catch ex As Exception
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
        Return ""
    End Function

    Public Function CanadaPostGetRates(ByVal sXML As String, ByVal tar As String, ByVal xweight As String, ByVal xH As String, ByVal xL As String, ByVal xW As String)
        Dim totalfreigth As Double = 0.0
        Dim dShipheight As Double = 0.0
        Dim dShiplength As Double = 0.0
        Dim dShipwidth As Double = 0.0
        Try
            Dim username = MyXML.GetElementsByTagName("Username")(0).InnerText
            Dim password = MyXML.GetElementsByTagName("Password")(0).InnerText
            Dim mailedBy = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText

            Dim url = MyXML.GetElementsByTagName("RateURL")(0).InnerText
            Dim method = "POST"
            Dim responseAsString As [String] = ""

            Dim mailingScenario As New mailingscenario()
            mailingScenario.parcelcharacteristics = New mailingscenarioParcelcharacteristics()
            mailingScenario.destination = New mailingscenarioDestination()
            Dim destDom As New mailingscenarioDestinationDomestic()
            mailingScenario.destination.Item = destDom

            mailingScenario.quotetype = mailingscenarioQuotetype.commercial
            mailingScenario.quotetypeSpecified = True
            mailingScenario.contractid = MyXML.GetElementsByTagName("ContractID")(0).InnerText

            Dim dShipWeight As Double = xweight

            Try
                dShipheight = xH
                dShiplength = xL
                dShipwidth = xW
            Catch ex As Exception

            End Try

            'Try
            '    For i As Integer = 0 To packcount - 1
            '        ShipmentWeight(i) = MyXML.GetElementsByTagName("Weight")(i).InnerText
            '        dShipWeight = dShipWeight + Double.Parse(MyXML.GetElementsByTagName("Weight")(i).InnerText)
            '    Next
            'Catch ex As Exception

            'End Try

            mailingScenario.customernumber = mailedBy
            mailingScenario.parcelcharacteristics.weight = dShipWeight 'MyXML.GetElementsByTagName("Weight")(0).InnerText
            Try
                If xH <> "" Then
                    mailingScenario.parcelcharacteristics.dimensions = New mailingscenarioParcelcharacteristicsDimensions()
                    mailingScenario.parcelcharacteristics.dimensions.height = dShipheight
                    mailingScenario.parcelcharacteristics.dimensions.length = dShiplength
                    mailingScenario.parcelcharacteristics.dimensions.width = dShipwidth
                End If


            Catch ex As Exception

            End Try

            mailingScenario.originpostalcode = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText.Replace(" ", "")
            destDom.postalcode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText.Trim.Replace(" ", "")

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

                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\xml\RateReq.xml", True)
                        sw.WriteLine(mailingScenarioSb.ToString())
                    End Using
                Catch ex As Exception

                End Try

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
                'Try
                '    Dim filedata As String = ""
                '    filedata = WriteRateResponseTest(priceQuotes)
                '    Dim outfile = New System.IO.StreamWriter(lookupfolder & "\shipping\xml\cpRateResponse.xml")
                '    outfile.Write(filedata)
                '    outfile.Close()
                'Catch ex As Exception

                'End Try
                ' Retrieve values from pricequotes object
                For Each priceQuote As Object In priceQuotes.pricequote
                    responseAsString += "Service Name: " & Convert.ToString(priceQuote.servicename) & vbCr & vbLf
                    responseAsString += "Price Name: $" & Convert.ToString(priceQuote.pricedetails.due) & vbCr & vbLf & vbCr & vbLf

                    totalfreigth = totalfreigth + priceQuote.pricedetails.due
                    '  Return Convert.ToString(priceQuote.pricedetails.due)
                Next
            Catch webEx As WebException
                Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                If response IsNot Nothing Then
                    responseAsString += ""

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
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
                Try
                    Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                    resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                    resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                    resmsg = resmsg & "</CanadaPostResponse>"

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(resmsg)
                    End Using
                    totalfreigth = ""

                    Return ""
                Catch ex As Exception

                End Try
            Catch ex As Exception
                responseAsString += "ERROR: " + ex.Message
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(resmsg)
                End Using
                totalfreigth = ""
                Return ""
            End Try

        Catch ex As Exception

        End Try







        Return totalfreigth
    End Function

    Public Function processWebmethod(ByVal sxml As String, ByVal tar As String)
        writelog("_______________________________________________________________")
        writelog("-------------CanadaPost processWebmethod--------------------------")

        Dim strConfig As String = ""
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
        Dim SOAPActionURL As String = ""
        Dim TotalFreight As String = ""

        Dim ContentType As String = "text/xml;charset=UTF-8"
        Try



            MyXML.LoadXml(sxml)

            Dim configXML As New XmlDocument

            Try
                strConfig = MyXML.GetElementsByTagName("PWC")(0).OuterXml
                configXML.LoadXml(MyXML.GetElementsByTagName("PWC")(0).OuterXml)
                MyXML.GetElementsByTagName("PWC")(0).InnerXml = ""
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
                Try
                    printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
                    networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
                Catch ex As Exception

                End Try

                sxml = MyXML.OuterXml
            Catch ex As Exception

            End Try
            sxml = sxml.Replace("xmlns='processRequest'", "")
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")



            Try
                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(networkid) & ":" & Convert.ToString(networkpassword)))

                Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)

                Dim encoding__1 As New UTF8Encoding()
                Dim buffer As Byte() = encoding__1.GetBytes(sxml)
                myRequest.ContentLength = buffer.Length
                myRequest.Headers.Add("Accept-Language", "en-CA")
                myRequest.Headers = New WebHeaderCollection()
                ' myRequest.Headers.Add("SOAPAction", "False")
                myRequest.Headers.Add("Authorization", auth)

                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = ContentType
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                'Create post stream
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()
                'Send request and get response



                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\" & tar & "Request.xml", True)
                        sw.WriteLine(sxml)
                    End Using
                Catch ex As Exception
                End Try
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



                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\" & tar & "Response.xml", True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception
                    End Try


                    Return Result
                Else
                    Return ""
                End If
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim fso, outputFile
                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(dkerror)
                    outputFile.close()
                    Return ""
                End Using
            Catch ex As Exception
                Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "<ErrorMessage>CanadaPost: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
                sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sErrorMsg)
                outputFile.close()
                Return ""
            End Try


        Catch ex As Exception
            writelog("_______________________________________________________________")
            writelog("--------CanadaPost processWebmethod--Error------" & ex.Message)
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
                Dim request As String = ""
                ' Your username, password and customer number are imported from the following file
                Dim username = MyXML.GetElementsByTagName("Username")(0).InnerText
                Dim password = MyXML.GetElementsByTagName("Password")(0).InnerText
                Dim mailedBy = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
                Dim mobo = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText

                Dim url = MyXML.GetElementsByTagName("VoidURL")(0).InnerText '& Convert.ToString(mailedBy) & "/" & Convert.ToString(mobo) & "/shipment/" & MyXML.GetElementsByTagName("ShipmentNumber")(rc).InnerText
                ' REST URL
                Dim method = "DELETE"
                ' HTTP Method

                request = request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:v8=""http://www.canadapost.ca/ws/soap/shipment/v8"">"
                request = request & "<soapenv:Header>"
                request = request & "<wsse:Security soapenv:mustUnderstand=""1"" xmlns:wsse=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd"" xmlns:wsu=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd"">" & vbCrLf
                request = request & "<wsse:UsernameToken wsu:Id=""UsernameToken-E13068BE8D459A5BB815565487769214"">" & vbCrLf
                request = request & "<wsse:Username>" & username & "</wsse:Username>" & vbCrLf
                request = request & "<wsse:Password Type=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText"">" & password & "</wsse:Password>"
                request = request & "</wsse:UsernameToken>" & vbCrLf
                request = request & "</wsse:Security>" & vbCrLf
                request = request & "</soapenv:Header>" & vbCrLf
                request = request & "<soapenv:Body>"
                request = request & "<v8:void-shipment-request>"
                request = request & "<mailed-by>" + MyXML.GetElementsByTagName("AccountNumber")(0).InnerText + "</mailed-by>"
                request = request & "<locale>EN</locale>"
                request = request & "<shipment-id>" + MyXML.GetElementsByTagName("ShipmentNumber")(rc).InnerText + "</shipment-id>"
                request = request & "</v8:void-shipment-request>"
                request = request & "</soapenv:Body>"
                request = request & "</soapenv:Envelope>"

                Try
                    Using sw As New System.IO.StreamWriter("C:\Shipping\xml\Request_CANADAPOST_VOID_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(request)
                    End Using
                Catch ex As Exception

                End Try
                Try

                    Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(MyXML.GetElementsByTagName("Username")(0).InnerText) & ":" & Convert.ToString(MyXML.GetElementsByTagName("Password")(0).InnerText)))

                    Dim myRequest As HttpWebRequest = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myRequest = CType(HttpWebRequest.Create(url), HttpWebRequest)

                    Dim encoding__1 As New UTF8Encoding()
                    Dim buffer As Byte() = encoding__1.GetBytes(request)
                    myRequest.ContentLength = buffer.Length
                    myRequest.Headers.Add("Accept-Language", "en-CA")
                    myRequest.Headers = New WebHeaderCollection()
                    myRequest.Headers.Add("SOAPAction", "http://www.canadapost.ca/ws/soap/shipment/v8/VoidShipment")
                    myRequest.Headers.Add("Authorization", auth)

                    myRequest.AllowAutoRedirect = False
                    myRequest.Method = "POST"
                    myRequest.ContentType = "text/xml;charset=UTF-8"
                    'Create post stream

                    Dim RequestStream As Stream = myRequest.GetRequestStream()
                    Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(request)
                    RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                    RequestStream.Close()

                    Dim myResponse As HttpWebResponse = Nothing
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Then
                        'Get the stream.
                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        'send the stream to a reader. 
                        Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                        'Read the result
                        Dim Result As String = readStream.ReadToEnd()
                        Dim MyXMLDocument As System.Xml.XmlDocument
                        MyXMLDocument = New System.Xml.XmlDocument
                        MyXMLDocument.LoadXml(Result)

                        Try
                            Using sw As New System.IO.StreamWriter("C:\Shipping\xml\Response_CANADAPOST_VOID_" & tar.Substring(0, tar.Length - 4) & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.WriteLine(Result)
                            End Using
                        Catch ex As Exception
                        End Try

                        Dim xe As XmlNodeList = MyXMLDocument.GetElementsByTagName("description")
                        If xe.Count > 0 Then
                            If xe(0).InnerText = "" Then
                                responseAsString = "<Status><StatusMessage>" & MyXML.GetElementsByTagName("ShipmentNumber")(rc).InnerText & "-" & "ERROR" & "</StatusMessage></Status>"
                            Else
                                responseAsString = "<Status><StatusMessage>" & MyXML.GetElementsByTagName("ShipmentNumber")(rc).InnerText & "-" & xe(0).InnerText & "</StatusMessage></Status>"
                            End If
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
                            Try
                                If rc = MyXML.GetElementsByTagName("ShipmentNumber").Count - 1 Then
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
                            End Try
                        End If

                    End If
                Catch webEx As WebException
                    Dim response As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)

                    If response IsNot Nothing Then
                        responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                        objWriter.Close()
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
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
        Return ""

    End Function

    Public Function CanadaPostVoidold(ByVal sXML As String, ByVal tar As String)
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
                    request.UseDefaultCredentials = True
                    request.Proxy.Credentials = System.Net.CredentialCache.DefaultCredentials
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
                        response.Close()
                        BFlag = True

                    Else
                        response.Close()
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
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                        objWriter.Close()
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
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message.ToString & vbCr & vbLf)
            objWriter.Close()
        End Try
        Return ""

    End Function
    Public Function Manifest_Canadapost(ByVal sxml As String, ByVal tar As String) As String
        Dim labelurl() As String = Nothing
        Dim ManifestID As String = ""
        Dim response1 As String = ""
        Try
            Dim URL As String = ""

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Dim GroupID As String = ""
            Dim EODPath As String = labelpath + "CanadapostEODBackup\"
            Try
                If System.IO.Directory.Exists(EODPath) Then
                Else
                    Directory.CreateDirectory(EODPath)
                End If
            Catch ex As Exception

            End Try
            Try
                Try
                    GroupID = myxml.GetElementsByTagName("GroupID")(0).InnerText.ToString()

                Catch ex As Exception

                End Try
                If GroupID = "" Then
                    Try
                        Dim strresponse As String = GetGroupID(sxml, tar, "")
                        Dim MyXMLGI As System.Xml.XmlDocument
                        MyXMLGI = New System.Xml.XmlDocument
                        MyXMLGI.LoadXml(strresponse)
                        Dim xe As XmlNodeList = MyXMLGI.GetElementsByTagName("description")
                        If xe.Count > 0 Then
                            If xe(0).InnerText = "" Then
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    response1 = "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"
                                    sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))

                                End Using
                                Return ""
                            Else
                                'Return "<Response><Status>Error</Status><StatusMessage>" & xe(0).InnerText & "</StatusMessage></Response>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    response1 = "<Response><Status>Error</Status><StatusMessage>" & xe(0).InnerText & "</StatusMessage></Response>"
                                    sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                                End Using
                                Return ""
                            End If
                        Else
                            Dim ManifestNodeList As XmlNodeList = Nothing
                            ManifestNodeList = MyXMLGI.SelectNodes("//groups")
                            Try
                                GroupID = MyXMLGI.GetElementsByTagName("group-id")(0).InnerText
                            Catch ex As Exception

                            End Try
                        End If
                    Catch ex As Exception

                    End Try

                End If
                If GroupID = "" Then
                    GroupID = "123456"
                End If
            Catch ex As Exception

            End Try
            Try
                If myxml.GetElementsByTagName("URLMODE")(0).InnerText.ToString().Contains("PROD") Then
                    URL = "https://soa-gw.canadapost.ca/rs/soap/manifest/v8"
                Else
                    URL = "https://ct.soa-gw.canadapost.ca/rs/soap/manifest/v8"
                End If
            Catch ex As Exception
                URL = "https://ct.soa-gw.canadapost.ca/rs/soap/manifest/v8"
            End Try
            Dim strRequest As String = ""

            strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:v8=""http://www.canadapost.ca/ws/soap/manifest/v8"">" & vbCrLf
            'strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
            strRequest = strRequest & "<soapenv:Header>" & vbCrLf
            strRequest = strRequest & "<wsse:Security xmlns:wsse=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd"" xmlns:wsu = ""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd"">" & vbCrLf
            strRequest = strRequest & "<wsse:UsernameToken>" & vbCrLf
            strRequest = strRequest & "<wsse:Username>" & myxml.GetElementsByTagName("Username")(0).InnerText & "</wsse:Username>" & vbCrLf
            strRequest = strRequest & "<wsse:Password Type=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText"">" & myxml.GetElementsByTagName("Password")(0).InnerText & "</wsse:Password>"
            strRequest = strRequest & "</wsse:UsernameToken>" & vbCrLf
            strRequest = strRequest & "</wsse:Security>" & vbCrLf
            strRequest = strRequest & "</soapenv:Header>" & vbCrLf

            strRequest = strRequest & "<soapenv:Body>" & vbCrLf
            strRequest = strRequest & "<v8:transmit-shipments-request>" & vbCrLf
            strRequest = strRequest & "<!--You may enter the following 5 items in any order-->" & vbCrLf
            strRequest = strRequest & "<mailed-by>" + myxml.GetElementsByTagName("AccountNumber")(0).InnerText + "</mailed-by>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<mobo></mobo>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            strRequest = strRequest & "<locale>EN</locale>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<platform-id></platform-id>" & vbCrLf
            strRequest = strRequest & "<transmit-set>" & vbCrLf
            strRequest = strRequest & "<!--You may enter the following 10 items in any order-->" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<customer-request-id></customer-request-id>" & vbCrLf
            strRequest = strRequest & "<group-ids>" & vbCrLf
            strRequest = strRequest & "<!--1 or more repetitions:-->" & vbCrLf
            strRequest = strRequest & "<group-id>" + GroupID + "</group-id>" & vbCrLf
            strRequest = strRequest & "</group-ids>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<cpc-pickup-indicator>true</cpc-pickup-indicator>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            strRequest = strRequest & "<requested-shipping-point>" + myxml.GetElementsByTagName("ShipFromZipCode")(0).InnerText.Replace(" ", "") + "</requested-shipping-point>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<shipping-point-id></shipping-point-id>" & vbCrLf
            strRequest = strRequest & "<detailed-manifests>true</detailed-manifests>" & vbCrLf
            strRequest = strRequest & "<method-of-payment>Account</method-of-payment>" & vbCrLf
            strRequest = strRequest & "<manifest-address>" & vbCrLf
            strRequest = strRequest & "<!--You may enter the following 4 items in any order-->" & vbCrLf
            strRequest = strRequest & "<manifest-company>" + myxml.GetElementsByTagName("ShipFromCompany")(0).InnerText + "</manifest-company>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<manifest-name></manifest-name>" & vbCrLf
            strRequest = strRequest & "<phone-number>" + myxml.GetElementsByTagName("ShipFromPhone")(0).InnerText + "</phone-number>" & vbCrLf
            strRequest = strRequest & "<address-details>" & vbCrLf
            strRequest = strRequest & "<!--You may enter the following 6 items in any order-->" & vbCrLf
            strRequest = strRequest & "<address-line-1>" + myxml.GetElementsByTagName("ShipFromAddressline1")(0).InnerText + "</address-line-1>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            strRequest = strRequest & "<address-line-2></address-line-2>" & vbCrLf
            strRequest = strRequest & "<city>" + myxml.GetElementsByTagName("ShipFromCity")(0).InnerText + "</city>" & vbCrLf
            strRequest = strRequest & "<prov-state>" + myxml.GetElementsByTagName("ShipFromState")(0).InnerText + "</prov-state>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            strRequest = strRequest & "<country-code>" + myxml.GetElementsByTagName("ShipFromCountry")(0).InnerText + "</country-code>" & vbCrLf
            strRequest = strRequest & "<postal-zip-code>" + myxml.GetElementsByTagName("ShipFromZipCode")(0).InnerText.Replace(" ", "") + "</postal-zip-code>" & vbCrLf
            strRequest = strRequest & "</address-details>" & vbCrLf
            strRequest = strRequest & "</manifest-address>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<customer-reference></customer-reference>" & vbCrLf
            strRequest = strRequest & "<!--Optional:-->" & vbCrLf
            'strRequest = strRequest & "<excluded-shipments>" & vbCrLf
            'strRequest = strRequest & "<!--1 or more repetitions:-->" & vbCrLf
            'strRequest = strRequest & "<shipment-id></shipment-id>" & vbCrLf
            'strRequest = strRequest & "</excluded-shipments>" & vbCrLf
            strRequest = strRequest & "</transmit-set>" & vbCrLf
            strRequest = strRequest & "</v8:transmit-shipments-request>" & vbCrLf
            strRequest = strRequest & "</soapenv:Body>" & vbCrLf
            strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf

            Try
                Using sw As New System.IO.StreamWriter(EODPath & "Request_Manifest_Cantrnasit_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw.WriteLine(strRequest)
                End Using
            Catch ex As Exception
            End Try

            Try

                Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(myxml.GetElementsByTagName("Username")(0).InnerText) & ":" & Convert.ToString(myxml.GetElementsByTagName("Password")(0).InnerText)))

                Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)

                Dim encoding__1 As New UTF8Encoding()
                Dim buffer As Byte() = encoding__1.GetBytes(strRequest)
                myRequest.ContentLength = buffer.Length
                myRequest.Headers.Add("Accept-Language", "en-CA")
                Try
                    Dim proxyaddress As String = myxml.GetElementsByTagName("ProxyUrl")(0).InnerText
                    Dim portno As Integer = myxml.GetElementsByTagName("ProxyPortNumber")(0).InnerText
                    If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                        ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                        'pno = Val(portno)
                        Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                        pry.Credentials = CredentialCache.DefaultCredentials
                        pry.BypassProxyOnLocal = True

                        Try
                            If myxml.GetElementsByTagName("NetworkID")(0).InnerText <> "" Then
                                pry.Credentials = New NetworkCredential(myxml.GetElementsByTagName("NetworkID")(0).InnerText, myxml.GetElementsByTagName("NetworkPassword")(0).InnerText)
                            End If

                        Catch ex As Exception
                        End Try
                        WebRequest.DefaultWebProxy = pry
                        myRequest.Proxy = pry
                    End If
                Catch ex As Exception
                End Try
                myRequest.Headers = New WebHeaderCollection()
                myRequest.Headers.Add("SOAPAction", "http://www.canadapost.ca/ws/soap/manifest/v8/TransmitShipments")
                myRequest.Headers.Add("Authorization", auth)

                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.ContentType = "text/xml;charset=UTF-8"
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                'Create post stream
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(strRequest)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()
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

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)
                    'MyXMLDocument.Load(labelpath + "Canreq.xml")
                    Try
                        Using sw As New System.IO.StreamWriter(EODPath & "Response_Manifest_Cantrnasit_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(Result)
                        End Using
                    Catch ex As Exception
                    End Try

                    Dim xe As XmlNodeList = MyXMLDocument.GetElementsByTagName("description")

                    If xe.Count > 0 Then
                        If xe(0).InnerText = "" Then
                            'Return "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                response1 = "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"

                                sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                            End Using
                            Return ""
                        Else
                            'Return "<Response><Status>Error</Status><StatusMessage>" & xe(0).InnerText & "</StatusMessage></Response>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                response1 = "<Response><Status>Error</Status><StatusMessage>" & xe(0).InnerText & "</StatusMessage></Response>"
                                sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                            End Using
                            Return ""
                        End If

                    Else
                        Dim ManifestNodeList As XmlNodeList = Nothing
                        ManifestNodeList = MyXMLDocument.SelectNodes("//manifest-id")
                        Try
                            ReDim Preserve labelurl(ManifestNodeList.Count - 1)
                        Catch ex As Exception

                        End Try
                        Try
                            ManifestID = MyXMLDocument.GetElementsByTagName("manifest-id")(0).InnerText
                        Catch ex As Exception

                        End Try
                        Try
                            If File.Exists(lookupfolder & "shipping\ecs\response\" & tar) Then
                                File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                            End If
                        Catch ex As Exception

                        End Try
                        For i As Integer = 0 To ManifestNodeList.Count - 1
                            Try
                                Dim GetArtifactIDVal As String = ""
                                Dim MyXMLDocumentArti As System.Xml.XmlDocument
                                MyXMLDocumentArti = New System.Xml.XmlDocument
                                System.Threading.Thread.Sleep(6000)
                                GetArtifactIDVal = GetArtifactID(sxml, tar, MyXMLDocument.GetElementsByTagName("manifest-id")(i).InnerText)
                                MyXMLDocumentArti.LoadXml(GetArtifactIDVal)

                                Dim xeArti As XmlNodeList = MyXMLDocumentArti.GetElementsByTagName("description")
                                If xeArti.Count > 0 Then
                                    If xeArti(0).InnerText = "" Then
                                        'Return "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            response1 = "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"
                                            sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                                        End Using
                                        Return ""
                                    Else
                                        If MyXMLDocumentArti.InnerText.Contains("9153") Then
                                            MyXMLDocumentArti = New System.Xml.XmlDocument
                                            GetArtifactIDVal = GetArtifactID(sxml, tar, MyXMLDocument.GetElementsByTagName("manifest-id")(i).InnerText)
                                            MyXMLDocumentArti.LoadXml(GetArtifactIDVal)
                                            Dim xeArti1 As XmlNodeList = MyXMLDocumentArti.GetElementsByTagName("description")
                                            If xeArti1.Count > 0 Then
                                                If xeArti1(0).InnerText = "" Then
                                                    'Return "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"
                                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                                        response1 = "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"
                                                        sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                                                    End Using
                                                    Return ""
                                                Else

                                                    'Return "<Response><Status>Error</Status><StatusMessage>" & xeArti1(0).InnerText & "</StatusMessage></Response>"
                                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                                        response1 = "<Response><Status>Error</Status><StatusMessage>" & xeArti1(0).InnerText & "</StatusMessage></Response>"
                                                        sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                                                    End Using
                                                    Return ""
                                                End If
                                            Else
                                            End If
                                        Else
                                            'Return "<Response><Status>Error</Status><StatusMessage>" & xeArti(0).InnerText & "</StatusMessage></Response>"
                                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                                response1 = "<Response><Status>Error</Status><StatusMessage>" & xeArti(0).InnerText & "</StatusMessage></Response>"
                                                sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                                            End Using
                                            Return ""
                                        End If

                                    End If

                                Else
                                End If
                                Try
                                    Dim ArtifactID As String = ""
                                    ArtifactID = MyXMLDocumentArti.GetElementsByTagName("artifact-id")(0).InnerText
                                    Try
                                        If myxml.GetElementsByTagName("URLMODE")(0).InnerText.ToString().Contains("PROD") Then
                                            URL = "https://soa-gw.canadapost.ca/rs/soap/artifact"
                                        Else
                                            URL = "https://ct.soa-gw.canadapost.ca/rs/soap/artifact"
                                        End If
                                    Catch ex As Exception
                                        URL = "https://ct.soa-gw.canadapost.ca/rs/soap/artifact"
                                    End Try
                                    Try
                                        auth = Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(myxml.GetElementsByTagName("Username")(0).InnerText) & ":" & Convert.ToString(myxml.GetElementsByTagName("Password")(0).InnerText)))
                                        System.Threading.Thread.Sleep(7000)
                                        strRequest = "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:art=""http://www.canadapost.ca/ws/soap/artifact"">" & vbCrLf
                                        strRequest = strRequest & "<soapenv:Header>" & vbCrLf
                                        strRequest = strRequest & "<wsse:Security soapenv:mustUnderstand=""1"" xmlns:wsse=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd"" xmlns:wsu=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd""><wsse:UsernameToken wsu:Id=""UsernameToken-2246DC470F5474EE1C15061489528951""><wsse:Username>" + myxml.GetElementsByTagName("Username")(0).InnerText + "</wsse:Username><wsse:Password Type=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText"">" + myxml.GetElementsByTagName("Password")(0).InnerText + "</wsse:Password><wsse:Nonce EncodingType=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-soap-message-security-1.0#Base64Binary"">" + auth + "</wsse:Nonce><wsu:Created>" + System.DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss.ff") + ".xml" + "</wsu:Created></wsse:UsernameToken></wsse:Security>" & vbCrLf
                                        strRequest = strRequest & "</soapenv:Header>" & vbCrLf
                                        strRequest = strRequest & "<soapenv:Body>" & vbCrLf
                                        strRequest = strRequest & "<art:get-artifact-request>" & vbCrLf
                                        strRequest = strRequest & "<!--You may enter the following 4 items in any order-->" & vbCrLf
                                        strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                                        strRequest = strRequest & "<locale>EN</locale>" & vbCrLf
                                        strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                                        'strRequest = strRequest & "<platform-id></platform-id>" & vbCrLf
                                        strRequest = strRequest & "<artifact-id>" + ArtifactID + "</artifact-id>" & vbCrLf
                                        strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                                        'strRequest = strRequest & "<page-index></page-index>" & vbCrLf
                                        strRequest = strRequest & "</art:get-artifact-request>" & vbCrLf
                                        strRequest = strRequest & "</soapenv:Body>" & vbCrLf
                                        strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf
                                        Try
                                            Using sw As New System.IO.StreamWriter(EODPath & "Request_Manifest_CanArtifact_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                                sw.WriteLine(strRequest)
                                            End Using
                                        Catch ex As Exception
                                        End Try
                                        Try

                                            Dim myRequestReport As HttpWebRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)

                                            Dim encoding_Report As New UTF8Encoding()
                                            Dim bufferReport As Byte() = encoding_Report.GetBytes(strRequest)
                                            myRequestReport.ContentLength = bufferReport.Length
                                            myRequestReport.Headers.Add("Accept-Language", "en-CA")
                                            Try
                                                Dim proxyaddress As String = myxml.GetElementsByTagName("ProxyUrl")(0).InnerText
                                                Dim portno As Integer = myxml.GetElementsByTagName("ProxyPortNumber")(0).InnerText
                                                If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                                                    ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                                                    'pno = Val(portno)
                                                    Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                                                    pry.Credentials = CredentialCache.DefaultCredentials
                                                    pry.BypassProxyOnLocal = True

                                                    Try
                                                        If myxml.GetElementsByTagName("NetworkID")(0).InnerText <> "" Then
                                                            pry.Credentials = New NetworkCredential(myxml.GetElementsByTagName("NetworkID")(0).InnerText, myxml.GetElementsByTagName("NetworkPassword")(0).InnerText)
                                                        End If

                                                    Catch ex As Exception
                                                    End Try
                                                    WebRequest.DefaultWebProxy = pry
                                                    myRequestReport.Proxy = pry
                                                End If
                                            Catch ex As Exception
                                            End Try
                                            myRequestReport.Headers = New WebHeaderCollection()
                                            myRequestReport.Headers.Add("SOAPAction", "http://www.canadapost.ca/ws/soap/artifact/GetArtifact")
                                            'myRequestReport.Headers.Add("Authorization", auth)
                                            'myRequestReport.PreAuthenticate = True

                                            myRequestReport.AllowAutoRedirect = False
                                            myRequestReport.KeepAlive = True
                                            myRequestReport.Method = "POST"
                                            myRequestReport.ContentType = "text/xml;charset=UTF-8"
                                            Try

                                                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                                            Catch ex As Exception

                                            End Try
                                            'Create post stream
                                            Dim RequestStreamReport As Stream = myRequestReport.GetRequestStream()
                                            Dim SomeBytesReport() As Byte = Encoding.UTF8.GetBytes(strRequest)
                                            RequestStreamReport.Write(SomeBytesReport, 0, SomeBytesReport.Length)
                                            RequestStreamReport.Close()
                                            Try
                                                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                                            Catch ex As Exception
                                            End Try
                                            Dim myResponseReport As HttpWebResponse = CType(myRequestReport.GetResponse(), HttpWebResponse)
                                            If myResponseReport.StatusCode = HttpStatusCode.OK Then
                                                Dim ReceiveStreamReport As Stream = myResponseReport.GetResponseStream()
                                                Dim encodeReport As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                                                'send the stream to a reader. 
                                                Dim readStreamReport As StreamReader = New StreamReader(ReceiveStreamReport, encodeReport)
                                                'Read the result
                                                Dim ResultReport As String = readStreamReport.ReadToEnd()
                                                Dim MyXMLDocumentReport As System.Xml.XmlDocument
                                                MyXMLDocumentReport = New System.Xml.XmlDocument
                                                MyXMLDocumentReport.LoadXml(ResultReport)
                                                Try
                                                    Using sw As New System.IO.StreamWriter(EODPath & "Response_Manifest_CanArtifact_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                                        sw.WriteLine(ResultReport)
                                                    End Using
                                                Catch ex As Exception
                                                End Try
                                                Dim xeReport As XmlNodeList = MyXMLDocumentReport.GetElementsByTagName("description")
                                                If xeReport.Count > 0 Then
                                                    If xeReport(0).InnerText = "" Then
                                                        'Return "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"
                                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                                            response1 = "<Response><Status>Error</Status><StatusMessage>ERROR</StatusMessage></Response>"
                                                            sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                                                        End Using
                                                        Return ""
                                                    Else
                                                        'Return "<Response><Status>Error</Status><StatusMessage>" & xe(0).InnerText & "</StatusMessage></Response>"
                                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                                            response1 = "<Response><Status>Error</Status><StatusMessage>" & xe(0).InnerText & "</StatusMessage></Response>"
                                                            sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                                                        End Using
                                                        Return ""
                                                    End If

                                                Else
                                                    Dim fileName As String = ""
                                                    Try
                                                        If ManifestNodeList.Count = 1 Then
                                                            labelurl(i) = labelpath & MyXMLDocument.GetElementsByTagName("manifest-id")(0).InnerText + ".pdf"
                                                            fileName = labelpath & MyXMLDocument.GetElementsByTagName("manifest-id")(0).InnerText + ".pdf"

                                                        Else
                                                            labelurl(i) = labelpath & MyXMLDocument.GetElementsByTagName("manifest-id")(i).InnerText + "_" + i.ToString() + ".pdf"
                                                            fileName = labelpath & MyXMLDocument.GetElementsByTagName("manifest-id")(i).InnerText + "_" + i.ToString() + ".pdf"

                                                        End If
                                                        'labelurl(i) = htmlpath & myxml.GetElementsByTagName("ManifestID")(0).InnerText + "_" + i.ToString() + ".pdf"
                                                        'Dim fileName As String = labelpath & myxml.GetElementsByTagName("ManifestID")(0).InnerText + "_" + i.ToString() + ".pdf"
                                                        Dim decodedImage As Byte() = Convert.FromBase64String(MyXMLDocumentReport.GetElementsByTagName("image")(0).InnerText)
                                                        Dim fileStream As FileStream = File.Create(fileName)
                                                        fileStream.Write(decodedImage, 0, decodedImage.Length)
                                                        fileStream.Close()
                                                    Catch ex As Exception

                                                    End Try
                                                End If
                                            End If
                                        Catch webExcp As System.Net.WebException
                                            Dim response As HttpWebResponse = webExcp.Response
                                            Using dkStream As New StreamReader(response.GetResponseStream())
                                                Dim dkerror As String = dkStream.ReadToEnd()
                                                Try
                                                    Using sw As New System.IO.StreamWriter(EODPath & "Response_Manifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                                        sw.WriteLine(dkerror)
                                                    End Using
                                                Catch ex As Exception
                                                End Try
                                                'Return "<Response><Status>Error</Status><StatusMessage>" & dkerror & "</StatusMessage></Response>"
                                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                                    response1 = "<Response><Status>Error</Status><StatusMessage>" & dkerror & "</StatusMessage></Response>"
                                                    sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                                                End Using
                                                Return ""
                                            End Using


                                        Catch ex As Exception
                                            'Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                                response1 = "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                                                sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                                            End Using
                                            Return ""
                                        End Try

                                    Catch ex As Exception
                                        'Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            response1 = "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                                            sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                                        End Using
                                        Return ""
                                    End Try
                                Catch ex As Exception
                                    'Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        response1 = "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                                        sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                                    End Using
                                    Return ""
                                End Try

                            Catch ex As Exception

                            End Try
                        Next
                        Try

                        Catch ex As Exception
                            'Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                response1 = "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                                sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                            End Using
                            Return ""
                        End Try

                    End If
                    Try
                        Dim labelurldata As String = ""
                        If labelurl Is Nothing Then
                        Else

                            Try
                                If labelurl.Length > 1 Then
                                    Dim r As Boolean = MergePdfFiles(labelurl, labelpath & ManifestID + ".pdf")
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                '**********************************No printing logic*************
                                Dim NoManifestPrintFlag As String = ""
                                Dim printername As String = ""
                                Try
                                    NoManifestPrintFlag = myxml.GetElementsByTagName("NoManifestPrintFlag")(0).InnerText
                                Catch ex As Exception
                                End Try
                                Try
                                    If NoManifestPrintFlag.Trim().ToUpper() = "TRUE" Then
                                    Else
                                        printername = globalLaserPrinter
                                        For Each im As String In labelurl
                                            RunExecutable(strPdfEXE, "/t """ & im & """ """ & printername & """")
                                        Next
                                    End If
                                Catch ex As Exception
                                End Try

                            Catch ex As Exception

                            End Try
                            Try
                                labelurldata = "<DOCUMENT>" + Environment.NewLine
                                labelurldata = labelurldata & "<Status>SUCCESS</Status>" + Environment.NewLine
                                labelurldata = labelurldata & "<Message>Manifest Generated Successfully</Message>" + Environment.NewLine
                                labelurldata = labelurldata & "<ManifestNumber>" + ManifestID + "</ManifestNumber>" + Environment.NewLine
                                labelurldata = labelurldata & "</DOCUMENT>" + Environment.NewLine
                            Catch ex As Exception

                            End Try
                        End If
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(labelurldata)
                        End Using
                        Return ""
                    Catch ex As Exception
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            response1 = "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                            sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                        End Using
                        Return ""

                    End Try

                End If

            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(EODPath & "Response_Manifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try
                    'Return "<Response><Status>Error</Status><StatusMessage>" & dkerror & "</StatusMessage></Response>"
                    Try
                        If File.Exists(lookupfolder & "shipping\ecs\response\" & tar) Then
                            File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                        End If
                    Catch ex As Exception

                    End Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        dkerror = dkerror.Replace("<?xml version=""1.0"" encoding=""UTF-8""?>", "")
                        response1 = "<Response><Status>Error</Status><StatusMessage>" & dkerror & "</StatusMessage></Response>"
                        sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                    End Using
                    Return ""
                End Using


            Catch ex As Exception
                'Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    response1 = "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                    sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
                End Using
                Return ""
            End Try

        Catch ex As Exception
            'Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                response1 = "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                sw.Write(response1.Replace("><", ">" & vbCrLf & "<"))
            End Using
            Return ""
        End Try
        Return ""
    End Function
    Public Shared Function MergePdfFiles(ByVal pdfFiles() As String, ByVal outputPath As String) As Boolean
        Dim result As Boolean = False
        Dim pdfCount As Integer = 0     'total input pdf file count
        Dim f As Integer = 0    'pointer to current input pdf file
        Dim fileName As String
        Dim reader As iTextSharp.text.pdf.PdfReader = Nothing
        Dim pageCount As Integer = 0
        Dim pdfDoc As iTextSharp.text.Document = Nothing    'the output pdf document
        Dim writer As PdfWriter = Nothing
        Dim cb As PdfContentByte = Nothing

        Dim page As PdfImportedPage = Nothing
        Dim rotation As Integer = 0

        Try
            pdfCount = pdfFiles.Length
            If pdfCount > 1 Then
                'Open the 1st item in the array PDFFiles
                fileName = pdfFiles(f)
                reader = New iTextSharp.text.pdf.PdfReader(fileName)
                'Get page count
                pageCount = reader.NumberOfPages

                pdfDoc = New iTextSharp.text.Document(reader.GetPageSizeWithRotation(1), 18, 18, 18, 18)

                writer = PdfWriter.GetInstance(pdfDoc, New IO.FileStream(outputPath, FileMode.OpenOrCreate))


                With pdfDoc
                    .Open()
                End With
                'Instantiate a PdfContentByte object
                cb = writer.DirectContent
                'Now loop thru the input pdfs
                While f < pdfCount
                    'Declare a page counter variable
                    Dim i As Integer = 0
                    'Loop thru the current input pdf's pages starting at page 1
                    While i < pageCount
                        i += 1
                        'Get the input page size
                        pdfDoc.SetPageSize(reader.GetPageSizeWithRotation(i))
                        'Create a new page on the output document
                        pdfDoc.NewPage()
                        'If it is the 1st page, we add bookmarks to the page
                        'Now we get the imported page
                        page = writer.GetImportedPage(reader, i)
                        'Read the imported page's rotation
                        rotation = reader.GetPageRotation(i)
                        'Then add the imported page to the PdfContentByte object as a template based on the page's rotation
                        If rotation = 90 Then
                            cb.AddTemplate(page, 0, -1.0F, 1.0F, 0, 0, reader.GetPageSizeWithRotation(i).Height)
                        ElseIf rotation = 270 Then
                            cb.AddTemplate(page, 0, 1.0F, -1.0F, 0, reader.GetPageSizeWithRotation(i).Width + 60, -30)
                        Else
                            cb.AddTemplate(page, 1.0F, 0, 0, 1.0F, 0, 0)
                        End If
                    End While
                    'Increment f and read the next input pdf file
                    f += 1
                    If f < pdfCount Then
                        fileName = pdfFiles(f)
                        reader = New iTextSharp.text.pdf.PdfReader(fileName)
                        pageCount = reader.NumberOfPages
                    End If
                End While
                'When all done, we close the document so that the pdfwriter object can write it to the output file
                pdfDoc.Close()
                result = True
            End If
        Catch ex As Exception
            Return False
        End Try
        Return result
    End Function
    Public Function GetGroupID(ByVal sxml As String, ByVal tar As String, ByVal ManifestID As String)
        Try
            Dim URL As String = ""
            Dim strRequest As String = ""
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Dim EODPath As String = labelpath + "CanadapostEODBackup\"
            Try
                If System.IO.Directory.Exists(EODPath) Then
                Else
                    Directory.CreateDirectory(EODPath)
                End If
            Catch ex As Exception

            End Try
            Try
                If myxml.GetElementsByTagName("URLMODE")(0).InnerText.ToString().Contains("PROD") Then
                    URL = "https://soa-gw.canadapost.ca/rs/soap/shipment/v8"
                Else
                    URL = "https://ct.soa-gw.canadapost.ca/rs/soap/shipment/v8"
                End If
            Catch ex As Exception
                URL = "https://ct.soa-gw.canadapost.ca/rs/soap/shipment/v8"
            End Try
            Try
                strRequest = "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:v8=""http://www.canadapost.ca/ws/soap/shipment/v8"">" & vbCrLf
                strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
                'strRequest = strRequest & "<soapenv:Header>" & vbCrLf
                'strRequest = strRequest & "<wsse:Security xmlns:wsse=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd"" xmlns:wsu = ""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd"">" & vbCrLf
                'strRequest = strRequest & "<wsse:UsernameToken>" & vbCrLf
                'strRequest = strRequest & "<wsse:Username>" & myxml.GetElementsByTagName("Username")(0).InnerText & "</wsse:Username>" & vbCrLf
                'strRequest = strRequest & "<wsse:Password Type=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText"">" & myxml.GetElementsByTagName("Password")(0).InnerText & "</wsse:Password>"
                'strRequest = strRequest & "</wsse:UsernameToken>" & vbCrLf
                'strRequest = strRequest & "</wsse:Security>" & vbCrLf
                'strRequest = strRequest & "</soapenv:Header>" & vbCrLf
                strRequest = strRequest & "<soapenv:Body>" & vbCrLf
                strRequest = strRequest & "<v8:get-groups-request>" & vbCrLf
                strRequest = strRequest & "<!--You may enter the following 5 items in any order-->" & vbCrLf
                strRequest = strRequest & "<mailed-by>" + myxml.GetElementsByTagName("AccountNumber")(0).InnerText + "</mailed-by>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                'strRequest = strRequest & "<mobo></mobo>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<locale>EN</locale>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                'strRequest = strRequest & "<platform-id></platform-id>" & vbCrLf
                'strRequest = strRequest & "<manifest-id>" + MyXMLDocument.GetElementsByTagName("manifest-id")(i).InnerText + "</manifest-id>" & vbCrLf
                'strRequest = strRequest & "<manifest-id>" + ManifestID + "</manifest-id>" & vbCrLf
                strRequest = strRequest & "</v8:get-groups-request>" & vbCrLf
                strRequest = strRequest & "</soapenv:Body>" & vbCrLf
                strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf
                Try
                    Using sw As New System.IO.StreamWriter(EODPath & "Request_Manifest_GroupID_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(strRequest)
                    End Using
                Catch ex As Exception
                End Try
                Try
                    'System.Threading.Thread.Sleep(7000)
                    Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(myxml.GetElementsByTagName("Username")(0).InnerText) & ":" & Convert.ToString(myxml.GetElementsByTagName("Password")(0).InnerText)))

                    Dim myRequestArti As HttpWebRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)

                    Dim encoding__Arti As New UTF8Encoding()
                    Dim bufferArti As Byte() = encoding__Arti.GetBytes(strRequest)
                    myRequestArti.ContentLength = bufferArti.Length
                    myRequestArti.Headers.Add("Accept-Language", "en-CA")
                    Try
                        Dim proxyaddress As String = myxml.GetElementsByTagName("ProxyUrl")(0).InnerText
                        Dim portno As Integer = myxml.GetElementsByTagName("ProxyPortNumber")(0).InnerText
                        If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                            ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                            'pno = Val(portno)
                            Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                            pry.Credentials = CredentialCache.DefaultCredentials
                            pry.BypassProxyOnLocal = True

                            Try
                                If myxml.GetElementsByTagName("NetworkID")(0).InnerText <> "" Then
                                    pry.Credentials = New NetworkCredential(myxml.GetElementsByTagName("NetworkID")(0).InnerText, myxml.GetElementsByTagName("NetworkPassword")(0).InnerText)
                                End If

                            Catch ex As Exception
                            End Try
                            WebRequest.DefaultWebProxy = pry
                            myRequestArti.Proxy = pry
                        End If
                    Catch ex As Exception
                    End Try
                    myRequestArti.Headers = New WebHeaderCollection()
                    myRequestArti.Headers.Add("SOAPAction", "http://www.canadapost.ca/ws/soap/shipment/v8/GetGroups")
                    myRequestArti.Headers.Add("Authorization", auth)

                    myRequestArti.AllowAutoRedirect = False
                    myRequestArti.Method = "POST"
                    myRequestArti.ContentType = "text/xml;charset=UTF-8"
                    Try

                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try
                    'Create post stream
                    Dim RequestStreamArti As Stream = myRequestArti.GetRequestStream()
                    Dim SomeBytesArti() As Byte = Encoding.UTF8.GetBytes(strRequest)
                    RequestStreamArti.Write(SomeBytesArti, 0, SomeBytesArti.Length)
                    RequestStreamArti.Close()
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim myResponseArti As HttpWebResponse = CType(myRequestArti.GetResponse(), HttpWebResponse)
                    If myResponseArti.StatusCode = HttpStatusCode.OK Then
                        Dim ReceiveStreamArti As Stream = myResponseArti.GetResponseStream()
                        Dim encodeArti As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        'send the stream to a reader. 
                        Dim readStreamArti As StreamReader = New StreamReader(ReceiveStreamArti, encodeArti)
                        'Read the result
                        Dim ResultArti As String = readStreamArti.ReadToEnd()
                        Dim MyXMLDocumentArti As System.Xml.XmlDocument
                        MyXMLDocumentArti = New System.Xml.XmlDocument
                        MyXMLDocumentArti.LoadXml(ResultArti)
                        Try
                            Using sw As New System.IO.StreamWriter(EODPath & "Response_Manifest_GroupID_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.WriteLine(ResultArti)
                            End Using
                        Catch ex As Exception
                        End Try
                        Return ResultArti

                    End If
                Catch webExcp As System.Net.WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Try
                            Using sw As New System.IO.StreamWriter(EODPath & "Response_Manifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.WriteLine(dkerror)
                            End Using
                        Catch ex As Exception
                        End Try
                        'Return "<Response><Status>Error</Status><StatusMessage>" & dkerror & "</StatusMessage></Response>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response><Status>Error</Status><StatusMessage>" & dkerror & "</StatusMessage></Response>")
                        End Using
                        Return ""
                    End Using


                Catch ex As Exception
                    'Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>")
                    End Using
                    Return ""
                End Try


            Catch ex As Exception
                'Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>")
                End Using
                Return ""
            End Try
        Catch ex As Exception
            'Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>")
            End Using
            Return ""
        End Try
        Return ""
    End Function


    Public Function GetArtifactID(ByVal sxml As String, ByVal tar As String, ByVal ManifestID As String)
        Try
            Dim URL As String = ""
            Dim strRequest As String = ""
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Dim EODPath As String = labelpath + "CanadapostEODBackup\"
            Try
                If System.IO.Directory.Exists(EODPath) Then
                Else
                    Directory.CreateDirectory(EODPath)
                End If
            Catch ex As Exception

            End Try
            Try
                If myxml.GetElementsByTagName("URLMODE")(0).InnerText.ToString().Contains("PROD") Then
                    URL = "https://soa-gw.canadapost.ca/rs/soap/manifest/v8"
                Else
                    URL = "https://ct.soa-gw.canadapost.ca/rs/soap/manifest/v8"
                End If
            Catch ex As Exception
                URL = "https://ct.soa-gw.canadapost.ca/rs/soap/manifest/v8"
            End Try
            Try
                strRequest = "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:v8=""http://www.canadapost.ca/ws/soap/manifest/v8"">" & vbCrLf
                '  strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
                strRequest = strRequest & "<soapenv:Header>" & vbCrLf
                strRequest = strRequest & "<wsse:Security xmlns:wsse=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd"" xmlns:wsu = ""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd"">" & vbCrLf
                strRequest = strRequest & "<wsse:UsernameToken>" & vbCrLf
                strRequest = strRequest & "<wsse:Username>" & myxml.GetElementsByTagName("Username")(0).InnerText & "</wsse:Username>" & vbCrLf
                strRequest = strRequest & "<wsse:Password Type=""http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText"">" & myxml.GetElementsByTagName("Password")(0).InnerText & "</wsse:Password>"
                strRequest = strRequest & "</wsse:UsernameToken>" & vbCrLf
                strRequest = strRequest & "</wsse:Security>" & vbCrLf
                strRequest = strRequest & "</soapenv:Header>" & vbCrLf

                strRequest = strRequest & "<soapenv:Body>" & vbCrLf
                strRequest = strRequest & "<v8:get-manifest-artifact-id-request>" & vbCrLf
                strRequest = strRequest & "<!--You may enter the following 5 items in any order-->" & vbCrLf
                strRequest = strRequest & "<mailed-by>" + myxml.GetElementsByTagName("AccountNumber")(0).InnerText + "</mailed-by>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                'strRequest = strRequest & "<mobo></mobo>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                strRequest = strRequest & "<locale>EN</locale>" & vbCrLf
                strRequest = strRequest & "<!--Optional:-->" & vbCrLf
                'strRequest = strRequest & "<platform-id></platform-id>" & vbCrLf
                'strRequest = strRequest & "<manifest-id>" + MyXMLDocument.GetElementsByTagName("manifest-id")(i).InnerText + "</manifest-id>" & vbCrLf
                strRequest = strRequest & "<manifest-id>" + ManifestID + "</manifest-id>" & vbCrLf
                strRequest = strRequest & "</v8:get-manifest-artifact-id-request>" & vbCrLf
                strRequest = strRequest & "</soapenv:Body>" & vbCrLf
                strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf
                Try
                    Using sw As New System.IO.StreamWriter(EODPath & "Request_Manifest_CanManifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(strRequest)
                    End Using
                Catch ex As Exception
                End Try
                Try
                    System.Threading.Thread.Sleep(7000)
                    Dim auth As String = "Basic " & Convert.ToBase64String(Encoding.[Default].GetBytes(Convert.ToString(myxml.GetElementsByTagName("Username")(0).InnerText) & ":" & Convert.ToString(myxml.GetElementsByTagName("Password")(0).InnerText)))

                    Dim myRequestArti As HttpWebRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)

                    Dim encoding__Arti As New UTF8Encoding()
                    Dim bufferArti As Byte() = encoding__Arti.GetBytes(strRequest)
                    myRequestArti.ContentLength = bufferArti.Length
                    myRequestArti.Headers.Add("Accept-Language", "en-CA")
                    Try
                        Dim proxyaddress As String = myxml.GetElementsByTagName("ProxyUrl")(0).InnerText
                        Dim portno As Integer = myxml.GetElementsByTagName("ProxyPortNumber")(0).InnerText
                        If Not proxyaddress Is Nothing And proxyaddress <> "" Then
                            ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
                            'pno = Val(portno)
                            Dim pry As New System.Net.WebProxy(proxyaddress, portno)
                            pry.Credentials = CredentialCache.DefaultCredentials
                            pry.BypassProxyOnLocal = True

                            Try
                                If myxml.GetElementsByTagName("NetworkID")(0).InnerText <> "" Then
                                    pry.Credentials = New NetworkCredential(myxml.GetElementsByTagName("NetworkID")(0).InnerText, myxml.GetElementsByTagName("NetworkPassword")(0).InnerText)
                                End If

                            Catch ex As Exception
                            End Try
                            WebRequest.DefaultWebProxy = pry
                            myRequestArti.Proxy = pry
                        End If
                    Catch ex As Exception
                    End Try
                    myRequestArti.Headers = New WebHeaderCollection()
                    myRequestArti.Headers.Add("SOAPAction", "http://www.canadapost.ca/ws/soap/manifest/v8/GetManifestArtifactId")
                    myRequestArti.Headers.Add("Authorization", auth)

                    myRequestArti.AllowAutoRedirect = False
                    myRequestArti.Method = "POST"
                    myRequestArti.ContentType = "text/xml;charset=UTF-8"
                    'Create post stream
                    Try

                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try
                    Dim RequestStreamArti As Stream = myRequestArti.GetRequestStream()
                    Dim SomeBytesArti() As Byte = Encoding.UTF8.GetBytes(strRequest)
                    RequestStreamArti.Write(SomeBytesArti, 0, SomeBytesArti.Length)
                    RequestStreamArti.Close()
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim myResponseArti As HttpWebResponse = CType(myRequestArti.GetResponse(), HttpWebResponse)
                    If myResponseArti.StatusCode = HttpStatusCode.OK Then
                        Dim ReceiveStreamArti As Stream = myResponseArti.GetResponseStream()
                        Dim encodeArti As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        'send the stream to a reader. 
                        Dim readStreamArti As StreamReader = New StreamReader(ReceiveStreamArti, encodeArti)
                        'Read the result
                        Dim ResultArti As String = readStreamArti.ReadToEnd()
                        Dim MyXMLDocumentArti As System.Xml.XmlDocument
                        MyXMLDocumentArti = New System.Xml.XmlDocument
                        MyXMLDocumentArti.LoadXml(ResultArti)
                        Try
                            Using sw As New System.IO.StreamWriter(EODPath & "Response_Manifest_CanManifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.WriteLine(ResultArti)
                            End Using
                        Catch ex As Exception
                        End Try
                        Return ResultArti

                    End If
                Catch webExcp As System.Net.WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Try
                            Using sw As New System.IO.StreamWriter(EODPath & "Response_Manifest_" & tar & "_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.WriteLine(dkerror)
                            End Using
                        Catch ex As Exception
                        End Try
                        'Return "<Response><Status>Error</Status><StatusMessage>" & dkerror & "</StatusMessage></Response>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Response><Status>Error</Status><StatusMessage>" & dkerror & "</StatusMessage></Response>")
                        End Using
                        Return ""
                    End Using


                Catch ex As Exception
                    'Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>")
                    End Using
                    Return ""
                End Try


            Catch ex As Exception
                'Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>")
                End Using
                Return ""
            End Try
        Catch ex As Exception
            'Return "<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Response><Status>Error</Status><StatusMessage>" & ex.Message & "</StatusMessage></Response>")
            End Using
            Return ""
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



            Dim _SAPGroupID As String = ""
            Dim strGroupID As String = ""

            Try
                _SAPGroupID = MyXML.GetElementsByTagName("GroupID")(0).InnerText
            Catch ex As Exception

            End Try

            If _SAPGroupID.Trim <> "" Then
                strGroupID = _SAPGroupID
            Else
                strGroupID = CanadaPostGetGroupID(xml, tar)
            End If





            Dim obj As New TransmitShipments.TransmitShipments
            Dim strResult As String = obj.ProcessManifest(sfilepath, strGroupID, strPdfEXE)

            Dim x As String
            x = strResult
        Catch ex As Exception

        End Try

        Return ""
    End Function


    Public Sub printlabel(ByVal strpdfname As String, ByVal printername As String)
        Try

            Dim oPS As New System.Drawing.Printing.PrinterSettings
            Try
                If globalprinter.Trim() <> "" Then
                    printername = globalprinter
                ElseIf printername = "" Then
                    printername = oPS.PrinterName
                End If
                'If printername = "" Then
                '    printername = oPS.PrinterName
                'End If
            Catch ex As Exception

            End Try

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("******************  Default Printer is  " & oPS.PrinterName)
                objWriter.WriteLine("******************  ADOBE PDF:   " & strPdfEXE)
                objWriter.WriteLine("******************   PDF file:   " & strpdfname)
                objWriter.Close()
            Catch ex1 As Exception
            End Try

            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")

        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub

    Public Function getadobeTimeout() As Integer
        Try

            Try
                Dim tout As Integer = 1000
                Using sr As New StreamReader(lookupfolder & "Shipping\Printers\ADOBEPDF.txt")
                    tout = sr.ReadToEnd()
                    Try
                        sr.Close()
                        sr.Dispose()
                    Catch ex As Exception
                    End Try
                End Using
                Return tout
            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try
        Return 4000
    End Function

    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Try
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("******************  Enter into printing module")
                objWriter.Close()
            Catch ex1 As Exception
            End Try

            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            process.Start()
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("******************  Printing process started for " & executable & "            " & arguments)
                objWriter.Close()
            Catch ex1 As Exception
            End Try

            Dim timeout As Integer = 3000
            timeout = getadobeTimeout()
            System.Threading.Thread.Sleep(timeout)
            Try
                process.Kill()
            Catch ex As Exception
            End Try
        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("******************  got Printing exception  " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
        End Try


    End Sub



End Class
