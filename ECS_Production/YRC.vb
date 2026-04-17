Imports System.Drawing
Imports System.Drawing.Imaging
Imports System.Xml
Imports GenCode128
Imports System.IO
Imports System.Windows.Forms
Imports System.Text
Imports System.Net
Imports System.Net.Security
Imports System.Security.Cryptography.X509Certificates
Imports System.Diagnostics

Public Class YRC

    Dim MyXML As New XmlDocument
    Dim packcount As Integer
    Dim strExportFile As String

    Public Function GetYRCRate(ByVal MyXML__1 As XmlDocument, ByVal tar As String) As String
        Dim Noofitems As Integer
        Dim packagecount As Integer
        Dim userAccessKey As String = MyXML.GetElementsByTagName("BUSID")(0).InnerText
        Dim strURL As String = "", strequ As String = "=", sErrorMsg As String = ""
        Try
            Dim strHandlingID As [String] = MyXML.GetElementsByTagName("HUID")(0).InnerText 'HUID

            Dim xmllist As XmlNodeList = MyXML.SelectNodes("/YRCRequest/Items")
            Noofitems = xmllist.Count


        Catch generatedExceptionName As Exception
        End Try
        packagecount = MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText ' No of packages count
        If packagecount > 0 Then

            If userAccessKey <> "" Then
                strURL = strURL & "BusId" & strequ & userAccessKey & "&"
            Else
                strURL = strURL & "BusId" & strequ & "" & "&"
            End If

            If NodeValue("BusRole", 0).ToUpper = "SENDER" Then
                strURL = strURL & "BusRole" & strequ & "Shipper" & "&"
            ElseIf NodeValue("BusRole", 0).ToUpper.ToUpper = "THIRDPARTY" Then
                strURL = strURL & "BusRole" & strequ & "Third Party" & "&"
            End If

            Dim strpayment As String = MyXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() ' Payment type
            If strpayment = "SENDER" Then
                strURL = strURL & "PaymentTerms" & strequ & "Prepaid" & "&"
            Else
                strURL = strURL & "PaymentTerms" & strequ & "Collect" & "&"
            End If

            strURL = strURL & "OrigCityName" & strequ & MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText & "&" ' Orgin city name
            strURL = strURL & "OrigStateCode" & strequ & MyXML.GetElementsByTagName("ShipFromState")(0).InnerText & "&" ' Origin state 
            strURL = strURL & "OrigZipCode" & strequ & MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText & "&" ' Orgin zip code
            Dim shipfromcountry As String = MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText ' Origin country
            If shipfromcountry = "US" Then
                strURL = strURL & "OrigNationCode" & strequ & "USA" & "&"
            ElseIf shipfromcountry = "CA" Then
                strURL = strURL & "OrigNationCode" & strequ & "CAN" & "&"
            Else
                strURL = strURL & "OrigNationCode" & strequ & "RUS" & "&"
            End If

            strURL = strURL & "DestCityName" & strequ & MyXML.GetElementsByTagName("ShipToCity")(0).InnerText & "&" ' Destination city name
            strURL = strURL & "DestStateCode" & strequ & MyXML.GetElementsByTagName("ShipToState")(0).InnerText & "&" ' Destinatoin sate
            strURL = strURL & "DestZipCode" & strequ & MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText & "&" ' Destinaiton zip
            Dim shiptocountry As String = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText ' Destination country

            If shiptocountry = "US" Then
                strURL = strURL & "DestNationCode" & strequ & "USA" & "&"
            ElseIf shipfromcountry = "CA" Then
                strURL = strURL & "DestNationCode" & strequ & "CAN" & "&"
            Else
                strURL = strURL & "DestNationCode" & strequ & "USA" & "&"
            End If
            'strURL = strURL + "DestNationCode" + strequ + NodeValue("/ECSShipRequest/ShipToCountry") + "&";
            'strURL = strURL + "TotalWeight" + strequ + NodeValue("/ECSShipRequest/TotalWeight") + "&";
            Dim strdimenssions As String = "" ' Package Dimensions
            If MyXML.GetElementsByTagName("Length")(0).InnerText <> "" And MyXML.GetElementsByTagName("Width")(0).InnerText <> "" And MyXML.GetElementsByTagName("Height")(0).InnerText <> "" Then
                Dim arrDimensions As [String]() = New [String](2) {MyXML.GetElementsByTagName("Length")(0).InnerText, MyXML.GetElementsByTagName("Width")(0).InnerText, MyXML.GetElementsByTagName("Height")(0).InnerText}
                'arrDimensions = strdimenssions.ToUpper().Split("X")
                Dim dimlength As [Double] = 0.0
                Dim dimwidth As [Double] = 0.0
                Dim dimheight As [Double] = 0.0
                Dim dimUnits As String = MyXML.GetElementsByTagName("WeightUnits")(0).InnerText ' dimensions unit of types
                If dimUnits = "Inches" Then
                    Try
                        dimwidth = Convert.ToInt32(arrDimensions(0)) * 2.54
                        dimheight = Convert.ToInt32(arrDimensions(1)) * 2.54
                        dimlength = Convert.ToInt32(arrDimensions(2)) * 2.54


                        Dim width As Single = Single.Parse(dimwidth.ToString().Trim()) / 100
                        Dim height As Single = Single.Parse(dimheight.ToString().Trim()) / 100
                        Dim length As Single = Single.Parse(dimlength.ToString().Trim()) / 100

                        Dim strdimension As Single = length * width * height
                        Dim cubicvalue As Single = Noofitems * strdimension
                        Dim valueone As Decimal
                        If Decimal.TryParse(cubicvalue.ToString(), valueone) Then
                            valueone = Math.Round(valueone, 3)

                            ' Do something with the new text value
                            cubicvalue = Single.Parse(valueone.ToString())
                        End If


                        strURL = strURL & "TotalCubicFeet" & strequ & cubicvalue & "" & "&"


                    Catch generatedExceptionName As Exception


                    End Try
                Else
                    Try
                        Dim length As Single = Single.Parse(arrDimensions(0).ToString().Trim()) / 100
                        Dim width As Single = Single.Parse(arrDimensions(1).ToString().Trim()) / 100
                        Dim height As Single = Single.Parse(arrDimensions(2).ToString().Trim()) / 100

                        Dim strdimension As Single = length * width * height
                        Dim cubicvalue As Single = Noofitems * strdimension

                        strURL = strURL & "TotalCubicFeet" & strequ & cubicvalue & "" & "&"


                    Catch generatedExceptionName As Exception


                    End Try
                End If
            End If


            Try
                strURL = strURL & "LineItemCount" & strequ & packagecount & "&"

            Catch generatedExceptionName As Exception
            End Try

            'ltlclass = ltlclass + NodeValue("/ECSShipRequest/Packages/LTLClass")[i];

            'strweight = strweight + NodeValue("/ECSShipRequest/Packages/Weight")[i];

            'if (i == (packagecount - 1))
            '{
            '    strURL = strURL + "LineItemWeight1" + strequ + NodeValue("/ECSShipRequest/Packages/Weight") + "&";
            '    strURL = strURL + "LineItemNmfcClass1" + strequ + NodeValue("/ECSShipRequest/Packages/LTLClass") + "&";
            '}

            Try
                Dim xmllistItems As XmlNodeList = MyXML.SelectNodes("/YRCRequest/Package")
                Noofitems = xmllistItems.Count                ' package count
                Dim itemno As Integer = 1
                For itemcount As Integer = 0 To Noofitems - 1
                    strURL = strURL & "LineItemWeight" & itemno & "="
                    strURL = strURL + MyXML.GetElementsByTagName("Weight")(itemcount).InnerText & "&" ' Item weight 
                    strURL = strURL & "LineItemNmfcClass" & itemno & "="
                    strURL = strURL + MyXML.GetElementsByTagName("FreightClass")(0).InnerText & "&" ' LTL Class type
                    itemno += 1
                Next
            Catch ex As Exception
            End Try



            Dim strserviceclass As String = MyXML.GetElementsByTagName("Service")(0).InnerText ' YRC Service Nmae
            If strserviceclass = "LTL" Then
                strURL = strURL & "ServiceClass" & strequ & "STD" & "&"
            Else
                strURL = strURL & "ServiceClass" & strequ & "ALL" & "&"
            End If

            Dim dtShipDate As DateTime = DateTime.Parse(MyXML.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
            Dim d As String = dtShipDate.ToString("yyyyMMdd")
            strURL = strURL & "PickupDate" & strequ & d & "&"
            strURL = strURL & "TypeQuery" & strequ & "QUOTE"
        End If

        Try
            'Dim stringurl As String = "https://my.yrc.com/dynamic/national/servlet?CONTROLLER=com.rdwy.ec.rexcommon.proxy.http.controller.ProxyApiController&redir=/tfq561&LOGIN_USERID=amer9248&LOGIN_PASSWORD=getmoney1&"
            Dim stringurl As String = MyXML.GetElementsByTagName("RateURL")(0).InnerText & "&redir=/tfq561&LOGIN_USERID=" & MyXML.GetElementsByTagName("Username")(0).InnerText & "&LOGIN_PASSWORD=" & MyXML.GetElementsByTagName("Password")(0).InnerText & "&"
            ' https://my.yrc.com/dynamic/national/servlet?CONTROLLER=com.rdwy.ec.rexcommon.proxy.http.controller.ProxyApiController&redir=/tfq561&LOGIN_USERID=aaapi&LOGIN_PASSWORD=yrcfreight&BusId=85332359425&BusRole=Shipper&PaymentTerms=Prepaid&OrigCityName=Ft Worth&OrigStateCode=TX&OrigZipCode=76155&OrigNationCode=USA&DestCityName=Danville&DestStateCode=IL&DestZipCode=61832&DestNationCode=USA&ServiceClass=STD&PickupDate=20121024&TypeQuery=QUOTE&LineItemWeight1=500&LineItemNmfcClass1=50&LineItemCount=1&AccOption1=NTFY&AccOptionCount=1

            Dim request As New System.Net.WebClient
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


            Dim res As Byte() = (request.DownloadData(stringurl & strURL))

            ' Dim res As Byte() = (New System.Net.WebClient().DownloadData(stringurl & strURL))
            Dim enc As New UTF8Encoding()
            Dim sReplyXML As String = enc.GetString(res)
            Dim ResultRateXML As New XmlDocument()
            ResultRateXML.LoadXml(sReplyXML)

            Dim FreightXML As XmlNodeList = ResultRateXML.SelectNodes("PageRoot/PageHead")
            Dim elemList As XmlNodeList = ResultRateXML.GetElementsByTagName("PageRoot")
            Dim attrVal As String = ""
            For i As Integer = 0 To elemList.Count - 1
                If elemList(i).Attributes("ReturnText") IsNot Nothing Then
                    attrVal = elemList(i).Attributes("ReturnText").Value
                End If
            Next
            If FreightXML.Count > 0 Then
                sErrorMsg = "<ShipResult>" + Environment.NewLine
                sErrorMsg = sErrorMsg & "<TotalCharges>"
                sErrorMsg = sErrorMsg + ResultRateXML.GetElementsByTagName("TotalCharges")(0).InnerText
                sErrorMsg = sErrorMsg & "</TotalCharges>"
                sErrorMsg = sErrorMsg & "</ShipResult>"
                Return sErrorMsg
            Else
                sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
                sErrorMsg = sErrorMsg & "<Error>"
                sErrorMsg = sErrorMsg & "<ErrorMessage>"
                sErrorMsg = sErrorMsg & attrVal
                sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                sErrorMsg = sErrorMsg & "</Error>"
                sErrorMsg = sErrorMsg & "</ShipResult>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sErrorMsg)
                outputFile.close()
                Return sErrorMsg

            End If
        Catch ex1 As Exception
            sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>"
            sErrorMsg = sErrorMsg & "<ErrorMessage>"
            sErrorMsg = sErrorMsg & ex1.Message.ToString()
            sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>"
            sErrorMsg = sErrorMsg & "</ShipResult>"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sErrorMsg)
            outputFile.close()
            Return sErrorMsg
        End Try
        Return sErrorMsg
    End Function
    Private Function RemovesplCharacters(ByVal pstrDate As [String]) As [String]
        Dim str As [String] = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function
    Public Function removespecialcharForPhone(ByVal strvalue As String) As String
        Dim sshiptophone As String = Nothing

        Try
            sshiptophone = strvalue
            sshiptophone = sshiptophone.Replace("-", "")
            sshiptophone = sshiptophone.Replace("+", "")
            sshiptophone = sshiptophone.Replace(" ", "")
            sshiptophone = sshiptophone.Replace("[", "")
            sshiptophone = sshiptophone.Replace("]", "")
            sshiptophone = sshiptophone.Replace("(", "")
            sshiptophone = sshiptophone.Replace(")", "")
            sshiptophone = sshiptophone.Replace("ext", "")
            sshiptophone = sshiptophone.Replace(" ", "")
            sshiptophone = sshiptophone.Replace(".", "")

            sshiptophone = sshiptophone.Replace("*", "")
        Catch ex As Exception
            Return strvalue
        End Try
        Return sshiptophone
    End Function

    Public Sub ProcessYRC(ByVal sXML As String, ByVal tar As String)
        Try
            MyXML.LoadXml(sXML)
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                    sw.WriteLine("Input XML Received inside ProcessYRC.")
                End Using
            Catch ex As Exception
            End Try
            Dim strResponse As String = ""
            Dim YRCRateChgs As [String]() = New [String](Integer.Parse(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText) - 1) {}
            Dim YRCDisChgs As [String]() = New [String](Integer.Parse(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText) - 1) {}
            Dim YRCProNo As [String]() = New [String](Integer.Parse(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText) - 1) {}
            Try

                Dim strLTLTrackno As String = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff", System.Globalization.CultureInfo.CreateSpecificCulture("en-US")))
                Dim accountNumber As String = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
                '"36194000142234"; // Clients Account Number
                Dim userAccessKey As String = "" 'objCarrierCredentials.accesslicencekey
                '""; // Client's Access Key
                Dim userName As String = MyXML.GetElementsByTagName("Username")(0).InnerText
                '"fanning1"; // Username
                Dim password As String = MyXML.GetElementsByTagName("Password")(0).InnerText
                'honeywell
                Dim AcceptURL As String = MyXML.GetElementsByTagName("PickupURL")(0).InnerText
                Dim strFreight As String = ""


                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                        sw.WriteLine("Calling GetYRCRate().")
                    End Using
                Catch ex As Exception
                End Try



                Try
                    strFreight = GetYRCRate(MyXML, tar)
                Catch ex2 As Exception
                End Try


                Dim myXmlDocument As New XmlDocument()
                Dim strfreightvalue As Double = 0.0
                Try
                    myXmlDocument.LoadXml(strFreight)
                    Dim Error_NodeList As XmlNodeList = myXmlDocument.SelectNodes("ShipResult/Error")
                    If Error_NodeList.Count > 0 Then

                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                sw.WriteLine("Got Error in GetYRCRates().")
                            End Using
                        Catch ex As Exception
                        End Try


                        Exit Sub

                    Else
                        Dim Result_NodeList As XmlNodeList = myXmlDocument.SelectNodes("ShipResult")
                        strFreight = Result_NodeList(0).SelectSingleNode("TotalCharges").InnerText
                        strfreightvalue = Double.Parse(strFreight)
                        YRCRateChgs(0) = (strfreightvalue / 100).ToString()
                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                sw.WriteLine("YRC RATE CHARGE IS :" & YRCRateChgs(0))
                            End Using
                        Catch ex As Exception
                        End Try
                    End If
                Catch ex As Exception
                    YRCRateChgs(0) = "0.00"
                End Try
                Dim dq As String = """"
                Dim strReq As String = ""
                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                        sw.WriteLine("Prepare Pickup Request.")
                    End Using
                Catch ex As Exception
                End Try
                strReq = "<soapenv:Envelope xmlns:xsi=" & dq & "http://www.w3.org/2001/XMLSchema-instance" & dq & " xmlns:xsd=" & dq & "http://www.w3.org/2001/XMLSchema" & dq & " xmlns:soapenv=" & dq & "http://schemas.xmlsoap.org/soap/envelope/" & dq & " xmlns:yrc=" & dq & "http://my.yrc.com/national/WebServices/YRCSecurePickup_V1.wsdl" & dq & " xmlns:soapenc=" & dq & "http://schemas.xmlsoap.org/soap/encoding/" & dq & ">" & vbLf
                strReq = strReq & "<soapenv:Header/>" & vbLf
                strReq = strReq & "<soapenv:Body>" & vbLf
                strReq = strReq & "<yrc:submitPickup soapenv:encodingStyle=" & dq & "http://schemas.xmlsoap.org/soap/encoding/" & dq & ">" & vbLf
                strReq = strReq & "<UsernameToken xsi:type=" & dq & "yrc:Credentials" & dq & " xmlns:yrc=" & dq & "http://my.yrc.com/national/WebServices/YRCCommonTypes_V1.xsd" & dq & ">" & vbLf
                strReq = strReq & "<Username xsi:type=" & dq & "xsd:string" & dq & ">" & userName & "</Username>" & vbLf
                strReq = strReq & "<Password xsi:type=" & dq & "xsd:string" & dq & ">" & password & "</Password>" & vbLf
                strReq = strReq & "</UsernameToken>" & vbLf

                strReq = strReq & "<submitPickupRequest xsi:type=" & dq & "yrc:YRCPickupRequest" & dq & " xmlns:yrc=" & dq & "http://my.yrc.com/national/WebServices/YRCPickupMessages_V1.xsd" & dq & ">" & vbLf
                '   strReq = strReq + "<YRCPickupRequest xmlns:xsi=" + dq + "http://www.w3.org/2001/XMLSchema-instance" + dq + " xmlns:xsd=" + dq + "http://www.w3.org/2001/XMLSchema" + dq + ">";
                strReq = (strReq & "<contactName xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText & "</contactName>" & vbLf
                strReq = (strReq & "<contactPhone xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText & "</contactPhone>" & vbLf
                strReq = strReq & "<contactPhoneExt xsi:type=" & dq & "xsd:string" & dq & "></contactPhoneExt>" & vbLf
                strReq = (strReq & "<contactEmailAddress xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromEmail")(0).InnerText & "</contactEmailAddress>" & vbLf
                strReq = strReq & "<isEmailConfirmationRequested xsi:type=" & dq & "yrc:booleanTextList" & dq & ">NO</isEmailConfirmationRequested>" & vbLf
                strReq = strReq & "<isLiftgateRequired xsi:type=" & dq & "yrc:booleanTextList" & dq & ">NO</isLiftgateRequired>" & vbLf
                strReq = (strReq & "<certifiedPickupEmailAddress xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromEmail")(0).InnerText & "</certifiedPickupEmailAddress>" & vbLf
                strReq = (strReq & "<pickupLocationCompany xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText & "</pickupLocationCompany>" & vbLf
                strReq = (strReq & "<pickupLocationAddress xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText & "</pickupLocationAddress>" & vbLf
                strReq = (strReq & "<pickupLocationCity xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText & "</pickupLocationCity>" & vbLf
                strReq = (strReq & "<pickupLocationState xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromState")(0).InnerText & "</pickupLocationState>" & vbLf
                strReq = strReq & "<pickupLocationZip xsi:type=" & dq & "xsd:string" & dq & ">" & MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText.Replace(" ", "") & "</pickupLocationZip>" & vbLf
                strReq = (strReq & "<pickupLocationContactName xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText & "</pickupLocationContactName>" & vbLf
                strReq = strReq & "<pickupLocationPhone xsi:type=" & dq & "xsd:string" & dq & ">" & removespecialcharForPhone(MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText) & "</pickupLocationPhone>" & vbLf
                strReq = strReq & "<pickupLocationPhoneExt xsi:type=" & dq & "xsd:string" & dq & "></pickupLocationPhoneExt>" & vbLf
                strReq = strReq & "<isAppointmentNeeded xsi:type=" & dq & "yrc:booleanTextList" & dq & ">NO</isAppointmentNeeded>" & vbLf
                strReq = strReq & "<isDockHighEquipmentNeeded xsi:type=" & dq & "yrc:booleanTextList" & dq & ">NO</isDockHighEquipmentNeeded>" & vbLf
                strReq = (strReq & "<pickupDate xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipDate")(0).InnerText & "</pickupDate>" & vbLf
                strReq = (strReq & "<pickupAfter xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("Readytime")(0).InnerText & "</pickupAfter>" & vbLf
                strReq = (strReq & "<dockCloses xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("Closetime")(0).InnerText & "</dockCloses>" & vbLf
                strReq = strReq & "<pickupNotes xsi:type=" & dq & "xsd:string" & dq & ">none</pickupNotes>" & vbLf
                strReq = strReq & "<pickupItemDetails xsi:type=" & dq & "yrc:PickupItemDetails" & dq & " soapenc:arrayType=" & dq & "yrc:PickupItemDetail[]" & dq & ">" & vbLf
                strReq = strReq & "<pickupItemDetail xsi:type=" & dq & "yrc:PickupItemDetail" & dq & ">" & vbLf
                strReq = (strReq & "<shipToCompany xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText & "</shipToCompany>" & vbLf
                strReq = (strReq & "<shipToCity xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipToCity")(0).InnerText & "</shipToCity>" & vbLf
                strReq = (strReq & "<shipToState xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipToState")(0).InnerText & "</shipToState>" & vbLf
                strReq = strReq & "<shipToZip xsi:type=" & dq & "xsd:string" & dq & ">" & MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText.Replace(" ", "") & "</shipToZip>" & vbLf
                ' strReq = strReq + "<shipToCountry xsi:type=" + dq + "yrc:countryCodeList" + dq + ">" + MyXml.GetElementsByTagName("ShipToCountry")[0].InnerText + "</shipToCountry>" + "\n";
                If MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText.ToUpper() = "US" Then
                    strReq = strReq & "<shipToCountry xsi:type=" & dq & "yrc:countryCodeList" & dq & ">USA</shipToCountry>" & vbLf
                ElseIf MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText.ToUpper() = "CA" Then
                    strReq = strReq & "<shipToCountry xsi:type=" & dq & "yrc:countryCodeList" & dq & ">CAN</shipToCountry>" & vbLf
                End If
                'strReq = strReq + "<totalPieces xsi:type=" + dq + "xsd:int" + dq + ">" + MyXml.GetElementsByTagName("NumberOfPieces")[0].InnerText + "</totalPieces>" + "\n";
                'strReq = strReq + "<typeOfPieces xsi:type=" + dq + "yrc:packageFormCodeList" + dq + ">" + MyXml.GetElementsByTagName("Description")[0].InnerText + "</typeOfPieces>" + "\n";
                strReq = (strReq & "<totalPieces xsi:type=" & dq & "xsd:int" & dq & ">") + MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText & "</totalPieces>" & vbLf
                strReq = strReq & "<typeOfPieces xsi:type=" & dq & "yrc:packageFormCodeList" & dq & ">CARTONS</typeOfPieces>" & vbLf
                strReq = strReq & "<weight xsi:type=" & dq & "yrc:weightType" & dq & ">" & vbLf
                strReq = (strReq & "<amount xsi:type=" & dq & "xsd:int" & dq & ">") + MyXML.GetElementsByTagName("Weight")(0).InnerText & "</amount>" & vbLf
                ' strReq = strReq + "<unitOfMeasureSpecified>false</unitOfMeasureSpecified>";
                strReq = strReq & "<unitOfMeasure xsi:type=" & dq & "yrc:unitOfMeasureTypeList" & dq & ">" + MyXML.GetElementsByTagName("WeightUnits")(0).InnerText & "</unitOfMeasure>" & vbLf
                strReq = strReq & "</weight>" & vbLf
                Dim strServicecode As String = ""
                If MyXML.GetElementsByTagName("Service")(0).InnerText <> "" Then
                    strServicecode = MyXML.GetElementsByTagName("Service")(0).InnerText
                Else
                    strServicecode = "LTL"
                End If

                strReq = strReq & "<requestedService xsi:type=" & dq & "yrc:serviceTypes" & dq & ">" & strServicecode & "</requestedService>" & vbLf
                strReq = strReq & "<quoteID />" & vbLf
                If MyXML.GetElementsByTagName("PaymentType")(0).InnerText = "SENDER" Then
                    strReq = strReq & "<paymentTerms xsi:type=" & dq & "yrc:paymentTermsCodeList" & dq & ">PREPAID</paymentTerms>" & vbLf
                ElseIf MyXML.GetElementsByTagName("PaymentType")(0).InnerText = "RECIPIENT" Then
                    strReq = strReq & "<paymentTerms xsi:type=" & dq & "yrc:paymentTermsCodeList" & dq & ">COLLECT</paymentTerms>" & vbLf
                ElseIf MyXML.GetElementsByTagName("PaymentType")(0).InnerText = "THIRD_PARTY" Then
                    strReq = strReq & "<paymentTerms xsi:type=" & dq & "yrc:paymentTermsCodeList" & dq & ">THIRD_PARTY</paymentTerms>" & vbLf
                End If
                strReq = strReq & "<isFood xsi:type=" & dq & "yrc:booleanTextList" & dq & ">NO</isFood>" & vbLf
                strReq = strReq & "<isPoison xsi:type=" & dq & "yrc:booleanTextList" & dq & ">NO</isPoison>" & vbLf
                strReq = strReq & "<isCertifiedPickupRequested xsi:type=" & dq & "yrc:booleanTextList" & dq & ">NO</isCertifiedPickupRequested>" & vbLf
                strReq = strReq & "<isHazardous xsi:type=" & dq & "yrc:booleanTextList" & dq & ">NO</isHazardous>" & vbLf
                strReq = strReq & "<sendItemConfirmationEmail xsi:type=" & dq & "yrc:booleanTextList" & dq & ">NO</sendItemConfirmationEmail>" & vbLf
                ' strReq = strReq + "<customerTrackingTypeSpecified>false</customerTrackingTypeSpecified>";
                strReq = strReq & "<customerTrackingType xsi:type=" & dq & "yrc:trackingTypes" & dq & ">BL</customerTrackingType>" & vbLf
                strReq = strReq & "<customerTrackingNumber xsi:type=" & dq & "xsd:string" & dq & ">" & strLTLTrackno & "</customerTrackingNumber>" & vbLf
                '345345
                strReq = strReq & "</pickupItemDetail>" & vbLf
                strReq = strReq & "</pickupItemDetails>" & vbLf
                strReq = strReq & "</submitPickupRequest>" & vbLf
                'strReq = strReq + "</YRCPickupRequest>";
                strReq = strReq & "</yrc:submitPickup>" & vbLf
                strReq = strReq & "</soapenv:Body>" & vbLf
                strReq = strReq & "</soapenv:Envelope>"

                strReq = removeSplcharactersXML(strReq)



                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                        sw.WriteLine("Pickup Request Prepared.")
                    End Using
                Catch ex As Exception
                End Try


                'ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(Function() True)
                ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(AddressOf customValidation)
                'ServicePointManager.Expect100Continue = False
                Dim myRequest As HttpWebRequest = Nothing
                'myRequest = (HttpWebRequest)HttpWebRequest.Create("https://mytest.yrc.com/dynamic/national/webservice/YRCSecurePickup_V1");
                Try
                    myRequest = DirectCast(HttpWebRequest.Create(MyXML.GetElementsByTagName("PickupURL")(0).InnerText), HttpWebRequest)
                Catch ex As Exception
                    myRequest = DirectCast(HttpWebRequest.Create("https://my.yrc.com/dynamic/national/webservice/YRCSecurePickup_V1"), HttpWebRequest)
                End Try

                Try
                    Dim ProxyAddress As String = ""
                    Dim PortNo As String = ""

                Catch ex As Exception
                End Try


                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                        sw.WriteLine("Checking for Proxy.")
                    End Using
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
                        myRequest.Proxy = pry
                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                sw.WriteLine("Proxy Assigned: " & proxyaddress & "      " & portno)
                            End Using
                        Catch ex As Exception
                        End Try
                    End If
                Catch ex As Exception
                End Try


                myRequest.Credentials = New NetworkCredential(userName, password)
                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                        sw.WriteLine(" Assigned YRC CREDENTILAS: " & userName & "      " & password)
                    End Using
                Catch ex As Exception
                End Try
                myRequest.PreAuthenticate = True
                ' myRequest.Credentials = new NetworkCredential("fanning1", "honeywell");
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                myRequest.Headers.Add("SOAPAction", "http://my.yrc.com/national/WebServices/YRCPublicPickup_V1.wsdl/submitPickup")

                myRequest.ContentType = "text/xml;charset=utf-8"
                'application/x-www-form-urlencoded";              
                'Create post stream 
                Dim strxml As [String] = strReq
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(strxml)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)

                RequestStream.Close()
                'Dim strResponse As String = ""
                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                        sw.WriteLine("Sending Pickup Request to https://my.yrc.com/dynamic/national/webservice/YRCSecurePickup_V1")
                    End Using
                Catch ex As Exception
                End Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Try
                    Dim myResponse As HttpWebResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Then
                        'Get the stream. 
                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        'send the stream to a reader. 
                        Dim readStream As New StreamReader(ReceiveStream, encode)
                        'Read the result 
                        Dim Result As [String] = readStream.ReadToEnd()
                        strResponse = Result

                        Result = Result.Replace("env:", "")
                        'Result = Result.Replace("v3:", "");
                        'Dim MyXMLDocument As System.Xml.XmlDocument = Nothing
                        myXmlDocument = New System.Xml.XmlDocument()
                        myXmlDocument.LoadXml(Result)
                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                sw.WriteLine("Got Pickup Response." & vbCrLf & Result)
                            End Using
                        Catch ex As Exception
                        End Try
                        Dim faultstring As [String] = ""

                        Try
                            'FileStream fs1 = new FileStream(filepath, FileMode.Open, FileAccess.Read);

                            Dim xmldoc1 As System.Xml.XmlDocument = Nothing
                            xmldoc1 = New XmlDocument()
                            xmldoc1.LoadXml(Result)
                            'XmlNodeList xmlnode1 = default(XmlNodeList);
                            'xmlnode1 = xmldoc1.GetElementsByTagName("statusCode");
                            faultstring = xmldoc1.GetElementsByTagName("statusCode")(0).InnerText
                            'severiaty = Nothing = MyXMLDocument.SelectSingleNode("ProcessShipmentReply/severiaty").InnerText 
                        Catch ex As Exception
                        End Try

                        If faultstring = "E" Then
                            Dim sErrorMsg As [String] = ""

                            'FileStream fs2 = new FileStream(filepath , FileMode.Open, FileAccess.Read);
                            Dim xmldoc2 As System.Xml.XmlDocument = Nothing
                            xmldoc2 = New XmlDocument()
                            xmldoc2.LoadXml(Result)

                            Dim Fedex_packages_NodeList As System.Xml.XmlNodeList = Nothing
                            Fedex_packages_NodeList = xmldoc2.GetElementsByTagName("item")
                            Dim errormessage As [String] = ""
                            If Fedex_packages_NodeList.Count > 0 Then
                                For i As Integer = 0 To Fedex_packages_NodeList.Count - 1

                                    errormessage = errormessage & Fedex_packages_NodeList(i).InnerText & System.Environment.NewLine
                                Next
                            End If
                            sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
                            sErrorMsg = sErrorMsg & "<Error>"
                            sErrorMsg = sErrorMsg & "<ErrorMessage>"
                            sErrorMsg = sErrorMsg & errormessage
                            sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                            sErrorMsg = sErrorMsg & "</Error>"
                            sErrorMsg = sErrorMsg & "</ShipResult>"


                            Dim fso, outputFile
                            fso = CreateObject("Scripting.FileSystemObject")
                            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile.Write(sErrorMsg)
                            outputFile.close()
                            Exit Sub


                        End If
                        Try
                            Dim strPickupResRefNO As [String] = ""
                            strPickupResRefNO = myXmlDocument.GetElementsByTagName("pickupReferenceId")(0).InnerText
                            'BOL Generation

                            Try
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                    sw.WriteLine("Generation BOL")
                                End Using
                            Catch ex As Exception
                            End Try

                            strResponse = processBOLYRC(strPickupResRefNO, "", "", YRCRateChgs, YRCDisChgs, tar)
                        Catch ex As Exception

                        End Try
                    End If
                Catch ex As Exception
                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                            sw.WriteLine("Got Exception :" & ex.Message)
                        End Using
                    Catch ex1 As Exception
                    End Try

                End Try
            Catch ex As Exception

            End Try


        Catch ex As Exception
            Dim sErrorMsg As String = ""
            sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>"
            sErrorMsg = sErrorMsg & "<ErrorMessage>"
            sErrorMsg = sErrorMsg & ex.Message.ToString()
            sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>"
            sErrorMsg = sErrorMsg & "</ShipResult>"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sErrorMsg)
            outputFile.close()
            Exit Sub
        End Try

    End Sub

    Public Function processBOLYRC(ByVal pdocRef As [String], ByVal pUserID As [String], ByVal pBatchNo As [String], ByVal YRCRateChgs As [String](), ByVal YRCDisChgs As [String](), ByVal tar As String) As String
        Dim strResponse As String = ""
        Try
            Dim dFromDate As DateTime = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
            Dim fromDate As String = dFromDate.ToString("MM-dd-yyyy")
            'addquery("1:" + fromDate);
            Dim dToDate As DateTime = DateTime.Now
            Dim toDate As String = dToDate.ToString("MM-dd-yyyy")
            'addquery("2:" + toDate);
            Dim dq As String = """"
            Dim strReq As String = ""
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                    sw.WriteLine("Preparing BOL Request")
                End Using
            Catch ex1 As Exception
            End Try
            strReq = "<soapenv:Envelope xmlns:xsi=" & dq & "http://www.w3.org/2001/XMLSchema-instance" & dq & " xmlns:xsd=" & dq & "http://www.w3.org/2001/XMLSchema" & dq & " xmlns:soapenv=" & dq & "http://schemas.xmlsoap.org/soap/envelope/" & dq & " xmlns:yrc=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCSecureBOL.wsdl" & dq & " xmlns:soapenc=" & dq & "http://schemas.xmlsoap.org/soap/encoding/" & dq & ">" & vbLf
            strReq = strReq & "<soapenv:Header/>" & vbLf
            strReq = strReq & "<soapenv:Body>" & vbLf
            strReq = strReq & "<yrc:submitBOL soapenv:encodingStyle=" & dq & "http://schemas.xmlsoap.org/soap/encoding/" & dq & ">" & vbLf
            strReq = strReq & "<UsernameToken xsi:type=" & dq & "yrc:Credentials" & dq & " xmlns:yrc=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCCommonTypes.xsd" & dq & ">" & vbLf
            strReq = strReq & "<Username xsi:type=" & dq & "xsd:string" & dq & ">" & MyXML.GetElementsByTagName("Username")(0).InnerText & "</Username>" & vbLf
            'fanning1;
            strReq = strReq & "<Password xsi:type=" & dq & "xsd:string" & dq & ">" & MyXML.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbLf
            'honeywell
            strReq = strReq & "</UsernameToken>" & vbLf

            strReq = strReq & "<submitBOLRequest xsi:type=" & dq & "yrc:submitBOLRequest" & dq & " xmlns:yrc=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBolMessages.xsd" & dq & ">" & vbLf
            strReq = strReq & "<bolDetail xsi:type=" & dq & "yrc1:BoLDetail" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            strReq = (strReq & "<pickupDate xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipDate")(0).InnerText & "</pickupDate>" & vbLf
            strReq = strReq & "<role xsi:type=" & dq & "yrc1:Roles" & dq & ">SH</role>" & vbLf
            strReq = strReq & "<autoSchedulePickup>true</autoSchedulePickup>" & vbLf
            strReq = strReq & "<autoEmailBOL>false</autoEmailBOL>" & vbLf
            strReq = strReq & "<autoEmailBOLaddress xsi:type=" & dq & "xsd:string" & dq & "></autoEmailBOLaddress>" & vbLf

            Try
                Dim strpayment As String = MyXML.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() ' Payment type
                If strpayment.ToUpper.StartsWith("SENDER") Then
                    strReq = strReq & "<paymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</paymentTerms>" & vbLf
                ElseIf strpayment.ToUpper.StartsWith("RECIPIENT") Then
                    strReq = strReq & "<paymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">C</paymentTerms>" & vbLf
                ElseIf strpayment.ToUpper.StartsWith("COLLECT") Then
                    strReq = strReq & "<paymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">C</paymentTerms>" & vbLf
                End If

            Catch ex As Exception
                strReq = strReq & "<paymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</paymentTerms>" & vbLf
            End Try


            'strReq = strReq & "<paymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</paymentTerms>" & vbLf
            strReq = strReq & "<originAddressSameAsShipper>true</originAddressSameAsShipper>" & vbLf
            strReq = strReq & "</bolDetail>" & vbLf

            strReq = strReq & "<shipper xsi:type=" & dq & "yrc1:Customer" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            strReq = (strReq & "<companyName xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText & "</companyName>" & vbLf
            'My Shipping Co
            strReq = (strReq & "<address xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText & "</address>" & vbLf
            '1213 Main St.
            strReq = (strReq & "<city xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText & "</city>" & vbLf
            'STOW
            strReq = (strReq & "<state xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromState")(0).InnerText & "</state>" & vbLf
            'OH
            strReq = strReq & "<zip xsi:type=" & dq & "xsd:string" & dq & ">" & MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText.Replace(" ", "") & "</zip>" & vbLf
            '44224
            If MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText.ToUpper() = "US" Then
                strReq = strReq & "<country xsi:type=" & dq & "yrc1:countryCodeList" & dq & ">USA</country>" & vbLf
                'USA " + MyXml.GetElementsByTagName("ShipFromCountry")[0].InnerText + "
            ElseIf MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText.ToUpper() = "CA" Then
                strReq = strReq & "<country xsi:type=" & dq & "yrc1:countryCodeList" & dq & ">CAN</country>" & vbLf
            End If
            'USA " + MyXml.GetElementsByTagName("ShipFromCountry")[0].InnerText + "
            strReq = strReq & "<phoneNumber xsi:type=" & dq & "xsd:string" & dq & ">" & removespecialcharForPhone(MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText) & "</phoneNumber>" & vbLf
            '3303849000
            strReq = strReq & "<businessID xsi:type=" & dq & "xsd:string" & dq & "/>" & vbLf
            strReq = strReq & "</shipper>" & vbLf

            strReq = strReq & "<consignee xsi:type=" & dq & "yrc1:Customer" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            strReq = (strReq & "<companyName xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText & "</companyName>" & vbLf
            'Ship to
            strReq = (strReq & "<address xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipToAddress1")(0).InnerText & "</address>" & vbLf
            '100 main st
            strReq = (strReq & "<city xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipToCity")(0).InnerText & "</city>" & vbLf
            'beverly hills
            strReq = (strReq & "<state xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipToState")(0).InnerText & "</state>" & vbLf
            'CA
            strReq = strReq & "<zip xsi:type=" & dq & "xsd:string" & dq & ">" & MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText.Replace(" ", "") & "</zip>" & vbLf
            '90210
            If MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText.ToUpper() = "US" Then
                strReq = strReq & "<country xsi:type=" & dq & "yrc1:countryCodeList" & dq & ">USA</country>" & vbLf
                'USA " + MyXml.GetElementsByTagName("ShipToCountry")[0].InnerText + "
            ElseIf MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText.ToUpper() = "CA" Then
                strReq = strReq & "<country xsi:type=" & dq & "yrc1:countryCodeList" & dq & ">CAN</country>" & vbLf
            End If
            'USA " + MyXml.GetElementsByTagName("ShipToCountry")[0].InnerText + "
            strReq = strReq & "<storeNumber xsi:type=" & dq & "xsd:string" & dq & "></storeNumber>" & vbLf
            strReq = (strReq & "<contactName xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipToContact")(0).InnerText & "</contactName>" & vbLf
            'Bob
            strReq = strReq & "<phoneNumber xsi:type=" & dq & "xsd:string" & dq & ">" & removespecialcharForPhone(MyXML.GetElementsByTagName("ShipToPhoneNumber")(0).InnerText) & "</phoneNumber>" & vbLf
            '330-456-1234
            strReq = strReq & "</consignee>" & vbLf

            strReq = strReq & "<commodityInformation xsi:type=" & dq & "yrc1:CommodityInformation" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            If MyXML.GetElementsByTagName("WeightUnits")(0).InnerText = "LBS" Then
                strReq = strReq & "<weightTypeIdentifier xsi:type=" & dq & "yrc1:WeightTypes" & dq & ">LB</weightTypeIdentifier>" & vbLf
            Else
                'LB
                strReq = strReq & "<weightTypeIdentifier xsi:type=" & dq & "yrc1:WeightTypes" & dq & ">KG</weightTypeIdentifier>" & vbLf
            End If
            'LB
            strReq = strReq & "</commodityInformation>" & vbLf

            strReq = strReq & "<commodityItem xsi:type=" & dq & "yrc1:CommodityArray" & dq & " soapenc:arrayType=" & dq & "yrc1:CommodityItem[]" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf

            For i As Integer = 0 To Integer.Parse(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText) - 1
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:CommodityItem" & dq & ">" & vbLf
                strReq = (strReq & "<totalWeight xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("Weight")(i).InnerText & "</totalWeight>" & vbLf
                '100
                strReq = strReq & "<handlingUnitQuantity xsi:type=" & dq & "xsd:string" & dq & ">1</handlingUnitQuantity>" & vbLf
                Dim strPackType As [String] = ""

                strPackType = MyXML.GetElementsByTagName("PackingType")(0).InnerText
                'If MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Skids" Then

                '    strPackType = "SKD"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Bags" Then

                '    strPackType = "BAG"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Barrels" Then

                '    strPackType = "BBL"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Boxes" Then

                '    strPackType = "BOX"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Cartons" Then

                '    strPackType = "CTN"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Cases" Then

                '    strPackType = "CAS"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Crates" Then

                '    strPackType = "CRT"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Cylinders" Then

                '    strPackType = "CYL"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Drums" Then

                '    strPackType = "DRM"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Kegs" Then

                '    strPackType = "KEG"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Packages" Then

                '    strPackType = "PKG"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Pallets" Then

                '    strPackType = "PLT"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Pieces" Then

                '    strPackType = "PCL"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Reels" Then

                '    strPackType = "REL"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Rolls" Then

                '    strPackType = "ROL"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Trunks" Then

                '    strPackType = "TRK"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Chests" Then

                '    strPackType = "TRK"
                'ElseIf MyXML.GetElementsByTagName("PackingType")(0).InnerText = "Tubes" Then
                '    strPackType = "TBE"
                'Else
                '    strPackType = MyXML.GetElementsByTagName("PackingType")(0).InnerText
                'End If

                strReq = strReq & "<handlingUnitType xsi:type=" & dq & "yrc1:HandlingUnitTypes" & dq & ">" & strPackType & "</handlingUnitType>" & vbLf
                Dim dblQuantity As [Double] = 0.0
                Dim strDesc As [String] = ""

                Try

                    'If Integer.Parse(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText) > 0 Then
                    '    For j As Integer = 0 To Integer.Parse(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText) - 1
                    '        Try

                    '            dblQuantity = dblQuantity + [Double].Parse(MyXML.GetElementsByTagName("ItemQuantity")(j).InnerText)


                    '        Catch ex As Exception
                    '        End Try
                    '        strDesc = MyXML.GetElementsByTagName("ItemDesc")(j).InnerText
                    '    Next
                    'End If


                    dblQuantity = [Double].Parse(MyXML.GetElementsByTagName("ItemQuantity")(i).InnerText)
                    strDesc = MyXML.GetElementsByTagName("ItemDesc")(i).InnerText

                    '10
                    strReq = strReq & "<packageQuantity xsi:type=" & dq & "xsd:string" & dq & ">" & dblQuantity.ToString("#0") & "</packageQuantity>" & vbLf

                Catch ex As Exception
                End Try

                strReq = strReq & "<packageUnitType xsi:type=" & dq & "yrc1:HandlingUnitTypes" & dq & ">" & MyXML.GetElementsByTagName("UOM")(i).InnerText & "</packageUnitType>" & vbLf
                'myclass.cs for LTL PackageTypes
                If strDesc.Length > 30 Then
                    strDesc = strDesc.Substring(0, 30)
                End If
                strReq = strReq & "<productDesc xsi:type=" & dq & "xsd:string" & dq & ">" & strDesc & "</productDesc>" & vbLf
                strReq = strReq & "<nmfc xsi:type=" & dq & "xsd:string" & dq & ">" & NodeValue("NMFC", 0) & "</nmfc>" & vbLf
                strReq = strReq & "<freightClass xsi:type=" & dq & "yrc1:FreightClassTypes" & dq & ">" & NodeValue("FreightClass", 0) & "</freightClass>" & vbLf
                'strReq = strReq & "<nmfc xsi:type=" & dq & "xsd:string" & dq & "></nmfc>" & vbLf
                'strReq = strReq & "<freightClass xsi:type=" & dq & "yrc1:FreightClassTypes" & dq & "></freightClass>" & vbLf
                strReq = strReq & "<isHazardous>false</isHazardous>" & vbLf

                'Aditional Options
                If MyXML.GetElementsByTagName("Length")(i).InnerText <> "" And MyXML.GetElementsByTagName("Width")(i).InnerText <> "" And MyXML.GetElementsByTagName("Height")(i).InnerText <> "" Then

                    Try
                        strReq = strReq & "<length xsi:type=" & dq & "xsd:string" & dq & ">" & MyXML.GetElementsByTagName("Length")(i).InnerText & "</length>" & vbLf
                        strReq = strReq & "<width xsi:type=" & dq & "xsd:string" & dq & ">" & MyXML.GetElementsByTagName("Width")(i).InnerText & "</width>" & vbLf
                        strReq = strReq & "<height xsi:type=" & dq & "xsd:string" & dq & ">" & MyXML.GetElementsByTagName("Height")(i).InnerText & "</height>" & vbLf


                    Catch ex As Exception
                    End Try
                End If


                strReq = strReq & "</item>" & vbLf
            Next
            strReq = strReq & "</commodityItem>" & vbLf


            If NodeValue("Reference1", 0) <> "" Then
                strReq = strReq & "<referenceNumbers xsi:type=" & dq & "yrc1:ReferenceNumberArray" & dq & " soapenc:arrayType=" & dq & "yrc1:ReferenceNumber[]" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ReferenceNumber" & dq & ">" & vbLf
                strReq = strReq & "<refNumber xsi:type=" & dq & "xsd:string" & dq & ">" & NodeValue("Reference1", 0) & "</refNumber>" & vbLf
                ' strReq = strReq & "<refNumber xsi:type=" & dq & "xsd:string" & dq & ">" & Convert.ToString(pdocRef) & "</refNumber>" & vbLf
                '345344555  PickupRefNo from processYRC function is used as Reference No in processing the BOLWebServices to get ProNumber and PickupRefNo of BOL Web Services.
                strReq = strReq & "<refNumberType xsi:type=" & dq & "yrc1:ReferenceNumberTypes" & dq & ">" & NodeValue("RefNumberType", 0) & "</refNumberType>" & vbLf ''RN ''BM
                strReq = strReq & "<storeNumber xsi:type=" & dq & "xsd:string" & dq & ">" & NodeValue("StoreNumber", 0) & "</storeNumber>" & vbLf
                strReq = strReq & "<deptNumber xsi:type=" & dq & "xsd:string" & dq & ">" & NodeValue("DeptNumber", 0) & "</deptNumber>" & vbLf
                ''For Suppliy Mentary page need then pass the Pieces as "1" other wise keep blank for refering the First Page
                strReq = strReq & "<pieces xsi:type=" & dq & "xsd:string" & dq & ">" & NodeValue("Pieces", 0) & "</pieces>" & vbLf
                strReq = strReq & "</item>" & vbLf
                strReq = strReq & "</referenceNumbers>" & vbLf
            End If

            strReq = strReq & "<specialInstuctions xsi:type=" & dq & "yrc1:SpecialInstructions" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            strReq = strReq & "<dockInstructions>" & NodeValue("SpecialInstructions", 0) & "</dockInstructions>" & vbLf
            strReq = strReq & "</specialInstuctions>" & vbLf
            strReq = strReq & "<cod xsi:type=" & dq & "yrc1:COD" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            Try
                If CheckNode("CODAmount") <> "" Then
                    '125.44
                    strReq = (strReq & "<codAmount xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("CODAmount")(0).InnerText & "</codAmount>" & vbLf
                Else
                    '
                    strReq = strReq & "<codAmount xsi:type=" & dq & "xsd:string" & dq & ">0.00</codAmount>" & vbLf
                End If
                If CheckNode("CODCurrency") <> "" Then
                    'USD
                    strReq = (strReq & "<codCurrency xsi:type=" & dq & "yrc1:CurrencyTypes" & dq & ">") + MyXML.GetElementsByTagName("CODCurrency")(0).InnerText & "</codCurrency>" & vbLf
                Else
                    'USD
                    strReq = strReq & "<codCurrency xsi:type=" & dq & "yrc1:CurrencyTypes" & dq & ">USD</codCurrency>" & vbLf
                End If
            Catch ex As Exception
                strReq = strReq & "<codAmount xsi:type=" & dq & "xsd:string" & dq & ">0.00</codAmount>" & vbLf
                '
                'USD
                strReq = strReq & "<codCurrency xsi:type=" & dq & "yrc1:CurrencyTypes" & dq & ">USD</codCurrency>" & vbLf
            End Try
            strReq = strReq & "<customerCheckOk>true</customerCheckOk>" & vbLf
            strReq = strReq & "<codFee xsi:type=" & dq & "yrc1:Terms" & dq & ">P</codFee>" & vbLf
            strReq = strReq & "</cod>" & vbLf
            strReq = strReq & "<serviceOptions xsi:type=" & dq & "yrc1:ServiceOptionsArray" & dq & " soapenc:arrayType=" & dq & "yrc1:ServiceOption[]" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            If CheckNode("HazMat") = "true" Then
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">HAZM</serviceOptionType>" & vbLf
                strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                strReq = strReq & "</item>" & vbLf
            End If
            If CheckNode("InsideDelivery") = "true" Then
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">ID</serviceOptionType>" & vbLf
                strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                strReq = strReq & "</item>" & vbLf
            End If
            If CheckNode("InsidePickup") = "true" Then
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">IP</serviceOptionType>" & vbLf
                strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                strReq = strReq & "</item>" & vbLf
            End If
            If CheckNode("LiftgateServiceatDelivery") = "true" Then
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">LFTD</serviceOptionType>" & vbLf
                strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                strReq = strReq & "</item>" & vbLf
            End If
            If CheckNode("LiftgateServiceatPickup") = "true" Then
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">LFTO</serviceOptionType>" & vbLf
                strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                strReq = strReq & "</item>" & vbLf
            End If
            If CheckNode("LimitedAccessDelivery") = "true" Then
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">LTDD</serviceOptionType>" & vbLf
                strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                strReq = strReq & "</item>" & vbLf
            End If
            If CheckNode("LimitedAccessPickup") = "true" Then
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">LTDO</serviceOptionType>" & vbLf
                strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                strReq = strReq & "</item>" & vbLf
            End If
            If CheckNode("MarkingorTagging") = "true" Then
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">MRK</serviceOptionType>" & vbLf
                strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                strReq = strReq & "</item>" & vbLf
            End If
            If CheckNode("NotifyConsignee") = "true" Then
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">NTFY</serviceOptionType>" & vbLf
                strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                strReq = strReq & "</item>" & vbLf
            End If
            If CheckNode("ResidentialDelivery") = "true" Then
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">HOMD</serviceOptionType>" & vbLf
                strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                strReq = strReq & "</item>" & vbLf
            End If
            If CheckNode("ResidentialPickup") = "true" Then
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">HOMP</serviceOptionType>" & vbLf
                strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                strReq = strReq & "</item>" & vbLf
            End If
            If CheckNode("SingleShipment") = "true" Then
                strReq = strReq & "<item xsi:type=" & dq & "yrc1:ServiceOption" & dq & ">" & vbLf
                strReq = strReq & "<serviceOptionType xsi:type=" & dq & "yrc1:ServiceOptionType" & dq & ">SS</serviceOptionType>" & vbLf
                strReq = strReq & "<serviceOptionPaymentTerms xsi:type=" & dq & "yrc1:Terms" & dq & ">P</serviceOptionPaymentTerms>" & vbLf
                strReq = strReq & "</item>" & vbLf
            End If
            strReq = strReq & "</serviceOptions>" & vbLf
            strReq = strReq & "<deliveryServiceOptions xsi:type=" & dq & "yrc1:DeliveryServiceOptions" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            Dim strservicecode As String = ""
            If NodeValue("DeliveryServiceOption", 0) <> "" Then
                strservicecode = NodeValue("DeliveryServiceOption", 0)
            Else
                strservicecode = "LTL"
            End If

            strReq = strReq & "<deliveryServiceOption xsi:type=" & dq & "yrc1:DeliveryServiceTypes" & dq & ">" & strservicecode & "</deliveryServiceOption>" & vbLf
            'LTL
            'strReq = strReq & "<deliveryServiceOption xsi:type=" & dq & "yrc1:DeliveryServiceTypes" & dq & ">" & strservicecode & "</deliveryServiceOption>" & vbLf

            If NodeValue("DeliveryServiceOption", 0).ToString.ToUpper() = "GTC" Then

                strReq = strReq & "<quoteIDNumber xsi:type=" & dq & "xsd:string" & dq & ">" & NodeValue("QuoteIDNumber", 0) & "</quoteIDNumber>" & vbLf
                strReq = strReq & "<GTCAdditionalInfo xsi:type=" & dq & "yrc1:GTCType" & dq & ">" & vbLf
                strReq = strReq & "<dueByDate xsi:type=" & dq & "xsd:string" & dq & ">" & NodeValue("DueByDate", 0) & "</dueByDate>" & vbLf
                strReq = strReq & "<dueByTime xsi:type=" & dq & "yrc1:DueByTimeType" & dq & ">" & NodeValue("DueByTime", 0) & "</dueByTime>" & vbLf
                strReq = strReq & "<GTCproactiveNotification xsi:type=" & dq & "yrc1:ProActiveNotification" & dq & ">" & vbLf
                strReq = strReq & "<isProActiveNotificationSelected>" & NodeValue("ProActiveNotification", 0) & "</isProActiveNotificationSelected>" & vbLf
                strReq = strReq & "<contactName xsi:type=" & dq & "xsd:string" & dq & ">" & NodeValue("ContactName", 0) & "</contactName>" & vbLf
                strReq = strReq & "<contactPhone xsi:type=" & dq & "xsd:string" & dq & ">" & NodeValue("ContactPhone", 0) & "</contactPhone>" & vbLf
                strReq = strReq & "</GTCproactiveNotification>" & vbLf
                strReq = strReq & "</GTCAdditionalInfo>" & vbLf

            End If
            If NodeValue("DeliveryServiceOption", 0).ToString.ToUpper() = "GTCFG" Then
                strReq = strReq & "<quoteIDNumber xsi:type=" & dq & "xsd:string" & dq & ">" & NodeValue("QuoteIDNumber", 0) & "</quoteIDNumber>" & vbLf
                strReq = strReq & "<GTCFGAdditionalInfo xsi:type=" & dq & "yrc1:GTCFGType" & dq & ">" & vbLf
                strReq = strReq & "<GTCFGproactiveNotification xsi:type=" & dq & "yrc1:ProActiveNotification" & dq & ">" & vbLf
                strReq = strReq & "<isProActiveNotificationSelected>" & NodeValue("ProActiveNotification", 0) & "</isProActiveNotificationSelected>" & vbLf
                strReq = strReq & "<contactName xsi:type=" & dq & "xsd:string" & dq & ">" & NodeValue("ContactName", 0) & "</contactName>" & vbLf
                strReq = strReq & "<contactPhone xsi:type=" & dq & "xsd:string" & dq & ">" & NodeValue("ContactPhone", 0) & "</contactPhone>" & vbLf
                strReq = strReq & "</GTCFGproactiveNotification>" & vbLf
                strReq = strReq & "</GTCFGAdditionalInfo>" & vbLf
            End If


            strReq = strReq & "</deliveryServiceOptions>" & vbLf

            strReq = strReq & "<pickupRequest xsi:type=" & dq & "yrc1:PickupRequest" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf
            strReq = (strReq & "<pickupLocationContactName xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText & "</pickupLocationContactName>" & vbLf
            'Jim Bob
            strReq = (strReq & "<pickupLocationPhone xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText & "</pickupLocationPhone>" & vbLf
            '3303849000
            strReq = strReq & "<pickupLocationPhoneExtension xsi:type=" & dq & "xsd:string" & dq & "></pickupLocationPhoneExtension>" & vbLf
            '123
            strReq = strReq & "<pickupNotes xsi:type=" & dq & "xsd:string" & dq & ">notes for pickup</pickupNotes>" & vbLf
            strReq = (strReq & "<shipmentReadyTime xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("Readytime")(0).InnerText & "</shipmentReadyTime>" & vbLf
            strReq = (strReq & "<dockCloseTime xsi:type=" & dq & "xsd:string" & dq & ">") + MyXML.GetElementsByTagName("Closetime")(0).InnerText & "</dockCloseTime>" & vbLf
            strReq = strReq & "<isCertifiedPickup>false</isCertifiedPickup>" & vbLf
            strReq = strReq & "<certifiedPickupEmailAddress xsi:type=" & dq & "xsd:string" & dq & "></certifiedPickupEmailAddress>" & vbLf
            strReq = strReq & "<sendConfirmationEmail>false</sendConfirmationEmail>" & vbLf
            strReq = strReq & "<confirmationEmailAddress xsi:type=" & dq & "xsd:string" & dq & "></confirmationEmailAddress>" & vbLf
            strReq = strReq & "</pickupRequest>" & vbLf

            strReq = strReq & "<bolLabelPDF xsi:type=" & dq & "yrc1:BolLabelPDF" & dq & " xmlns:yrc1=" & dq & "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd" & dq & ">" & vbLf

            If NodeValue("BOLReport", 0) = "FALSE" Then
                strReq = strReq & "<generateBolPDF>false</generateBolPDF>" & vbLf
            Else
                strReq = strReq & "<generateBolPDF>true</generateBolPDF>" & vbLf
            End If

            strReq = strReq & "<bolDocumentType xsi:type=" & dq & "yrc1:BolDocumentType" & dq & ">STD</bolDocumentType>" & vbLf
            strReq = strReq & "<generateShippingLabelsPDF>true</generateShippingLabelsPDF>" & vbLf
            strReq = strReq & "<numberOfLabelsPerShipment xsi:type=" & dq & "xsd:string" & dq & ">" & Val(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText) & "</numberOfLabelsPerShipment>" & vbLf
            strReq = strReq & "<labelStartingPosition xsi:type=" & dq & "xsd:string" & dq & ">1</labelStartingPosition>" & vbLf
            strReq = strReq & "<labelFormat xsi:type=" & dq & "yrc1:LabelFormat" & dq & ">CONT_4X6</labelFormat>" & vbLf
            'AVERY_5164
            strReq = strReq & "<generateProLabelsPDF>true</generateProLabelsPDF>" & vbLf
            strReq = strReq & "<proLabelBorders>false</proLabelBorders>" & vbLf
            strReq = strReq & "<proLabelsPerPage xsi:type=" & dq & "xsd:string" & dq & ">1</proLabelsPerPage>" & vbLf
            strReq = strReq & "</bolLabelPDF>" & vbLf
            strReq = strReq & "</submitBOLRequest>" & vbLf
            strReq = strReq & "</yrc:submitBOL>" & vbLf
            strReq = strReq & "</soapenv:Body>" & vbLf
            strReq = strReq & "</soapenv:Envelope>"

            strReq = removeSplcharactersXML(strReq)
            'try
            '{
            '    string mydocpath1 = lookupfolder & "\Processweaver\\BackUp";


            '    using (System.IO.StreamWriter outfile =
            '      new System.IO.StreamWriter(mydocpath1 + @"\ShipYRC3.xml"))
            '    {
            '        outfile.Write(strReq);
            '    }
            '}
            'catch (Exception ex)
            '{
            '}
            'ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(Function() True)

            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                    sw.WriteLine(" BOL Request Prepared.")
                End Using
            Catch ex1 As Exception
            End Try
            ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(AddressOf customValidation)

            Dim myRequest As HttpWebRequest = Nothing

            'myRequest = (HttpWebRequest)HttpWebRequest.Create("https://mytest.yrc.com/dynamic/national/webservice/YRCSecureBOL");
            'myRequest = DirectCast(HttpWebRequest.Create("https://mytest.yrc.com/dynamic/national/webservice/YRCSecureBOL"), HttpWebRequest)
            myRequest = DirectCast(HttpWebRequest.Create(MyXML.GetElementsByTagName("BOLURL")(0).InnerText), HttpWebRequest)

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
                    myRequest.Proxy = pry

                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                            sw.WriteLine("Assigned Proxy to  BOL Request : " & proxyaddress & "     " & portno)
                        End Using
                    Catch ex1 As Exception
                    End Try
                End If
            Catch ex As Exception
            End Try



            ' myRequest.Credentials = new NetworkCredential("fanning1", "honeywell");
            myRequest.Credentials = New NetworkCredential(MyXML.GetElementsByTagName("Username")(0).InnerText, MyXML.GetElementsByTagName("Password")(0).InnerText)
            myRequest.PreAuthenticate = True
            ' myRequest.Credentials = new NetworkCredential("fanning1", "honeywell");
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.Headers.Add("SOAPAction", "http://my.yrc.com/national/WebServices/2009/01/31/YRCSecureBOL.wsdl/YRCSecureBOL")
            myRequest.ContentType = "text/xml;charset=utf-8"
            'application/x-www-form-urlencoded";              
            'Create post stream 
            Dim strxml As [String] = strReq
            Dim RequestStream As Stream = myRequest.GetRequestStream()
            Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(strxml)
            RequestStream.Write(SomeBytes, 0, SomeBytes.Length)

            RequestStream.Close()
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                    sw.WriteLine("Sending BOL Request over : " & MyXML.GetElementsByTagName("BOLURL")(0).InnerText)
                End Using
            Catch ex1 As Exception
            End Try

            'Send request and get response 
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Try
                Dim myResponse As HttpWebResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'Get the stream. 
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As New StreamReader(ReceiveStream, encode)
                    'Read the result 
                    Dim Result As [String] = readStream.ReadToEnd()
                    strResponse = Result
                    Result = Result.Replace("env:", "")
                    'Result = Result.Replace("v3:", "");
                    Dim MyXMLBOLDocument As System.Xml.XmlDocument = Nothing
                    MyXMLBOLDocument = New System.Xml.XmlDocument()
                    MyXMLBOLDocument.LoadXml(Result)
                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                            sw.WriteLine("Got BOL Response" & vbCrLf & Result)
                        End Using
                    Catch ex1 As Exception
                    End Try
                    Dim faultstring As [String] = ""

                    Try
                        'FileStream fs1 = new FileStream(filepath, FileMode.Open, FileAccess.Read);

                        Dim xmldoc1 As System.Xml.XmlDocument = Nothing
                        xmldoc1 = New XmlDocument()
                        xmldoc1.LoadXml(Result)
                        ' Dim xmlnode1 As XmlNodeList = Nothing
                        'xmlnode1 = xmldoc1.GetElementsByTagName("faultstring")
                        faultstring = xmldoc1.GetElementsByTagName("statusCode")(0).InnerText
                        'severiaty = Nothing = MyXMLDocument.SelectSingleNode("ProcessShipmentReply/severiaty").InnerText 
                    Catch ex As Exception
                    End Try

                    If faultstring = "E" Then
                        Dim sErrorMsg As [String] = ""

                        'FileStream fs2 = new FileStream(filepath , FileMode.Open, FileAccess.Read);
                        Dim xmldoc2 As System.Xml.XmlDocument = Nothing
                        xmldoc2 = New XmlDocument()
                        xmldoc2.LoadXml(Result)

                        Dim Fedex_packages_NodeList As System.Xml.XmlNodeList = Nothing
                        Fedex_packages_NodeList = xmldoc2.GetElementsByTagName("item")
                        Dim errormessage As [String] = ""
                        If Fedex_packages_NodeList.Count > 0 Then
                            For i As Integer = 0 To Fedex_packages_NodeList.Count - 1

                                errormessage = errormessage & Fedex_packages_NodeList(i).InnerText & System.Environment.NewLine
                            Next
                        End If

                        sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & "<ErrorMessage>"
                        sErrorMsg = sErrorMsg & errormessage
                        sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                        sErrorMsg = sErrorMsg & "</Error>"
                        sErrorMsg = sErrorMsg & "</ShipResult>"
                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                sw.WriteLine("Got BOL Response with error .")
                            End Using
                        Catch ex1 As Exception
                        End Try

                        Dim fso, outputFile
                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(sErrorMsg)
                        outputFile.close()
                         Return ""
                    Else
                        'Print Labels and BOL

                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                                sw.WriteLine("Label Printing Started.")
                            End Using
                        Catch ex1 As Exception
                        End Try
                        Try
                            Dim LabelErrMsg As String = ""
                            ' LabelErrMsg = PrintYRCLabel(MyXMLBOLDocument)

                            Dim strLabelPath As [String] = ""
                            strLabelPath = lookupfolder & "Shipping\"

                            Dim strThrumbPath As String = ""


                            Dim BOLimagedata As [String] = Nothing
                            Dim Labelimagedata As [String] = Nothing
                            Dim Labelimagedata1 As [String] = Nothing

                            Dim manager As New XmlNamespaceManager(MyXMLBOLDocument.NameTable)
                            manager.AddNamespace("env", "http://schemas.xmlsoap.org/soap/envelope/")
                            manager.AddNamespace("xsd", "http://www.w3.org/2001/XMLSchema")
                            manager.AddNamespace("xsi", "http://www.w3.org/2001/XMLSchema-instance")
                            manager.AddNamespace("enc", "http://schemas.xmlsoap.org/soap/encoding/")
                            manager.AddNamespace("ns0", "http://my.yrc.com/national/WebServices/2009/01/31/YRCSecureBOL.wsdl")
                            manager.AddNamespace("ns1", "http://my.yrc.com/national/WebServices/2009/01/31/YRCCommonTypes.xsd")
                            manager.AddNamespace("ns2", "http://my.yrc.com/national/WebServices/2009/01/31/YRCBolMessages.xsd")
                            manager.AddNamespace("ns3", "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd")
                            manager.AddNamespace("EncStyl", "http://schemas.xmlsoap.org/soap/encoding/")

                            ' XmlNode MyNode = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/ns2:submitBOLResponse", manager);
                            'XmlNode MyNode1 = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/xsd:base64Binary", manager);
                            ' imagename = MyNode1.InnerText.Trim();
                            Dim MyNode As XmlNode = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/ns2:submitBOLResponse/statusCode", manager)
                            Dim StatusNode As String = MyNode.InnerText.Trim()
                            Dim LTLPronumber As String = ""
                            If StatusNode = "0" Then
                                Try
                                    LTLPronumber = MyXMLBOLDocument.GetElementsByTagName("proNumber")(0).InnerText

                                Catch generatedExceptionName As Exception
                                End Try
                                Dim strLTLTrackno As String = ""
                                If LTLPronumber <> "" Then
                                    strLTLTrackno = LTLPronumber
                                End If

                                Dim query As String = "Envelope/Body/ns2:submitBOLResponse"
                                Dim nodeList As XmlNodeList = MyXMLBOLDocument.SelectNodes(query, manager)
                                Dim BOLFileName As [String] = ""
                                Dim LabelFileName As [String] = ""
                                For i As Integer = 0 To nodeList.Count - 1
                                    Try
                                        If NodeValue("BOLReport", 0) = "FALSE" Then
                                            Dim LabelID5 As XmlNode = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/xsd:base64Binary[@id='ID4']", manager)
                                            Labelimagedata = LabelID5.InnerText.Trim()

                                        Else

                                            Dim BOLID4 As XmlNode = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/xsd:base64Binary[@id='ID4']", manager)
                                            BOLimagedata = BOLID4.InnerText.Trim()

                                            BOLFileName = strLabelPath + "BOL_" & strLTLTrackno + "_" & i & ".pdf"
                                            '  String BOLFileName = strLabelPath + strLTLTrackno + ".pdf";
                                            Dim BOLbytes As Byte() = Convert.FromBase64String(BOLimagedata)
                                            Dim BOLstream As System.IO.FileStream = New FileStream(BOLFileName, FileMode.CreateNew)
                                            Dim BOLwriter As System.IO.BinaryWriter = New BinaryWriter(BOLstream)
                                            BOLwriter.Write(BOLbytes, 0, BOLbytes.Length)
                                            BOLwriter.Close()

                                            Dim LabelID5 As XmlNode = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/xsd:base64Binary[@id='ID5']", manager)
                                            Labelimagedata = LabelID5.InnerText.Trim()




                                        End If
                                    Catch ex As Exception

                                    End Try

                                    Try

                                        LabelFileName = strLabelPath + strLTLTrackno + "_" & i & ".pdf"
                                        '   String LabelFileName = strLabelPath + strLTLTrackno + ".pdf";
                                        Dim Labelbytes As Byte() = Convert.FromBase64String(Labelimagedata)
                                        'System.IO.FileStream stream = new FileStream(@lookupfolder & "file.pdf", FileMode.CreateNew);                                   
                                        Dim Labelstream As System.IO.FileStream = New FileStream(LabelFileName, FileMode.CreateNew)
                                        Dim Labelwriter As System.IO.BinaryWriter = New BinaryWriter(Labelstream)
                                        Labelwriter.Write(Labelbytes, 0, Labelbytes.Length)
                                        Labelwriter.Close()

                                    Catch ex As Exception
                                    End Try


                                    Try
                                        printstr = BOLFileName
                                        Dim sPrinterID As String = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
                                        If Not sPrinterID Is Nothing Then

                                            ''BOL Report Print
                                            If NodeValue("BOLReport", 0) = "TRUE" Or NodeValue("BOLReport", 0) = "" Then
                                                Dim BOLCount As Integer = 1
                                                Try
                                                    BOLCount = Val(NodeValue("BOLPRINT", 0))

                                                Catch ex As Exception

                                                End Try
                                                If BOLCount > 0 Then
                                                    For BOLP As Integer = 0 To BOLCount - 1
                                                        printlabel_BOL(printstr, sPrinterID)
                                                    Next
                                                Else
                                                    printlabel_BOL(printstr, sPrinterID)
                                                End If
                                            End If

                                            printlabel(LabelFileName, sPrinterID)

                                        End If
                                    Catch ex As Exception

                                    End Try
                                Next

                                Dim strBOLResRefNO As String = MyXMLBOLDocument.GetElementsByTagName("pickupReferenceNumber")(0).InnerText
                                Dim strBOLProNO As String = MyXMLBOLDocument.GetElementsByTagName("proNumber")(0).InnerText

                                Dim sErrorMsg As String = ""
                                sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
                                sErrorMsg = sErrorMsg & "<BOLReference>"
                                sErrorMsg = sErrorMsg & strBOLResRefNO
                                sErrorMsg = sErrorMsg & "</BOLReference>" + Environment.NewLine
                                sErrorMsg = sErrorMsg & "<BOLPRONumber>"
                                sErrorMsg = sErrorMsg & strBOLProNO
                                sErrorMsg = (sErrorMsg & "</BOLPRONumber>") + Environment.NewLine
                                sErrorMsg = sErrorMsg & "<FreightCost>"
                                sErrorMsg = sErrorMsg & YRCRateChgs(0).ToString()
                                sErrorMsg = (sErrorMsg & "</FreightCost>") + Environment.NewLine
                                sErrorMsg = sErrorMsg & "<DiscountCost>"
                                sErrorMsg = sErrorMsg & ""
                                sErrorMsg = (sErrorMsg & "</DiscountCost>") + Environment.NewLine
                                sErrorMsg = sErrorMsg & "</ShipResult>"


                                Dim fso, outputFile
                                fso = CreateObject("Scripting.FileSystemObject")
                                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                outputFile.Write(sErrorMsg)
                                outputFile.close()
                                 Return ""
                            Else
                                Dim Errornode As String = "Envelope/Body/ns3:StatusMessages/item"
                                Dim nodeList As XmlNodeList = MyXMLBOLDocument.SelectNodes(Errornode, manager)
                                For i As Integer = 0 To nodeList.Count - 1
                                    Dim ErrNode As XmlNode = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/ns3:StatusMessages/item", manager)
                                    LabelErrMsg = ErrNode.InnerText.Trim()
                                Next
                                Dim sErrorMsg As [String] = ""
                                sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
                                sErrorMsg = sErrorMsg & "<Error>"
                                sErrorMsg = sErrorMsg & "<ErrorMessage>"
                                sErrorMsg = sErrorMsg & LabelErrMsg
                                sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
                                sErrorMsg = sErrorMsg & "</Error>"
                                sErrorMsg = sErrorMsg & "</ShipResult>"

                                Dim fso, outputFile
                                fso = CreateObject("Scripting.FileSystemObject")
                                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                                outputFile.Write(sErrorMsg)
                                outputFile.close()
                                Return sErrorMsg
                                 Return ""
                            End If

                        Catch ex As Exception
                        End Try
                    End If
                End If
            Catch ex As Exception

            End Try

        Catch ex As Exception

            Dim sErrorMsg As [String] = ""
            sErrorMsg = (sErrorMsg & "<ShipResult>") + Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>"
            sErrorMsg = sErrorMsg & "<ErrorMessage>"
            sErrorMsg = sErrorMsg & ex.Message.ToString()
            sErrorMsg = (sErrorMsg & "</ErrorMessage>") + Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>"
            sErrorMsg = sErrorMsg & "</ShipResult>"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sErrorMsg)
            outputFile.close()
             Return ""

        End Try
        Return ""
    End Function


    Public Function PrintYRCLabel(ByVal MyXMLBOLDocument As XmlDocument) As String
        Dim ErrorMsg As [String] = ""
        ' To catch the YRC Server Error
        'MyXMLBOLDocument = new System.Xml.XmlDocument();
        'MyXMLBOLDocument.Load(lookupfolder & "\CarrierCertification13212\\YRCFreight\\YRCServerException.xml");
        Try
            Dim strLabelPath As [String] = ""
            strLabelPath = lookupfolder & "Shipping\"

            Dim strThrumbPath As String = ""


            Dim BOLimagedata As [String] = Nothing
            Dim Labelimagedata As [String] = Nothing

            Dim manager As New XmlNamespaceManager(MyXMLBOLDocument.NameTable)
            manager.AddNamespace("env", "http://schemas.xmlsoap.org/soap/envelope/")
            manager.AddNamespace("xsd", "http://www.w3.org/2001/XMLSchema")
            manager.AddNamespace("xsi", "http://www.w3.org/2001/XMLSchema-instance")
            manager.AddNamespace("enc", "http://schemas.xmlsoap.org/soap/encoding/")
            manager.AddNamespace("ns0", "http://my.yrc.com/national/WebServices/2009/01/31/YRCSecureBOL.wsdl")
            manager.AddNamespace("ns1", "http://my.yrc.com/national/WebServices/2009/01/31/YRCCommonTypes.xsd")
            manager.AddNamespace("ns2", "http://my.yrc.com/national/WebServices/2009/01/31/YRCBolMessages.xsd")
            manager.AddNamespace("ns3", "http://my.yrc.com/national/WebServices/2009/01/31/YRCBoLTypes.xsd")
            manager.AddNamespace("EncStyl", "http://schemas.xmlsoap.org/soap/encoding/")

            ' XmlNode MyNode = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/ns2:submitBOLResponse", manager);
            'XmlNode MyNode1 = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/xsd:base64Binary", manager);
            ' imagename = MyNode1.InnerText.Trim();
            Dim MyNode As XmlNode = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/ns2:submitBOLResponse/statusCode", manager)
            Dim StatusNode As String = MyNode.InnerText.Trim()
            Dim LTLPronumber As String = ""
            If StatusNode = "0" Then
                Try
                    LTLPronumber = MyXMLBOLDocument.GetElementsByTagName("proNumber")(0).InnerText


                Catch generatedExceptionName As Exception
                End Try
                Dim strLTLTrackno As String = ""
                If LTLPronumber <> "" Then
                    strLTLTrackno = LTLPronumber
                End If

                Dim query As String = "Envelope/Body/ns2:submitBOLResponse"
                Dim nodeList As XmlNodeList = MyXMLBOLDocument.SelectNodes(query, manager)
                For i As Integer = 0 To nodeList.Count - 1
                    Dim BOLID4 As XmlNode = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/xsd:base64Binary[@id='ID4']", manager)
                    BOLimagedata = BOLID4.InnerText.Trim()

                    Dim LabelID5 As XmlNode = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/xsd:base64Binary[@id='ID5']", manager)
                    Labelimagedata = LabelID5.InnerText.Trim()

                    Try
                        Dim BOLFileName As [String] = strLabelPath + strLTLTrackno + "_" & i & "_" & i & ".pdf"
                        '  String BOLFileName = strLabelPath + strLTLTrackno + ".pdf";
                        Dim BOLbytes As Byte() = Convert.FromBase64String(BOLimagedata)
                        Dim BOLstream As System.IO.FileStream = New FileStream(BOLFileName, FileMode.CreateNew)
                        Dim BOLwriter As System.IO.BinaryWriter = New BinaryWriter(BOLstream)
                        BOLwriter.Write(BOLbytes, 0, BOLbytes.Length)
                        BOLwriter.Close()


                        Dim LabelFileName As [String] = strLabelPath + strLTLTrackno + "_" & i & ".pdf"
                        '   String LabelFileName = strLabelPath + strLTLTrackno + ".pdf";
                        Dim Labelbytes As Byte() = Convert.FromBase64String(Labelimagedata)
                        'System.IO.FileStream stream = new FileStream(@lookupfolder & "file.pdf", FileMode.CreateNew);                                   
                        Dim Labelstream As System.IO.FileStream = New FileStream(LabelFileName, FileMode.CreateNew)
                        Dim Labelwriter As System.IO.BinaryWriter = New BinaryWriter(Labelstream)
                        Labelwriter.Write(Labelbytes, 0, Labelbytes.Length)

                        'String LabelFileName = strLabelPath + strLTLTrackno + "_" + i + ".JPG";
                        'byte[] base64byte = Convert.FromBase64String(Labelimagedata);
                        'FileStream obj = File.Create(LabelFileName);
                        'obj.Write(base64byte, 0, base64byte.Length);
                        'obj.Close();  
                        Labelwriter.Close()
                    Catch ex As Exception
                    End Try
                Next
            Else
                Dim Errornode As String = "Envelope/Body/ns3:StatusMessages/item"
                Dim nodeList As XmlNodeList = MyXMLBOLDocument.SelectNodes(Errornode, manager)
                For i As Integer = 0 To nodeList.Count - 1
                    Dim ErrNode As XmlNode = MyXMLBOLDocument.SelectSingleNode("Envelope/Body/ns3:StatusMessages/item", manager)

                    ErrorMsg = ErrNode.InnerText.Trim()
                Next
                Return ErrorMsg
            End If
        Catch ex As Exception
        End Try
        Return ErrorMsg
    End Function

    Function NodeValue(ByVal sNode As String, ByVal rc As Integer) As String
        Try
            Return MyXML.GetElementsByTagName(sNode)(rc).InnerText
        Catch ex As Exception
            Return ""
        End Try
    End Function
    Private Shared Function customValidation(ByVal sender As Object, ByVal cert As X509Certificate, ByVal chain As X509Chain, ByVal [error] As System.Net.Security.SslPolicyErrors) As Boolean
        Return True
    End Function

    Public Sub printlabel(ByVal strpdfname As String, ByVal printername As String)
        Try

            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub


    Public Sub RePrintlabel(ByVal strLabelPath As String, ByVal sXML As String, ByVal tar As String)
        Try
            MyXML.LoadXml(sXML)

            Dim strpdfname As String = strLabelPath & MyXML.GetElementsByTagName("TrackingNo")(0).InnerText.ToString() & "_0.pdf"
            Dim printername As String = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
            Dim strBOL As String = strLabelPath & "BOL_" & NodeValue("BOLNo", 0) & "_0.pdf"

            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")

            If NodeValue("BOLNo", 0) <> "" Then
                printlabel_BOL(strBOL, printername)
            End If

        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub


    Public Sub printlabel_BOL(ByVal strpdfname As String, ByVal printername As String)
        Try
            Dim oPS As New System.Drawing.Printing.PrinterSettings
            printername = oPS.PrinterName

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

    Public Function removeSplcharactersXML(ByVal strValue As String) As String
        strValue = strValue.Replace("&", "&amp;")
        strValue = strValue.Replace("'", "&apos;")

        Return strValue
    End Function

End Class
