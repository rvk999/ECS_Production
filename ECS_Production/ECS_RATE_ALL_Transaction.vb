Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Threading
Imports System.Xml
Imports Newtonsoft.Json

Public Class ECS_RATE_ALL_Transaction
    Dim sxml As String = ""
    Public Xtar As String = ""
    Dim finalresult As String = ""
    Dim ERROR_RESPONSE As String = ""
    Public labelpath As String = ""

    Public ResultXML_PITTOHOIFreight As String = ""
    Public ResultXML_ConwayFreight As String = ""
    Public ResultXML_MainFreight As String = ""
    Public ResultXML_CHRobinsonFreight As String = ""
    Public Function ECS_RateAll(ByVal rXml As String, ByVal tar As String)
        Try
            sxml = rXml

            Xtar = tar
            Dim t1 As New Thread(AddressOf prepareConwayFreightShop)
            Dim t2 As New Thread(AddressOf preparePITTOHIOFreightShop)
            Dim t3 As New Thread(AddressOf PrepareMainFreightShop)
            Dim t4 As New Thread(AddressOf prepareCH_RobinsonreightShop)

            Dim reqXML As New XmlDocument
            reqXML.LoadXml(sxml)

            Try
                For i As Integer = 0 To reqXML.GetElementsByTagName("CarrierDetails").Count - 1
                    Dim xcarrname As String = reqXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper
                    If xcarrname = "CONWAYFREIGHT" Or xcarrname = "XPOLOGISTICS" Or xcarrname = "XPO" Or xcarrname = "XPOCONWAY" Then
                        t1.Start()
                    ElseIf xcarrname = "PITTOHIO" Then
                        t2.Start()
                    ElseIf xcarrname = "MAINFREIGHT" Then
                        t3.Start()
                    ElseIf xcarrname = "CHROBINSON" Then
                        t4.Start()
                    End If
                Next
            Catch ex As Exception
            End Try
            Try
                For i As Integer = 0 To reqXML.GetElementsByTagName("CarrierDetails").Count - 1
                    Dim xcarrname As String = reqXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper
                    If xcarrname = "CONWAYFREIGHT" Or xcarrname = "XPOLOGISTICS" Or xcarrname = "XPO" Or xcarrname = "XPOCONWAY" Then
                        t1.Join()
                    ElseIf xcarrname = "PITTOHIO" Then
                        t2.Join()
                    ElseIf xcarrname = "MAINFREIGHT" Then
                        t3.Join()
                    ElseIf xcarrname = "CHROBINSON" Then
                        t4.Join()
                    End If
                Next
            Catch ex As Exception
            End Try
            Try
                Dim conwayxml As New XmlDocument
                Try
                    conwayxml.LoadXml(ResultXML_ConwayFreight)
                Catch ex As Exception
                End Try
                Dim PITxml As New XmlDocument
                Try
                    PITxml.LoadXml(ResultXML_PITTOHOIFreight)
                Catch ex As Exception

                End Try
                Dim MainFreightxml As New XmlDocument
                Try
                    MainFreightxml.LoadXml(ResultXML_MainFreight)
                Catch ex As Exception

                End Try
                Dim CHRobinson As New XmlDocument
                Try
                    CHRobinson.LoadXml(removeSplcharactersres(ResultXML_CHRobinsonFreight))
                Catch ex As Exception

                End Try

                finalresult = "<RateShop>"
                Try
                    For I As Integer = 0 To conwayxml.GetElementsByTagName("Rate").Count - 1
                        finalresult = finalresult & conwayxml.GetElementsByTagName("Rate")(I).OuterXml
                    Next
                Catch ex As Exception
                End Try
                Try
                    For I As Integer = 0 To PITxml.GetElementsByTagName("Rate").Count - 1
                        finalresult = finalresult & PITxml.GetElementsByTagName("Rate")(I).OuterXml
                    Next
                Catch ex As Exception

                End Try
                Try
                    For I As Integer = 0 To MainFreightxml.GetElementsByTagName("Rate").Count - 1
                        finalresult = finalresult & MainFreightxml.GetElementsByTagName("Rate")(I).OuterXml
                    Next
                Catch ex As Exception
                End Try
                Try
                    For I As Integer = 0 To CHRobinson.GetElementsByTagName("Rate").Count - 1
                        finalresult = finalresult & CHRobinson.GetElementsByTagName("Rate")(I).OuterXml
                    Next
                Catch ex As Exception

                End Try
                finalresult = finalresult & "<ERROR_RESPONSE>" & removespecialcharacters(ERROR_RESPONSE) & "</ERROR_RESPONSE>"
                finalresult = finalresult & "</RateShop>"

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(finalresult)
                End Using
                Return ""
            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try
        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            sw.Write(finalresult)
        End Using
        Return ""
    End Function
    Public Function removeSplcharactersres(ByVal strvalue As String) As String
        Dim sshiptophone As String = ""
        sshiptophone = strvalue
        sshiptophone = sshiptophone.Replace("&", "&amp;")
        sshiptophone = sshiptophone.Replace("""", "&quot;")
        sshiptophone = sshiptophone.Replace("'", "&apos;")
        Return sshiptophone
    End Function
    Public Function getDate(Optional dt As String = "")

        Dim year As String = Now.Year
        Dim month As String = Now.Month
        Dim day As String = Now.Day
        Dim hr As String = Now.Hour
        Dim mi As String = Now.Minute
        Dim se As String = Now.Second
        If dt <> "" Then

            Dim s() As String = dt.Split("-")

            year = s(0)
            month = s(1)
            day = s(2)

        End If



        If month.Length < 2 Then
            month = "0" & month
        End If

        If day.Length < 2 Then
            day = "0" & day
        End If
        If Val(hr) < 10 Then
            hr = "0" & hr
        End If

        If Val(mi) < 10 Then
            mi = "0" & mi
        End If
        If Val(se) < 10 Then
            se = "0" & se
        End If

        Return year & "-" & month & "-" & day & "T" & hr & ":" & mi & ":" & se & ".0000000Z"
    End Function
    Public Function prepareCH_RobinsonreightShop()
        Dim boolCarrier = ""
        Dim CarrierDetails As New XmlDocument
        Dim description As String = ""
        Dim CarrierName As String = ""
        Dim MyXML As New XmlDocument
        MyXML.LoadXml(sxml)
        Dim TokenURL As String = ""
        Dim RateURL As String = ""
        Dim Result As String = ""
        Dim token As String = ""
        Dim Result1 As String = ""
        Dim QouteId As String = ""
        Dim totalCharge As String = ""
        Dim totalFreightCharge As String = ""
        Dim StaticServiceType As String = ""

        Dim customer As String = ""
        Try
            For i As Integer = 0 To MyXML.GetElementsByTagName("CarrierDetails").Count - 1
                If MyXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper = "CHROBINSON" Then

                    CarrierName = MyXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper
                    Try
                        '  description = reqXML.GetElementsByTagName("Description")(i).InnerText
                    Catch ex As Exception
                    End Try

                    boolCarrier = "TRUE"
                End If
            Next

            If boolCarrier = "TRUE" Then

                Try
                    For i As Integer = 0 To MyXML.GetElementsByTagName("CarrierDetails").Count - 1
                        Dim str As String = MyXML.GetElementsByTagName("CarrierDetails")(i).OuterXml
                        Dim cdxml As New XmlDocument
                        cdxml.LoadXml(str)
                        If cdxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("CHROBINSON") Then
                            CarrierDetails.LoadXml(str)
                            Exit For
                        End If
                    Next
                Catch ex As Exception

                End Try

                Dim packcount As Integer = Convert.ToInt32(MyXML.GetElementsByTagName("PackageCount")(0).InnerText)
                Dim shipFrom As New XmlDocument
                shipFrom.LoadXml(MyXML.GetElementsByTagName("Sender")(0).OuterXml)
                Dim shipTo As New XmlDocument
                shipTo.LoadXml(MyXML.GetElementsByTagName("Recipient")(0).OuterXml)
                '********* Token***********************
                Dim user As String = CarrierDetails.GetElementsByTagName("UserID")(0).InnerText
                Dim password As String = CarrierDetails.GetElementsByTagName("Password")(0).InnerText

                Try
                    TokenURL = CarrierDetails.GetElementsByTagName("TokenURL")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    If TokenURL = "" Then
                        TokenURL = System.Configuration.ConfigurationManager.AppSettings("CHRS_TOKEN")
                    End If
                Catch ex As Exception

                End Try
                If TokenURL = "" Then
                    TokenURL = "https://sandbox-api.navisphere.com/v1/oauth/token"
                End If

                Try
                    RateURL = CarrierDetails.GetElementsByTagName("RateURL")(0).InnerText
                Catch ex As Exception

                End Try
                If CarrierDetails.GetElementsByTagName("URL").Count > 0 Then
                    RateURL = CarrierDetails.GetElementsByTagName("URL")(0).InnerText
                End If
                If RateURL = "" Then
                    RateURL = System.Configuration.ConfigurationManager.AppSettings("CHRS_RATE")
                End If

                If RateURL = "" Then
                    RateURL = "https://sandbox-api.navisphere.com/v1/quotes"
                End If

                Dim LRequest1 As String = ""
                Try
                    LRequest1 = LRequest1 & "{"
                    LRequest1 = LRequest1 & """client_id""" & ": """ & user & """," & vbCrLf
                    LRequest1 = LRequest1 & """client_secret""" & ": """ & password & """," & vbCrLf
                    LRequest1 = LRequest1 & """audience""" & ": """ & "https://inavisphere.chrobinson.com" & """," & vbCrLf
                    LRequest1 = LRequest1 & """grant_type""" & ": """ & "client_credentials" & """" & vbCrLf
                    LRequest1 = LRequest1 & "}"

                    Dim strError As String = ""

                    Dim encoding As New ASCIIEncoding()
                    Dim myrequest As HttpWebRequest = CType(WebRequest.Create(TokenURL), HttpWebRequest)
                    myrequest.Method = "POST"
                    myrequest.ContentType = "application/json"

                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try


                    Dim data() As Byte
                    data = encoding.GetBytes(LRequest1)

                    myrequest.ContentLength = data.Length
                    Dim newStream As Stream = myrequest.GetRequestStream()
                    newStream.Write(data, 0, data.Length)
                    newStream.Close()
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim myresponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                    Dim ReceiveStream As Stream

                    If myresponse.StatusCode = HttpStatusCode.OK Or myresponse.StatusCode = HttpStatusCode.Created Then
                        ReceiveStream = myresponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                        Dim responseXML As String = ""
                        responseXML = readStream.ReadToEnd()
                        responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                        Dim myjsonresult As XmlDocument = New XmlDocument()
                        Try
                            myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                            Result = myjsonresult.InnerXml
                        Catch ex As Exception
                            Result = responseXML
                        End Try
                    End If
                    Dim tokenxml As New XmlDocument
                    tokenxml.LoadXml(Result)
                    token = tokenxml.GetElementsByTagName("access_token")(0).InnerText
                Catch ex As Exception
                    ERROR_RESPONSE = ERROR_RESPONSE & "CH_Robinson Error is  : " & ex.Message.ToString & Environment.NewLine
                    'ResultXML_CHRobinsonFreight = "<Response><Error>" & ex3.Message & "</Error></Response>"
                    Return ""
                    ResultXML_CHRobinsonFreight = ""
                End Try

                '***** rate Request ********************
                Dim LRequest2 As String = ""
                LRequest2 = LRequest2 & "{" & vbCrLf
                LRequest2 = LRequest2 & """items""" & ":" & " [" & vbCrLf
                For i As Integer = 0 To packcount - 1
                    LRequest2 = LRequest2 & "{" & vbCrLf
                    If MyXML.GetElementsByTagName("Description")(i).InnerText <> "" Then
                        LRequest2 = LRequest2 & """description""" & ": """ & MyXML.GetElementsByTagName("Description")(i).InnerText & """," & vbCrLf
                    End If

                    If MyXML.GetElementsByTagName("Class")(i).InnerText <> "" Then
                        LRequest2 = LRequest2 & """freightClass""" & ": " & MyXML.GetElementsByTagName("Class")(i).InnerText & "," & vbCrLf
                    End If

                    LRequest2 = LRequest2 & """actualWeight""" & ": " & MyXML.GetElementsByTagName("WeightValue")(i).InnerText & "," & vbCrLf

                    If MyXML.GetElementsByTagName("WeightUnits")(i).InnerText.ToUpper.Contains("KG") Then
                        LRequest2 = LRequest2 & """weightUnit""" & ": """ & "KILOGRAMS" & """," & vbCrLf
                    Else
                        LRequest2 = LRequest2 & """weightUnit""" & ": """ & "POUNDS" & """," & vbCrLf
                    End If
                    Try
                        If MyXML.GetElementsByTagName("Length")(i).InnerText <> "" Then
                            LRequest2 = LRequest2 & """length""" & ": " & MyXML.GetElementsByTagName("Length")(i).InnerText & "," & vbCrLf
                            LRequest2 = LRequest2 & """width""" & ": " & MyXML.GetElementsByTagName("Width")(i).InnerText & "," & vbCrLf
                            LRequest2 = LRequest2 & """height""" & ": " & MyXML.GetElementsByTagName("Height")(i).InnerText & "," & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If MyXML.GetElementsByTagName("DimensionUnit")(i).InnerText.ToUpper.Contains("IN") Then
                            LRequest2 = LRequest2 & """linearUnit""" & ": ""Inches""," & vbCrLf
                        Else
                            LRequest2 = LRequest2 & """linearUnit""" & ": ""Centimeters""," & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        LRequest2 = LRequest2 & """pallets""" & ": " & MyXML.GetElementsByTagName("PalletCount")(i).InnerText & "," & vbCrLf ' MyXml.GetElementsByTagName("PackageCount")(i).InnerText
                    Catch ex As Exception
                        '    LRequest2 = LRequest2 & """pallets""" & ": " & "1" & "," & vbCrLf ' MyXml.GetElementsByTagName("PackageCount")(i).InnerText
                    End Try
                    '  LRequest2 = LRequest2 & """pallets""" & ": " & "1" & "," & vbCrLf ' MyXml.GetElementsByTagName("PackageCount")(i).InnerText
                    LRequest2 = LRequest2 & """pieces""" & ": " & MyXML.GetElementsByTagName("NumberOfBoxes")(i).InnerText & "," & vbCrLf

                    'LRequest2 = LRequest2 & """palletSpaces""" & ": " & MyXml.GetElementsByTagName("Description")(i).InnerText & "," & vbCrLf
                    'LRequest2 = LRequest2 & """volume""" & ": " & MyXml.GetElementsByTagName("Description")(i).InnerText & "," & vbCrLf
                    'LRequest2 = LRequest2 & """volumeUnit""" & ": """ & MyXml.GetElementsByTagName("Description")(i).InnerText & """," & vbCrLf
                    'LRequest2 = LRequest2 & """density""" & ": " & MyXml.GetElementsByTagName("Description")(i).InnerText & "," & vbCrLf
                    'LRequest2 = LRequest2 & """linearSpace""" & ": " & MyXml.GetElementsByTagName("Description")(i).InnerText & "," & vbCrLf

                    'LRequest2 = LRequest2 & """declaredValue""" & ": " & MyXml.GetElementsByTagName("DeclaredValue")(i).InnerText & "," & vbCrLf
                    Try
                        If Double.Parse(MyXML.GetElementsByTagName("DeclaredValue")(i).InnerText) > 0 Then
                            LRequest2 = LRequest2 & """declaredValue""" & ": " & MyXML.GetElementsByTagName("DeclaredValue")(i).InnerText & "," & vbCrLf
                        Else
                            '   LRequest2 = LRequest2 & """declaredValue""" & ": " & "0" & "," & vbCrLf
                        End If
                    Catch ex As Exception
                        'LRequest2 = LRequest2 & """declaredValue""" & ": " & "0" & "," & vbCrLf
                    End Try
                    If MyXML.GetElementsByTagName("PackageType")(i).InnerText <> "" Then
                        Dim strLpackType As String = ""
                        Dim strLpackTypeCode As String = ""
                        Try
                            strLpackType = MyXML.GetElementsByTagName("PackageType")(i).InnerText.ToString()
                            '  strLpackTypeCode = MyXml.GetElementsByTagName("LPackTypeCode")(i).InnerText.ToString()
                            If strLpackType.ToUpper.Contains("PALLET") Then
                                strLpackTypeCode = "PLT"
                            ElseIf strLpackType.ToUpper.Contains("CRATE") Then
                                strLpackTypeCode = "CRT"
                            ElseIf strLpackType.ToUpper.Contains("DRUM") Then
                                strLpackTypeCode = "DRM"
                            ElseIf strLpackType.ToUpper.Contains("TOTE") Then
                                strLpackTypeCode = "TOT"
                            ElseIf strLpackType.ToUpper.Contains("ROLL") Then
                                strLpackTypeCode = "ROL"
                            ElseIf strLpackType.ToUpper.Contains("BOX") Then
                                strLpackTypeCode = "BOX"
                            Else
                                strLpackTypeCode = "PLT"
                            End If
                        Catch ex As Exception
                            strLpackTypeCode = "PLT"
                        End Try
                        LRequest2 = LRequest2 & """packagingCode""" & ": """ & strLpackTypeCode & """," & vbCrLf
                    End If

                    Try
                        LRequest2 = LRequest2 & """productCode""" & ": """ & MyXML.GetElementsByTagName("Description")(i).InnerText & """," & vbCrLf
                    Catch ex As Exception

                    End Try
                    Try
                        LRequest2 = LRequest2 & """productName""" & ": """ & MyXML.GetElementsByTagName("Description")(i).InnerText & """," & vbCrLf
                    Catch ex As Exception

                    End Try

                    'LRequest2 = LRequest2 & """temperatureSensitive""" & ": """ & "Dry" & """," & vbCrLf
                    'LRequest2 = LRequest2 & """temperatureUnit""" & ": """ & "Fahrenheit" & """," & vbCrLf
                    'LRequest2 = LRequest2 & """unitsPerPallet""" & ": " & "36" & "," & vbCrLf
                    'LRequest2 = LRequest2 & """unitWeight""" & ": " & "14" & "," & vbCrLf
                    'LRequest2 = LRequest2 & """unitVolume""" & ": " & "3" & "," & vbCrLf
                    Try
                        If MyXML.GetElementsByTagName("isStackable")(i).InnerText.Trim() <> "" Then
                            LRequest2 = LRequest2 & """isStackable""" & ": """ & MyXML.GetElementsByTagName("isStackable")(i).InnerText & """," & vbCrLf & """," & vbCrLf
                        End If
                    Catch ex As Exception

                    End Try
                    'LRequest2 = LRequest2 & """isOverWeightOverDimensional""" & ": """ & "False" & """," & vbCrLf
                    'LRequest2 = LRequest2 & """isUsedGood""" & ": """ & "False" & """," & vbCrLf
                    LRequest2 = LRequest2 & """isHazardous""" & ": """ & "False" & """" & vbCrLf
                    If i = packcount - 1 Then
                        LRequest2 = LRequest2 & "}" & vbCrLf
                    Else
                        LRequest2 = LRequest2 & "}" & "," & vbCrLf
                    End If

                Next

                LRequest2 = LRequest2 & "]" & "," & vbCrLf
                LRequest2 = LRequest2 & """origin""" & ":" & "{" & vbCrLf
                LRequest2 = LRequest2 & """locationName""" & ": """ & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & """," & vbCrLf
                LRequest2 = LRequest2 & """address1""" & ": """ & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & """," & vbCrLf
                Try
                    If shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText.Trim() <> "" Then
                        LRequest2 = LRequest2 & """address2""" & ": """ & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText.Trim() & """," & vbCrLf
                    End If
                Catch ex As Exception

                End Try
                Try
                    If shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText.Trim() <> "" Then
                        LRequest2 = LRequest2 & """address3""" & ": """ & shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText & """," & vbCrLf
                    End If
                Catch ex As Exception

                End Try

                LRequest2 = LRequest2 & """city""" & ": """ & shipFrom.GetElementsByTagName("City")(0).InnerText & """," & vbCrLf
                LRequest2 = LRequest2 & """stateProvinceCode""" & ": """ & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & """," & vbCrLf
                LRequest2 = LRequest2 & """countryCode""" & ": """ & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & """," & vbCrLf
                LRequest2 = LRequest2 & """postalCode""" & ": """ & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & " ""," & vbCrLf
                LRequest2 = LRequest2 & """latitude""" & ": " & "31.717096" & "," & vbCrLf
                LRequest2 = LRequest2 & """longitude""" & ": " & "-99.132553" & "," & vbCrLf
                Try
                    LRequest2 = LRequest2 & """isResidential""" & ": """ & MyXML.GetElementsByTagName("ResidentialPickup")(0).InnerText & """," & vbCrLf
                Catch ex As Exception
                    LRequest2 = LRequest2 & """isResidential""" & ": """ & "False" & """," & vbCrLf
                End Try
                LRequest2 = LRequest2 & """specialRequirement""" & ": " & "{" & vbCrLf
                Try
                    LRequest2 = LRequest2 & """liftGate""" & ": """ & MyXML.GetElementsByTagName("LiftGatePickup")(0).InnerText & """," & vbCrLf
                Catch ex As Exception
                    LRequest2 = LRequest2 & """liftGate""" & ": """ & "False" & """," & vbCrLf
                End Try
                Try
                    LRequest2 = LRequest2 & """insidePickup""" & ": """ & MyXML.GetElementsByTagName("InsidePickup")(0).InnerText & """," & vbCrLf
                Catch ex As Exception
                    LRequest2 = LRequest2 & """insidePickup""" & ": """ & "False" & """," & vbCrLf
                End Try
                Try
                    LRequest2 = LRequest2 & """residentialNonCommercial""" & ": """ & MyXML.GetElementsByTagName("ResidentialPickup")(0).InnerText & """" & vbCrLf
                Catch ex As Exception
                    LRequest2 = LRequest2 & """residentialNonCommercial""" & ": """ & "False" & """" & vbCrLf
                End Try
                'LRequest2 = LRequest2 & """insidePickup""" & ": """ & MyXML.GetElementsByTagName("InsidePickup")(0).InnerText & """," & vbCrLf
                'LRequest2 = LRequest2 & """insideDelivery""" & ": """ & MyXML.GetElementsByTagName("InsideDelivery")(0).InnerText & """," & vbCrLf
                'LRequest2 = LRequest2 & """residentialNonCommercial""" & ": """ & "False" & """," & vbCrLf
                'LRequest2 = LRequest2 & """limitedAccess""" & ": """ & MyXML.GetElementsByTagName("LimitedAccessPickup")(0).InnerText & """," & vbCrLf
                'LRequest2 = LRequest2 & """tradeShoworConvention""" & ": """ & MyXML.GetElementsByTagName("TradeShowPickup")(0).InnerText & """," & vbCrLf
                'LRequest2 = LRequest2 & """constructionSite""" & ": """ & MyXML.GetElementsByTagName("ConstructionSideDelivery")(0).InnerText & """," & vbCrLf
                'LRequest2 = LRequest2 & """dropOffAtCarrierTerminal""" & ": """ & "False" & """," & vbCrLf
                'LRequest2 = LRequest2 & """pickupAtCarrierTerminal""" & ": """ & "False" & """" & vbCrLf
                LRequest2 = LRequest2 & "}" & vbCrLf
                LRequest2 = LRequest2 & "}" & "," & vbCrLf
                LRequest2 = LRequest2 & """destination""" & ": " & "{" & vbCrLf
                LRequest2 = LRequest2 & """locationName""" & ": """ & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & """," & vbCrLf
                LRequest2 = LRequest2 & """address1""" & ": """ & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & """," & vbCrLf
                Try
                    If shipTo.GetElementsByTagName("StreetLine2")(0).InnerText.Trim() <> "" Then
                        LRequest2 = LRequest2 & """address2""" & ": """ & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & """," & vbCrLf
                    End If
                Catch ex As Exception

                End Try
                Try
                    If shipTo.GetElementsByTagName("StreetLine3")(0).InnerText.Trim() <> "" Then
                        LRequest2 = LRequest2 & """address3""" & ": """ & shipTo.GetElementsByTagName("StreetLine3")(0).InnerText & """," & vbCrLf
                    End If
                Catch ex As Exception

                End Try

                LRequest2 = LRequest2 & """city""" & ": """ & shipTo.GetElementsByTagName("City")(0).InnerText & """," & vbCrLf
                LRequest2 = LRequest2 & """stateProvinceCode""" & ": """ & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & """," & vbCrLf
                LRequest2 = LRequest2 & """countryCode""" & ": """ & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & """," & vbCrLf
                LRequest2 = LRequest2 & """postalCode""" & ": """ & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & """," & vbCrLf
                ' LRequest2 = LRequest2 & """latitude""" & ": " & "31.717096" & "," & vbCrLf
                'LRequest2 = LRequest2 & """longitude""" & ": " & "-99.132553" & "," & vbCrLf
                Try
                    LRequest2 = LRequest2 & """isResidential""" & ": """ & MyXML.GetElementsByTagName("ResidentialDelivery")(0).InnerText & """," & vbCrLf
                Catch ex As Exception
                    LRequest2 = LRequest2 & """isResidential""" & ": """ & "False" & """," & vbCrLf
                End Try

                ' LRequest2 = LRequest2 & """isResidential""" & ": """ & "False" & """," & vbCrLf
                LRequest2 = LRequest2 & """specialRequirement""" & ": " & "{" & vbCrLf
                Try
                    LRequest2 = LRequest2 & """liftGate""" & ": """ & MyXML.GetElementsByTagName("LiftGateDelivery")(0).InnerText & """," & vbCrLf
                Catch ex As Exception
                    LRequest2 = LRequest2 & """liftGate""" & ": """ & "False" & """," & vbCrLf
                End Try
                Try
                    LRequest2 = LRequest2 & """insideDelivery""" & ": """ & MyXML.GetElementsByTagName("InsideDelivery")(0).InnerText & """," & vbCrLf
                Catch ex As Exception
                    LRequest2 = LRequest2 & """insideDelivery""" & ": """ & "False" & """," & vbCrLf
                End Try
                Try
                    LRequest2 = LRequest2 & """residentialNonCommercial""" & ": """ & MyXML.GetElementsByTagName("ResidentialDelivery")(0).InnerText & """" & vbCrLf
                Catch ex As Exception
                    LRequest2 = LRequest2 & """residentialNonCommercial""" & ": """ & "False" & """" & vbCrLf
                End Try
                'LRequest2 = LRequest2 & """insidePickup""" & ": """ & MyXML.GetElementsByTagName("InsidePickup")(0).InnerText & """," & vbCrLf
                'LRequest2 = LRequest2 & """insideDelivery""" & ": """ & MyXML.GetElementsByTagName("InsideDelivery")(0).InnerText & """," & vbCrLf
                'LRequest2 = LRequest2 & """residentialNonCommercial""" & ": """ & "False" & """," & vbCrLf
                'LRequest2 = LRequest2 & """limitedAccess""" & ": """ & MyXML.GetElementsByTagName("LimitedAccessPickup")(0).InnerText & """," & vbCrLf
                'LRequest2 = LRequest2 & """tradeShoworConvention""" & ": """ & MyXML.GetElementsByTagName("TradeShowPickup")(0).InnerText & """," & vbCrLf
                'LRequest2 = LRequest2 & """constructionSite""" & ": """ & MyXML.GetElementsByTagName("ConstructionSideDelivery")(0).InnerText & """," & vbCrLf
                'LRequest2 = LRequest2 & """dropOffAtCarrierTerminal""" & ": """ & "False" & """," & vbCrLf
                'LRequest2 = LRequest2 & """pickupAtCarrierTerminal""" & ": """ & "False" & """" & vbCrLf
                LRequest2 = LRequest2 & "}" & vbCrLf
                LRequest2 = LRequest2 & "}" & "," & vbCrLf
                LRequest2 = LRequest2 & """shipDate""" & ": """ & getDate(MyXML.GetElementsByTagName("ShipDate")(0).InnerText) & """," & vbCrLf '"2018-07-10T20:30:00.0000000Z" 
                LRequest2 = LRequest2 & """customerCode""" & ": """ & CarrierDetails.GetElementsByTagName("AccountNumber")(0).InnerText & """," & vbCrLf
                Try
                    LRequest2 = LRequest2 & """platform""" & ": """ & MyXML.GetElementsByTagName("platform")(0).InnerText & """," & vbCrLf
                Catch ex As Exception

                End Try
                Try
                    LRequest2 = LRequest2 & """transactionId""" & ": """ & MyXML.GetElementsByTagName("transactionId")(0).InnerText & """," & vbCrLf
                Catch ex As Exception

                End Try
                ' LRequest2 = LRequest2 & """declaredValue""" & ": " & MyXML.GetElementsByTagName("AccountNumber")(0).InnerText & "," & vbCrLf
                LRequest2 = LRequest2 & """transportModes""" & ": " & "[" & vbCrLf
                LRequest2 = LRequest2 & "{" & vbCrLf
                LRequest2 = LRequest2 & """mode""" & ": """ & "LTL" & """" & vbCrLf

                'End Try
                Dim NonContractService As String = "FALSE"
                Try
                    NonContractService = MyXML.GetElementsByTagName("NonContractService")(0).InnerText.ToUpper
                Catch ex As Exception

                End Try

                Try
                    If NonContractService = "TRUE" Then
                        LRequest2 = LRequest2 & "}" & vbCrLf
                        StaticServiceType = CarrierDetails.GetElementsByTagName("ServiceType")(0).InnerText.ToUpper
                    Else
                        StaticServiceType = ""
                        LRequest2 = LRequest2 & "}," & vbCrLf
                        LRequest2 = LRequest2 & "{" & vbCrLf
                        LRequest2 = LRequest2 & """mode""" & ": """ & "TL" & """" & vbCrLf
                        LRequest2 = LRequest2 & "}" & vbCrLf
                    End If
                Catch ex As Exception

                End Try


                LRequest2 = LRequest2 & "]" & "" & vbCrLf
                '    LRequest2 = LRequest2 & """referenceNumbers""" & ": " & "[" & vbCrLf
                '    LRequest2 = LRequest2 & "{" & vbCrLf
                '    LRequest2 = LRequest2 & """type""" & ": """ & "MBOL" & """," & vbCrLf
                'LRequest2 = LRequest2 & """value""" & ": """ & "54971564" & """" & vbCrLf
                'LRequest2 = LRequest2 & "}" & vbCrLf
                '    LRequest2 = LRequest2 & "]" & vbCrLf
                LRequest2 = LRequest2 & "}"




                Dim encoding1 As New ASCIIEncoding()
                Dim strError1 As String = ""
                Try
                    Dim objRequest1 As HttpWebRequest
                    objRequest1 = CType(HttpWebRequest.Create(RateURL), HttpWebRequest) '"https://sandbox-api.navisphere.com/v1/quotes"
                    objRequest1.Headers.Add("Authorization", "Bearer " & token)
                    objRequest1.Method = "POST"
                    objRequest1.ContentType = "application/json"
                    Dim data1() As Byte
                    data1 = encoding1.GetBytes(LRequest2)
                    objRequest1.ContentLength = data1.Length
                    Dim newStream1 As Stream = objRequest1.GetRequestStream()
                    newStream1.Write(data1, 0, data1.Length)
                    newStream1.Close()
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    Dim objResponse1 As HttpWebResponse = CType(objRequest1.GetResponse(), HttpWebResponse)
                    Dim encode As Encoding
                    Dim ReceiveStream1 As Stream
                    If objResponse1.StatusCode = HttpStatusCode.OK Or objResponse1.StatusCode = HttpStatusCode.Created Then
                        ReceiveStream1 = objResponse1.GetResponseStream()
                        encode = System.Text.Encoding.GetEncoding("utf-8")
                        Dim readStream1 As StreamReader = New StreamReader(ReceiveStream1, encode)
                        Dim responseXML1 As String = ""
                        responseXML1 = readStream1.ReadToEnd()
                        responseXML1 = "{ ""rootNode"": {" + responseXML1.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                        Dim myjsonresult1 As XmlDocument = New XmlDocument()

                        Try
                            myjsonresult1 = DirectCast(JsonConvert.DeserializeXmlNode(responseXML1), XmlDocument)
                            Result1 = myjsonresult1.InnerXml
                        Catch ex As Exception
                            Result1 = responseXML1
                        End Try
                    End If
                    Dim MYRESXML As New XmlDocument
                    MYRESXML.LoadXml(Result1)
                    Try
                        Dim ratelist As XmlNodeList = MYRESXML.SelectNodes("rootNode/quoteSummaries")
                        If ratelist.Count > 0 Then
                            Dim rateliststring As [String]() = New [String](Integer.Parse(ratelist.Count) - 1) {}
                            Dim scac As [String]() = New [String](Integer.Parse(ratelist.Count) - 1) {}
                            Dim QouteId1 As [String]() = New [String](Integer.Parse(ratelist.Count) - 1) {}
                            Dim minimumTransitDays As [String]() = New [String](Integer.Parse(ratelist.Count) - 1) {}
                            ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<RateShop>"
                            For i As Integer = 0 To ratelist.Count - 1
                                Dim Freightcost As Double = 0
                                Try
                                    Freightcost = Double.Parse(ratelist(i).SelectSingleNode("totalCharge").InnerText)
                                Catch ex As Exception
                                End Try
                                Dim totalAccessorialCharge As Double = 0
                                Try
                                    totalAccessorialCharge = Double.Parse(ratelist(i).SelectSingleNode("totalAccessorialCharge").InnerText)
                                Catch ex As Exception
                                End Try
                                Try
                                    minimumTransitDays(i) = ratelist(i).SelectSingleNode("transit/minimumTransitDays").InnerText
                                Catch ex As Exception

                                End Try
                                If Freightcost > 0 Then
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<Rate>"
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<Carrier>CHROBINSON</Carrier>"
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<AccountNumber>" & CarrierDetails.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>"
                                    Try
                                        ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<Service>" & ratelist(i).SelectSingleNode("carrier/carrierName").InnerText & "</Service>"
                                        ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<CarrierServiceCode>" & ratelist(i).SelectSingleNode("carrier/scac").InnerText & "</CarrierServiceCode>"
                                    Catch ex As Exception
                                        ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<Service>" & StaticServiceType & "</Service>"
                                        ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<CarrierServiceCode>" & StaticServiceType & "</CarrierServiceCode>"
                                    End Try
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<quoteId>" & ratelist(i).SelectSingleNode("quoteId").InnerText & "</quoteId>" & vbCrLf
                                    Try
                                        ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<transportModeType>" & ratelist(i).SelectSingleNode("transportModeType").InnerText & "</transportModeType>"
                                    Catch ex As Exception

                                    End Try
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<PublishedRate>" & Freightcost & "</PublishedRate>"
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<DiscountedRate>" & Freightcost & "</DiscountedRate>" 'transitTime ServiceDays
                                    Try
                                        ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<TotalAccessorialCharge>" & totalAccessorialCharge & "</TotalAccessorialCharge>"
                                    Catch ex As Exception

                                    End Try
                                    Dim InsideDelivery As String = "", InsidePickup As String = "", SaturdayDelivery As String = "", OverLength As String = "", Hazmat As String = ""
                                    Dim ResidentialDelivery As String = "", ResidentialPickup As String = "", LiftGateDelivery As String = "", LiftGatePickup As String = "", FreezeProtection As String = "", LimitedAccessDelivery As String = ""
                                    Dim LimitedAccessPickup As String = "", DeliveryNotification As String = "", CallbeforeDelivery As String = ""
                                    Dim fUEL As String = "", Other As String = ""
                                    Dim splrateslist As XmlNodeList = ratelist(i).SelectNodes("rates")

                                    If splrateslist.Count > 0 Then
                                        For j As Integer = 0 To splrateslist.Count - 1
                                            Try
                                                If splrateslist(j).SelectSingleNode("rateCode").InnerText.ToUpper = "LFT" Then
                                                    LiftGatePickup = splrateslist(j).SelectSingleNode("totalRate").InnerText
                                                ElseIf splrateslist(j).SelectSingleNode("rateCode").InnerText.ToUpper = "LFD" Then
                                                    LiftGateDelivery = splrateslist(j).SelectSingleNode("totalRate").InnerText
                                                ElseIf splrateslist(j).SelectSingleNode("rateCode").InnerText.ToUpper = "IPU" Then
                                                    InsidePickup = splrateslist(j).SelectSingleNode("totalRate").InnerText
                                                ElseIf splrateslist(j).SelectSingleNode("rateCode").InnerText.ToUpper = "IDL" Then
                                                    InsideDelivery = splrateslist(j).SelectSingleNode("totalRate").InnerText
                                                ElseIf splrateslist(j).SelectSingleNode("rateCode").InnerText.ToUpper = "REP" Then
                                                    ResidentialPickup = splrateslist(j).SelectSingleNode("totalRate").InnerText
                                                ElseIf splrateslist(j).SelectSingleNode("rateCode").InnerText.ToUpper = "RES" Then
                                                    ResidentialDelivery = splrateslist(j).SelectSingleNode("totalRate").InnerText
                                                ElseIf splrateslist(j).SelectSingleNode("rateCode").InnerText.ToUpper = "405" Then
                                                    fUEL = splrateslist(j).SelectSingleNode("totalRate").InnerText
                                                ElseIf splrateslist(j).SelectSingleNode("rateCode").InnerText.ToUpper = "400" Then
                                                    fUEL = splrateslist(j).SelectSingleNode("totalRate").InnerText
                                                Else
                                                    Other = splrateslist(j).SelectSingleNode("totalRate").InnerText
                                                End If

                                            Catch ex As Exception

                                            End Try
                                        Next

                                    End If
                                    '   ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<SaturdayDelivery>" & SaturdayDelivery & "</SaturdayDelivery>" & vbCrLf
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<InsideDelivery>" & InsideDelivery & "</InsideDelivery>" & vbCrLf
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<InsidePickup>" & InsidePickup & "</InsidePickup>" & vbCrLf
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<ResidentialPickup>" & ResidentialPickup & "</ResidentialPickup>" & vbCrLf
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<ResidentialDelivery>" & ResidentialDelivery & "</ResidentialDelivery>" & vbCrLf
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<LiftGateDelivery>" & LiftGateDelivery & "</LiftGateDelivery>" & vbCrLf
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<LiftGatePickup>" & LiftGatePickup & "</LiftGatePickup>" & vbCrLf
                                    '   ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<OverLength>" & OverLength & "</OverLength>" & vbCrLf
                                    'ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<Hazmat>" & Hazmat & "</Hazmat>" & vbCrLf
                                    'ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<FreezeProtection>" & FreezeProtection & "</FreezeProtection>" & vbCrLf
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<LimitedAccessPickup>" & LimitedAccessPickup & "</LimitedAccessPickup>" & vbCrLf
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<LimitedAccessDelivery>" & LimitedAccessDelivery & "</LimitedAccessDelivery>" & vbCrLf
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<Fuel>" & fUEL & "</Fuel>" & vbCrLf
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<Other>" & Other & "</Other>" & vbCrLf

                                    Try
                                        ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "<TimeinTransit>" & minimumTransitDays(i) & "</TimeinTransit>" & vbCrLf
                                    Catch ex As Exception

                                    End Try
                                    ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "</Rate>"
                                End If
                            Next

                            ResultXML_CHRobinsonFreight = ResultXML_CHRobinsonFreight & "</RateShop>"
                        End If

                    Catch ex As Exception
                        ResultXML_CHRobinsonFreight = ""
                    End Try



                Catch webExcp As System.Net.WebException
                    strError1 = webExcp.Message
                    Dim response As HttpWebResponse = webExcp.Response
                    Try
                        Using dkStream As New StreamReader(response.GetResponseStream())

                            Dim dkerror As String = dkStream.ReadToEnd()
                            ERROR_RESPONSE = ERROR_RESPONSE & "CH_Robinson Error is  : " & dkerror.ToString & Environment.NewLine
                            Return ""
                            ResultXML_CHRobinsonFreight = ""
                        End Using
                    Catch ex3 As Exception
                        ERROR_RESPONSE = ERROR_RESPONSE & "CH_Robinson Error is  : " & ex3.Message.ToString & Environment.NewLine
                        'ResultXML_CHRobinsonFreight = "<Response><Error>" & ex3.Message & "</Error></Response>"
                        Return ""
                        ResultXML_CHRobinsonFreight = ""
                    End Try

                Catch ex As Exception
                    ERROR_RESPONSE = ERROR_RESPONSE & "CH_Robinson Error is  : " & ex.Message.ToString & Environment.NewLine
                    'ResultXML_CHRobinsonFreight = "<Response><Error>" & ex3.Message & "</Error></Response>"
                    Return ""
                    ResultXML_CHRobinsonFreight = ""
                End Try
            End If
        Catch ex As Exception
            ERROR_RESPONSE = ERROR_RESPONSE & "CH_Robinson Error is  : " & ex.Message.ToString & Environment.NewLine
            'ResultXML_CHRobinsonFreight = "<Response><Error>" & ex3.Message & "</Error></Response>"
            Return ""
            ResultXML_CHRobinsonFreight = ""
        End Try
        Return ""
    End Function

    Public Function PrepareMainFreightShop(ByVal tar As String) As String
        Dim description As String = ""
        Dim CarrierName As String = ""
        Dim reqXML As New XmlDocument
        Dim Strxml As String = ""
        Dim strURL As String = ""
        Dim reqXMLDocument As New System.Xml.XmlDocument
        Dim CarrierDetails As New XmlDocument
        Dim token As String = ""
        Dim Insurance As String = ""
        Dim DeclaredValue As String = ""
        Dim RoutingType As String = ""
        Dim TransportMode As String = ""
        reqXML.LoadXml(sxml)
        tar = Xtar
        Dim boolCarrier = ""
        Try
            For i As Integer = 0 To reqXML.GetElementsByTagName("CarrierDetails").Count - 1
                If reqXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper = "MAINFREIGHT" Then

                    CarrierName = reqXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper
                    Try
                        description = reqXML.GetElementsByTagName("Description")(i).InnerText
                    Catch ex As Exception
                    End Try

                    boolCarrier = "TRUE"
                End If
            Next

            If boolCarrier = "TRUE" Then
                Try
                    For i As Integer = 0 To reqXML.GetElementsByTagName("CarrierDetails").Count - 1
                        Dim str As String = reqXML.GetElementsByTagName("CarrierDetails")(i).OuterXml
                        Dim cdxml As New XmlDocument
                        cdxml.LoadXml(str)
                        If cdxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("MAINFREIGHT") Then
                            CarrierDetails.LoadXml(str)
                            Exit For
                        End If
                    Next
                Catch ex As Exception

                End Try

                Dim strPayment As String = ""
                Dim shipFrom As New XmlDocument
                shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
                Dim shipTo As New XmlDocument
                shipTo.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml)
                Dim Origin As New XmlDocument
                Try
                    Origin.LoadXml(reqXML.GetElementsByTagName("Origin")(0).OuterXml)
                Catch ex As Exception

                End Try

                Dim SoldTo As New XmlDocument
                Try
                    SoldTo.LoadXml(reqXML.GetElementsByTagName("SoldTo")(0).OuterXml)
                Catch ex As Exception

                End Try

                Dim PaymentXml As New XmlDocument
                PaymentXml.LoadXml(reqXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)
                Dim PicupXml As New XmlDocument
                Try
                    PicupXml.LoadXml(reqXML.GetElementsByTagName("PickupInformation")(0).OuterXml)
                Catch ex As Exception

                End Try
                Dim IntXml As New XmlDocument
                Try
                    IntXml.LoadXml(reqXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
                Catch ex As Exception

                End Try


                Dim packcount As Integer = Convert.ToInt32(reqXML.GetElementsByTagName("PackageCount")(0).InnerText)
                Dim RATEURL As String = ""
                Dim SOAPActionRATEURL As String = ""
                Dim HostName As String = ""
                Try
                    RATEURL = reqXML.GetElementsByTagName("RateUrl")(0).InnerText
                Catch ex As Exception
                End Try
                Try
                    If RATEURL = "" Or RATEURL = Nothing Then
                        RATEURL = System.Configuration.ConfigurationManager.AppSettings("MAINFREIGHTRATEURL")
                    End If
                Catch ex As Exception
                End Try
                If RATEURL = "" Or RATEURL = Nothing Then
                    RATEURL = "http://webservicesuat.mainfreightusa.com/MainfreightRating/Service.svc"
                End If
                Try
                    SOAPActionRATEURL = System.Configuration.ConfigurationManager.AppSettings("MAINFREIGHTRATESOAPACTIONURL")
                Catch ex As Exception

                End Try
                If SOAPActionRATEURL = "" Or SOAPActionRATEURL Is Nothing Then
                    SOAPActionRATEURL = "http://tempuri.org/IService/RateShipment"
                End If
                Try
                    HostName = System.Configuration.ConfigurationManager.AppSettings("MAINFREIGHTHOSTNAME")
                Catch ex As Exception

                End Try
                If HostName = "" Or HostName Is Nothing Then
                    HostName = "webservicesuat.mainfreightusa.com"
                End If
                Try
                    Insurance = reqXML.GetElementsByTagName("InsuranceAmount")(0).InnerText
                Catch ex As Exception

                End Try
                If Insurance = "" Then
                    Insurance = "0"
                End If
                Try
                    DeclaredValue = reqXML.GetElementsByTagName("DeclaredValue")(0).InnerText
                Catch ex As Exception
                End Try
                Try
                    RoutingType = reqXML.GetElementsByTagName("RoutingType")(0).InnerText
                Catch ex As Exception

                End Try
                Try
                    TransportMode = reqXML.GetElementsByTagName("TransportMode")(0).InnerText
                Catch ex As Exception

                End Try
                Dim trackingno As [String]() = New [String](Integer.Parse(reqXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
                Dim freight As [String]() = New [String](Double.Parse(reqXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
                freight(0) = "0.0"
                For i As Integer = 0 To CarrierDetails.GetElementsByTagName("ServiceType").Count - 1
                    Dim strRequest As String = ""
                    Try
                        Try
                            strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:tem=""http://tempuri.org/"" xmlns:main=""http://schemas.datacontract.org/2004/07/MainfreightRating.Model.Input"">" & vbCrLf
                            strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
                            strRequest = strRequest & "<soapenv:Body>" & vbCrLf
                            strRequest = strRequest & "<tem:RateShipment>" & vbCrLf
                            strRequest = strRequest & "<tem:subscriptionKey>" & CarrierDetails.GetElementsByTagName("MeterNumber")(0).InnerText & "</tem:subscriptionKey>" & vbCrLf
                            strRequest = strRequest & "<tem:shipment>" & vbCrLf
                            strRequest = strRequest & "<main:Accessorials>" & vbCrLf
                            'strRequest = strRequest & "<main:AccessorialIn>" & vbCrLf
                            Try
                                If reqXML.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>LiftgateDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If reqXML.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>InsideDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception

                            End Try
                            Try
                                If reqXML.GetElementsByTagName("AppointmentDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>AppointmentDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("DebrisRemoval")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>DebrisRemoval</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("NotificationRequired")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>NotificationRequired</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("TwoManDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>TwoManDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("TwoManPickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>TwoManPickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("ThreeManDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>ThreeManDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("ThreeManPickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>ThreeManPickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("FourManDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>FourManDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("FourManPickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>FourManPickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("AppointmentPickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>AppointmentPickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("HazardousShipment")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>HazardousShipment</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>InsidePickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("LiftgatePickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>LiftgatePickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>LimitedAccessDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try

                            Try
                                If reqXML.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>LimitedAccessPickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try

                            Try
                                If reqXML.GetElementsByTagName("OverSizeShipment")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>OverSizeShipment</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("Packing")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>Packing</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("PalletJack")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>PalletJack</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>ResidentialPickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>ResidentialDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("Unpacking")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>Unpacking</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            ''******************************************
                            Try
                                If reqXML.GetElementsByTagName("AfterHoursDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>AfterHoursDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("AMDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>AMDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("BillOfLadingCorrectionFee")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>BillOfLadingCorrectionFee</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("CfsStationFee")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>CfsStationFee</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("CodFee")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>CodFee</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("ConventionHotelDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>ConventionHotelDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("ConventionHotelPickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>ConventionHotelPickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("CrossBorderFee")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>CrossBorderFee</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("GuaranteedDeliveryStandard")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>GuaranteedDeliveryStandard</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("HolidayDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>HolidayDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("InBondFee")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>InBondFee</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("MilitaryDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>MilitaryDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("MilitaryPickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>MilitaryPickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("OverLengthShipment")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>OverLengthShipment</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("ProtectFromFreeze")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>ProtectFromFreeze</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("ResidentialInsideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>ResidentialInsideDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("ResidentialInsidePickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>ResidentialInsidePickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>SaturdayDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("SchoolDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>SchoolDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("SchoolPickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>SchoolPickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("SortAndSegregationFee")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>SortAndSegregationFee</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("SundayDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>SundayDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("TimeSpecificDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>TimeSpecificDelivery</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If reqXML.GetElementsByTagName("TimeSpecificPickup")(0).InnerText.ToUpper() = "TRUE" Then
                                    strRequest = strRequest & "<main:AccessorialIn><main:AccessorialType>TimeSpecificPickup</main:AccessorialType></main:AccessorialIn>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            ''*********************************************************

                            'strRequest = strRequest & "</main:AccessorialIn>" & vbCrLf
                            strRequest = strRequest & "</main:Accessorials>" & vbCrLf
                            strRequest = strRequest & "<main:CustomerCode></main:CustomerCode>" & vbCrLf '" & reqXML.GetElementsByTagName("AccountNumber")(0).InnerText & "
                            strRequest = strRequest & "<main:DestinationCode></main:DestinationCode>" & vbCrLf '" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "
                            strRequest = strRequest & "<main:DestinationSite></main:DestinationSite>" & vbCrLf '" & removeSplcharactersXML(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "
                            strRequest = strRequest & "<main:DestinationCity>" & removeSplcharactersXML(shipTo.GetElementsByTagName("City")(0).InnerText) & "</main:DestinationCity>" & vbCrLf
                            strRequest = strRequest & "<main:DestinationState>" & removeSplcharactersXML(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</main:DestinationState>" & vbCrLf
                            strRequest = strRequest & "<main:DestinationZip>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</main:DestinationZip>" & vbCrLf
                            strRequest = strRequest & "<main:DestinationCountry>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</main:DestinationCountry>" & vbCrLf
                            'If EnvironmentCheck.ToUpper() = "TEST" Then
                            'strRequest = strRequest & "<main:Environment>Test</main:Environment>" & vbCrLfProduction
                            'Else
                            strRequest = strRequest & "<main:Environment>Production</main:Environment>" & vbCrLf
                            'End If

                            strRequest = strRequest & "<main:Fees>" & vbCrLf
                            Try
                                If Convert.ToDouble(Insurance) > 0 Then
                                    strRequest = strRequest & "<main:Fee>" & vbCrLf
                                    strRequest = strRequest & "<main:Amount>" & Math.Round(Convert.ToDouble(reqXML.GetElementsByTagName("InsuranceAmount")(0).InnerText)) & "</main:Amount>" & vbCrLf 'Math.Ceiling(Convert.ToDouble())
                                    strRequest = strRequest & "<main:FeeType>Insurance</main:FeeType>" & vbCrLf
                                    strRequest = strRequest & "</main:Fee>" & vbCrLf
                                End If
                            Catch ex As Exception
                            End Try
                            Try
                                If Insurance = "0" Then
                                    If Convert.ToDouble(reqXML.GetElementsByTagName("DeclaredValue")(0).InnerText) > 0 Then
                                        strRequest = strRequest & "<main:Fee>" & vbCrLf
                                        strRequest = strRequest & "<main:Amount>" & Math.Round(Convert.ToDouble(reqXML.GetElementsByTagName("DeclaredValue")(0).InnerText)) & "</main:Amount>" & vbCrLf 'Math.Ceiling(Convert.ToDouble())
                                        strRequest = strRequest & "<main:FeeType>DeclaredValue</main:FeeType>" & vbCrLf
                                        strRequest = strRequest & "</main:Fee>" & vbCrLf
                                    End If
                                End If
                            Catch ex As Exception
                            End Try
                            strRequest = strRequest & "</main:Fees>" & vbCrLf

                            strRequest = strRequest & "<main:OriginCity>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</main:OriginCity>" & vbCrLf
                            strRequest = strRequest & "<main:OriginCode></main:OriginCode>" & vbCrLf '" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "
                            strRequest = strRequest & "<main:OriginCountry>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("CountryCode")(0).InnerText) & "</main:OriginCountry>" & vbCrLf
                            strRequest = strRequest & "<main:OriginSite></main:OriginSite>" & vbCrLf '" & removeSplcharactersXML(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "
                            strRequest = strRequest & "<main:OriginState>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</main:OriginState>" & vbCrLf
                            strRequest = strRequest & "<main:OriginZip>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</main:OriginZip>" & vbCrLf
                            ''strRequest = strRequest & "<main:RequestID></main:RequestID>" & vbCrLf
                            strRequest = strRequest & "<main:RoutingType>" & RoutingType & "</main:RoutingType>" & vbCrLf
                            strRequest = strRequest & "<main:ServiceLevel>" & CarrierDetails.GetElementsByTagName("ServiceType")(i).InnerText & "</main:ServiceLevel>" & vbCrLf
                            'strRequest = strRequest & "<main:ServiceLevel>ThreeToFiveDay</main:ServiceLevel>" & vbCrLf
                            strRequest = strRequest & "<main:ShipmentDate>" & CarrierDetails.GetElementsByTagName("ShipDate")(0).InnerText & "T00:00:00</main:ShipmentDate>" & vbCrLf
                            strRequest = strRequest & "<main:ShipmentLines>" & vbCrLf
                            For j As Integer = 0 To reqXML.GetElementsByTagName("Packagedetails").Count - 1
                                Dim Packlxml As New XmlDocument
                                Packlxml.LoadXml(reqXML.GetElementsByTagName("Packagedetails")(j).OuterXml)
                                strRequest = strRequest & "<main:ShipmentLine>" & vbCrLf
                                If Packlxml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper() = "IN" Then
                                    strRequest = strRequest & "<main:Height>" & Math.Round(Convert.ToDouble(Packlxml.GetElementsByTagName("Height")(0).InnerText)) & "</main:Height>" & vbCrLf
                                    strRequest = strRequest & "<main:Length>" & Math.Round(Convert.ToDouble(Packlxml.GetElementsByTagName("Length")(0).InnerText)) & "</main:Length>" & vbCrLf
                                ElseIf Packlxml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper() = "CM" Then
                                    strRequest = strRequest & "<main:Height>" & Math.Round(Convert.ToDouble(Packlxml.GetElementsByTagName("Height")(0).InnerText) * 0.393701) & "</main:Height>" & vbCrLf
                                    strRequest = strRequest & "<main:Length>" & Math.Round(Convert.ToDouble(Packlxml.GetElementsByTagName("Length")(0).InnerText) * 0.393701) & "</main:Length>" & vbCrLf
                                End If
                                ''strRequest = strRequest & "<main:MotorClass>" + reqXML.GetElementsByTagName("Class")(0).InnerText + "</main:MotorClass>" & vbCrLf
                                strRequest = strRequest & "<main:MotorClass>" & Packlxml.GetElementsByTagName("Class")(0).InnerText & "</main:MotorClass>" & vbCrLf
                                strRequest = strRequest & "<main:NMFC>" & Packlxml.GetElementsByTagName("NMFCCode")(0).InnerText & "</main:NMFC>" & vbCrLf
                                strRequest = strRequest & "<main:Pieces>" & Packlxml.GetElementsByTagName("NumberOfBoxes")(0).InnerText & "</main:Pieces>" & vbCrLf
                                If Packlxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper() = "LB" Or Packlxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper() = "LBS" Then
                                    strRequest = strRequest & "<main:Weight>" & Math.Round(Convert.ToDouble(Packlxml.GetElementsByTagName("WeightValue")(0).InnerText)) & "</main:Weight>" & vbCrLf
                                ElseIf Packlxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper() = "KG" Or Packlxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper() = "KGS" Then
                                    strRequest = strRequest & "<main:Weight>" & Math.Round(Convert.ToDouble(Packlxml.GetElementsByTagName("WeightValue")(0).InnerText) * 2.20462) & "</main:Weight>" & vbCrLf
                                End If
                                If Packlxml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper() = "IN" Then
                                    strRequest = strRequest & "<main:Width>" & Math.Round(Convert.ToDouble(Packlxml.GetElementsByTagName("Width")(0).InnerText)) & "</main:Width>" & vbCrLf
                                ElseIf Packlxml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper() = "CM" Then
                                    strRequest = strRequest & "<main:Width>" & Math.Round(Convert.ToDouble(Packlxml.GetElementsByTagName("Width")(0).InnerText) * 0.393701) & "</main:Width>" & vbCrLf
                                End If
                                strRequest = strRequest & "</main:ShipmentLine>" & vbCrLf
                            Next
                            strRequest = strRequest & "</main:ShipmentLines>" & vbCrLf
                            strRequest = strRequest & "<main:TransportMode>" & TransportMode & "</main:TransportMode>" & vbCrLf
                            strRequest = strRequest & "</tem:shipment>" & vbCrLf
                            strRequest = strRequest & "</tem:RateShipment>" & vbCrLf
                            strRequest = strRequest & "</soapenv:Body>" & vbCrLf
                            strRequest = strRequest & "</soapenv:Envelope>" & vbCrLf

                        Catch ex As Exception
                            ResultXML_MainFreight = "<response><Rate><Carrier>MainFreight</Carrier><Error><Message>" & ex.Message & "</Message></Error></Rate></response>"
                        End Try
                        Try
                            Dim myRequest As HttpWebRequest
                            myRequest = CType(HttpWebRequest.Create(RATEURL), HttpWebRequest)
                            myRequest.PreAuthenticate = True
                            myRequest.AllowAutoRedirect = True
                            myRequest.Method = "POST"
                            myRequest.ContentType = "text/xml;charset=UTF-8"
                            myRequest.Headers.Add("SoapAction", SOAPActionRATEURL)
                            myRequest.Host = HostName
                            myRequest.KeepAlive = True

                            Dim RequestStream As Stream = myRequest.GetRequestStream()
                            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(strRequest)
                            RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                            RequestStream.Close()
                            'read the response and send it back
                            Try
                                Try
                                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                                Catch ex As Exception
                                End Try
                                Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                                If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = 201 Then
                                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                                    Dim responseXML As String = ""
                                    responseXML = readStream.ReadToEnd()
                                    Dim myjsonresult As XmlDocument = New XmlDocument()
                                    responseXML = Convert.ToString(responseXML)
                                    Try
                                        responseXML = RemoveAllNamespaces(responseXML)
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        myjsonresult.LoadXml(responseXML)
                                    Catch ex As Exception
                                    End Try

                                    Try
                                        If myjsonresult.GetElementsByTagName("Result").Count > 0 Then

                                            'RateFreight = myjsonresult.SelectSingleNode("Envelope/Body/RateShipmentResponse/RateShipmentResult/RateResults/Result/Total").InnerText.ToString
                                            'Return ""
                                            ResultXML_MainFreight = ResultXML_MainFreight & "<Rate>"
                                            ResultXML_MainFreight = ResultXML_MainFreight & "<Carrier>" & CarrierName & "</Carrier>"
                                            ResultXML_MainFreight = ResultXML_MainFreight & "<Service>" & myjsonresult.SelectSingleNode("Envelope/Body/RateShipmentResponse/RateShipmentResult/RateResults/Result/Shipment/ServiceLevel").InnerText.ToString & "</Service>"
                                            ResultXML_MainFreight = ResultXML_MainFreight & "<SCAC>" & myjsonresult.SelectSingleNode("Envelope/Body/RateShipmentResponse/RateShipmentResult/RateResults/Result/CarrierSCAC").InnerText.ToString & "</SCAC>"
                                            ResultXML_MainFreight = ResultXML_MainFreight & "<PublishedRate>" & myjsonresult.SelectSingleNode("Envelope/Body/RateShipmentResponse/RateShipmentResult/RateResults/Result/Total").InnerText.ToString & "</PublishedRate>"
                                            ResultXML_MainFreight = ResultXML_MainFreight & "<DiscountedRate>" & myjsonresult.SelectSingleNode("Envelope/Body/RateShipmentResponse/RateShipmentResult/RateResults/Result/Total").InnerText.ToString & "</DiscountedRate>" 'transitTime ServiceDays
                                            ResultXML_MainFreight = ResultXML_MainFreight & "<EstmatedTime></EstmatedTime>" & vbCrLf '" & myjsonresult.SelectSingleNode("Envelope/Body/RateShipmentResponse/RateShipmentResult/RateResults/Result/ExpirationDate").InnerText.ToString & "
                                            ResultXML_MainFreight = ResultXML_MainFreight & "</Rate>"

                                            'Return ""
                                            'ElseIf myjsonresult.GetElementsByTagName("Beyond").Count > 0 Then
                                            '    If tar.Trim().ToUpper().Contains("XCARRIER") Then
                                            '        ERROR_RESPONSE = ERROR_RESPONSE & "MainFreight Error Is  : " & myjsonresult.GetElementsByTagName("Rule")(0).InnerText & Environment.NewLine
                                            '        ResultXML_MainFreight = ""
                                            '    Else
                                            '        ResultXML_MainFreight = "<response><Rate><Carrier>MainFreight</Carrier><Error><Message>" & myjsonresult.GetElementsByTagName("Rule")(0).InnerText & "</Message></Error></Rate></response>"
                                            '    End If
                                        End If
                                    Catch ex As Exception

                                    End Try
                                    Try
                                        If myjsonresult.GetElementsByTagName("ErrorMessage")(0).InnerText <> "" Then
                                            ResultXML_MainFreight = "<response><Rate><Carrier>MainFreight</Carrier><Error><Message>" & myjsonresult.GetElementsByTagName("ErrorMessage")(0).InnerText & "</Message></Error></Rate></response>"
                                        End If
                                    Catch ex As Exception
                                    End Try
                                    Try
                                        If myjsonresult.GetElementsByTagName("RateResults")(0).InnerText = "" Then
                                            If myjsonresult.GetElementsByTagName("Beyond").Count > 0 Then
                                                ResultXML_MainFreight = "<response><Rate><Carrier>MainFreight</Carrier><Error><Message>" & myjsonresult.GetElementsByTagName("Rule")(0).InnerText & "</Message></Error></Rate></response>"
                                            End If
                                        End If
                                    Catch ex As Exception
                                    End Try

                                End If
                            Catch webExcp As System.Net.WebException
                                Dim strError As String = webExcp.Message
                                Dim response As HttpWebResponse = webExcp.Response
                                Dim dkerrorXml As XmlDocument = New XmlDocument()
                                Try
                                    Using dkStream As New StreamReader(response.GetResponseStream())
                                        Dim dkerror As String = dkStream.ReadToEnd()
                                        dkerror = Convert.ToString(dkerror)
                                        Try
                                            dkerror = RemoveAllNamespaces(dkerror)
                                        Catch ex As Exception
                                        End Try
                                        Try
                                            dkerrorXml.LoadXml(dkerror)
                                        Catch ex As Exception
                                        End Try
                                        ResultXML_MainFreight = "<response><Rate><Carrier>MainFreight</Carrier><Error><Message>" & dkerrorXml.GetElementsByTagName("faultstring")(0).InnerText & "</Message></Error></Rate></response>"
                                    End Using
                                Catch ex3 As Exception
                                    ResultXML_MainFreight = "<response><Rate><Carrier>MainFreight</Carrier><Error><Message>" & ex3.Message & "</Message></Error></Rate></response>"
                                End Try
                            Catch ex As Exception
                                ResultXML_MainFreight = "<response><Rate><Carrier>MainFreight</Carrier><Error><Message>" & ex.Message & "</Message></Error></Rate></response>"
                            End Try
                        Catch ex As Exception
                            ResultXML_MainFreight = "<response><Rate><Carrier>MainFreight</Carrier><Error><Message>" & ex.Message & "</Message></Error></Rate></response>"
                        End Try

                    Catch ex As Exception
                        ResultXML_MainFreight = "<response><Rate><Carrier>MainFreight</Carrier><Error><Message>" & ex.Message & "</Message></Error></Rate></response>"
                    End Try
                Next
                ResultXML_MainFreight = "<RateShop>" & ResultXML_MainFreight & "</RateShop>"
                ResultXML_MainFreight = ResultXML_MainFreight.Replace("&", "")
            End If
        Catch ex As Exception
            ResultXML_MainFreight = "<response><Rate><Carrier>MainFreight</Carrier><Error><Message>" & ex.Message & "</Message></Error></Rate></response>"
        End Try
        Return ""
    End Function
    Public Function removeSplcharactersXML(ByVal strvalue As String) As String
        Dim sshiptophone As String = ""
        sshiptophone = strvalue
        sshiptophone = sshiptophone.Replace("&", "&amp;")
        sshiptophone = sshiptophone.Replace("<", "&lt;")
        sshiptophone = sshiptophone.Replace(">", "&gt;")
        sshiptophone = sshiptophone.Replace("""", "&quot;")
        sshiptophone = sshiptophone.Replace("'", "&apos;")
        Return sshiptophone
    End Function

    Public Function removespecialcharacters(ByVal strvalue As String) As String
        Dim sshipto As String = ""
        sshipto = strvalue
        sshipto = sshipto.Replace("&", "")
        sshipto = sshipto.Replace("<", "")
        sshipto = sshipto.Replace(">", "")
        sshipto = sshipto.Replace("""", "")
        sshipto = sshipto.Replace("'", "")
        Return sshipto
    End Function
    Public Function prepareConwayFreightShop()
        Dim boolCarrier = ""
        Dim description As String = ""
        Try
            Dim servicecount As Integer = 0
            Dim strurl As String = ""
            Dim strIsExp As Boolean = True
            'Dim ResultXML As String = ""
            Dim strRequest As String = ""
            Dim discountcharge As String = ""
            Dim listcharge As String = ""
            Dim strfrmcntry As String = ""
            Dim strtocntry As String = ""
            Dim AccountType As String = ""
            Dim CarrierDetails As New XmlDocument
            Dim urlstring As String = ""
            Dim reqXML As New XmlDocument
            reqXML.LoadXml(sxml)
            For i As Integer = 0 To reqXML.GetElementsByTagName("CarrierDetails").Count - 1
                If reqXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper = "CONWAYFREIGHT" Or reqXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper = "XPOLOGISTICS" Or reqXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper = "XPO" Or reqXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper = "XPOCONWAY" Then

                    description = reqXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper
                    'Try
                    '    description = reqXML.GetElementsByTagName("Description")(i).InnerText
                    'Catch ex As Exception
                    'End Try
                    boolCarrier = "TRUE"
                End If
            Next

            If boolCarrier = "TRUE" Then

                Try
                    For i As Integer = 0 To reqXML.GetElementsByTagName("CarrierDetails").Count - 1
                        Dim str As String = reqXML.GetElementsByTagName("CarrierDetails")(i).OuterXml
                        Dim cdxml As New XmlDocument
                        cdxml.LoadXml(str)
                        If cdxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("CONWAY") Or cdxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("XPOLOGISTICS") Or cdxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("XPO") Or cdxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("XPOCONWAY") Then
                            CarrierDetails.LoadXml(str)
                            Exit For
                        End If
                    Next
                Catch ex As Exception

                End Try

                If CarrierDetails.GetElementsByTagName("Description").Count > 0 Then
                    description = CarrierDetails.GetElementsByTagName("Description")(0).InnerText
                End If
                If CarrierDetails.GetElementsByTagName("URL").Count > 0 Then
                    urlstring = CarrierDetails.GetElementsByTagName("URL")(0).InnerText
                End If
                If urlstring = "" Or urlstring Is Nothing Then
                    urlstring = "https://www.Con-way.com/XMLj/X-Rate"
                End If
                'CarrierDetails.LoadXml(reqXML.GetElementsByTagName("CarrierDetails")(0).OuterXml)

                Dim shipFrom As New XmlDocument
                shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
                Dim shipTo As New XmlDocument
                shipTo.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml)
                Dim Origin As New XmlDocument
                Origin.LoadXml(reqXML.GetElementsByTagName("Origin")(0).OuterXml)
                Dim SoldTo As New XmlDocument
                SoldTo.LoadXml(reqXML.GetElementsByTagName("SoldTo")(0).OuterXml)
                Dim PaymentXml As New XmlDocument
                PaymentXml.LoadXml(reqXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)
                Dim PicupXml As New XmlDocument
                PicupXml.LoadXml(reqXML.GetElementsByTagName("PickupInformation")(0).OuterXml)

                Dim IntXml As New XmlDocument
                Try
                    IntXml.LoadXml(reqXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
                Catch ex As Exception

                End Try

                Dim SplServicesXml As New XmlDocument
                SplServicesXml.LoadXml(reqXML.GetElementsByTagName("SpecialServices")(0).OuterXml)

                Dim FreightShipDetailxml As New XmlDocument
                FreightShipDetailxml.LoadXml(reqXML.GetElementsByTagName("FreightShipmentDetail")(0).OuterXml)

                Dim packagecount As Integer = Integer.Parse(reqXML.GetElementsByTagName("PackageCount")(0).InnerText)

                Dim conwayUri As New Uri(urlstring)
                Dim shipdate As String = DateTime.Parse(reqXML.GetElementsByTagName("ShipDate")(0).InnerText.ToString()).ToString("M/dd/yy")


                Try
                    If shipFrom.GetElementsByTagName("CountryCode")(0).InnerText = "CA" Then
                        strfrmcntry = "CN"
                    Else
                        strfrmcntry = shipFrom.GetElementsByTagName("CountryCode")(0).InnerText

                    End If
                    If shipTo.GetElementsByTagName("CountryCode")(0).InnerText = "CA" Then
                        strtocntry = "CN"
                    Else
                        strtocntry = shipTo.GetElementsByTagName("CountryCode")(0).InnerText

                    End If
                    Try
                        AccountType = reqXML.GetElementsByTagName("AccountType")(0).InnerText.ToString()
                    Catch ex As Exception
                        AccountType = "S"
                    End Try
                    Dim rateRequest As [String] = "<RateRequest>"
                    rateRequest = rateRequest + "<OriginZip country=""" + strfrmcntry + """>" + shipFrom.GetElementsByTagName("PostalCode")(0).InnerText + "</OriginZip>"
                    rateRequest = rateRequest + "<DestinationZip country=""" + strtocntry + """>" + shipTo.GetElementsByTagName("PostalCode")(0).InnerText + "</DestinationZip>"
                    rateRequest = rateRequest + "<CustNmbr shipcode=""" + AccountType + """>" + CarrierDetails.GetElementsByTagName("AccountNumber")(0).InnerText + "</CustNmbr>"
                    rateRequest = rateRequest + "<ChargeCode>P</ChargeCode>"
                    '  "<DiscountRate>0</DiscountRate>" +
                    rateRequest = rateRequest + "<EffectiveDate>" + shipdate + "</EffectiveDate>"
                    Dim dblTDim As [Double] = 0.0
                    Try
                        Dim packnodelist As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
                        For i As Integer = 0 To packagecount - 1
                            Try
                                rateRequest = rateRequest + "<Item>"
                                'rateRequest = rateRequest + "<CmdtyClass>" + packnodelist(i).SelectSingleNode("Class").InnerText + "</CmdtyClass>"
                                Try
                                    If packnodelist(i).SelectSingleNode("Class").InnerText <> "" Then
                                        rateRequest = rateRequest + "<CmdtyClass>" + packnodelist(i).SelectSingleNode("Class").InnerText + "</CmdtyClass>"
                                    Else
                                        rateRequest = rateRequest + "<CmdtyClass>50</CmdtyClass>"

                                    End If

                                Catch ex As Exception
                                    rateRequest = rateRequest + "<CmdtyClass>50</CmdtyClass>"
                                End Try
                                Dim weightval As Double = 0
                                Try
                                    weightval = packnodelist(i).SelectSingleNode("WeightValue").InnerText
                                Catch ex As Exception

                                End Try
                                Dim WeightUnt As String = ""
                                Try
                                    WeightUnt = packnodelist(i).SelectSingleNode("WeightUnits").InnerText.ToUpper()
                                    If WeightUnt.Contains("LB") Or WeightUnt.ToUpper() = "LB" Or WeightUnt.StartsWith("L") Then
                                        WeightUnt = "LBS"
                                    Else
                                        WeightUnt = "KGS"
                                    End If
                                Catch ex As Exception

                                End Try
                                rateRequest = rateRequest + "<Weight unit=""" + WeightUnt.ToLower() + """>" + weightval.ToString("#0") + "</Weight>"
                                'rateRequest = rateRequest + "<Dimensions>"
                                'rateRequest = rateRequest + "<Length>50</Length>"
                                'rateRequest = rateRequest + "<Width>50</Width>"
                                'rateRequest = rateRequest + "<Height>50</Height>"
                                'rateRequest = rateRequest + "</Dimensions>"
                                'rateRequest = rateRequest + "<Weight unit=""" + packnodelist(i).SelectSingleNode("WeightUnits").InnerText.ToLower() + """>" + weightval.ToString("#0") + "</Weight>"
                                rateRequest = rateRequest + "</Item>"
                            Catch ex As Exception

                            End Try

                            Dim Noofitems As Integer = 1
                            Try
                                Noofitems = packnodelist(i).SelectSingleNode("NumberOfBoxes").InnerText
                                Dim dblDim As [Double] = 0.0
                                dblDim = Convert.ToDouble(packnodelist(i).SelectSingleNode("Length").InnerText.ToString().Trim()) * Convert.ToDouble(packnodelist(i).SelectSingleNode("Width").InnerText.ToString().Trim()) * Convert.ToDouble(packnodelist(i).SelectSingleNode("Height").InnerText.ToString().Trim())
                                dblDim = dblDim / 1728
                                dblDim = Noofitems * (dblDim)
                                dblTDim = dblTDim + Math.Ceiling(dblDim).ToString()
                            Catch ex As Exception

                            End Try
                        Next
                    Catch ex As Exception

                    End Try

                    Try
                        Try
                            If (SplServicesXml.GetElementsByTagName("ExhibitionPickup")(0).InnerText.ToUpper = "TRUE") Then
                                rateRequest = rateRequest + "<Accessorial>PEO</Accessorial>"
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            If (SplServicesXml.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper = "TRUE") Then
                                rateRequest = rateRequest + "<Accessorial>RSO</Accessorial>"
                            End If
                        Catch ex As Exception

                        End Try

                        'Delivery options 
                        Try
                            If reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y") Or reqXML.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("T") Then
                                rateRequest = rateRequest + "<Accessorial>ZHM</Accessorial>"
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            If (SplServicesXml.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper = "TRUE") Then
                                rateRequest = rateRequest + "<Accessorial>OIP</Accessorial>"
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            If (SplServicesXml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper = "TRUE") Then
                                rateRequest = rateRequest + "<Accessorial>DID</Accessorial>"
                            End If
                        Catch ex As Exception

                        End Try

                        Try
                            If (SplServicesXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper = "TRUE") Then
                                rateRequest = rateRequest + "<Accessorial>RSD</Accessorial>"
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            If (SplServicesXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper = "TRUE") Then
                                rateRequest = rateRequest + "<Accessorial>DSH</Accessorial>"
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            If (SplServicesXml.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper = "TRUE") Then
                                rateRequest = rateRequest + "<Accessorial>DLG</Accessorial>"
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            If (SplServicesXml.GetElementsByTagName("LiftGatePickup")(0).InnerText.ToUpper = "TRUE") Then
                                rateRequest = rateRequest + "<Accessorial>OLG</Accessorial>"
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            If (SplServicesXml.GetElementsByTagName("ExhibitionDelivery")(0).InnerText.ToUpper = "TRUE") Then
                                rateRequest = rateRequest + "<Accessorial>PED</Accessorial>"
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            If (SplServicesXml.GetElementsByTagName("CallbeforeDelivery")(0).InnerText.ToUpper = "TRUE") Then
                                rateRequest = rateRequest + "<Accessorial>TDC</Accessorial>"
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            If (SplServicesXml.GetElementsByTagName("DeliveryNotification")(0).InnerText.ToUpper = "TRUE") Then
                                rateRequest = rateRequest + "<Accessorial>DNC</Accessorial>"
                            End If
                        Catch ex As Exception

                        End Try
                        Dim dblDiml As [Double] = 0.0
                        Try
                            Dim packnodelist1 As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
                            dblDiml = Convert.ToDouble(packnodelist1(0).SelectSingleNode("Length").InnerText.ToString().Trim()) ' * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Width").InnerText.ToString().Trim()) * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Height").InnerText.ToString().Trim())
                            dblDiml = dblDiml / 12
                            dblDiml = Math.Ceiling(dblDiml).ToString()
                        Catch ex As Exception

                        End Try

                        Try
                            If (SplServicesXml.GetElementsByTagName("OverLength")(0).InnerText.ToUpper = "TRUE") Then
                                If dblDiml >= 8 Then
                                    rateRequest = rateRequest + "<Accessorial>ELS</Accessorial>"
                                    rateRequest = rateRequest + "<ExcessiveLength>" & dblDiml & "</ExcessiveLength>"
                                End If
                            End If
                        Catch ex As Exception

                        End Try



                        rateRequest = rateRequest + "<TotalCubeVolume>" + dblTDim.ToString + "</TotalCubeVolume>"
                        'Try
                        '    If (SplServicesXml.GetElementsByTagName("OverLength")(0).InnerText.ToUpper = "TRUE") Then
                        '        If dblTDim >= 8 Then
                        '        End If
                        '        'rateRequest = rateRequest + "<TotalCubeVolume>" & dblTDim & "</TotalCubeVolume>"
                        If reqXML.GetElementsByTagName("SICCode").Count > 0 Then
                            rateRequest = rateRequest + "<SIC>" & reqXML.GetElementsByTagName("SICCode")(0).InnerText & "</SIC>"
                        End If

                        '        'rateRequest = rateRequest + "<TotalQuantity>1</TotalQuantity>"
                        '        'rateRequest = rateRequest + "<TotalLinealFeet>" & dblTDim & "</TotalLinealFeet>"
                        '        'rateRequest = rateRequest + "<MobileDevice>" & dblTDim & "</MobileDevice>"
                        '    End If
                        'Catch ex As Exception
                        'End Try
                    Catch ex As Exception

                    End Try
                    rateRequest = rateRequest + "</RateRequest>"

                    Dim postData As [String] = "RateRequest=" + rateRequest
                    Dim encoding As New ASCIIEncoding()
                    Dim postBuffer As Byte() = encoding.GetBytes(postData)

                    ' Set up the HTTP Request
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try
                    Dim wReq As HttpWebRequest = DirectCast(WebRequest.Create(urlstring), HttpWebRequest)
                    wReq.ContentType = "application/x-www-form-urlencoded"
                    wReq.ContentLength = postBuffer.Length
                    wReq.Method = "POST"
                    wReq.Timeout = 100000
                    wReq.KeepAlive = False

                    Dim myCred As New NetworkCredential(CarrierDetails.GetElementsByTagName("UserID")(0).InnerText, CarrierDetails.GetElementsByTagName("Password")(0).InnerText)
                    Dim myCache As New CredentialCache()
                    myCache.Add(conwayUri, "basic", myCred)
                    wReq.Credentials = myCache
                    wReq.PreAuthenticate = True

                    Dim reqStream As Stream = wReq.GetRequestStream()
                    reqStream.Write(postBuffer, 0, postBuffer.Length)
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception

                    End Try
                    Dim wResp As HttpWebResponse = DirectCast(wReq.GetResponse(), HttpWebResponse)
                    Dim respStream As Stream = wResp.GetResponseStream()
                    Dim xmlReader As New XmlTextReader(respStream)
                    Dim xmlRateQuote As New XmlDocument()
                    xmlRateQuote.Load(xmlReader)

                    'The entire XML Response String
                    Dim respString As [String] = xmlRateQuote.InnerXml

                    Dim errorrNodes As XmlNodeList = xmlRateQuote.GetElementsByTagName("Error")
                    If (errorrNodes.Count > 0) Then
                        Try
                            ResultXML_ConwayFreight = "<response><Rate><Carrier>Conway</Carrier><Error><Message>" & xmlRateQuote.GetElementsByTagName("Error").Item(0).InnerText & "</Message></Error></Rate></response>"
                            Return ""
                        Catch ex As Exception
                        End Try
                    Else
                        ResultXML_ConwayFreight = "<RateShop>"

                        discountcharge = xmlRateQuote.GetElementsByTagName("NetCharge").Item(0).InnerText
                        discountcharge = Double.Parse(xmlRateQuote.GetElementsByTagName("NetCharge").Item(0).InnerText)

                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<Rate>"
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<Carrier>" & description & "</Carrier>"
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<Service>Conway</Service>"
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<CarrierServiceCode>Conway</CarrierServiceCode>"
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<PublishedRate>" & discountcharge & "</PublishedRate>"
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<DiscountedRate> " & discountcharge & "</DiscountedRate>"

                        Try
                            ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<EstmatedTime>" & xmlRateQuote.GetElementsByTagName("EstDeliverDate").Item(0).InnerText & "</EstmatedTime>"
                            ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<TimeinTransit>" & xmlRateQuote.GetElementsByTagName("TransitTime").Item(0).InnerText & "</TimeinTransit>"
                        Catch ex As Exception

                        End Try
                        Dim InsideDelivery As String = "", InsidePickup As String = "", SaturdayDelivery As String = "", OverLength As String = "", Hazmat As String = ""
                        Dim ResidentialDelivery As String = "", ResidentialPickup As String = "", LiftGateDelivery As String = "", LiftGatePickup As String = "", FreezeProtection As String = "", LimitedAccessDelivery As String = ""
                        Dim LimitedAccessPickup As String = "", DeliveryNotification As String = "", CallbeforeDelivery As String = ""
                        Try
                            For Each node As XmlNode In xmlRateQuote.DocumentElement.SelectNodes("//OtherAccessorialCharges") ' or just SelectNodes("*")

                                If (node.Attributes.ItemOf("code").InnerText = "OIP") Then
                                    InsidePickup = node.InnerText
                                End If
                                If (node.Attributes.ItemOf("code").InnerText = "DID") Then
                                    InsideDelivery = node.InnerText
                                End If

                                If (node.Attributes.ItemOf("code").InnerText = "OLG") Then
                                    LiftGatePickup = node.InnerText
                                End If
                                If (node.Attributes.ItemOf("code").InnerText = "DLG") Then
                                    LiftGateDelivery = node.InnerText
                                End If

                                If (node.Attributes.ItemOf("code").InnerText = "TDC") Then
                                    CallbeforeDelivery = node.InnerText
                                End If
                                If (node.Attributes.ItemOf("code").InnerText = "DNC") Then
                                    DeliveryNotification = node.InnerText
                                End If

                                If (node.Attributes.ItemOf("code").InnerText = "RSO") Then
                                    ResidentialPickup = node.InnerText
                                End If
                                If (node.Attributes.ItemOf("code").InnerText = "RSD") Then
                                    ResidentialDelivery = node.InnerText
                                End If

                                If (node.Attributes.ItemOf("code").InnerText = "ELS") Then
                                    OverLength = node.InnerText
                                End If
                                If (node.Attributes.ItemOf("code").InnerText = "DSH") Then
                                    SaturdayDelivery = node.InnerText
                                End If
                                If (node.Attributes.ItemOf("code").InnerText = "ZHM") Then
                                    Hazmat = node.InnerText
                                End If
                            Next
                        Catch ex As Exception

                        End Try

                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<SaturdayDelivery>" & SaturdayDelivery & "</SaturdayDelivery>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<InsideDelivery>" & InsideDelivery & "</InsideDelivery>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<InsidePickup>" & InsidePickup & "</InsidePickup>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<ResidentialPickup>" & ResidentialPickup & "</ResidentialPickup>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<ResidentialDelivery>" & ResidentialDelivery & "</ResidentialDelivery>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<LiftGateDelivery>" & LiftGateDelivery & "</LiftGateDelivery>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<LiftGatePickup>" & LiftGatePickup & "</LiftGatePickup>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<OverLength>" & OverLength & "</OverLength>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<Hazmat>" & Hazmat & "</Hazmat>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<FreezeProtection>" & FreezeProtection & "</FreezeProtection>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<LimitedAccessDelivery>" & LimitedAccessDelivery & "</LimitedAccessDelivery>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<CallbeforeDelivery>" & CallbeforeDelivery & "</CallbeforeDelivery>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "<DeliveryNotification>" & DeliveryNotification & "</DeliveryNotification>" & vbCrLf
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight & "</Rate>"
                        ResultXML_ConwayFreight = ResultXML_ConwayFreight + "</RateShop>"
                        ' Return ResultXML_ConwayFreight

                    End If

                Catch ex As Exception

                End Try
            Else
                ResultXML_ConwayFreight = ""
            End If
        Catch ex As Exception
            ResultXML_ConwayFreight = "<response><Rate><Carrier>Conway</Carrier><Error><Message>" & ex.Message.ToString() & "</Message></Error></Rate></response>"
            Return ""
        End Try
        Return ""
    End Function



    Public Function preparePITTOHIOFreightShop() As String


        Dim description As String = ""

        Dim MyXml As New XmlDocument()
        MyXml.LoadXml(sxml)
        Dim myResponse As HttpWebResponse = Nothing
        Dim Result As [String], ResultXML As [String] = ""
        Dim arrDimensions As [String]() = Nothing
        Dim arrDate As [String]() = Nothing
        ' Dim dblDim As [Double] = 0.0
        Dim RateQuery As [String] = ""
        Dim FreightCost As [String] = ""
        Dim strShipResult As [String] = ""


        Dim xmlText As String = ""
        Dim xmlresponse As String = Nothing
        Dim strFromZipCode As String = "", strToZipCode = "", strFromCountry = "", strToCountry = "", strPaymentType = "", strCurrencyType = "", mexicoServiceCenter = "", requestReferenceNumber = ""

        Dim Ratexml As System.Xml.XmlDocument = Nothing
        Dim strResponse As String = ""
        Dim sErrorMsg As String = ""

        Dim reqXML As New XmlDocument
        Dim dq As String = """"
        reqXML.LoadXml(sxml)

        Dim boolCarrier = ""
        Dim urlstring As String = ""

        Try
            For i As Integer = 0 To reqXML.GetElementsByTagName("CarrierDetails").Count - 1
                If reqXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper = "PITTOHIO" Then
                    description = reqXML.GetElementsByTagName("Carrier")(i).InnerText.ToUpper
                    'Try
                    '    description = reqXML.GetElementsByTagName("Description")(i).InnerText
                    'Catch ex As Exception
                    'End Try
                    boolCarrier = "TRUE"
                End If
            Next
            If boolCarrier = "TRUE" Then
                Dim CarrierDetails As New XmlDocument
                Try
                    For i As Integer = 0 To reqXML.GetElementsByTagName("CarrierDetails").Count - 1
                        Dim str As String = reqXML.GetElementsByTagName("CarrierDetails")(i).OuterXml
                        Dim cdxml As New XmlDocument
                        cdxml.LoadXml(str)
                        If cdxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("PITTOHIO") Then
                            CarrierDetails.LoadXml(str)
                            Exit For
                        End If
                    Next
                Catch ex As Exception

                End Try
                'Else
                'End If

                If CarrierDetails.GetElementsByTagName("Description").Count > 0 Then
                    description = CarrierDetails.GetElementsByTagName("Description")(0).InnerText
                End If
                If CarrierDetails.GetElementsByTagName("URL").Count > 0 Then
                    urlstring = CarrierDetails.GetElementsByTagName("URL")(0).InnerText
                End If
                If urlstring = "" Then
                    Try
                        urlstring = System.Configuration.ConfigurationManager.AppSettings("XPITIOHO")
                    Catch ex As Exception
                    End Try
                End If
                If urlstring = "" Or urlstring Is Nothing Then
                    urlstring = "http://works.pittohio.com/mypittohio/b2bratecalc.asp?"
                End If


                Dim shipFrom As New XmlDocument
                shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
                Dim shipTo As New XmlDocument
                shipTo.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml)
                Dim Origin As New XmlDocument
                Origin.LoadXml(reqXML.GetElementsByTagName("Origin")(0).OuterXml)
                Dim SoldTo As New XmlDocument
                SoldTo.LoadXml(reqXML.GetElementsByTagName("SoldTo")(0).OuterXml)
                Dim PaymentXml As New XmlDocument
                PaymentXml.LoadXml(reqXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)
                Dim PicupXml As New XmlDocument
                PicupXml.LoadXml(reqXML.GetElementsByTagName("PickupInformation")(0).OuterXml)

                Dim IntXml As New XmlDocument
                Try
                    IntXml.LoadXml(reqXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
                Catch ex As Exception

                End Try

                Dim SplServicesXml As New XmlDocument
                SplServicesXml.LoadXml(reqXML.GetElementsByTagName("SpecialServices")(0).OuterXml)

                Dim FreightShipDetailxml As New XmlDocument
                FreightShipDetailxml.LoadXml(reqXML.GetElementsByTagName("FreightShipmentDetail")(0).OuterXml)



                Dim Packlist As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
                Dim Accessorialist As XmlNodeList = reqXML.SelectNodes("Request/Accessorials")





                RateQuery = "uid=" & CarrierDetails.GetElementsByTagName("UserID")(0).InnerText & "&"
                RateQuery = RateQuery & "pwd=" & CarrierDetails.GetElementsByTagName("Password")(0).InnerText & "&"
                RateQuery = RateQuery & "shipcity=" & shipFrom.GetElementsByTagName("City")(0).InnerText & "&"
                RateQuery = RateQuery & "shipstate=" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "&"
                RateQuery = RateQuery & "shipzip=" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "&"


                RateQuery = RateQuery & "conscity=" & shipTo.GetElementsByTagName("City")(0).InnerText & "&"
                RateQuery = RateQuery & "consstate=" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "&"
                RateQuery = RateQuery & "conszip=" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "&"

                Dim PayTerms As String = ""
                Try
                    If PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "SENDER" Then
                        PayTerms = "P"
                    ElseIf PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "RECIPIENT" Then
                        PayTerms = "I"
                    ElseIf PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "THIRDPARTY" Then
                        PayTerms = "3"
                    Else
                        PayTerms = "P"

                    End If
                Catch ex As Exception
                    PayTerms = "P"
                End Try


                RateQuery = RateQuery & "PayTerms=" & PayTerms & "&"

                RateQuery = RateQuery & "ShipDate=" & MyXml.GetElementsByTagName("ShipDate")(0).InnerText & "&"

                Try

                    Dim itemno As Integer = 1
                    For itemcount As Integer = 0 To Packlist.Count - 1

                        RateQuery = RateQuery & "Weight" & itemno & "="
                        RateQuery = RateQuery + MyXml.GetElementsByTagName("WeightValue")(itemcount).InnerText + "&"
                        RateQuery = RateQuery & "Class" & itemno & "="
                        RateQuery = RateQuery + MyXml.GetElementsByTagName("Class")(itemcount).InnerText + "&"

                        itemno += 1
                    Next

                Catch ex As Exception
                End Try

                'nmfc1 = 1234567&
                'Dim acceres = ""
                'Try
                '    If MyXml.GetElementsByTagName("CodAmount")(0).InnerText <> "" OrElse MyXml.GetElementsByTagName("ConstructionSideDelivery")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("ConventionSiteDel")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("HeatTrack")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("HeatTrackProtectFromFreeze")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("HolidayDelCharge")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("MineSiteDelivery")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("Notification")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("OverlengthFreight")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("PublicSelfStorage")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("ConstructionSiteDel")(0).InnerText.ToUpper() = "TRUE" OrElse MyXml.GetElementsByTagName("ResidentialPickUpCharge")(0).InnerText.ToUpper() = "TRUE" Then
                '        acceres = "TRUE"
                '    End If
                'Catch ex As Exception

                'End Try

                'Try
                '    If MyXml.GetElementsByTagName("HazardousMaterial")(0).InnerText.ToUpper() = "TRUE" Then
                '        acceres = "TRUE"
                '    End If
                'Catch ex As Exception

                'End Try

                'Try
                '    If acceres = "TRUE" Then
                '        RateQuery = RateQuery & "acc_res=" & MyXml.GetElementsByTagName("accres")(0).InnerText & "&"
                '    End If
                'Catch ex As Exception

                'End Try

                Try
                    If MyXml.GetElementsByTagName("CodAmount")(0).InnerText <> "" Then
                        RateQuery = RateQuery & "cod=" & MyXml.GetElementsByTagName("Cod")(0).InnerText & "&"
                    End If
                Catch ex As Exception

                End Try

                Try
                    If MyXml.GetElementsByTagName("ConstructionSiteDel")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_CSD=Y&"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("ConventionSiteDel")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_CNV=Y&"
                    End If
                Catch ex As Exception

                End Try



                Try
                    If MyXml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y") Or MyXml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("T") Then
                        ' If MyXml.GetElementsByTagName("HazardousMaterial")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_HAZ=Y&"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("HeatTrack")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_DNF=Y&"
                    End If
                Catch ex As Exception

                End Try


                Try
                    If MyXml.GetElementsByTagName("HeatTrackProtectFromFreeze")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_PFF=Y&"
                    End If

                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("HolidayDelCharge")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_HOL=Y&"
                    End If


                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_IDL=Y&"
                    End If
                Catch ex As Exception

                End Try

                Try

                    If MyXml.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_LGD=Y&"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_LAD=Y&"
                    End If
                Catch ex As Exception

                End Try
                Try

                    If MyXml.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_LAP=Y&"
                    End If


                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("MineSiteDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_MSD=Y&"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("DeliveryNotification")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_MNC=Y&"
                    End If
                Catch ex As Exception

                End Try

                ' longest dimension 

                Dim Noofitems As Integer = 1
                Dim dblTDim As [Double] = 8
                Try
                    Dim packnodelist1 As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
                    If reqXML.GetElementsByTagName("OverLength")(0).InnerText.ToUpper.ToString() = "TRUE" Then
                        For i As Integer = 0 To packnodelist1.Count - 1
                            Noofitems = packnodelist1(i).SelectSingleNode("NumberOfBoxes").InnerText
                            Dim dblDim As [Double] = 0.0
                            dblDim = Convert.ToDouble(packnodelist1(i).SelectSingleNode("Length").InnerText.ToString().Trim()) ' * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Width").InnerText.ToString().Trim()) * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Height").InnerText.ToString().Trim())
                            dblDim = dblDim / 12
                            dblDim = Noofitems * (dblDim)
                            dblDim = Math.Ceiling(dblDim).ToString()
                            If dblDim > dblTDim Then
                                dblTDim = dblDim
                            End If
                        Next
                        If dblTDim >= 8 Then
                            RateQuery = RateQuery & "Acc_OVR=Y&"
                            RateQuery = RateQuery & "frtlen=" & dblTDim & "&"
                        End If
                    End If

                Catch ex As Exception

                End Try
                'Try
                '    dblDim = Convert.ToDouble(reqXML.GetElementsByTagName("Length")(0).InnerText.ToString().Trim())
                '    dblDim = Math.Ceiling(dblDim / 12)
                'Catch ex As Exception

                'End Try
                'Try
                '    If MyXml.GetElementsByTagName("OverLength")(0).InnerText.ToUpper() = "TRUE" And dblDim >= 8 Then
                '        RateQuery = RateQuery & "Acc_OVR=Y&"
                '        RateQuery = RateQuery & "frtlen=" & dblDim & "&"
                '    End If
                'Catch ex As Exception

                'End Try
                Try
                    If MyXml.GetElementsByTagName("PublicSelfStorage")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_PSS=Y&"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_RES=Y&"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_REP=Y&"
                    End If
                Catch ex As Exception

                End Try

                Try
                    If MyXml.GetElementsByTagName("ConstructionSideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Acc_REP=Y&"
                    End If
                Catch ex As Exception

                End Try



                RateQuery = RateQuery & "test=" & CarrierDetails.GetElementsByTagName("MeterNumber")(0).InnerText & "&"


                Try
                    'HttpResponse.Redirect(RateQuery);
                    Dim myRequest As HttpWebRequest = DirectCast(HttpWebRequest.Create(urlstring & RateQuery), HttpWebRequest)
                    myRequest.AllowAutoRedirect = False
                    myRequest.Method = "GET"
                    myRequest.ContentType = "application/x-www-form-urlencoded"
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex As Exception
                    End Try
                    myResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim readStream As New StreamReader(ReceiveStream)
                    Result = readStream.ReadToEnd()
                    Dim MyXMLDocument As New System.Xml.XmlDocument()
                    MyXMLDocument.LoadXml(Result)


                    If MyXMLDocument.GetElementsByTagName("B2BRateCalc")(0).InnerText <> "" Then
                        ' System.Xml.XmlNodeList xmlnode = default(System.Xml.XmlNodeList);
                        Dim FreightXML As XmlNodeList = MyXMLDocument.SelectNodes("B2BRateCalc/Error")
                        If FreightXML.Count > 0 Then
                            ResultXML_PITTOHOIFreight = ""
                            ResultXML_PITTOHOIFreight = "<RateShop>" & Environment.NewLine
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<Rate>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<Error>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<Carrier>PITTOHIO</Carrier>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<ErrorMessage>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & FreightXML(0).SelectSingleNode("ErrorMessage").InnerText
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "</ErrorMessage>" + Environment.NewLine
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "</Error>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "</Rate>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "</RateShop>"
                            'Return strShipResult

                        Else


                            FreightCost = MyXMLDocument.GetElementsByTagName("TotalCharges")(0).InnerText

                            ResultXML_PITTOHOIFreight = ""
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<RateShop>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<Rate>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<Carrier>" & description & "</Carrier>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<Service>PITTOHIO</Service>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<CarrierServiceCode>PITTOHIO</CarrierServiceCode>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<PublishedRate>" & FreightCost & "</PublishedRate>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<DiscountedRate>" & FreightCost & "</DiscountedRate>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<TimeinTransit>" & MyXMLDocument.GetElementsByTagName("AdvertisedTransit")(0).InnerText & "</TimeinTransit>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<EstmatedTime></EstmatedTime>"

                            Dim InsideDelivery As String = "", InsidePickup As String = "", SaturdayDelivery As String = "", OverLength As String = "", Hazmat As String = ""
                            Dim ResidentialDelivery As String = "", ResidentialPickup As String = "", LiftGateDelivery As String = "", LiftGatePickup As String = "", FreezeProtection As String = "", LimitedAccessDelivery As String = ""
                            Dim LimitedAccessPickup As String = "", DeliveryNotification As String = ""

                            Try
                                If MyXMLDocument.GetElementsByTagName("LGD").Count > 0 Then
                                    LiftGateDelivery = MyXMLDocument.GetElementsByTagName("LGD")(0).InnerText
                                End If
                                If MyXMLDocument.GetElementsByTagName("MNC").Count > 0 Then
                                    DeliveryNotification = MyXMLDocument.GetElementsByTagName("MNC")(0).InnerText
                                End If
                                If MyXMLDocument.GetElementsByTagName("IDL").Count > 0 Then
                                    InsideDelivery = MyXMLDocument.GetElementsByTagName("IDL")(0).InnerText
                                End If
                                If MyXMLDocument.GetElementsByTagName("REP").Count > 0 Then
                                    ResidentialPickup = MyXMLDocument.GetElementsByTagName("REP")(0).InnerText
                                End If
                                If MyXMLDocument.GetElementsByTagName("LAP").Count > 0 Then
                                    ResidentialDelivery = MyXMLDocument.GetElementsByTagName("LAP")(0).InnerText
                                End If
                                If MyXMLDocument.GetElementsByTagName("LAP").Count > 0 Then
                                    LimitedAccessDelivery = MyXMLDocument.GetElementsByTagName("LAP")(0).InnerText
                                End If
                                If MyXMLDocument.GetElementsByTagName("LAP").Count > 0 Then
                                    LimitedAccessPickup = MyXMLDocument.GetElementsByTagName("LAP")(0).InnerText
                                End If
                                If MyXMLDocument.GetElementsByTagName("OVR").Count > 0 Then
                                    OverLength = MyXMLDocument.GetElementsByTagName("OVR")(0).InnerText
                                End If
                                If MyXMLDocument.GetElementsByTagName("HAZ").Count > 0 Then
                                    Hazmat = MyXMLDocument.GetElementsByTagName("HAZ")(0).InnerText
                                End If

                            Catch ex As Exception
                            End Try
                            Dim OtherAccessorialCharges As String = ""
                            Try
                                OtherAccessorialCharges = MyXMLDocument.GetElementsByTagName("AccessorialCharges")(0).InnerText
                            Catch ex As Exception

                            End Try

                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<SaturdayDelivery>" & SaturdayDelivery & "</SaturdayDelivery>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<InsideDelivery>" & InsideDelivery & "</InsideDelivery>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<InsidePickup>" & InsidePickup & "</InsidePickup>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<ResidentialPickup>" & ResidentialPickup & "</ResidentialPickup>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<ResidentialDelivery>" & ResidentialDelivery & "</ResidentialDelivery>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<LiftGateDelivery>" & LiftGateDelivery & "</LiftGateDelivery>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<LiftGatePickup>" & LiftGatePickup & "</LiftGatePickup>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<OverLength>" & OverLength & "</OverLength>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<Hazmat>" & Hazmat & "</Hazmat>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<FreezeProtection>" & FreezeProtection & "</FreezeProtection>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<LimitedAccessPickup>" & LimitedAccessPickup & "</LimitedAccessPickup>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<LimitedAccessDelivery>" & LimitedAccessDelivery & "</LimitedAccessDelivery>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<DeliveryNotification>" & DeliveryNotification & "</DeliveryNotification>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<OtherandSpecialServiceCharges>" & OtherAccessorialCharges & "</OtherandSpecialServiceCharges>" & vbCrLf
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "</Rate>"
                            ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "</RateShop>"
                        End If
                    End If


                Catch webExcp As System.Net.WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        ResultXML_PITTOHOIFreight = ""
                        ResultXML_PITTOHOIFreight = "<RateShop>" & Environment.NewLine
                        ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<Rate>"
                        ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<Error>"
                        ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<Carrier>PITTOHIO</Carrier>"
                        ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "<ErrorMessage>BAD Request"

                        ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "</ErrorMessage>" + Environment.NewLine
                        ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "</Error>"
                        ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "</Rate>"
                        ResultXML_PITTOHOIFreight = ResultXML_PITTOHOIFreight & "</RateShop>"
                        'Return strShipResult

                    End Using
                End Try
                'Return FreightCost

            Else
                ResultXML_PITTOHOIFreight = ""
            End If




        Catch ex As Exception

        End Try


    End Function


End Class
