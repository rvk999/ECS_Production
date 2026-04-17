Imports System
Imports ECS_Production.OLDDM
Imports System.IO
Imports System.Text
Imports System.Xml.Serialization
Imports System.Collections.Generic

Imports System.Collections
Imports System.Web.Services.Protocols
Imports ECS_Production.FedExRatesReference

Imports System.Xml
Imports System.Net

Public Class SpeedRateShop

    Public proxyurl As String = ""
    Public proxyport As Integer = 0
    Dim proxyaddress As String = ""
    Dim pno As Integer = 0
    Dim userid As String = ""
    Dim pwd As String = ""

    Public osxml As String = ""
    Public otar As String = ""

    Dim resultflag As String = ""
    Dim FinalResult As String = ""


    Public Sub getALLRates()

        Try

            Dim t1 As New Threading.Thread(AddressOf getCONWAYRates)
            t1.Start()

            Dim t2 As New Threading.Thread(AddressOf CTSPRateRequest)
            t2.Start()


            Dim t3 As New Threading.Thread(AddressOf ODgetrates)
            t3.Start()





            t1.Join()
            t2.Join()
            t3.Join()
            FinalResult = "<AllRateResponse>" & vbCrLf & FinalResult & "</AllRateResponse>"



            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & otar, True)
                objWriter.WriteLine(FinalResult)
                objWriter.Close()
            Catch ex As Exception

            End Try
            '  MsgBox(FinalResult)

            ' MsgBox("OK")
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub


    Public Sub getCONWAYRates()
        Dim sxml As String = ""
        Dim tar As String = "CONWAY_" & otar
        Try

            Try
                Dim myxml As New Xml.XmlDocument
                myxml.LoadXml(osxml)

                sxml = "<RateRequest>" & vbCrLf & myxml.GetElementsByTagName("RateRequest")(0).InnerXml & vbCrLf & "</RateRequest>"
                myxml.LoadXml(sxml)
                Try
                    userid = myxml.GetElementsByTagName("UserId")(0).InnerText
                    Dim e As Xml.XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/UserId")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception
                End Try

                Try
                    pwd = myxml.GetElementsByTagName("Password")(0).InnerText
                    Dim e As Xml.XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/Password")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception

                End Try

                Try
                    proxyaddress = myxml.GetElementsByTagName("ProxyAddress")(0).InnerText
                    Dim e As Xml.XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/ProxyAddress")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception

                End Try

                Try
                    pno = Val(myxml.GetElementsByTagName("PortNo")(0).InnerText)
                    Dim e As Xml.XmlElement
                    e = myxml.SelectSingleNode("/RateRequest/PortNo")
                    e.ParentNode.RemoveChild(e)
                Catch ex As Exception

                End Try


                sxml = myxml.InnerXml
            Catch ex As Exception

            End Try



            Dim postData As [String] = "RateRequest=" & sxml
            Dim encoding As New ASCIIEncoding()
            Dim postBuffer As Byte() = encoding.GetBytes(postData)
            Dim wReq As HttpWebRequest = DirectCast(WebRequest.Create("https://www.Con-way.com/XMLj/X-Rate"), HttpWebRequest)
            wReq.ContentType = "application/x-www-form-urlencoded"
            wReq.ContentLength = postBuffer.Length
            wReq.Method = "POST"
            wReq.Timeout = 10000
            wReq.KeepAlive = False

            Dim myCred As New NetworkCredential(userid, pwd)
            Dim myCache As New CredentialCache()
            Dim ui As New System.Uri("https://www.Con-way.com/XMLj/X-Rate")
            myCache.Add(ui, "basic", myCred)
            wReq.Credentials = myCache
            wReq.PreAuthenticate = True


            Try
                If proxyaddress <> "" Then
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    wReq.Proxy = pry
                End If
            Catch ex As Exception

            End Try

            Dim reqStream As Stream = wReq.GetRequestStream()
            reqStream.Write(postBuffer, 0, postBuffer.Length)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim wResp As HttpWebResponse = DirectCast(wReq.GetResponse(), HttpWebResponse)
            Dim respStream As Stream = wResp.GetResponseStream()
            Dim xmlReader As New System.Xml.XmlTextReader(respStream)
            Dim xmlRateQuote As New System.Xml.XmlDocument()
            xmlRateQuote.Load(xmlReader)

            'The entire XML Response String
            Dim respString As [String] = xmlRateQuote.InnerXml
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\XML\" & tar, True)
                objWriter.WriteLine(respString)
                objWriter.Close()
            Catch ex As Exception

            End Try
            Dim response As String = ""
            If xmlRateQuote.GetElementsByTagName("Error").Count > 0 Then
                'response = "<Response>" & vbCrLf
                response = response & "<Error>CONWAY : " & xmlRateQuote.GetElementsByTagName("Error")(0).InnerText & "</Error>" & vbCrLf
                'response = response & "</Response>"


                FinalResult = FinalResult & vbCrLf & response
                'Try
                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                '    objWriter.WriteLine(response)
                '    objWriter.Close()
                'Catch ex As Exception

                'End Try


            Else
                'TotalAccessorialCharges    TransitTime
                'response = "<Response>" & vbCrLf
                response = "<Carrier>CONWAY</Carrier>" & vbCrLf
                Try
                    response = response & "<SCAC>CONWAY</SCAC>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    response = response & "<DiscountFreight>" & xmlRateQuote.GetElementsByTagName("Discount")(0).InnerText & "</DiscountFreight>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    response = response & "<TotalAccessorialCharges>" & xmlRateQuote.GetElementsByTagName("TotalAccessorialCharges")(0).InnerText & "</TotalAccessorialCharges>" & vbCrLf
                Catch ex As Exception
                End Try
                Try
                    response = response & "<FinalCharge>" & xmlRateQuote.GetElementsByTagName("NetCharge")(0).InnerText & "</FinalCharge>" & vbCrLf
                Catch ex As Exception
                End Try

                Try
                    response = response & "<TransitTime>" & xmlRateQuote.GetElementsByTagName("TransitTime")(0).InnerText & "</TransitTime>" & vbCrLf
                Catch ex As Exception

                End Try
                'response = response & "</Response>"

                FinalResult = FinalResult & vbCrLf & response


                'Try
                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\CONWAY" & tar, True)
                '    objWriter.WriteLine(response)
                '    objWriter.Close()
                'Catch ex As Exception

                'End Try

            End If



        Catch ex As Exception

        End Try



    End Sub

    Public Sub ABFSRateRequest(ByVal sxml As String, ByVal tar As String)
        Try

            Dim scac As String = ""
            Dim myRequest As HttpWebRequest = Nothing
            Dim query As String = "DL=2"
            Dim myxmldoc As New Xml.XmlDocument
            myxmldoc.LoadXml(sxml)
            'Try
            '    sxml = "<CTSRequest>" & vbCrLf & myxmldoc.GetElementsByTagName("CTSRequest")(0).InnerXml & vbCrLf & "</CTSRequest>"
            '    myxmldoc.LoadXml(sxml)
            'Catch ex As Exception

            'End Try

            For i As Integer = 0 To myxmldoc.GetElementsByTagName("Query").Count - 1
                query = query & "&" & myxmldoc.GetElementsByTagName("Query")(i).InnerText
            Next

            Try
                scac = "ABF"
            Catch ex As Exception

            End Try




            Dim postData As [String] = query
            Dim encoding As New ASCIIEncoding()
            Dim postBuffer As Byte() = encoding.GetBytes(postData)
            Dim wReq As HttpWebRequest = DirectCast(WebRequest.Create("http://www.abfs.com/xml/aquotexml.asp?"), HttpWebRequest)
            wReq.ContentType = "application/x-www-form-urlencoded"
            wReq.ContentLength = postBuffer.Length
            wReq.Method = "POST"
            wReq.Timeout = 10000
            wReq.KeepAlive = False

            'Dim myCred As New NetworkCredential(userid, pwd)
            'Dim myCache As New CredentialCache()
            'Dim ui As New System.Uri("https://www.Con-way.com/XMLj/X-Rate")
            'myCache.Add(ui, "basic", myCred)
            'wReq.Credentials = myCache
            'wReq.PreAuthenticate = True


            Try
                If proxyaddress <> "" Then
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    wReq.Proxy = pry
                End If
            Catch ex As Exception

            End Try

            Dim reqStream As Stream = wReq.GetRequestStream()
            reqStream.Write(postBuffer, 0, postBuffer.Length)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim wResp As HttpWebResponse = DirectCast(wReq.GetResponse(), HttpWebResponse)
            Dim respStream As Stream = wResp.GetResponseStream()
            Dim xmlReader As New System.Xml.XmlTextReader(respStream)
            Dim xmlRateQuote As New System.Xml.XmlDocument()
            xmlRateQuote.Load(xmlReader)

            'The entire XML Response String
            Dim respString As [String] = xmlRateQuote.InnerXml

            Try
                Dim objWriter1 As New System.IO.StreamWriter(lookupfolder & "Shipping\xml\" & tar, True)
                objWriter1.WriteLine(respString)
                objWriter1.Close()
            Catch ex As Exception
            End Try

            Dim resdoc As New XmlDocument
            resdoc.LoadXml(respString)
            If resdoc.GetElementsByTagName("ERRORMESSAGE").Count > 0 Then
                Dim responseXML As String = "<ABFResponse>" & vbCrLf
                responseXML = responseXML & "<Error>" & resdoc.GetElementsByTagName("ERRORMESSAGE")(0).InnerText & "</Error>" & vbCrLf
                responseXML = responseXML & "</ABFResponse>"
                Try
                    Dim objWriter2 As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter2.WriteLine(responseXML)
                    objWriter2.Close()
                Catch ex As Exception
                End Try
            Else
                Dim responseXML As String = "<ABFResponse>" & vbCrLf


                responseXML = responseXML & "<QUOTEID>" & resdoc.GetElementsByTagName("QUOTEID")(0).InnerText & "</QUOTEID>" & vbCrLf
                responseXML = responseXML & "<CHARGE>" & resdoc.GetElementsByTagName("CHARGE")(0).InnerText & "</CHARGE>" & vbCrLf
                responseXML = responseXML & "<ADVERTISEDDUEDATE>" & resdoc.GetElementsByTagName("ADVERTISEDDUEDATE")(0).InnerText & "</ADVERTISEDDUEDATE>" & vbCrLf

                responseXML = responseXML & "<GUARANTEEDOPTIONS>" & vbCrLf
                responseXML = responseXML & resdoc.GetElementsByTagName("GUARANTEEDOPTIONS")(0).InnerXml.ToString.Replace("><", ">" & vbCrLf & "<") & vbCrLf
                responseXML = responseXML & "</GUARANTEEDOPTIONS>" & vbCrLf
                responseXML = responseXML & "</ABFResponse>"
                Try
                    Dim objWriter2 As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter2.WriteLine(responseXML)
                    objWriter2.Close()
                Catch ex As Exception
                End Try

            End If

        Catch ex As Exception
        End Try

    End Sub

    Public Sub CTSPRateRequest()
        Try
            Dim sxml As String = ""
            Dim tar As String = "CTS_" & otar
            Dim scac As String = ""
            Dim myRequest As HttpWebRequest
            Dim query As String = "action=xml"
            Dim myxmldoc As New Xml.XmlDocument
            myxmldoc.LoadXml(osxml)
            Try
                sxml = "<CTSRequest>" & vbCrLf & myxmldoc.GetElementsByTagName("CTSRequest")(0).InnerXml & vbCrLf & "</CTSRequest>"
                myxmldoc.LoadXml(sxml)
            Catch ex As Exception

            End Try

            For i As Integer = 0 To myxmldoc.GetElementsByTagName("Query").Count - 1
                query = query & "&" & myxmldoc.GetElementsByTagName("Query")(i).InnerText
            Next

            Try
                scac = myxmldoc.GetElementsByTagName("SCAC")(0).InnerText
            Catch ex As Exception

            End Try

            myRequest = CType(HttpWebRequest.Create("http://www.shipwithcts.com/cts/shiprite/rater.cfm?" & query), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "application/x-www-form-urlencoded"


            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try
                    Try
                        ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                    Catch ex1 As Exception
                    End Try
                    myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                Catch ex As Exception
                End Try

                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'Get the stream.
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    'Read the result
                    Dim Result As String = readStream.ReadToEnd()



                    Dim resdoc As New XmlDocument
                    resdoc.LoadXml(Result)

                    Try
                        Dim objWriter1 As New System.IO.StreamWriter(lookupfolder & "Shipping\xml\" & tar, True)
                        objWriter1.WriteLine(Result)
                        objWriter1.Close()

                    Catch ex As Exception

                    End Try

                    Try

                        If resdoc.GetElementsByTagName("Error")(0).InnerText = 0 Then

                            Dim flag As Integer = 0

                            For ind As Integer = 0 To resdoc.GetElementsByTagName("scac").Count - 1

                                If resdoc.GetElementsByTagName("scac")(ind).InnerText.ToUpper = scac.ToUpper Then
                                    flag = 1
                                    Try
                                        Dim lxml As New XmlDocument
                                        lxml.LoadXml("<A>" & resdoc.GetElementsByTagName("Carrier")(ind).InnerXml & "</A>")

                                        Dim sresult As String = "" '"<CTSResponse>" & vbCrLf
                                        'sresult = sresult & "<Status>Success</Status>" & vbCrLf
                                        sresult = sresult & "<Carrier>" & lxml.GetElementsByTagName("name")(0).InnerText & "</Carrier>" & vbCrLf
                                        sresult = sresult & "<SCAC>" & lxml.GetElementsByTagName("scac")(0).InnerText & "</SCAC>" & vbCrLf
                                        sresult = sresult & "<FinalCharge>" & lxml.GetElementsByTagName("finalcharge")(0).InnerText & "</FinalCharge>" & vbCrLf
                                        ' sresult = sresult & "</CTSResponse>"
                                        FinalResult = FinalResult & vbCrLf & sresult
                                        'Dim objWriter1 As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                                        'objWriter1.WriteLine(sresult)
                                        'objWriter1.Close()

                                    Catch ex As Exception

                                    End Try

                                    Exit For

                                End If

                            Next
                            Try
                                If flag = 0 Then
                                    Dim sresult As String = "" '"<CTSResponse>" & vbCrLf
                                    ' sresult = sresult & "<Status>Success</Status>" & vbCrLf
                                    For x As Integer = 0 To resdoc.GetElementsByTagName("scac").Count - 1

                                        Dim lxml As New XmlDocument
                                        lxml.LoadXml("<A>" & resdoc.GetElementsByTagName("Carrier")(x).InnerXml & "</A>")

                                        sresult = sresult & "<Carrier>" & lxml.GetElementsByTagName("name")(0).InnerText & "</Carrier>" & vbCrLf
                                        sresult = sresult & "<SCAC>" & lxml.GetElementsByTagName("scac")(0).InnerText & "</SCAC>" & vbCrLf
                                        sresult = sresult & "<FinalCharge>" & lxml.GetElementsByTagName("finalcharge")(0).InnerText & "</FinalCharge>" & vbCrLf
                                    Next

                                    FinalResult = FinalResult & vbCrLf & sresult
                                    ' sresult = sresult & "</CTSResponse>"
                                    ' FinalResult = FinalResult & sresult
                                    'Dim objWriter1 As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                                    'objWriter1.WriteLine(sresult)
                                    'objWriter1.Close()

                                End If
                            Catch ex As Exception
                            End Try

                        Else
                            Dim sresult1 As String = "" '"<CTSResponse>" & vbCrLf
                            'sresult1 = sresult1 & "<Status>Failed</Status>" & vbCrLf

                            sresult1 = sresult1 & "<Error>CTS : " & resdoc.GetElementsByTagName("Error")(0).InnerText & "</Error>" & vbCrLf
                            FinalResult = FinalResult & vbCrLf & sresult1
                            'sresult1 = sresult1 & "</CTSResponse>"
                            'FinalResult = FinalResult & sresult1
                            'Dim objWriter1 As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                            'objWriter1.WriteLine(sresult1)
                            'objWriter1.Close()

                        End If


                    Catch ex As Exception
                        'Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        'objWriter.WriteLine(Result)
                        'FinalResult = FinalResult & Result
                        'objWriter.Close()
                    End Try


                End If
            Catch ex As Exception

            End Try
        Catch ex As Exception
        End Try

    End Sub



    Public Sub ODgetrates()

        Dim sxml As String = ""
        Dim tar As String = "OLDDOMAIN_" & otar

        Dim opostalcode As String = Nothing
        Dim ocountry As String = Nothing
        Dim dpostalcode As String = Nothing
        Dim dcountry As String = Nothing
        Dim requestertype As String = "S"
        Dim user As String = Nothing
        Dim password As String = Nothing
        Dim account As String = Nothing
        Dim mexicocenter As String = Nothing
        Dim currency As String = "USD"
        Dim reference As String = Nothing


        Try

            Dim serviceobj As New ODRate_v1_0

            Dim itemobj() As Freight = Nothing
            Dim AcceObj() As Accessorial = Nothing

            Dim myxml As New Xml.XmlDocument
            myxml.LoadXml(osxml)


            Try
                sxml = "<Request>" & vbCrLf & myxml.GetElementsByTagName("Request")(0).InnerXml & vbCrLf & "</Request>"
                myxml.LoadXml(sxml)
            Catch ex As Exception

            End Try
            Try
                proxyurl = myxml.GetElementsByTagName("ProxyAddress")(0).InnerText
                proxyport = Val(myxml.GetElementsByTagName("PortNo")(0).InnerText)
            Catch ex As Exception

            End Try


            Try

                opostalcode = myxml.GetElementsByTagName("OriginPostalCode")(0).InnerText
                ocountry = myxml.GetElementsByTagName("OriginCountry")(0).InnerText

                dpostalcode = myxml.GetElementsByTagName("DestinationPostalCode")(0).InnerText
                dcountry = myxml.GetElementsByTagName("DestinationCountry")(0).InnerText

                requestertype = myxml.GetElementsByTagName("RequestorType")(0).InnerText

                user = myxml.GetElementsByTagName("User")(0).InnerText
                password = myxml.GetElementsByTagName("Password")(0).InnerText
                account = myxml.GetElementsByTagName("Account")(0).InnerText

                'mexicocenter = myxml.GetElementsByTagName("Item").Count
                currency = myxml.GetElementsByTagName("Currency")(0).InnerText
                reference = myxml.GetElementsByTagName("Reference")(0).InnerText
            Catch ex As Exception

            End Try


            Dim i As Integer = 0
            Try
                i = myxml.GetElementsByTagName("Item").Count
                ReDim Preserve itemobj(i - 1)

            Catch ex As Exception
            End Try


            If i > 0 Then
                For ind As Integer = 0 To i - 1
                    Dim s As String = "<Item>" & myxml.GetElementsByTagName("Item")(ind).InnerXml & "</Item>"
                    Dim myxmldoc As New Xml.XmlDocument
                    myxmldoc.LoadXml(s)

                    itemobj(ind) = New Freight

                    itemobj(ind).nmfcClass = myxmldoc.GetElementsByTagName("Class")(0).InnerText
                    itemobj(ind).weight = myxmldoc.GetElementsByTagName("Weight")(0).InnerText
                    itemobj(ind).length = myxmldoc.GetElementsByTagName("Length")(0).InnerText
                    itemobj(ind).width = myxmldoc.GetElementsByTagName("Width")(0).InnerText
                    itemobj(ind).height = myxmldoc.GetElementsByTagName("Height")(0).InnerText
                    itemobj(ind).handlingUnits = myxmldoc.GetElementsByTagName("HandlingUnits")(0).InnerText
                    itemobj(ind).density = myxmldoc.GetElementsByTagName("Density")(0).InnerText
                Next
            End If


            Dim j As Integer = 0




            Try
                If myxml.GetElementsByTagName("ArrivalNotification")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "ARN"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("CallForAppointment")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "CA"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try

            Try
                If myxml.GetElementsByTagName("HazardousMaterials")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "HAZ"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try



            Try
                If myxml.GetElementsByTagName("OverLengthLessThanTwentyFt")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "OVL"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("OverLengthGreaterThanTwentyFt")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "OV2"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("ResidentialPickupOrDelivery")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "RDC"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("InsidePickupOrDelivery")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "IDC"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("LiftGateService")(0).InnerText.ToUpper = "TRUE" Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "HYD"
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("CodAmount").Count > 0 Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "COD"
                    AcceObj(j).value = myxml.GetElementsByTagName("CodAmount")(0).InnerText
                    j = j + 1
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("InsuranceAmount").Count > 0 Then
                    ReDim Preserve AcceObj(j)
                    AcceObj(j) = New Accessorial
                    AcceObj(j).code = "IND"
                    AcceObj(j).value = myxml.GetElementsByTagName("InsuranceAmount")(0).InnerText
                    j = j + 1
                End If
            Catch ex As Exception
            End Try



            Try

                If proxyurl <> "" And proxyport <> 0 Then
                    Dim myProxy As System.Net.WebProxy = New System.Net.WebProxy(proxyurl, proxyport)
                    serviceobj.Proxy = myProxy
                End If

            Catch ex As Exception

            End Try

            Dim result As RateResult = serviceobj.getRateEstimate(opostalcode, ocountry, dpostalcode, dcountry, requestertype, user, password, account, itemobj, AcceObj, "", currency, reference)

            Try
                WriteReply(result, lookupfolder & "shipping\xml\" & tar)
            Catch ex As Exception

            End Try

            Dim responsexml As String = ""

            Try
                If result.errorMessages.Length > 0 Then
                    ' responsexml = "<Response>" & vbCrLf
                    For er As Integer = 0 To result.errorMessages.Length - 1
                        responsexml = responsexml & "<Error> OLD Domain : " & result.errorMessages(er) & "</Error>" & vbCrLf
                    Next
                    FinalResult = FinalResult & vbCrLf & responsexml
                    'responsexml = responsexml & "</Response>"

                    'Try
                    '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    '    objWriter.WriteLine(responsexml)
                    '    objWriter.Close()
                    'Catch ex As Exception
                    'End Try

                    Exit Sub
                End If
            Catch ex As Exception
            End Try


            Try

                responsexml = "<Carrier>OLD Domain</Carrier>" & vbCrLf '<Response>" & vbCrLf
                responsexml = responsexml & "<SCAC>ODFL</SCAC>" & vbCrLf
                responsexml = responsexml & "<FinalCharge>" & result.rateEstimate.netFreightCharge & "</FinalCharge>" & vbCrLf

                Try
                    responsexml = responsexml & "<TransitTime>" & result.destinationCitiesArray(0).serviceDays & "</TransitTime>" & vbCrLf
                Catch ex As Exception

                End Try
                'responsexml = responsexml & "</Response>"
                FinalResult = FinalResult & vbCrLf & responsexml
                'Try
                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                '    objWriter.WriteLine(responsexml)
                '    objWriter.Close()
                'Catch ex As Exception
                'End Try

            Catch ex As Exception

            End Try


        Catch ex As Exception
        End Try

    End Sub
    Public Sub WriteReply(ByVal request As RateResult, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(RateResult))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub

    Public Sub WriteRequest(ByVal request As ODRate_v1_0, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(RateResult))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub
End Class
