Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.IO
Imports Newtonsoft.Json
Imports System.Net
Imports System.Text

Public Class GLSDEAPI_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Public Imagedata_Tags As String = ""
    Public label_image_byte_code As String = ""

    Dim Myxml As New XmlDocument()
    Dim strTrackingNo As String = ""
    Dim xlabelurl() As String = Nothing
    Public labelurldata As String = ""
    Dim ResultMs As String = ""
    Dim ServiceCode As String = ""
    Dim Servicetype() As String = Nothing
    Public Function ProcessShipment(ByVal sxml As String, ByVal tar As String) As String
        Myxml.LoadXml(sxml)
        Dim strxml As String = ""
        Try
            Dim packagecount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)

            Try
                ReDim Preserve xlabelurl(packagecount - 1)
            Catch ex As Exception
            End Try


            Dim URL As String = ""
            Dim Host As String = ""
            Try
                URL = Myxml.GetElementsByTagName("URL")(0).InnerText
                Host = Myxml.GetElementsByTagName("Host")(0).InnerText
            Catch ex As Exception
            End Try

            If URL = "" Then
                URL = "https://api-qs.gls-group.eu/public/v1/shipments"
                Host = "api-qs.gls-group.eu"
            End If


            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml) 'Recipient
            Dim Pickup As New XmlDocument
            Try
                Pickup.LoadXml(Myxml.GetElementsByTagName("PickupInformation")(0).OuterXml)
            Catch ex As Exception
            End Try

            Dim AlterShipperlist As XmlNodeList = Myxml.SelectNodes("Request/PWC/AlternativeShipper")
            Dim ReturnAddlist As XmlNodeList = Myxml.SelectNodes("Request/PWC/ReturnAddress")
            Dim AlterRecilist As XmlNodeList = Myxml.SelectNodes("Request/PWC/AlternativeRecipient")

            Try
                Servicetype = Myxml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                ServiceCode = Servicetype(1).ToString()
            Catch ex As Exception
                ServiceCode = Myxml.GetElementsByTagName("ServiceType")(0).InnerText
            End Try


            strxml = ""
            strxml = strxml & "{" & vbCrLf
            strxml = strxml & """shipperId"": """ & Myxml.GetElementsByTagName("AccountNumber")(0).InnerText & """," & vbCrLf
            If Myxml.GetElementsByTagName("ShipDate")(0).InnerText <> "" Then
                strxml = strxml & """shipmentDate"": """ & Myxml.GetElementsByTagName("ShipDate")(0).InnerText & """," & vbCrLf    ''yyyy-MM-dd
            End If
            If (Myxml.GetElementsByTagName("CustomerTransactionId")(0).InnerText <> "") Then
                strxml = strxml & """references"":[""" & Myxml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & """]," & vbCrLf
            End If

            strxml = strxml & """addresses"":" & vbCrLf
            strxml = strxml & "{" & vbCrLf
            If ServiceCode = "PickandShipService" Or ServiceCode = "PickandReturnService" Then
                strxml = strxml & """pickup"":" & vbCrLf
                strxml = strxml & "{" & vbCrLf
                strxml = strxml & """name1"":""" & Pickup.GetElementsByTagName("ContactCompany")(0).InnerText & """," & vbCrLf
                strxml = strxml & """name2"":""""," & vbCrLf
                strxml = strxml & """name3"":""""," & vbCrLf
                strxml = strxml & """street1"": """ & Myxml.GetElementsByTagName("PickupStreetLine1")(0).InnerText & """," & vbCrLf
                strxml = strxml & """country"": """ & shipTo.GetElementsByTagName("PickupCountryCode")(0).InnerText & """," & vbCrLf
                strxml = strxml & """zipCode"": """ & shipTo.GetElementsByTagName("PickupPostalCode")(0).InnerText & """," & vbCrLf
                strxml = strxml & """city"": """ & shipTo.GetElementsByTagName("PickupCity")(0).InnerText & """"

                If (Myxml.GetElementsByTagName("Contact")(0).InnerText <> "") Then
                    strxml = strxml & "," & vbCrLf & """contact"": """ & Pickup.GetElementsByTagName("Contact")(0).InnerText & """"
                End If

                If (Myxml.GetElementsByTagName("Email")(0).InnerText <> "") Then
                    strxml = strxml & "," & vbCrLf & """email"": """ & Pickup.GetElementsByTagName("Email")(0).InnerText & """"
                End If

                If (Myxml.GetElementsByTagName("Phone")(0).InnerText <> "") Then
                    strxml = strxml & "," & vbCrLf & """phone"": """ & Pickup.GetElementsByTagName("Phone")(0).InnerText & """"
                End If
                Try
                    If (Myxml.GetElementsByTagName("Mobile")(0).InnerText <> "") Then
                        strxml = strxml & "," & vbCrLf & """mobile"": """ & Pickup.GetElementsByTagName("Mobile")(0).InnerText & """"
                    End If
                Catch ex As Exception
                    strxml = strxml & "," & vbCrLf & """mobile"": """""
                End Try

                strxml = strxml & vbCrLf & "}"
            End If
            If (ServiceCode <> "PickandReturnService") Then
                If (ServiceCode = "PickandShipService") Then
                    strxml = strxml & "," & vbCrLf
                End If
                strxml = strxml & """delivery"":" & vbCrLf
                strxml = strxml & "{" & vbCrLf
                strxml = strxml & """name1"":""" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & """," & vbCrLf
                strxml = strxml & """street1"": """ & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & """," & vbCrLf
                If (shipTo.GetElementsByTagName("StreetLine2")(0).InnerText <> "") Then
                    strxml = strxml & """street2"": """ & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & """," & vbCrLf
                End If
                strxml = strxml & """country"": """ & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & """," & vbCrLf
                strxml = strxml & """zipCode"": """ & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & """," & vbCrLf
                strxml = strxml & """city"": """ & shipTo.GetElementsByTagName("City")(0).InnerText & """"

                If (Myxml.GetElementsByTagName("Contact")(0).InnerText <> "") Then
                    strxml = strxml & "," & vbCrLf & """contact"": """ & shipTo.GetElementsByTagName("Contact")(0).InnerText & """"
                End If

                If (Myxml.GetElementsByTagName("Email")(0).InnerText <> "") Then
                    strxml = strxml & "," & vbCrLf & """email"": """ & shipTo.GetElementsByTagName("Email")(0).InnerText & """"
                End If

                If (Myxml.GetElementsByTagName("Phone")(0).InnerText <> "") Then
                    strxml = strxml & "," & vbCrLf & """phone"": """ & shipTo.GetElementsByTagName("Phone")(0).InnerText & """"
                End If
                Try
                    If (Myxml.GetElementsByTagName("Mobile")(0).InnerText <> "") Then
                        strxml = strxml & "," & vbCrLf & """mobile"": """ & shipTo.GetElementsByTagName("Mobile")(0).InnerText & """"
                    End If
                Catch ex As Exception
                End Try

                strxml = strxml & vbCrLf & "}"
            End If

            If (AlterShipperlist.Count > 0) Then
                strxml = strxml & "," & vbCrLf
                strxml = strxml & """alternativeShipper"":" & vbCrLf
                strxml = strxml & "{" & vbCrLf
                strxml = strxml & """name1"": """ & AlterShipperlist(0).SelectSingleNode("CompanyName").InnerText & """," & vbCrLf
                If (AlterShipperlist(0).SelectSingleNode("ShipperName2").InnerText <> "") Then
                    strxml = strxml & """name2"":""""," & vbCrLf
                End If

                If (AlterShipperlist(0).SelectSingleNode("ShipperName3").InnerText <> "") Then
                    strxml = strxml & """name3"":""""," & vbCrLf
                End If

                strxml = strxml & """street1"": """ & AlterShipperlist(0).SelectSingleNode("StreetLine1").InnerText & """," & vbCrLf
                strxml = strxml & """country"": """ & AlterShipperlist(0).SelectSingleNode("CountryCode").InnerText & """," & vbCrLf
                strxml = strxml & """zipCode"": """ & AlterShipperlist(0).SelectSingleNode("PostalCode").InnerText & """," & vbCrLf
                strxml = strxml & """city"": """ & AlterShipperlist(0).SelectSingleNode("City").InnerText & """" & vbCrLf

                If (AlterShipperlist(0).SelectSingleNode("Contact").InnerText <> "") Then
                    strxml = strxml & "," & vbCrLf & """contact"": """ & AlterShipperlist(0).SelectSingleNode("Contact").InnerText & """"
                End If

                If (AlterShipperlist(0).SelectSingleNode("Email").InnerText <> "") Then
                    strxml = strxml & "," & vbCrLf & """email"": """ & AlterShipperlist(0).SelectSingleNode("Email").InnerText & """"
                End If

                If (AlterShipperlist(0).SelectSingleNode("Phone").InnerText <> "") Then
                    strxml = strxml & "," & vbCrLf & """phone"": """ & AlterShipperlist(0).SelectSingleNode("Phone").InnerText & """"
                End If

                Try
                    If (AlterShipperlist(0).SelectSingleNode("Mobile").InnerText <> "") Then
                        strxml = strxml & "," & vbCrLf & """mobile"": """ & AlterShipperlist(0).SelectSingleNode("Mobile").InnerText & """"
                    End If
                Catch ex As Exception
                End Try

                strxml = strxml & vbCrLf & "}"
            End If
            If ServiceCode = "ShopReturnService" Or ServiceCode = "ExchangeService" Or ServiceCode = "IntercompanyService" Then
                If (ReturnAddlist.Count > 0) Then
                    strxml = strxml & "," & vbCrLf
                    strxml = strxml & """return"":" & vbCrLf
                    strxml = strxml & "{" & vbCrLf
                    strxml = strxml & """name1"": """ & ReturnAddlist(0).SelectSingleNode("CompanyName").InnerText & """," & vbCrLf
                    If (ReturnAddlist(0).SelectSingleNode("ReturnAddName2").InnerText <> "") Then
                        strxml = strxml & """name2"":""""," & vbCrLf
                    End If

                    If (ReturnAddlist(0).SelectSingleNode("ReturnAddName3").InnerText <> "") Then
                        strxml = strxml & """name3"":""""," & vbCrLf
                    End If

                    strxml = strxml & """street1"": """ & ReturnAddlist(0).SelectSingleNode("StreetLine1").InnerText & """," & vbCrLf
                    strxml = strxml & """country"": """ & ReturnAddlist(0).SelectSingleNode("CountryCode").InnerText & """," & vbCrLf
                    strxml = strxml & """zipCode"": """ & ReturnAddlist(0).SelectSingleNode("PostalCode").InnerText & """," & vbCrLf
                    strxml = strxml & """city"": """ & ReturnAddlist(0).SelectSingleNode("City").InnerText & """"

                    If (ReturnAddlist(0).SelectSingleNode("Contact").InnerText <> "") Then
                        strxml = strxml & "," & vbCrLf & """contact"": """ & ReturnAddlist(0).SelectSingleNode("Contact").InnerText & """"
                    End If

                    If (ReturnAddlist(0).SelectSingleNode("Email").InnerText <> "") Then
                        strxml = strxml & "," & vbCrLf & """email"": """ & ReturnAddlist(0).SelectSingleNode("Email").InnerText & """"
                    End If

                    If (ReturnAddlist(0).SelectSingleNode("Phone").InnerText <> "") Then
                        strxml = strxml & "," & vbCrLf & """phone"": """ & ReturnAddlist(0).SelectSingleNode("Phone").InnerText & """"
                    End If

                    Try
                        If (ReturnAddlist(0).SelectSingleNode("Mobile").InnerText <> "") Then
                            strxml = strxml & "," & vbCrLf & """mobile"": """ & ReturnAddlist(0).SelectSingleNode("Mobile").InnerText & """"
                        End If
                    Catch ex As Exception
                    End Try

                    strxml = strxml & vbCrLf & "}"
                End If
            End If
            strxml = strxml & vbCrLf & "}," & vbCrLf

            Dim Packlist As XmlNodeList = Myxml.SelectNodes("Request/Packagedetails")
            strxml = strxml & """parcels"":" & vbCrLf
            strxml = strxml & "["
            For i As Integer = 0 To Packlist.Count - 1
                strxml = strxml & vbCrLf & "{" & vbCrLf
                strxml = strxml & """weight"": " & Packlist(i).SelectSingleNode("WeightValue").InnerText

                If (Packlist(i).SelectSingleNode("CustomerReferenceNumber").InnerText <> "") Then
                    strxml = strxml & "," & vbCrLf & """references"": [""" & Packlist(i).SelectSingleNode("CustomerReferenceNumber").InnerText & """]"
                End If
                Try
                    If (Packlist(i).SelectSingleNode("Description").InnerText <> "") Then
                        strxml = strxml & "," & vbCrLf & """comment"": """ & Packlist(i).SelectSingleNode("Description").InnerText & """"
                    End If
                Catch ex As Exception
                End Try
                If ServiceCode <> "" And ServiceCode <> "Business Parcel" Then
                    strxml = strxml & "," & vbCrLf & """services"":" & vbCrLf
                    strxml = strxml & "[" & vbCrLf
                    strxml = strxml & "{" & vbCrLf
                    If ServiceCode = "CashService" Then
                        If (Myxml.GetElementsByTagName("CodAmount")(0).InnerText <> "") Then
                            strxml = strxml & """name"": ""cod""," & vbCrLf
                            strxml = strxml & """infos"": " & vbCrLf
                            strxml = strxml & "[" & vbCrLf
                            strxml = strxml & "{" & vbCrLf
                            strxml = strxml & """name"": ""amount""," & vbCrLf
                            strxml = strxml & """value"": """ & Myxml.GetElementsByTagName("CodAmount")(0).InnerText & """" & vbCrLf
                            strxml = strxml & "}," & vbCrLf
                            strxml = strxml & "{" & vbCrLf
                            strxml = strxml & """name"": ""reference""," & vbCrLf
                            strxml = strxml & """value"": """ & Myxml.GetElementsByTagName("Codrefer")(0).InnerText & """" & vbCrLf
                            strxml = strxml & "}" & vbCrLf
                            strxml = strxml & "]" & vbCrLf
                        End If
                    ElseIf ServiceCode = "AddonLiabilityService" Then
                        strxml = strxml & """name"": ""addonliabilityservice""," & vbCrLf
                        strxml = strxml & """infos"": " & vbCrLf
                        strxml = strxml & "[" & vbCrLf
                        strxml = strxml & "{" & vbCrLf
                        strxml = strxml & """name"": ""amount"","
                        strxml = strxml & """value"": """ & Myxml.GetElementsByTagName("AddLiablAmount")(0).InnerText & """" & vbCrLf
                        strxml = strxml & "}" & vbCrLf
                        strxml = strxml & "]" & vbCrLf
                    Else
                        strxml = strxml & """name"": """ & ServiceCode.ToLower() & """" & vbCrLf
                        If ServiceCode <> "ShopReturnService" And ServiceCode <> "" Then
                            If ServiceCode = "DeliveryAtWorkService" And AlterRecilist.Count > 0 Then
                                strxml = strxml & "," & vbCrLf & """infos"": " & vbCrLf
                                strxml = strxml & "[" & vbCrLf
                                strxml = strxml & "{" & """name"": ""phone""," & """value"": """ & AlterRecilist(0).SelectSingleNode("Phone").InnerText & """" & "}," & vbCrLf
                                strxml = strxml & "{" & """name"": ""recipientname""," & """value"": """ & AlterRecilist(0).SelectSingleNode("Contact").InnerText & """" & "}," & vbCrLf
                                strxml = strxml & "{" & """name"": ""building""," & """value"": """ & AlterRecilist(0).SelectSingleNode("building").InnerText & """" & "}," & vbCrLf
                                strxml = strxml & "{" & """name"": ""floor""," & """value"": """ & AlterRecilist(0).SelectSingleNode("floor").InnerText & """" & "}," & vbCrLf
                                strxml = strxml & "{" & """name"": ""roomnumber""," & """value"": """ & AlterRecilist(0).SelectSingleNode("roomnumber").InnerText & """" & "}," & vbCrLf
                                strxml = strxml & "{" & """name"": ""alternativerecipient""," & """value"": ""alt rec""" & "}" & vbCrLf
                                strxml = strxml & "]" & vbCrLf
                            ElseIf ServiceCode = "ShopDeliveryService" Then
                                Try
                                    strxml = strxml & "," & vbCrLf & """infos"": " & vbCrLf
                                    strxml = strxml & "[" & vbCrLf
                                    If (Myxml.GetElementsByTagName("DirectShop")(0).InnerText.ToUpper() = "TRUE") Then
                                        strxml = strxml & "{" & """name"": ""directshop""," & """value"": ""Y""" & "}" & vbCrLf
                                    ElseIf (Myxml.GetElementsByTagName("ParcelShopID")(0).InnerText <> "") Then
                                        strxml = strxml & "{" & """name"": ""parcelshopid""," & """value"": """ & Myxml.GetElementsByTagName("ParcelShopID")(0).InnerText & """" & "}" & vbCrLf
                                    End If
                                    strxml = strxml & "]" & vbCrLf
                                Catch ex As Exception
                                End Try
                            ElseIf ServiceCode = "DepositService" Then
                                strxml = strxml & "," & vbCrLf & """infos"": " & vbCrLf
                                strxml = strxml & "[" & vbCrLf
                                strxml = strxml & "{" & """name"": ""placeofdeposit""," & """value"": """ & Myxml.GetElementsByTagName("DepositPlace")(0).InnerText & """" & "}," & vbCrLf
                                strxml = strxml & "{" & """name"": ""contact""," & """value"": """ & Myxml.GetElementsByTagName("DepositContact")(0).InnerText & """" & "}," & vbCrLf
                                strxml = strxml & "{" & """name"": ""phone""," & """value"": """ & Myxml.GetElementsByTagName("DepositPhone")(0).InnerText & """" & "}" & vbCrLf
                                strxml = strxml & "]" & vbCrLf
                            ElseIf ServiceCode = "IdentPINService" Then
                                strxml = strxml & "," & vbCrLf & """infos"": " & vbCrLf
                                strxml = strxml & "[" & vbCrLf
                                strxml = strxml & "{" & """name"": ""pin""," & """value"": """ & Myxml.GetElementsByTagName("IdentPinvalue")(0).InnerText & """" & "}," & vbCrLf
                                strxml = strxml & "{" & """name"": ""birthdate""," & """value"": """ & Myxml.GetElementsByTagName("Identbirthdate")(0).InnerText & """" & "}" & vbCrLf
                                strxml = strxml & "]" & vbCrLf
                            ElseIf ServiceCode = "ShopReturnService" Then
                                If (Myxml.GetElementsByTagName("returnonly")(0).InnerText.ToUpper() = "TRUE") Then
                                    strxml = strxml & "," & vbCrLf & """infos"": " & vbCrLf
                                    strxml = strxml & "[" & vbCrLf
                                    strxml = strxml & "{" & """name"": ""returnonly""," & """value"": ""Y""" & "}" & vbCrLf
                                    strxml = strxml & "]" & vbCrLf
                                End If
                            End If
                        End If
                    End If
                    strxml = strxml & "}" & vbCrLf
                    strxml = strxml & "]" & vbCrLf
                End If
                strxml = strxml & "}"

                If (i <> Packlist.Count - 1) Then
                    strxml = strxml & ","
                End If
            Next

            strxml = strxml & vbCrLf & "]"

            Try
                If (ServiceCode = "ShopReturnService" And Myxml.GetElementsByTagName("returnonly")(0).InnerText.ToUpper() <> "TRUE") Or ServiceCode = "ExchangeService" Or ServiceCode = "IntercompanyService" Then
                    strxml = strxml & "," & vbCrLf & """returns"" :" & vbCrLf
                    strxml = strxml & "[" & vbCrLf
                    strxml = strxml & "{" & vbCrLf
                    strxml = strxml & """weight"": " & Myxml.GetElementsByTagName("returnweight")(0).InnerText
                    strxml = strxml & vbCrLf & "}" & vbCrLf
                    strxml = strxml & "]"
                End If
            Catch ex As Exception
            End Try
            strxml = strxml & "," & vbCrLf
            strxml = strxml & """labelFormat"": """ & Myxml.GetElementsByTagName("LabelFormat")(0).InnerText & """," & vbCrLf
            strxml = strxml & """labelSize"":  """ & Myxml.GetElementsByTagName("LabelSize")(0).InnerText & """" & vbCrLf
            strxml = strxml & "}" & vbCrLf

            Try
                Dim mydocpath1 As String = "C:\Shipping\ecs\response1"
                File.WriteAllText(mydocpath1 + "\GLSDEAPIShipFinal_REQUEST_" & ServiceCode & ".txt", strxml)
            Catch ex As Exception
            End Try

            Dim AuthHeader As String = ""

            AuthHeader = Myxml.GetElementsByTagName("UserID")(0).InnerText + ":" + Myxml.GetElementsByTagName("Password")(0).InnerText

            Dim bytesToEncode As Byte() = System.Text.Encoding.UTF8.GetBytes(AuthHeader)
            Dim encodedAuthHeaderText As String = Convert.ToBase64String(bytesToEncode)

            Dim myRequest As HttpWebRequest = Nothing
            myRequest = DirectCast(HttpWebRequest.Create(URL), HttpWebRequest)
            myRequest.PreAuthenticate = True
            myRequest.Method = "POST"
            myRequest.ContentType = "application/json"
            myRequest.Credentials = New NetworkCredential(Myxml.GetElementsByTagName("UserID")(0).InnerText, Myxml.GetElementsByTagName("Password")(0).InnerText)
            myRequest.KeepAlive = True
            myRequest.Host = Host
            myRequest.Headers.Add("Authorization", "Basic " + encodedAuthHeaderText)

            Dim encoding As New ASCIIEncoding()
            Dim data() As Byte
            data = encoding.GetBytes(strxml)

            myRequest.ContentLength = data.Length
            Dim newStream As Stream = myRequest.GetRequestStream()
            newStream.Write(data, 0, data.Length)
            newStream.Close()
            'Send request and get response
            Dim MyResult As New XmlDocument
            Dim Result As String = ""
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.Created Then
                'Get the stream.
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                Result = readStream.ReadToEnd()
                Result = "{ ""rootNode"": {" + Result.Trim().TrimStart("{"c).TrimEnd("}"c) + "}"
                MyResult = DirectCast(JsonConvert.DeserializeXmlNode(Result), XmlDocument)

                Try
                    Dim mydocpath1 As String = "C:\Shipping\ecs\response1"
                    File.WriteAllText(mydocpath1 + "\GLSDEAPIShipFinal_RES" & ServiceCode & ".xml", MyResult.InnerXml)
                Catch ex As Exception
                End Try
                Dim Numberlist As XmlNodeList = MyResult.SelectNodes("rootNode/parcels")
                If (MyResult.GetElementsByTagName("description").Count > 0) Then
                    ResultMs = ""
                    ResultMs = ResultMs & "<Response>" & vbCrLf
                    ResultMs = ResultMs & "<Message_Type>Error</Message_Type>" & vbCrLf
                    ResultMs = ResultMs & "<ErrorMessage>" & vbCrLf
                    ResultMs = ResultMs & MyResult.GetElementsByTagName("description")(0).InnerText & vbCrLf
                    ResultMs = ResultMs & "</ErrorMessage>" & vbCrLf
                    ResultMs = ResultMs & "</Response>" & vbCrLf
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ResultMs)
                    End Using
                    Return ResultMs
                ElseIf (Numberlist.Count > 0) Then
                    Dim Imagedata() As String = New [String](Numberlist.Count - 1) {}
                    For i As Integer = 0 To Numberlist.Count - 1
                        Try
                            Imagedata(i) = MyResult.GetElementsByTagName("labels")(i).InnerText
                            Dim imagebase64byte() As Byte = Convert.FromBase64String(Imagedata(i))

                            Dim strLabel As String = ""
                            strLabel = labelpath & Numberlist(i).SelectSingleNode("trackId").InnerText & ".GIF"
                            Dim imgobj As FileStream = File.Create(strLabel)
                            imgobj.Write(imagebase64byte, 0, imagebase64byte.Length)
                            imgobj.Close()
                            '...................Printing Docs....................................
                            Try
                                Dim obj As New TOLL_Process()
                                obj.CarrierName = "GLS"
                                obj.ImageData = Imagedata(i)
                                obj.PrintLabel("", "")
                            Catch ex As Exception

                            End Try
                            label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & Imagedata(i) & "</ImageData>" & vbCrLf
                            Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & strLabel & "</LabelUrl>" & vbCrLf
                        Catch ex As Exception
                        End Try
                    Next

                    ResultMs = ""
                    ResultMs = "<Response>" & Environment.NewLine
                    ResultMs = ResultMs + " <SIN>" & Numberlist(0).SelectSingleNode("trackId").InnerText & "</SIN>" & vbCrLf
                    ResultMs = ResultMs + "<TotalFreight>0.00</TotalFreight>" & vbCrLf
                    ResultMs = ResultMs + "<TotalDiscountedFreight>0.00</TotalDiscountedFreight>" & vbCrLf


                    For j As Integer = 0 To packagecount - 1
                        ResultMs = ResultMs + "<Package>" & vbCrLf
                        ResultMs = ResultMs + " <TrackingNumber>" & Numberlist(j).SelectSingleNode("trackId").InnerText & "</TrackingNumber>" & vbCrLf
                        ResultMs = ResultMs & "<Freight>0.00</Freight>" & vbCrLf
                        ResultMs = ResultMs & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                        ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                        ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                        ResultMs = ResultMs & "</Package>" & vbCrLf
                    Next
                    ResultMs = ResultMs & label_image_byte_code & vbCrLf
                    ResultMs = ResultMs & Imagedata_Tags & vbCrLf
                    ResultMs = ResultMs + "</Response>" & vbCrLf
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ResultMs)
                    End Using
                    Return ResultMs
                End If
            End If
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Using dkStream As New StreamReader(response.GetResponseStream())

                Dim dkerror As String = dkStream.ReadToEnd()
                dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "}"

                Dim Errorres As New XmlDocument
                Errorres = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                Try
                    Dim mydocpath1 As String = "C:\Shipping\ecs\response1"
                    File.WriteAllText(mydocpath1 + "\GLSDEAPIShipFinal_ERROR" & ServiceCode & ".xml", Errorres.InnerXml)
                Catch ex As Exception
                End Try
                ResultMs = ""
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<Message_Type>Error</Message_Type>" & vbCrLf
                ResultMs = ResultMs & "<ErrorMessage>" & vbCrLf
                ResultMs = ResultMs & Errorres.GetElementsByTagName("description")(0).InnerText & vbCrLf
                ResultMs = ResultMs & "</ErrorMessage>" & vbCrLf
                ResultMs = ResultMs & "</Response>" & vbCrLf
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using

                Return ResultMs
            End Using
        Catch ex As Exception
        End Try
        Return ""
    End Function
End Class
