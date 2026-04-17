Imports System.Xml
Imports System.IO
Imports System.Net
Imports System.Text
Public Class EUROPE_VALIDATE_PROCESS


    Public issucuss As String = "Y"
    Public error_message As String = ""
    Public validservices As String = ""
    Public org_gpl As String = ""
    Public org_lpl As String = ""
    Public isvalidgpl As String = "0"
    Public new_gpl As String = ""
    Public new_lpl As String = ""

    Public totalfreight As String = "0.0"





    Public Function processQuoteValidate(ByVal sxml As String, ByVal tar As String)


        Try

            Dim MYxml As New XmlDocument
            MYxml.LoadXml(sxml)

            Try
                org_gpl = MYxml.GetElementsByTagName("GlobalProductCode")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                org_lpl = MYxml.GetElementsByTagName("LocalProductCode")(0).InnerText
            Catch ex As Exception
            End Try

            Dim str As String = ""


            str = str & "<?xml version='1.0' encoding='UTF-8'?>"
            str = str & "<q1:DCTRequest xmlns:q1='http://www.dhl.com'>"
            str = str & "<GetQuote>"
            str = str & "<Request>"
            str = str & "<ServiceHeader>"
            str = str & "<MessageTime>" & MYxml.GetElementsByTagName("MessageTime")(0).InnerText & "</MessageTime>"
            str = str & "<MessageReference>" & MYxml.GetElementsByTagName("MessageReference")(0).InnerText & "</MessageReference>"
            str = str & "<SiteID>" & MYxml.GetElementsByTagName("SiteID")(0).InnerText & "</SiteID>"
            str = str & "<Password>" & MYxml.GetElementsByTagName("Password")(0).InnerText & "</Password>"
            str = str & "</ServiceHeader>"
            str = str & "</Request>"



            Dim shipperxml As New XmlDocument
            shipperxml.LoadXml(MYxml.GetElementsByTagName("Shipper")(0).OuterXml)


            Dim recxml As New XmlDocument
            recxml.LoadXml(MYxml.GetElementsByTagName("Consignee")(0).OuterXml)


            Dim billxml As New XmlDocument
            billxml.LoadXml(MYxml.GetElementsByTagName("Billing")(0).OuterXml)

            str = str & "<From>"
            str = str & "<CountryCode>" & shipperxml.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>"
            str = str & "<Postalcode>" & shipperxml.GetElementsByTagName("PostalCode")(0).InnerText & "</Postalcode>"
            str = str & "<City>" & shipperxml.GetElementsByTagName("City")(0).InnerText & "</City>"
            str = str & "</From>"

            str = str & "<BkgDetails>"
            Try
                If billxml.GetElementsByTagName("ShippingPaymentType")(0).InnerText.ToUpper = "S" Then
                    str = str & "<PaymentCountryCode>" & shipperxml.GetElementsByTagName("CountryCode")(0).InnerText & "</PaymentCountryCode>"
                Else
                    str = str & "<PaymentCountryCode>" & recxml.GetElementsByTagName("CountryCode")(0).InnerText & "</PaymentCountryCode>"
                End If

            Catch ex As Exception
                str = str & "<PaymentCountryCode>" & shipperxml.GetElementsByTagName("CountryCode")(0).InnerText & "</PaymentCountryCode>"
            End Try

            str = str & "<Date>" & MYxml.GetElementsByTagName("Date")(0).InnerText & "</Date>"
            str = str & "<ReadyTime>PT10H21M</ReadyTime>"
            ' str = str & "<ReadyTimeGMTOffset>+01:00</ReadyTimeGMTOffset>"
            If MYxml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper = "C" Then
                str = str & "<DimensionUnit>CM</DimensionUnit>"
            Else
                str = str & "<DimensionUnit>IN</DimensionUnit>"
            End If

            If MYxml.GetElementsByTagName("WeightUnit")(0).InnerText.ToUpper = "K" Then
                str = str & "<WeightUnit>KG</WeightUnit>"
            Else
                str = str & "<WeightUnit>LB</WeightUnit>"
            End If



            str = str & "<Pieces>"
            For i As Integer = 0 To MYxml.GetElementsByTagName("Piece").Count - 1

                Dim pxml As New XmlDocument
                pxml.LoadXml(MYxml.GetElementsByTagName("Piece")(i).OuterXml)

                str = str & "<Piece>"
                str = str & "<PieceID>" & i + 1 & "</PieceID>"
                Try
                    str = str & "<Height>" & MYxml.GetElementsByTagName("Height")(0).InnerText & "</Height>"
                    str = str & "<Depth>" & MYxml.GetElementsByTagName("Depth")(0).InnerText & "</Depth>"
                    str = str & "<Width>" & MYxml.GetElementsByTagName("Width")(0).InnerText & "</Width>"
                Catch ex As Exception
                End Try
                str = str & "<Weight>" & MYxml.GetElementsByTagName("Weight")(0).InnerText & "</Weight>"
                str = str & "</Piece>"
            Next
            str = str & "</Pieces>"

            Try
                str = str & "<PaymentAccountNumber>" & billxml.GetElementsByTagName("BillingAccountNumber")(0).InnerText & "</PaymentAccountNumber>"
            Catch ex As Exception
            End Try

            Try

                If MYxml.GetElementsByTagName("IsDutiable").Count > 0 Then
                    str = str & "<IsDutiable>" & MYxml.GetElementsByTagName("IsDutiable")(0).InnerText & "</IsDutiable>"
                End If
            Catch ex As Exception
                str = str & "<IsDutiable>N</IsDutiable>"
            End Try


            str = str & "<NetworkTypeCode>AL</NetworkTypeCode>"
            str = str & "</BkgDetails>"

            str = str & "<To>"
            str = str & "<CountryCode>" & recxml.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>"
            str = str & "<Postalcode>" & recxml.GetElementsByTagName("PostalCode")(0).InnerText & "</Postalcode>"
            str = str & "<City>" & recxml.GetElementsByTagName("City")(0).InnerText & "</City>"
            str = str & "</To>"

            str = str & "<Dutiable>"
            str = str & "<DeclaredCurrency>" & MYxml.GetElementsByTagName("DeclaredCurrency")(0).InnerText & "</DeclaredCurrency>"
            str = str & "<DeclaredValue>" & MYxml.GetElementsByTagName("DeclaredValue")(0).InnerText & "</DeclaredValue>"
            str = str & "</Dutiable>"
            str = str & "</GetQuote>"
            str = str & "</q1:DCTRequest>"



            Try
                System.IO.File.Delete(lookupfolder & "shipping\xml\DTDQUOTECREQ_" & tar)
            Catch ex As Exception
            End Try
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\xml\DTDQUOTECREQ_" & tar, True)
                    sw.Write(str)
                    sw.Dispose()
                End Using
            Catch ex As Exception
            End Try


            Dim myRequestFDX As HttpWebRequest
            myRequestFDX = CType(HttpWebRequest.Create("https://xmlpi-ea.dhl.com/XMLShippingServlet"), HttpWebRequest)


            'If proxyaddress <> "" Then
            '    ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
            '    pno = Val(portno)
            '    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
            '    pry.Credentials = CredentialCache.DefaultCredentials
            '    pry.BypassProxyOnLocal = True
            '    WebRequest.DefaultWebProxy = pry
            '    myRequestFDX.Proxy = pry
            'End If

            myRequestFDX.AllowAutoRedirect = False
            myRequestFDX.Method = "POST"
            myRequestFDX.ContentType = "application/x-www-form-urlencoded"
            'Create post stream
            Dim strxml As String = MYxml.InnerXml
            Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(str)
            RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

            RequestStreamFDX.Close()

            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)


                If myResponseFDX.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
                    Dim Result As String = readStream.ReadToEnd()


                    Dim resultxml As New XmlDocument
                    resultxml.LoadXml(Result)
                    Try
                        Try
                            System.IO.File.Delete(lookupfolder & "shipping\xml\" & tar)
                        Catch ex As Exception
                        End Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\xml\DTDCRESPONSE_" & tar, True)
                            sw.Write(Result)
                            sw.Dispose()
                        End Using
                    Catch ex As Exception
                    End Try




                    Try

                        For i As Integer = 0 To resultxml.GetElementsByTagName("QtdShp").Count - 1
                            Dim qxml As New XmlDocument
                            qxml.LoadXml(resultxml.GetElementsByTagName("QtdShp")(i).OuterXml)
                            If org_gpl = qxml.GetElementsByTagName("GlobalProductCode")(0).InnerText Then
                                new_gpl = org_gpl
                                new_lpl = qxml.GetElementsByTagName("LocalProductCode")(0).InnerText
                                totalfreight = qxml.GetElementsByTagName("ShippingCharge")(0).InnerText
                            End If
                        Next

                    Catch ex As Exception
                    End Try



                    Dim rstring As String = "<EuropeDhlResponse>"
                    Try
                        If resultxml.GetElementsByTagName("ConditionData").Count > 0 Then
                            Try
                                error_message = ""

                                Dim ErrorrMessage As String = "<EuropeDhlResponse>" & vbCrLf
                                For x As Integer = 0 To resultxml.GetElementsByTagName("ConditionData").Count - 1
                                    ErrorrMessage = ErrorrMessage & "<Error>" & resultxml.GetElementsByTagName("ConditionData")(x).InnerText & "</Error>" & vbCrLf
                                    error_message = error_message & resultxml.GetElementsByTagName("ConditionData")(x).InnerText & "        "
                                Next
                                ErrorrMessage = ErrorrMessage & "</EuropeDhlResponse>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(ErrorrMessage)
                                    sw.Close()
                                    sw.Dispose()
                                End Using
                            Catch ex As Exception
                            End Try
                            issucuss = "N"
                        Else

                            Try
                                rstring = rstring & "<Error>Global and Local Product Codes are invalid. </Error>" & vbCrLf
                                For i As Integer = 0 To resultxml.GetElementsByTagName("GlobalProductCode").Count - 1
                                    If org_gpl = resultxml.GetElementsByTagName("GlobalProductCode")(i).InnerText Then
                                        new_gpl = org_gpl
                                        new_lpl = resultxml.GetElementsByTagName("LocalProductCode")(i).InnerText
                                    End If
                                    rstring = rstring & "<Product>" & vbCrLf
                                    rstring = rstring & "<GlobalProductCode>" & resultxml.GetElementsByTagName("GlobalProductCode")(i).InnerText & "</GlobalProductCode>" & vbCrLf
                                    rstring = rstring & "<LocalProductCode>" & resultxml.GetElementsByTagName("LocalProductCode")(i).InnerText & "</LocalProductCode>" & vbCrLf
                                    rstring = rstring & "<ProductShortName>" & resultxml.GetElementsByTagName("ProductShortName")(i).InnerText & "</ProductShortName>" & vbCrLf
                                    rstring = rstring & "<LocalProductName>" & resultxml.GetElementsByTagName("LocalProductName")(i).InnerText & "</LocalProductName>" & vbCrLf
                                    rstring = rstring & "</Product>" & vbCrLf
                                Next
                            Catch ex As Exception
                            End Try
                            rstring = rstring & "</EuropeDhlResponse>"
                            validservices = rstring
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception
            End Try

        Catch ex As Exception
        End Try
        Return ""
    End Function



    Public Function processValidate(ByVal sxml As String, ByVal tar As String, Optional url As String = "https://xmlpi-ea.dhl.com/XMLShippingServlet")


        Try

            Dim MYxml As New XmlDocument
            MYxml.LoadXml(sxml)

            Try
                org_gpl = MYxml.GetElementsByTagName("GlobalProductCode")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                org_lpl = MYxml.GetElementsByTagName("LocalProductCode")(0).InnerText
            Catch ex As Exception
            End Try

            Dim str As String = ""


            str = str & "<?xml version='1.0' encoding='UTF-8'?>"
            str = str & "<p:DCTRequest xmlns:p='http://www.dhl.com' xmlns:p1='http://www.dhl.com/datatypes' xmlns:p2='http://www.dhl.com/DCTRequestdatatypes' xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xsi:schemaLocation='http://www.dhl.com DCT-req.xsd '>"
            str = str & "<GetCapability>"
            str = str & "<Request>"
            str = str & "<ServiceHeader>"
            str = str & "<MessageTime>" & MYxml.GetElementsByTagName("MessageTime")(0).InnerText & "</MessageTime>"
            str = str & "<MessageReference>" & MYxml.GetElementsByTagName("MessageReference")(0).InnerText & "</MessageReference>"
            str = str & "<SiteID>" & MYxml.GetElementsByTagName("SiteID")(0).InnerText & "</SiteID>"
            str = str & "<Password>" & MYxml.GetElementsByTagName("Password")(0).InnerText & "</Password>"
            str = str & "</ServiceHeader>"
            str = str & "</Request>"
            Dim shipperxml As New XmlDocument
            shipperxml.LoadXml(MYxml.GetElementsByTagName("Shipper")(0).OuterXml)


            Dim recxml As New XmlDocument
            recxml.LoadXml(MYxml.GetElementsByTagName("Consignee")(0).OuterXml)


            Dim billxml As New XmlDocument
            billxml.LoadXml(MYxml.GetElementsByTagName("Billing")(0).OuterXml)

            str = str & "<From>"
            str = str & "<CountryCode>" & shipperxml.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>"
            str = str & "<Postalcode>" & shipperxml.GetElementsByTagName("PostalCode")(0).InnerText & "</Postalcode>"
            str = str & "</From>"

            str = str & "<BkgDetails>"
            Try
                If billxml.GetElementsByTagName("ShippingPaymentType")(0).InnerText.ToUpper = "S" Then
                    str = str & "<PaymentCountryCode>" & shipperxml.GetElementsByTagName("CountryCode")(0).InnerText & "</PaymentCountryCode>"
                Else
                    str = str & "<PaymentCountryCode>" & recxml.GetElementsByTagName("CountryCode")(0).InnerText & "</PaymentCountryCode>"
                End If

            Catch ex As Exception
                str = str & "<PaymentCountryCode>" & shipperxml.GetElementsByTagName("CountryCode")(0).InnerText & "</PaymentCountryCode>"
            End Try

            str = str & "<Date>" & MYxml.GetElementsByTagName("Date")(0).InnerText & "</Date>"
            str = str & "<ReadyTime>PT10H21M</ReadyTime>"
            str = str & "<ReadyTimeGMTOffset>+01:00</ReadyTimeGMTOffset>"
            If MYxml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper = "C" Then
                str = str & "<DimensionUnit>CM</DimensionUnit>"
            Else
                str = str & "<DimensionUnit>IN</DimensionUnit>"
            End If

            If MYxml.GetElementsByTagName("WeightUnit")(0).InnerText.ToUpper = "K" Then
                str = str & "<WeightUnit>KG</WeightUnit>"
            Else
                str = str & "<WeightUnit>LB</WeightUnit>"
            End If



            str = str & "<Pieces>"
            For i As Integer = 0 To MYxml.GetElementsByTagName("Piece").Count - 1

                Dim pxml As New XmlDocument
                pxml.LoadXml(MYxml.GetElementsByTagName("Piece")(i).OuterXml)

                str = str & "<Piece>"
                str = str & "<PieceID>" & i + 1 & "</PieceID>"
                Try
                    str = str & "<Height>" & MYxml.GetElementsByTagName("Height")(0).InnerText & "</Height>"
                    str = str & "<Depth>" & MYxml.GetElementsByTagName("Depth")(0).InnerText & "</Depth>"
                    str = str & "<Width>" & MYxml.GetElementsByTagName("Width")(0).InnerText & "</Width>"
                Catch ex As Exception
                End Try
                str = str & "<Weight>" & MYxml.GetElementsByTagName("Weight")(0).InnerText & "</Weight>"
                str = str & "</Piece>"
            Next
            str = str & "</Pieces>"
            Try

                If MYxml.GetElementsByTagName("IsDutiable").Count > 0 Then
                    str = str & "<IsDutiable>" & MYxml.GetElementsByTagName("IsDutiable")(0).InnerText & "</IsDutiable>"
                End If
            Catch ex As Exception
                str = str & "<IsDutiable>N</IsDutiable>"
            End Try


            str = str & "<NetworkTypeCode>AL</NetworkTypeCode>"
            str = str & "</BkgDetails>"
            str = str & "<To>"
            str = str & "<CountryCode>" & recxml.GetElementsByTagName("CountryCode")(0).InnerText & "</CountryCode>"
            str = str & "<Postalcode>" & recxml.GetElementsByTagName("PostalCode")(0).InnerText & "</Postalcode>"
            str = str & "<City>" & recxml.GetElementsByTagName("City")(0).InnerText & "</City>"
            str = str & "</To>"

            str = str & "<Dutiable>"
            str = str & "<DeclaredCurrency>" & MYxml.GetElementsByTagName("DeclaredCurrency")(0).InnerText & "</DeclaredCurrency>"
            str = str & "<DeclaredValue>" & MYxml.GetElementsByTagName("DeclaredValue")(0).InnerText & "</DeclaredValue>"
            str = str & "</Dutiable>"
            str = str & "</GetCapability>"
            str = str & "</p:DCTRequest>"



            Try
                System.IO.File.Delete(lookupfolder & "shipping\xml\DTDCREQ_" & tar)
            Catch ex As Exception
            End Try
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\xml\DTDCREQ_" & tar, True)
                    sw.Write(str)
                    sw.Dispose()
                End Using
            Catch ex As Exception
            End Try


            Dim myRequestFDX As HttpWebRequest
            myRequestFDX = CType(HttpWebRequest.Create(url), HttpWebRequest)


            'If proxyaddress <> "" Then
            '    ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))
            '    pno = Val(portno)
            '    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
            '    pry.Credentials = CredentialCache.DefaultCredentials
            '    pry.BypassProxyOnLocal = True
            '    WebRequest.DefaultWebProxy = pry
            '    myRequestFDX.Proxy = pry
            'End If

            myRequestFDX.AllowAutoRedirect = False
            myRequestFDX.Method = "POST"
            myRequestFDX.ContentType = "application/x-www-form-urlencoded"
            'Create post stream
            Dim strxml As String = MYxml.InnerXml
            Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(str)
            RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

            RequestStreamFDX.Close()

            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)


                If myResponseFDX.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
                    Dim Result As String = readStream.ReadToEnd()


                    Dim resultxml As New XmlDocument
                    resultxml.LoadXml(Result)
                    Try
                        Try
                            System.IO.File.Delete(lookupfolder & "shipping\xml\" & tar)
                        Catch ex As Exception
                        End Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\xml\DTDCRESPONSE_" & tar, True)
                            sw.Write(Result)
                            sw.Dispose()
                        End Using
                    Catch ex As Exception
                    End Try


                    Dim rstring As String = "<EuropeDhlResponse>"
                    Try
                        If resultxml.GetElementsByTagName("ConditionData").Count > 0 Then
                            Try
                                error_message = ""

                                Dim ErrorrMessage As String = "<EuropeDhlResponse>" & vbCrLf
                                For x As Integer = 0 To resultxml.GetElementsByTagName("ConditionData").Count - 1
                                    ErrorrMessage = ErrorrMessage & "<Error>" & resultxml.GetElementsByTagName("ConditionData")(x).InnerText & "</Error>" & vbCrLf
                                    error_message = error_message & resultxml.GetElementsByTagName("ConditionData")(x).InnerText & "        "
                                Next
                                ErrorrMessage = ErrorrMessage & "</EuropeDhlResponse>"
                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                    sw.Write(ErrorrMessage)
                                    sw.Close()
                                    sw.Dispose()
                                End Using
                            Catch ex As Exception
                            End Try
                            issucuss = "N"
                        Else

                            Try
                                rstring = rstring & "<Error>Global and Local Product Codes are invalid. </Error>" & vbCrLf
                                For i As Integer = 0 To resultxml.GetElementsByTagName("GlobalProductCode").Count - 1
                                    If org_gpl = resultxml.GetElementsByTagName("GlobalProductCode")(i).InnerText Then
                                        new_gpl = org_gpl
                                        new_lpl = resultxml.GetElementsByTagName("LocalProductCode")(i).InnerText
                                    End If
                                    rstring = rstring & "<Product>" & vbCrLf
                                    rstring = rstring & "<GlobalProductCode>" & resultxml.GetElementsByTagName("GlobalProductCode")(i).InnerText & "</GlobalProductCode>" & vbCrLf
                                    rstring = rstring & "<LocalProductCode>" & resultxml.GetElementsByTagName("LocalProductCode")(i).InnerText & "</LocalProductCode>" & vbCrLf
                                    rstring = rstring & "<ProductShortName>" & resultxml.GetElementsByTagName("ProductShortName")(i).InnerText & "</ProductShortName>" & vbCrLf
                                    rstring = rstring & "<LocalProductName>" & resultxml.GetElementsByTagName("LocalProductName")(i).InnerText & "</LocalProductName>" & vbCrLf
                                    rstring = rstring & "</Product>" & vbCrLf
                                Next
                            Catch ex As Exception
                            End Try
                            rstring = rstring & "</EuropeDhlResponse>"
                            validservices = rstring
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception
            End Try

        Catch ex As Exception
        End Try
        Return ""
    End Function





End Class
