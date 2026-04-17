Imports System.Collections.Generic
Imports System.Text
Imports ECS_Production.UPSFreight_RateServices

Imports System.IO
Imports System.Xml.Serialization
Imports System.Net
Imports System.Xml

Namespace UPSFreight


    Public Class ClsUPSFreight

        Public Function GetFreightRate(ByVal sXML As String, ByVal tar As String)
            Try
                Dim MyXml As XmlDocument = New XmlDocument
                MyXml.LoadXml(sXML)

                Dim freightRateService As New FreightRateService()
                Dim freightRateRequest As New FreightRateRequest()
                Dim request As New RequestType()
                Dim requestOption As [String]() = {"Rate"}
                request.RequestOption = requestOption
                freightRateRequest.Request = request

                '* ****************ShipFrom******************************* 

                Dim shipFrom As New ShipFromType()
                Dim shipFromAddress As New AddressType()
                Dim shipFromAddressLines As [String]() = {MyXml.GetElementsByTagName("SHIPPERADDRESSLINE")(0).InnerText} '{"39300 Civik Center Drive", "#280"}
                '{ "ShipFrom address" };
                shipFromAddress.AddressLine = shipFromAddressLines
                shipFromAddress.City = MyXml.GetElementsByTagName("SHIPPPERCITY")(0).InnerText '"FREMONT"
                shipFromAddress.StateProvinceCode = MyXml.GetElementsByTagName("SHIPPERSTATEPROVINCECODE")(0).InnerText '"CA"
                shipFromAddress.PostalCode = MyXml.GetElementsByTagName("SHIPPERPOSTALCODE")(0).InnerText ' "94538"
                shipFromAddress.CountryCode = MyXml.GetElementsByTagName("SHIPPERCOUNTRYCODE")(0).InnerText '"US"
                shipFrom.Address = shipFromAddress
                shipFrom.AttentionName = MyXml.GetElementsByTagName("SHIPPERCONTACT")(0).InnerText '"PROCESSWEAVER"
                shipFrom.Name = MyXml.GetElementsByTagName("SHIPPERNAME")(0).InnerText '"RAJU"
                freightRateRequest.ShipFrom = shipFrom
                '* ****************ShipFrom******************************* 


                '* ****************ShipTo*************************************** 

                Dim shipTo As New ShipToType()
                Dim shipToAddress As New AddressType()
                Dim shipToAddressLines As [String]() = {MyXml.GetElementsByTagName("CONSIGNEEADDRESSLINE")(0).InnerText} ' {"101 Developer Way"}
                shipToAddress.AddressLine = shipToAddressLines
                shipToAddress.City = MyXml.GetElementsByTagName("CONSIGNEECITY")(0).InnerText '"Richmond"
                shipToAddress.StateProvinceCode = MyXml.GetElementsByTagName("CONSIGNEESTATEPROVINCECODE")(0).InnerText '"VA"
                shipToAddress.PostalCode = MyXml.GetElementsByTagName("CONSIGNEEPOSTALCODE")(0).InnerText '"23224"
                shipToAddress.CountryCode = MyXml.GetElementsByTagName("CONSIGNEECOUNTRYCODE")(0).InnerText ' "US"
                shipTo.Address = shipToAddress
                shipTo.AttentionName = MyXml.GetElementsByTagName("CONSIGNEECONTACT")(0).InnerText '"PROCESS123"
                shipTo.Name = MyXml.GetElementsByTagName("SHIPTONAME")(0).InnerText '"PROCESS123"
                freightRateRequest.ShipTo = shipTo
                '* ****************ShipTo*************************************** 


                '* ***************PaymentInformationType************************* 

                Dim paymentInfo As New PaymentInformationType()
                Dim payer As New PayerType()
                payer.AttentionName = MyXml.GetElementsByTagName("PAYERCONTACT")(0).InnerText '"RAJU"
                payer.Name = MyXml.GetElementsByTagName("PAYERNAME")(0).InnerText '"RAJU"
                payer.ShipperNumber = MyXml.GetElementsByTagName("SHIPPERNUMBER")(0).InnerText ' "12345"
                Dim payerAddress As New AddressType()
                Dim payerAddressLines As [String]() = {MyXml.GetElementsByTagName("PAYERADDRESSLINE")(0).InnerText} ' {"39300 Civik Center Drive", "#280"}
                payerAddress.AddressLine = payerAddressLines
                payerAddress.City = MyXml.GetElementsByTagName("PAYERCITY")(0).InnerText '"FREMONT"
                payerAddress.StateProvinceCode = MyXml.GetElementsByTagName("PAYERSTATEPROVINCECODE")(0).InnerText '"CA"
                payerAddress.PostalCode = MyXml.GetElementsByTagName("PAYERPOSTALCODE")(0).InnerText ' "94538"
                payerAddress.CountryCode = MyXml.GetElementsByTagName("PAYERCOUNTRYCODE")(0).InnerText ' "US"
                payer.Address = payerAddress
                paymentInfo.Payer = payer
                Dim shipBillOption As New RateCodeDescriptionType()
                shipBillOption.Code = MyXml.GetElementsByTagName("SB_OPTIONCODE")(0).InnerText '"30"
                shipBillOption.Description = MyXml.GetElementsByTagName("SB_OPTIONDESCRIPTION")(0).InnerText '"Bill to Third Party"
                paymentInfo.ShipmentBillingOption = shipBillOption
                freightRateRequest.PaymentInformation = paymentInfo
                '* ***************PaymentInformationType************************* 


                'Below code use dummy data for referenced. Please update as required


                '* ***************Service************************************** 

                Dim service As New RateCodeDescriptionType()
                service.Code = MyXml.GetElementsByTagName("SERVICECODE")(0).InnerText '"308"
                service.Description = MyXml.GetElementsByTagName("SERVICEDESCRIPTION")(0).InnerText '"UPS Freight LTL"
                '"UPS Ground Freight";
                freightRateRequest.Service = service
                '* ***************Service************************************** 



                '* **************Commodity************************************* 

                Dim commodity As New CommodityType()
                Dim commValue As New CommodityValueType()
                commValue.CurrencyCode = MyXml.GetElementsByTagName("CURRENCYCODE")(0).InnerText '"USD"
                commValue.MonetaryValue = MyXml.GetElementsByTagName("MONETARYVALUE")(0).InnerText '"5670"
                commodity.CommodityValue = commValue
                commodity.NumberOfPieces = MyXml.GetElementsByTagName("NUMBEROFPIECES")(0).InnerText '"20"

                Dim packagingType As New RateCodeDescriptionType()
                packagingType.Code = MyXml.GetElementsByTagName("PKGCODE")(0).InnerText ' "BAG"
                packagingType.Description = MyXml.GetElementsByTagName("PKGDESCRIPTION")(0).InnerText '"BAG"
                commodity.PackagingType = packagingType
                Dim weight As New WeightType()
                Dim unitOfMeasurement As New UnitOfMeasurementType()
                unitOfMeasurement.Code = MyXml.GetElementsByTagName("UNITOFMEASUREMENTCODE")(0).InnerText '"LBS"
                unitOfMeasurement.Description = MyXml.GetElementsByTagName("UNITOFMEASUREMENTDESCRIPTION")(0).InnerText '"Pounds"
                weight.UnitOfMeasurement = unitOfMeasurement
                weight.Value = MyXml.GetElementsByTagName("WEIGHTVALUE")(0).InnerText '"200"
                commodity.Weight = weight
                commodity.Description = MyXml.GetElementsByTagName("COMMODITYDESCRIPTION")(0).InnerText '"LCD TVS"

                Dim commodityValue As New CommodityValueType()
                commodityValue.CurrencyCode = MyXml.GetElementsByTagName("CURRENCYCODE")(0).InnerText '"USD"
                commodityValue.MonetaryValue = MyXml.GetElementsByTagName("MONETARYVALUE")(0).InnerText ' "100"
                commodity.CommodityValue = commodityValue
                commodity.Description = MyXml.GetElementsByTagName("COMMODITYDESCRIPTION")(0).InnerText ' "LCD TVS"
                commodity.FreightClass = MyXml.GetElementsByTagName("FREIGHTCLASS")(0).InnerText '"60"
                Dim commodityArray As CommodityType() = {commodity}
                freightRateRequest.Commodity = commodityArray
                '* **************Commodity************************************* 



                '* **************HandlingUnitOne************************************* 

                Dim handUnitType As New HandlingUnitType()
                handUnitType.Quantity = MyXml.GetElementsByTagName("QUANTITY")(0).InnerText '"1"
                Dim rateCodeDescType As New RateCodeDescriptionType()
                rateCodeDescType.Code = MyXml.GetElementsByTagName("HANDLINGUNITONECODE")(0).InnerText ' "SKD"
                rateCodeDescType.Description = MyXml.GetElementsByTagName("HANDLINGUNITONEDESCRIPTION")(0).InnerText ' "SKID"
                handUnitType.Type = rateCodeDescType
                freightRateRequest.HandlingUnitOne = handUnitType

                '* **************HandlingUnitOne************************************* 



                Dim upss As New UPSSecurity()
                Dim upsSvcToken As New UPSSecurityServiceAccessToken()
                upsSvcToken.AccessLicenseNumber = MyXml.GetElementsByTagName("ACCESSLICENSENUMBER")(0).InnerText ' "FC45B4B21F34AF0C"
                upss.ServiceAccessToken = upsSvcToken
                Dim upsSecUsrnameToken As New UPSSecurityUsernameToken()
                upsSecUsrnameToken.Username = MyXml.GetElementsByTagName("UPSUSERNAME")(0).InnerText '"xcarrier"
                upsSecUsrnameToken.Password = MyXml.GetElementsByTagName("UPSPASSWORD")(0).InnerText ' "Process123"
                upss.UsernameToken = upsSecUsrnameToken
                freightRateService.UPSSecurityValue = upss

                'ServicePointManager.CertificatePolicy = New TrustAllCertificatePolicy()


                Dim strResult As String = WriteRequestTest(freightRateRequest)

                Console.Write(strResult)
                Dim freightRateResponse As FreightRateResponse = freightRateService.ProcessFreightRate(freightRateRequest)
                Dim strResponse As String = WriteRequestTest(freightRateResponse)

                Dim MyXmlResult As XmlDocument = New XmlDocument
                MyXmlResult.LoadXml(strResponse)
                Dim strStatus As String
                Dim strTotalFreight As String = ""
                Dim strQuoteId As String

                Try

                    strStatus = MyXmlResult.GetElementsByTagName("Description")(0).InnerText
                    Dim resmsg As String
                    If strStatus.ToUpper = "SUCCESS" Then
                        strTotalFreight = MyXmlResult.GetElementsByTagName("MonetaryValue")(0).InnerText
                        strQuoteId = MyXmlResult.GetElementsByTagName("Code")(1).InnerText
                        resmsg = "<UPSFREIGHT_RESPONSE>" & vbCrLf
                        resmsg = resmsg & "<FREIGHT>" & strTotalFreight & "</FREIGHT>" & vbCrLf
                        resmsg = resmsg & "<QUOTEID>" & strQuoteId & "</QUOTEID>" & vbCrLf
                        resmsg = resmsg & "</UPSFREIGHT_RESPONSE>"
                    Else
                        resmsg = "<UPSFREIGHT_RESPONSE>" & vbCrLf
                        resmsg = resmsg & "<Error>" & strStatus & "</Error>" & vbCrLf
                        resmsg = resmsg & "</UPSFREIGHT_RESPONSE>"
                    End If
                   

                    Dim fso, outputFile

                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(resmsg)
                    outputFile.close()
                Catch ex As Exception
                    Dim resmsg As String = "<UPSFREIGHT_RESPONSE>" & vbCrLf
                    resmsg = resmsg & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                    resmsg = resmsg & "</UPSFREIGHT_RESPONSE>"

                    Dim fso, outputFile

                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(resmsg)
                    outputFile.close()
                End Try


            Catch ex As System.Web.Services.Protocols.SoapException
                Dim resmsg As String = "<UPSFREIGHT_RESPONSE>" & vbCrLf
                resmsg = resmsg & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                resmsg = resmsg & "</UPSFREIGHT_RESPONSE>"

                Dim fso, outputFile

                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception

            Finally
                ' Console.ReadKey()
            End Try

            Return ""
        End Function
        Public Shared Function WriteRequestTest(ByVal request As FreightRateRequest) As String
            Dim stream As MemoryStream = Nothing
            Dim writer As TextWriter = Nothing
            Try
                stream = New MemoryStream()
                ' read xml in memory 
                writer = New StreamWriter(stream, Encoding.Unicode)
                ' get serialise object 
                Dim serializer As New XmlSerializer(GetType(FreightRateRequest))
                serializer.Serialize(writer, request)
                ' read object 
                Dim count As Integer = Convert.ToInt32(stream.Length)
                ' saves object in memory stream 
                Dim arr As Byte() = New Byte(count - 1) {}
                stream.Seek(0, SeekOrigin.Begin)
                ' copy stream contents in byte array 
                stream.Read(arr, 0, count)
                Dim utf As New UnicodeEncoding()
                ' convert byte array to string 
                Dim strrequestxml As String = utf.GetString(arr).Trim()
                Return utf.GetString(arr).Trim()
            Catch
                Return String.Empty
            Finally
                If stream IsNot Nothing Then
                    stream.Close()
                End If
                If writer IsNot Nothing Then
                    writer.Close()
                End If
            End Try
        End Function
        Public Shared Function WriteRequestTest(ByVal request As FreightRateResponse) As String
            Dim stream As MemoryStream = Nothing
            Dim writer As TextWriter = Nothing
            Try
                stream = New MemoryStream()
                ' read xml in memory 
                writer = New StreamWriter(stream, Encoding.Unicode)
                ' get serialise object 
                Dim serializer As New XmlSerializer(GetType(FreightRateResponse))
                serializer.Serialize(writer, request)
                ' read object 
                Dim count As Integer = Convert.ToInt32(stream.Length)
                ' saves object in memory stream 
                Dim arr As Byte() = New Byte(count - 1) {}
                stream.Seek(0, SeekOrigin.Begin)
                ' copy stream contents in byte array 
                stream.Read(arr, 0, count)
                Dim utf As New UnicodeEncoding()
                ' convert byte array to string 
                Dim strrequestxml As String = utf.GetString(arr).Trim()
                Return utf.GetString(arr).Trim()
            Catch
                Return String.Empty
            Finally
                If stream IsNot Nothing Then
                    stream.Close()
                End If
                If writer IsNot Nothing Then
                    writer.Close()
                End If
            End Try
        End Function
    End Class


    Public Class TrustAllCertificatePolicy
        Implements System.Net.ICertificatePolicy
        Public Sub New()
        End Sub

        Public Function CheckValidationResult(ByVal sp As ServicePoint, ByVal cert As System.Security.Cryptography.X509Certificates.X509Certificate, ByVal req As WebRequest, ByVal problem As Integer) As Boolean Implements ICertificatePolicy.CheckValidationResult
            Return True
        End Function
    End Class

End Namespace

