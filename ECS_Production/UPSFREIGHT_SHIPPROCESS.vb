Imports System.IO
Imports System.Xml
Imports System.Net
Imports System.Text
Imports System.Xml.Serialization
Imports ECS_Production.UPSFRSHIP
Public Class UPSFREIGHT_SHIPPROCESS


    Public Function processShipment(ByVal sxml As String, ByVal tar As String)
        Try
            Dim myxml As New XmlDocument()
            myxml.LoadXml(sxml)
            Dim freightShipService As New FreightShipService()
            Dim freightShipRequest As New FreightShipRequest()
            Dim request As New RequestType()
            Dim requestOption As [String]() = {"1"}
            request.RequestOption = requestOption
            freightShipRequest.Request = request
            Dim shipment As New UPSFRSHIP.ShipmentType()

            '* ****************ShipFrom******************************* 

            Dim shipFrom As New ShipFromType()
            Dim shipFromAddress As New FreightShipAddressType()
            Dim shipFromAddressLines As [String]() = {myxml.GetElementsByTagName("SHIPPERADDRESSLINE1")(0).InnerText, myxml.GetElementsByTagName("SHIPPERADDRESSLINE2")(0).InnerText}
            shipFromAddress.AddressLine = shipFromAddressLines
            shipFromAddress.City = myxml.GetElementsByTagName("SHIPPPERCITY")(0).InnerText
            shipFromAddress.StateProvinceCode = myxml.GetElementsByTagName("SHIPPERSTATEPROVINCECODE")(0).InnerText
            shipFromAddress.PostalCode = myxml.GetElementsByTagName("SHIPPERPOSTALCODE")(0).InnerText
            shipFromAddress.CountryCode = myxml.GetElementsByTagName("SHIPPERCOUNTRYCODE")(0).InnerText
            shipFrom.Address = shipFromAddress
            shipFrom.AttentionName = myxml.GetElementsByTagName("SHIPPERNAME")(0).InnerText
            shipFrom.Name = myxml.GetElementsByTagName("SHIPPERNAME")(0).InnerText

            Dim shipFromPhone As New FreightShipPhoneType()
            shipFromPhone.Number = myxml.GetElementsByTagName("SHIPPERPHONE")(0).InnerText
            shipFromPhone.Extension = ""
            shipFrom.Phone = shipFromPhone
            shipFrom.EMailAddress = myxml.GetElementsByTagName("SHIPPEREMAIL")(0).InnerText

            shipment.ShipFrom = shipFrom
            '* ****************ShipFrom******************************* 


            shipment.ShipperNumber = myxml.GetElementsByTagName("UPSACCOUNTNUMBER")(0).InnerText

            '* ****************ShipTo*************************************** 

            Dim shipTo As New ShipToType()
            Dim shipToAddress As New FreightShipAddressType()
            Dim shipToAddressLines As [String]() = {myxml.GetElementsByTagName("CONSIGNEEADDRESSLINE1")(0).InnerText, myxml.GetElementsByTagName("CONSIGNEEADDRESSLINE2")(0).InnerText}
            shipToAddress.AddressLine = shipToAddressLines
            shipToAddress.City = myxml.GetElementsByTagName("CONSIGNEECITY")(0).InnerText
            shipToAddress.StateProvinceCode = myxml.GetElementsByTagName("CONSIGNEESTATEPROVINCECODE")(0).InnerText
            shipToAddress.PostalCode = myxml.GetElementsByTagName("CONSIGNEEPOSTALCODE")(0).InnerText
            shipToAddress.CountryCode = myxml.GetElementsByTagName("CONSIGNEECOUNTRYCODE")(0).InnerText
            shipTo.Address = shipToAddress
            shipTo.AttentionName = myxml.GetElementsByTagName("CONSIGNEECONTACT")(0).InnerText
            shipTo.Name = myxml.GetElementsByTagName("CONSIGNEENAME")(0).InnerText
            Dim shipToPhone As New FreightShipPhoneType()
            shipToPhone.Number = myxml.GetElementsByTagName("CONSIGNEEPHONE")(0).InnerText
            shipToPhone.Extension = ""
            shipTo.Phone = shipToPhone
            shipTo.EMailAddress = myxml.GetElementsByTagName("CONSIGNEEEMAIL")(0).InnerText
            shipment.ShipTo = shipTo
            '* ****************ShipTo*************************************** 


            '* ***************PaymentInformationType************************* 

            Dim paymentInfo As New PaymentInformationType()
            Dim payer As New PayerType()
            payer.AttentionName = myxml.GetElementsByTagName("PAYERCONTACT")(0).InnerText
            payer.Name = myxml.GetElementsByTagName("PAYERNAME")(0).InnerText
            Dim payerPhone As New FreightShipPhoneType()
            payerPhone.Number = myxml.GetElementsByTagName("PAYERPHONE")(0).InnerText
            payerPhone.Extension = ""
            payer.Phone = payerPhone
            payer.ShipperNumber = myxml.GetElementsByTagName("PAYERNUMBER")(0).InnerText
            payer.EMailAddress = myxml.GetElementsByTagName("PAYEREMAIL")(0).InnerText

            Dim payerAddress As New FreightShipAddressType()
            Dim payerAddressLines As [String]() = {myxml.GetElementsByTagName("PAYERADDRESSLINE1")(0).InnerText, myxml.GetElementsByTagName("PAYERADDRESSLINE2")(0).InnerText}
            payerAddress.AddressLine = payerAddressLines
            payerAddress.City = myxml.GetElementsByTagName("PAYERCITY")(0).InnerText
            payerAddress.StateProvinceCode = myxml.GetElementsByTagName("PAYERSTATEPROVINCECODE")(0).InnerText
            payerAddress.PostalCode = myxml.GetElementsByTagName("PAYERPOSTALCODE")(0).InnerText
            payerAddress.CountryCode = myxml.GetElementsByTagName("PAYERCOUNTRYCODE")(0).InnerText
            payer.Address = payerAddress
            payer.ShipperNumber = myxml.GetElementsByTagName("PAYERNUMBER")(0).InnerText
            paymentInfo.Payer = payer


            Dim shipBillOption As New ShipCodeDescriptionType()
            shipBillOption.Code = myxml.GetElementsByTagName("SB_OPTIONCODE")(0).InnerText
            shipBillOption.Description = myxml.GetElementsByTagName("SB_OPTIONDESCRIPTION")(0).InnerText
            paymentInfo.ShipmentBillingOption = shipBillOption
            shipment.PaymentInformation = paymentInfo
            '* ***************PaymentInformationType************************* 


            '* ***************Service************************************** 

            Dim service As New ShipCodeDescriptionType()
            service.Code = myxml.GetElementsByTagName("SERVICECODE")(0).InnerText
            service.Description = myxml.GetElementsByTagName("SERVICEDESCRIPTION")(0).InnerText
            shipment.Service = service
            '* ***************Service************************************** 


            'Below sample contains dummy data for your reference
            'Please update dummy date as per your requirement
            '* **************Commodity************************************* 

            Dim commodity() As CommodityType
            ReDim Preserve commodity(myxml.GetElementsByTagName("COMMODITYDESCRIPTION").Count - 1)

            For i As Integer = 0 To myxml.GetElementsByTagName("COMMODITYDESCRIPTION").Count - 1

                commodity(i) = New CommodityType
                commodity(i).NumberOfPieces = myxml.GetElementsByTagName("NUMBEROFPIECES")(i).InnerText
                Dim nmfcCommodity As New NMFCCommodityType()
                nmfcCommodity.PrimeCode = myxml.GetElementsByTagName("NMFCCODE")(i).InnerText
                'nmfcCommodity.SubCode = "02";
                commodity(i).NMFCCommodity = nmfcCommodity
                commodity(i).FreightClass = myxml.GetElementsByTagName("FREIGHTCLASS")(i).InnerText
                Dim packagingType As New ShipCodeDescriptionType()
                packagingType.Code = myxml.GetElementsByTagName("PKGCODE")(i).InnerText
                packagingType.Description = myxml.GetElementsByTagName("PKGDESCRIPTION")(i).InnerText
                commodity(i).PackagingType = packagingType
                Dim weight As New WeightType()
                weight.Value = myxml.GetElementsByTagName("WEIGHTVALUE")(i).InnerText
                Dim unitOfMeasurement As New FreightShipUnitOfMeasurementType()
                unitOfMeasurement.Code = myxml.GetElementsByTagName("UNITOFMEASUREMENTCODE")(i).InnerText
                unitOfMeasurement.Description = myxml.GetElementsByTagName("UNITOFMEASUREMENTDESCRIPTION")(i).InnerText
                weight.UnitOfMeasurement = unitOfMeasurement
                commodity(i).Weight = weight
                Dim commodityValue As New CommodityValueType()
                commodityValue.CurrencyCode = myxml.GetElementsByTagName("CURRENCYCODE")(0).InnerText
                commodityValue.MonetaryValue = myxml.GetElementsByTagName("MONETARYVALUE")(0).InnerText
                commodity(i).CommodityValue = commodityValue
                commodity(i).Description = myxml.GetElementsByTagName("COMMODITYDESCRIPTION")(0).InnerText
            Next
            shipment.Commodity = commodity



            '* **************HandlingUnitOne************************** 

            Dim handlingUnit As New HandlingUnitType()
            handlingUnit.Quantity = myxml.GetElementsByTagName("QUANTITY")(0).InnerText
            Dim handlingUnitType As New ShipCodeDescriptionType()
            handlingUnitType.Code = myxml.GetElementsByTagName("HANDLINGUNITONECODE")(0).InnerText
            handlingUnitType.Description = myxml.GetElementsByTagName("HANDLINGUNITONEDESCRIPTION")(0).InnerText
            handlingUnit.Type = handlingUnitType
            shipment.HandlingUnitOne = handlingUnit



            '* **************Commodity************************************* 
            Dim dobj As New DocumentsType()
            shipment.Documents = dobj

            Dim im As ImageType() = New ImageType(0) {}
            im(0) = New ImageType()
            im(0).Type = New ShipCodeDescriptionType()
            im(0).Format = New ShipCodeDescriptionType()
            im(0).Type.Code = "21"
            im(0).Format.Code = "01"
            shipment.Documents.Image = im

            'shipment.HandlingUnitTwo = New HandlingUnitType()
            'shipment.HandlingUnitTwo.Quantity = "2"
            'shipment.HandlingUnitTwo.Type = New ShipCodeDescriptionType()
            'shipment.HandlingUnitTwo.Type.Code = "SKD"
            'shipment.HandlingUnitTwo.Type.Description = "SKID"
            '* **************HandlingUnitOne************************** 


            'Dim shopt() As ShipmentServiceOptionsType

            'ReDim Preserve shopt(0)
            'shopt(0) = New ShipmentServiceOptionsType
            'shopt(0).COD = New CODType
            'shopt(0).COD.CODBillingOption = New ShipCodeDescriptionType
            'shopt(0).COD.CODBillingOption.Code = ""
            'shopt(0).COD.CODBillingOption.Description = ""

            'shopt(0).COD.CODValue = New CODValueType


            'shopt(0).COD.CODValue.MonetaryValue = myxml.GetElementsByTagName("CODAMOUNT")(0).InnerText()



            Dim upss As New UPSSecurity()
            Dim upssSvcAccessToken As New UPSSecurityServiceAccessToken()
            upssSvcAccessToken.AccessLicenseNumber = myxml.GetElementsByTagName("ACCESSLICENSENUMBER")(0).InnerText
            '"FC45B4B21F34AF0C";// "6CB44746AB3B16A6";// "FC45B4B21F34AF0C";//'"1C84D15B245B91E0";//
            upss.ServiceAccessToken = upssSvcAccessToken
            Dim upssUsrNameToken As New UPSSecurityUsernameToken()
            upssUsrNameToken.Username = myxml.GetElementsByTagName("UPSUSERNAME")(0).InnerText
            upssUsrNameToken.Password = myxml.GetElementsByTagName("UPSPASSWORD")(0).InnerText
            upss.UsernameToken = upssUsrNameToken
            freightShipService.UPSSecurityValue = upss

            freightShipRequest.Shipment = shipment

            ' System.Net.ServicePointManager.CertificatePolicy = new FreightShipWSSample.TrustAllCertificatePolicy();
            Console.WriteLine(freightShipRequest)
            Dim response As String = ""
            Try
                WriteRequest(freightShipRequest, lookupfolder & "shipping\xml\upsfreightrequest_" & tar & ".xml")
                Dim fresponse As FreightShipResponse = freightShipService.ProcessShipment(freightShipRequest)
                WriteSMCRequest(fresponse, lookupfolder & "shipping\xml\uspfreightresponse_" & tar & ".xml")

                If fresponse.ShipmentResults.Documents.Image.Length > 0 Then


                    Dim pickconformnumber As String = ""
                    Try

                        Dim pickupobj As New UPSFREIGHTPICKUP
                        pickconformnumber = pickupobj.processPickupRequest(sxml, fresponse.ShipmentResults.BOLID, fresponse.ShipmentResults.ShipmentNumber)
                    Catch ex As Exception

                    End Try


                    Dim str As [String] = ""
                    str = fresponse.ShipmentResults.Documents.Image(0).GraphicImage
                    Dim base64byte As Byte() = Convert.FromBase64String(str)

                    Dim obj As FileStream = File.Create(labelpath & "UPSFreigthLabe" + fresponse.ShipmentResults.ShipmentNumber & ".pdf")
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()
                    obj.Dispose()
                    Try
                        Dim strpdfname As String = labelpath & "UPSFreigthLabe" + fresponse.ShipmentResults.ShipmentNumber & ".pdf"
                        RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & globalLaserPrinter & """")
                    Catch ex As Exception

                    End Try
                    response = "<Response>" & vbCrLf
                    response = response & "<TrackingNumber>" & fresponse.ShipmentResults.ShipmentNumber & "</TrackingNumber>" & vbCrLf
                    response = response & "<BolID>" & fresponse.ShipmentResults.BOLID & "</BolID>" & vbCrLf
                    response = response & "<PickupConformationNumber>" & pickconformnumber & "</PickupConformationNumber>" & vbCrLf
                    response = response & "<TotalCharge>" & fresponse.ShipmentResults.TotalShipmentCharge.MonetaryValue & "</TotalCharge>" & vbCrLf
                    response = response & "</Response>"
                    Try
                        Try
                            If System.IO.File.Exists(lookupfolder & "Shipping\ecs\response\" & tar) Then
                                System.IO.File.Delete(lookupfolder & "Shipping\ecs\response\" & tar)
                            End If
                        Catch ex As Exception
                        End Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        objWriter.WriteLine(response)
                        objWriter.Close()
                        objWriter.Dispose()
                    Catch ex As Exception
                    End Try

                Else
                    response = ""
                    response = "<Response>" & vbCrLf
                    For i As Integer = 0 To fresponse.Response.Alert.Length - 1
                        response = response & "<Error>" & fresponse.Response.Alert(i).Description & "</Error>" & vbCrLf
                    Next
                    response = response & "</Response>"
                    Try
                        Try
                            If System.IO.File.Exists(lookupfolder & "Shipping\ecs\response\" & tar) Then
                                System.IO.File.Delete(lookupfolder & "Shipping\ecs\response\" & tar)
                            End If
                        Catch ex As Exception
                        End Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        objWriter.WriteLine(response)
                        objWriter.Close()
                        objWriter.Dispose()
                    Catch ex As Exception
                    End Try

                End If


            Catch sex As System.Web.Services.Protocols.SoapException

                Dim str As String = ""
                str = str & "  " & sex.Detail.LastChild.InnerText
                'str = str & "   " & sex.Detail.LastChild.OuterXml

                response = ""
                response = "<Response>" & vbCrLf
                response = response & "<Error>" & str & "</Error>" & vbCrLf
                response = response & "</Response>"


                Try
                    Try
                        If System.IO.File.Exists(lookupfolder & "Shipping\ecs\response\" & tar) Then
                            System.IO.File.Delete(lookupfolder & "Shipping\ecs\response\" & tar)
                        End If
                    Catch ex1 As Exception
                    End Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter.WriteLine(response)
                    objWriter.Close()
                    objWriter.Dispose()
                     Return ""
                Catch ex2 As Exception
                End Try


            Catch ex As Exception
                Try



                    response = ""
                    response = "<Response>" & vbCrLf

                    response = response & "<Error>" & ex.Message & "</Error>" & vbCrLf

                    response = response & "</Response>"
                    Try
                        Try
                            If System.IO.File.Exists(lookupfolder & "Shipping\ecs\response\" & tar) Then
                                System.IO.File.Delete(lookupfolder & "Shipping\ecs\response\" & tar)
                            End If
                        Catch ex1 As Exception
                        End Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        objWriter.WriteLine(response)
                        objWriter.Close()
                        objWriter.Dispose()
                    Catch ex2 As Exception
                    End Try

                Catch ex1 As Exception

                End Try
            End Try

        Catch ex As Exception

            Try
                Try
                    If System.IO.File.Exists(lookupfolder & "Shipping\ecs\response\" & tar) Then
                        System.IO.File.Delete(lookupfolder & "Shipping\ecs\response\" & tar)
                    End If
                Catch ex1 As Exception
                End Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                objWriter.WriteLine("<Response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</Response>")
                objWriter.Close()
                objWriter.Dispose()
            Catch ex2 As Exception
            End Try
        End Try
        Return ""

    End Function

    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New Diagnostics.ProcessStartInfo(executable, arguments)

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Printer process details are : " & executable & "         " & arguments)
                objWriter.Close()
            Catch ex As Exception
            End Try


            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Diagnostics.Process()
            process.StartInfo = starter
            process.Start()

            Dim pdfsleeptime As Integer = 10000

            Try
                Using sr As New StreamReader(lookupfolder & "Shipping\Printers\ADOBEPDF.txt")
                    pdfsleeptime = sr.ReadLine
                End Using
            Catch ex As Exception

            End Try
            System.Threading.Thread.Sleep(pdfsleeptime)
            Try
                process.Kill()
            Catch ex As Exception

            End Try

        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Got Exception inside Run Executable: " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
        End Try


        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("Label Print Processed Succussfully.")
            objWriter.Close()
        Catch ex1 As Exception
        End Try

    End Sub


    Public Sub WriteSMCRequest(ByVal request As FreightShipResponse, ByVal filename As String)
        Try
            If File.Exists(filename) Then
                File.Delete(filename)
            End If
            Dim serializer As New XmlSerializer(GetType(FreightShipResponse))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub


    Public Sub WriteRequest(ByVal request As FreightShipRequest, ByVal filename As String)
        Try
            If File.Exists(filename) Then
                File.Delete(filename)
            End If
            Dim serializer As New XmlSerializer(GetType(FreightShipRequest))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub






End Class
