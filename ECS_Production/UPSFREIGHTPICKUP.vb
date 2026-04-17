Imports System.IO
Imports System.Xml
Imports System.Net
Imports System.Text
Imports System.Xml.Serialization
Imports ECS_Production.UF_PICKUP

Public Class UPSFREIGHTPICKUP



    Public Function processCancelPickup(ByVal sxml As String, ByVal tar As String)
        Try
            Dim response As String = ""
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Try

                Dim service As New FreightPickupService()

                Dim req As New FreightCancelPickupRequest()
                req.PickupRequestConfirmationNumber = myxml.GetElementsByTagName("PICKUPCONFORMATIONNUMBER")(0).InnerText
                req.Request = New RequestType()

                Dim requestOption As [String]() = {"1"}
                req.Request.RequestOption = requestOption

                Dim upss As New UPSSecurity()
                Dim upssSvcAccessToken As New UPSSecurityServiceAccessToken()
                upssSvcAccessToken.AccessLicenseNumber = myxml.GetElementsByTagName("ACCESSLICENSENUMBER")(0).InnerText
                upss.ServiceAccessToken = upssSvcAccessToken
                Dim upssUsrNameToken As New UPSSecurityUsernameToken()
                upssUsrNameToken.Username = myxml.GetElementsByTagName("UPSUSERNAME")(0).InnerText
                upssUsrNameToken.Password = myxml.GetElementsByTagName("UPSPASSWORD")(0).InnerText
                upss.UsernameToken = upssUsrNameToken
                service.UPSSecurityValue = upss


                Dim res As FreightCancelPickupResponse = service.ProcessFreightCancelPickup(req)


                response = "<Response>" & vbCrLf & "<Status>Cancel pickup request processed successfully!</Status>" & vbCrLf & "</Response>"
               

            Catch sex As System.Web.Services.Protocols.SoapException
                response = "<Response>" & vbCrLf & "<Error>" & sex.Message & "</Error>" & vbCrLf & "<Error>" & sex.Detail.LastChild.InnerText & "</Error>" & vbCrLf & "</Response>"
            Catch ex As Exception
            End Try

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





        Catch ex As Exception
        End Try

        Return ""
    End Function


    Public Function processPickupRequest(ByVal sxml As String, ByVal bol As String, ByVal shipno As String) As String

        Dim pickxml As New XmlDocument
        pickxml.LoadXml(sxml)




        Dim pickupConformationNumber As String = ""
        Try


            Dim freightPickupService As New FreightPickupService()
            Dim freightPickupRequest As New FreightPickupRequest()
            Dim request As New RequestType()
            Dim requestOption As [String]() = {"1"}
            request.RequestOption = requestOption
            freightPickupRequest.Request = request

            '* *****************Requestor***************************** 

            Dim requester As New RequesterType()
            requester.Name = pickxml.GetElementsByTagName("PICKUPREQUESTERCOMPANY")(0).InnerText
            requester.AttentionName = pickxml.GetElementsByTagName("PICKUPREQUESTERCONTACT")(0).InnerText
            Dim requesterPhone As New PhoneType()
            requesterPhone.Number = pickxml.GetElementsByTagName("PICKUPREQUESTERPHONE")(0).InnerText
            requesterPhone.Extension = ""
            requester.Phone = requesterPhone
            requester.ThirdPartyIndicator = pickxml.GetElementsByTagName("THIRDPARTYINDICATOR")(0).InnerText
            requester.EMailAddress = pickxml.GetElementsByTagName("PICKUPREQUESTEREMAIL")(0).InnerText
            freightPickupRequest.Requester = requester
            '* *****************Requestor***************************** 


            '* ****************ShipFrom******************************** 

            Dim shipFrom As New ShipFromType()
            Dim shipFromAddress As New AddressType()
            Dim shipFromAddressLines As [String]() = {pickxml.GetElementsByTagName("SHIPPERADDRESSLINE1")(0).InnerText}
            shipFromAddress.AddressLine = shipFromAddressLines
            shipFromAddress.City = pickxml.GetElementsByTagName("SHIPPPERCITY")(0).InnerText
            shipFromAddress.StateProvinceCode = pickxml.GetElementsByTagName("SHIPPERSTATEPROVINCECODE")(0).InnerText
            shipFromAddress.PostalCode = pickxml.GetElementsByTagName("SHIPPERPOSTALCODE")(0).InnerText
            shipFromAddress.CountryCode = pickxml.GetElementsByTagName("SHIPPERCOUNTRYCODE")(0).InnerText
            shipFrom.Address = shipFromAddress
            shipFrom.AttentionName = ""
            shipFrom.Name = pickxml.GetElementsByTagName("SHIPPERNAME")(0).InnerText

            Dim shipFromPhone As New PhoneType()
            shipFromPhone.Number = pickxml.GetElementsByTagName("SHIPPERPHONE")(0).InnerText

            shipFromPhone.Extension = ""
            shipFrom.Phone = shipFromPhone
            shipFrom.EMailAddress = pickxml.GetElementsByTagName("SHIPPEREMAIL")(0).InnerText
            freightPickupRequest.ShipFrom = shipFrom
            '* ****************ShipFrom******************************* 


            '* ***************Existing Shipment Id********************* 

            Dim existingShipIDType As New ExistingShipmentIDType()
            existingShipIDType.BOLID = bol
            existingShipIDType.ShipmentNumber = shipno
            freightPickupRequest.ExistingShipmentID = existingShipIDType
            '* ***************Existing Shipment Id********************* 


            '* ****************PickupDate and Delivery Instr************* 

            freightPickupRequest.PickupDate = pickxml.GetElementsByTagName("PICKUPDATE")(0).InnerText
            freightPickupRequest.EarliestTimeReady = pickxml.GetElementsByTagName("PICKUPEARLIESTTIMEREADY")(0).InnerText
            freightPickupRequest.LatestTimeReady = pickxml.GetElementsByTagName("PICKUPLATESTTIMEREADY")(0).InnerText
            freightPickupRequest.DeliveryInstructions = pickxml.GetElementsByTagName("PICKUPDELIVERYINSTRUCTIONS")(0).InnerText
            freightPickupRequest.PickupInstructions = pickxml.GetElementsByTagName("PICKUPINSTRUCTIONS")(0).InnerText
            freightPickupRequest.DestinationCountryCode = pickxml.GetElementsByTagName("CONSIGNEECOUNTRYCODE")(0).InnerText
            '* ****************PickupDate and Delivery Instr************* 


            Dim upss As New UPSSecurity()
            Dim upssSvcAccessToken As New UPSSecurityServiceAccessToken()
            upssSvcAccessToken.AccessLicenseNumber = pickxml.GetElementsByTagName("ACCESSLICENSENUMBER")(0).InnerText
            upss.ServiceAccessToken = upssSvcAccessToken
            Dim upssUsrNameToken As New UPSSecurityUsernameToken()
            upssUsrNameToken.Username = pickxml.GetElementsByTagName("UPSUSERNAME")(0).InnerText
            upssUsrNameToken.Password = pickxml.GetElementsByTagName("UPSPASSWORD")(0).InnerText
            upss.UsernameToken = upssUsrNameToken
            freightPickupService.UPSSecurityValue = upss

            '' System.Net.ServicePointManager.CertificatePolicy = New TrustAllCertificatePolicy()
            Console.WriteLine(freightPickupRequest)

            WriteRequest(freightPickupRequest, lookupfolder & "shipping\xml\UPSFREIGHT_PICKUPREQUEST.xml")
            Dim freightPickupResponse As FreightPickupResponse = freightPickupService.ProcessFreightPickup(freightPickupRequest)
            WriteSMCRequest(freightPickupResponse, lookupfolder & "shipping\xml\UPSFREIGHT_PICKUPRESPONSE.xml")

            pickupConformationNumber = freightPickupResponse.PickupRequestConfirmationNumber

        Catch ex As System.Web.Services.Protocols.SoapException
            pickupConformationNumber = ex.Detail.LastChild.InnerText
        Catch ex As Exception
        End Try


        Return pickupConformationNumber
    End Function

    Public Shared Sub WriteSMCRequest(ByVal request As FreightPickupResponse, ByVal filename As String)
        Try
            If File.Exists(filename) Then
                File.Delete(filename)
            End If
            Dim serializer As New XmlSerializer(GetType(FreightPickupResponse))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub


    Public Shared Sub WriteRequest(ByVal request As FreightPickupRequest, ByVal filename As String)
        Try
            If File.Exists(filename) Then
                File.Delete(filename)
            End If
            Dim serializer As New XmlSerializer(GetType(FreightPickupRequest))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub


End Class
