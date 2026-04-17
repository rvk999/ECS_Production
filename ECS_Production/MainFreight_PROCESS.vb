Imports System
Imports System.IO
Imports System.Linq
Imports System.Net
Imports System.Text
Imports System.Xml
Imports System.Xml.Linq

Public Class MainFreight_PROCESS
    Dim Tracking As String = ""
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Dim label_image_byte_code As String = ""
    Dim reqXML As New XmlDocument
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Dim Imagedata_Tags As String = ""
    Public labelurl() As String = Nothing
    Dim htmlbolurl As String = Nothing
    Public labelurldata As String = ""
    Dim ResultMs As String = ""
    Dim ErrorResponse As String = "", errormsg As String = ""
    Dim URL As String = ""
    Dim RATEURL As String = ""
    Dim EnvironmentCheck As String = ""
    Dim RoutingType As String = ""
    Dim TransportMode As String = ""
    Dim BookingsubscriptionKey As String = ""
    Dim HousebillNumber As String = ""
    Dim ShippingInstructions As String = ""
    Dim HostName As String = ""
    Dim RateFreight As String = ""
    Dim Insurance As String = ""
    Dim DeclaredValue As String = ""
    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim reqXML As New XmlDocument
        reqXML.LoadXml(sxml)
        Dim SOAPActionURL As String = ""
        Try
            URL = reqXML.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception
        End Try
        If URL = "" Or URL Is Nothing Then
            URL = "http://webservicesuat.mainfreightusa.com/MainfreightBooking/Service.svc"
        End If
        If SOAPActionURL = "" Or SOAPActionURL Is Nothing Then
            SOAPActionURL = "http://tempuri.org/IService/SubmitBooking"
        End If
        Try
            RATEURL = reqXML.GetElementsByTagName("RateUrl")(0).InnerText
        Catch ex As Exception
        End Try
        If RATEURL = "" Or RATEURL Is Nothing Then
            RATEURL = "http://webservicesuat.mainfreightusa.com/MainfreightRating/Service.svc"
        End If
        Try
            HostName = reqXML.GetElementsByTagName("ManinFreightHostName")(0).InnerText
        Catch ex As Exception
        End Try
        If HostName = "" Or HostName Is Nothing Then
            HostName = "webservicesuat.mainfreightusa.com"
        End If
        Try
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim PaymentXml As New XmlDocument
            Dim PicupXml As New XmlDocument
            Dim SplServicesXml As New XmlDocument
            Dim IntXml As New XmlDocument
            Dim FreightShipDetailxml As New XmlDocument
            Try
                PaymentXml.LoadXml(reqXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)
            Catch ex As Exception
            End Try
            Try
                PicupXml.LoadXml(reqXML.GetElementsByTagName("PickupInformation")(0).OuterXml)
            Catch ex As Exception
            End Try
            Try
                IntXml.LoadXml(reqXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception
            End Try
            Try
                SplServicesXml.LoadXml(reqXML.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception
            End Try
            Try
                FreightShipDetailxml.LoadXml(reqXML.GetElementsByTagName("FreightShipmentDetail")(0).OuterXml)
            Catch ex As Exception
            End Try
            Dim Packlist As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
            Dim trackingno As [String]() = New [String](Integer.Parse(reqXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(reqXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(reqXML.GetElementsByTagName("PackageCount")(0).InnerText)
            Try
                ReDim Preserve labelurl(trackingno.Length - 1)
            Catch ex As Exception

            End Try

            Dim strLTLTrackno As String = ""
            Try
                strLTLTrackno = reqXML.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            Catch ex As Exception
            End Try
            If strLTLTrackno.Trim() = "" Then
                strLTLTrackno = "HB" & System.DateTime.Now.ToString("yyyyMMddHHmmssffff")
            End If
            Try
                EnvironmentCheck = reqXML.GetElementsByTagName("Environment")(0).InnerText
            Catch ex As Exception

            End Try
            If EnvironmentCheck = "" Or EnvironmentCheck.ToUpper() = "TEST" Then
                EnvironmentCheck = "Test"
            End If
            Try
                RoutingType = reqXML.GetElementsByTagName("RoutingType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                TransportMode = reqXML.GetElementsByTagName("TransportMode")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                BookingsubscriptionKey = reqXML.GetElementsByTagName("BOOKSubscriptionKey")(0).InnerText
            Catch ex As Exception

            End Try
            If BookingsubscriptionKey = "" Then
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>MAINFREIGHT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & "BOOKSubscriptionKey should not be empty."
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                'Return ErrorResponse
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End If

            Try
                ShippingInstructions = reqXML.GetElementsByTagName("ShippingInstructions")(0).InnerText
            Catch ex As Exception

            End Try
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
            Dim strFreight As String = ""
            'Try
            '    strFreight = prepareFreightShop(sxml)
            '    Dim Freightxml As New XmlDocument
            '    If RateFreight = "" Then
            '        'Return strFreight
            '        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            '            sw.Write(strFreight)
            '        End Using
            '        Return ""
            '    Else
            '        freight(0) = RateFreight
            '    End If
            'Catch ex As Exception
            'End Try
            Try
                If reqXML.GetElementsByTagName("RateAPIFlag")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                    strFreight = prepareFreightShop(sxml)
                    Dim Freightxml As New XmlDocument
                    If RateFreight = "" Then
                        'Return strFreight
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(strFreight)
                        End Using
                        Return ""
                    Else
                        freight(0) = RateFreight
                    End If
                Else
                    freight(0) = "0.0"
                End If
            Catch ex As Exception
            End Try
            'freight(0) = "0.0"

            Dim strRequest As String = ""
            Try
                strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:tem=""http://tempuri.org/"" xmlns:wcf=""http://schemas.datacontract.org/2004/07/wcfMainfreightBooking.Models"" xmlns:wcf1=""http://schemas.datacontract.org/2004/07/wcfMainfreightBooking"" xmlns:i=""i"">" & vbCrLf
                strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
                strRequest = strRequest & "<soapenv:Body>" & vbCrLf
                strRequest = strRequest & "<tem:SubmitBooking>" & vbCrLf
                strRequest = strRequest & "<tem:subscriptionKey>" & BookingsubscriptionKey & "</tem:subscriptionKey>" & vbCrLf
                ''strRequest = strRequest & "<tem:subscriptionKey>00000000-0000-0000-0000-000000000000</tem:subscriptionKey>" & vbCrLf
                strRequest = strRequest & "<tem:shipment>" & vbCrLf
                strRequest = strRequest & "<wcf:Accessorials>" & vbCrLf

                Try
                    If reqXML.GetElementsByTagName("AppointmentDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>AppointmentDelivery</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("AppointmentPickup")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>AppointmentPickup</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("DebrisRemoval")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>DebrisRemoval</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("FourManDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>FourManDelivery</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("FourManPickup")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>FourManPickup</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("HazardousShipment")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>HazardousShipment</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>InsideDelivery</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>InsidePickup</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("LiftgateDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>LiftgateDelivery</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("LiftgatePickup")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>LiftgatePickup</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>LimitedAccessDelivery</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>LimitedAccessPickup</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("NotificationRequired")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>NotificationRequired</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("OverSizeShipment")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>OverSizeShipment</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("Packing")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>Packing</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("PalletJack")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>PalletJack</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>ResidentialDelivery</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>ResidentialPickup</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("ThreeManDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>ThreeManDelivery</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("ThreeManPickup")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>ThreeManPickup</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("TwoManDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>TwoManDelivery</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("TwoManPickup")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>TwoManPickup</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("Unpacking")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>Unpacking</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If reqXML.GetElementsByTagName("WhiteGlove")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "<wcf1:Accessorials>WhiteGlove</wcf1:Accessorials>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try

                strRequest = strRequest & "</wcf:Accessorials>" & vbCrLf
                strRequest = strRequest & "<wcf:ConsigneeReferenceNumber>" & reqXML.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText & "</wcf:ConsigneeReferenceNumber>" & vbCrLf

                strRequest = strRequest & "<wcf:DestinationAddress1>" & removeSplcharactersXML(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "</wcf:DestinationAddress1>" & vbCrLf
                strRequest = strRequest & "<wcf:DestinationAddress2>" & removeSplcharactersXML(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText) & "</wcf:DestinationAddress2>" & vbCrLf
                strRequest = strRequest & "<wcf:DestinationCity>" & removeSplcharactersXML(shipTo.GetElementsByTagName("City")(0).InnerText) & "</wcf:DestinationCity>" & vbCrLf
                strRequest = strRequest & "<wcf:DestinationContactEmail>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</wcf:DestinationContactEmail>" & vbCrLf
                strRequest = strRequest & "<wcf:DestinationContactName>" & removeSplcharactersXML(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</wcf:DestinationContactName>" & vbCrLf
                strRequest = strRequest & "<wcf:DestinationContactPhone>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</wcf:DestinationContactPhone>" & vbCrLf
                strRequest = strRequest & "<wcf:DestinationCountry>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</wcf:DestinationCountry>" & vbCrLf
                strRequest = strRequest & "<wcf:DestinationName>" & removeSplcharactersXML(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</wcf:DestinationName>" & vbCrLf
                'strRequest = strRequest & "<wcf:DestinationRequiredFrom></wcf:DestinationRequiredFrom>" & vbCrLf '" & reqXML.GetElementsByTagName("EarliestTimeReady")(0).InnerText & "
                'strRequest = strRequest & "<wcf:DestinationRequiredTo></wcf:DestinationRequiredTo>" & vbCrLf '" & reqXML.GetElementsByTagName("LatestTimeReady")(0).InnerText & "
                strRequest = strRequest & "<wcf:DestinationState>" & removeSplcharactersXML(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</wcf:DestinationState>" & vbCrLf
                strRequest = strRequest & "<wcf:DestinationZip>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</wcf:DestinationZip>" & vbCrLf
                If EnvironmentCheck.ToUpper() = "TEST" Then
                    strRequest = strRequest & "<wcf:Environment>Test</wcf:Environment>" & vbCrLf
                Else
                    strRequest = strRequest & "<wcf:Environment>Production</wcf:Environment>" & vbCrLf
                End If

                strRequest = strRequest & "<wcf:Fees>" & vbCrLf
                Try
                    If Convert.ToDouble(Insurance) > 0 Then
                        strRequest = strRequest & "<wcf:Fee>" & vbCrLf
                        strRequest = strRequest & "<wcf:Amount>" & Math.Round(Convert.ToDouble(reqXML.GetElementsByTagName("InsuranceAmount")(0).InnerText)) & "</wcf:Amount>" & vbCrLf 'Math.Ceiling(Convert.ToDouble())
                        strRequest = strRequest & "<wcf:FeeType>Insurance</wcf:FeeType>" & vbCrLf
                        strRequest = strRequest & "</wcf:Fee>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Try
                    If Insurance = "0" Then
                        If Convert.ToDouble(reqXML.GetElementsByTagName("DeclaredValue")(0).InnerText) > 0 Then
                            strRequest = strRequest & "<wcf:Fee>" & vbCrLf
                            strRequest = strRequest & "<wcf:Amount>" & Math.Round(Convert.ToDouble(reqXML.GetElementsByTagName("DeclaredValue")(0).InnerText)) & "</wcf:Amount>" & vbCrLf 'Math.Ceiling(Convert.ToDouble())
                            strRequest = strRequest & "<wcf:FeeType>DeclaredValue</wcf:FeeType>" & vbCrLf
                            strRequest = strRequest & "</wcf:Fee>" & vbCrLf
                        End If
                    End If
                Catch ex As Exception
                End Try
                strRequest = strRequest & "</wcf:Fees>" & vbCrLf

                strRequest = strRequest & "<wcf:Housebill>" & strLTLTrackno & "</wcf:Housebill>" & vbCrLf
                strRequest = strRequest & "<wcf:Notes>" & removeSplcharactersXML(ShippingInstructions) & "</wcf:Notes>" & vbCrLf

                strRequest = strRequest & "<wcf:OriginAddress1>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText) & "</wcf:OriginAddress1>" & vbCrLf
                strRequest = strRequest & "<wcf:OriginAddress2>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText) & "</wcf:OriginAddress2>" & vbCrLf
                strRequest = strRequest & "<wcf:OriginCity>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</wcf:OriginCity>" & vbCrLf
                strRequest = strRequest & "<wcf:OriginContactEmail>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</wcf:OriginContactEmail>" & vbCrLf
                strRequest = strRequest & "<wcf:OriginContactName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</wcf:OriginContactName>" & vbCrLf
                strRequest = strRequest & "<wcf:OriginContactPhone>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</wcf:OriginContactPhone>" & vbCrLf
                strRequest = strRequest & "<wcf:OriginCountry>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</wcf:OriginCountry>" & vbCrLf
                strRequest = strRequest & "<wcf:OriginName>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText) & "</wcf:OriginName>" & vbCrLf
                'strRequest = strRequest & "<wcf:OriginReadyFrom></wcf:OriginReadyFrom>" & vbCrLf '" & reqXML.GetElementsByTagName("EarliestTimeReady")(0).InnerText & "
                'strRequest = strRequest & "<wcf:OriginReadyTo></wcf:OriginReadyTo>" & vbCrLf '" & reqXML.GetElementsByTagName("LatestTimeReady")(0).InnerText & "
                strRequest = strRequest & "<wcf:OriginState>" & removeSplcharactersXML(shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText) & "</wcf:OriginState>" & vbCrLf
                strRequest = strRequest & "<wcf:OriginZip>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</wcf:OriginZip>" & vbCrLf
                strRequest = strRequest & "<wcf:ServiceLevel>" & reqXML.GetElementsByTagName("ServiceType")(0).InnerText & "</wcf:ServiceLevel>" & vbCrLf
                'strRequest = strRequest & "<wcf:ServiceLevel>ThreeToFiveDay</wcf:ServiceLevel>" & vbCrLf
                strRequest = strRequest & "<wcf:ShipmentLines>" & vbCrLf
                For j As Integer = 0 To packcount - 1
                    Dim Packlxml As New XmlDocument
                    Packlxml.LoadXml(reqXML.GetElementsByTagName("Packagedetails")(j).OuterXml)
                    strRequest = strRequest & "<wcf:ShipmentLine>" & vbCrLf
                    strRequest = strRequest & "<wcf:Description>" & removeSplcharactersXML(Packlxml.GetElementsByTagName("Description")(0).InnerText) & "</wcf:Description>" & vbCrLf
                    'If Packlxml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper() = "IN" Then
                    strRequest = strRequest & "<wcf:Height>" & Math.Round(Convert.ToDouble(Packlxml.GetElementsByTagName("Height")(0).InnerText)) & "</wcf:Height>" & vbCrLf
                    strRequest = strRequest & "<wcf:Length>" & Math.Round(Convert.ToDouble(Packlxml.GetElementsByTagName("Length")(0).InnerText)) & "</wcf:Length>" & vbCrLf

                    strRequest = strRequest & "<wcf:LinearUnit>" & Packlxml.GetElementsByTagName("DimensionUnit")(0).InnerText & "</wcf:LinearUnit>" & vbCrLf
                    'ElseIf Packlxml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper() = "CM" Then
                    'strRequest = strRequest & "<wcf:Height>" & Packlxml.GetElementsByTagName("Height")(0).InnerText & "</wcf:Height>" & vbCrLf
                    'strRequest = strRequest & "<wcf:Length>" & Packlxml.GetElementsByTagName("Length")(0).InnerText & "</wcf:Length>" & vbCrLf
                    'strRequest = strRequest & "<wcf:Width>" & Packlxml.GetElementsByTagName("Width")(0).InnerText & "</wcf:Width>" & vbCrLf
                    'strRequest = strRequest & "<wcf:LinearUnit>" & Packlxml.GetElementsByTagName("DimensionUnit")(0).InnerText & "</wcf:LinearUnit>" & vbCrLf
                    'End If
                    strRequest = strRequest & "<wcf:MotorClass>" & Packlxml.GetElementsByTagName("Class")(0).InnerText & "</wcf:MotorClass>" & vbCrLf
                    strRequest = strRequest & "<wcf:NMFC>" & Packlxml.GetElementsByTagName("NMFCCode")(0).InnerText & "</wcf:NMFC>" & vbCrLf
                    If Packlxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() = "PALLET" Then
                        strRequest = strRequest & "<wcf:PackType>Pallet</wcf:PackType>" & vbCrLf
                    ElseIf Packlxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() = "BOX" Then
                        strRequest = strRequest & "<wcf:PackType>Box</wcf:PackType>" & vbCrLf
                    ElseIf Packlxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() = "CARTON" Then
                        strRequest = strRequest & "<wcf:PackType>Carton</wcf:PackType>" & vbCrLf
                    ElseIf Packlxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() = "CRATE" Then
                        strRequest = strRequest & "<wcf:PackType>Crate</wcf:PackType>" & vbCrLf
                    ElseIf Packlxml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() = "PIECE" Then
                        strRequest = strRequest & "<wcf:PackType>Piece</wcf:PackType>" & vbCrLf
                    End If
                    strRequest = strRequest & "<wcf:Pieces>" & Packlxml.GetElementsByTagName("NumberOfBoxes")(0).InnerText & "</wcf:Pieces>" & vbCrLf
                    strRequest = strRequest & "<wcf:Weight>" & Math.Round(Convert.ToDouble((Packlxml.GetElementsByTagName("WeightValue")(0).InnerText))) & "</wcf:Weight>" & vbCrLf
                    strRequest = strRequest & "<wcf:WeightUnit>" & Packlxml.GetElementsByTagName("WeightUnits")(0).InnerText & "</wcf:WeightUnit>" & vbCrLf
                    strRequest = strRequest & "<wcf:Width>" & Math.Round(Convert.ToDouble(Packlxml.GetElementsByTagName("Width")(0).InnerText)) & "</wcf:Width>" & vbCrLf
                    strRequest = strRequest & "</wcf:ShipmentLine>" & vbCrLf
                Next
                strRequest = strRequest & "</wcf:ShipmentLines>" & vbCrLf
                strRequest = strRequest & "<wcf:ShipperReferenceNumber>" & reqXML.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText & "</wcf:ShipperReferenceNumber>" & vbCrLf
                strRequest = strRequest & "</tem:shipment>" & vbCrLf
                strRequest = strRequest & "</tem:SubmitBooking>" & vbCrLf
                strRequest = strRequest & "</soapenv:Body>" & vbCrLf
                strRequest = strRequest & "</soapenv:Envelope>"


                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\XML\" & "Ship_Request_" + System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.Write(strRequest)
                    End Using
                Catch ex As Exception

                End Try
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>MAINFREIGHT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                'Return ErrorResponse
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            End Try
            Try
                Dim myRequest As HttpWebRequest
                myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                myRequest.PreAuthenticate = True
                myRequest.AllowAutoRedirect = True
                myRequest.Method = "POST"
                myRequest.ContentType = "text/xml;charset=UTF-8"
                myRequest.Headers.Add("SoapAction", SOAPActionURL)
                myRequest.Host = HostName
                myRequest.KeepAlive = True
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(strRequest)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Try
                    Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                    If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = HttpStatusCode.Found Then
                        Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                        Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                        Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                        Dim responseXML As String = ""
                        responseXML = readStream.ReadToEnd()
                        Dim myjsonresult As XmlDocument = New XmlDocument()
                        responseXML = Convert.ToString(responseXML)
                        responseXML = RemoveAllNamespaces(responseXML)

                        Try
                            myjsonresult.LoadXml(responseXML)
                        Catch ex As Exception
                        End Try
                        Try
                            Using sw As New StreamWriter(lookupfolder & "shipping\XML\" & "Ship_Response_" + System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                                sw.Write(responseXML)
                            End Using
                        Catch ex As Exception

                        End Try
                        Dim Labeldata As String = ""
                        If (myjsonresult.GetElementsByTagName("HasError")(0).InnerText.ToUpper() <> "FALSE") Then
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>MAINFREIGHT</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & myjsonresult.GetElementsByTagName("Message")(0).InnerText
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            'Return ErrorResponse
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        Else
                            trackingno(0) = strLTLTrackno
                            ResultMs = ""
                            ResultMs = ResultMs & "<Response>" + Environment.NewLine
                            ResultMs = ResultMs & "<SIN>" & trackingno(0) & "</SIN>" + Environment.NewLine
                            ResultMs = ResultMs & "<TotalFreight>" & freight(0) & "</TotalFreight>" + Environment.NewLine
                            ResultMs = ResultMs & "<TotalDiscountedFreight>" & freight(0) & "</TotalDiscountedFreight>" + Environment.NewLine
                            For pakcount As Integer = 0 To Packlist.Count - 1
                                ResultMs = ResultMs & "<Package>" + Environment.NewLine
                                ResultMs = ResultMs & "<TrackingNumber>" & trackingno(0) & "</TrackingNumber>"
                                ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>"
                                ResultMs = ResultMs & "<TotalDiscountedFreight>" + freight(0) + "</TotalDiscountedFreight>"
                                ResultMs = ResultMs & "</Package>" + Environment.NewLine
                            Next
                            ResultMs = ResultMs + "</Response>"
                            'Return ResultMs
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ResultMs)
                            End Using
                            Return ""
                            'Return ""
                        End If
                    End If
                Catch webExcp As System.Net.WebException
                    Dim strError As String = webExcp.Message
                    Dim response As HttpWebResponse = webExcp.Response
                    Dim dkerrorXml As XmlDocument = New XmlDocument()
                    Try
                        Using dkStream As New StreamReader(response.GetResponseStream())
                            Dim dkerror As String = dkStream.ReadToEnd()
                            Try
                                dkerrorXml.LoadXml(dkerror)
                            Catch ex As Exception
                            End Try
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult> " & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>MAINFREIGHT</Carrier>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            Try
                                ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("faultstring")(0).InnerText
                            Catch ex As Exception
                            End Try
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            'Return ErrorResponse
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End Using
                    Catch ex3 As Exception
                        ErrorResponse = "<ShipResult>" & dkerrorXml.InnerXml & "</ShipResult>"
                        'Return ErrorResponse
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End Try
                Catch ex As Exception
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>MAINFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    ' Return ErrorResponse '"<errorMessage>" & ex.Message & "</errorMessage>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                End Try
            Catch ex As Exception
            End Try
        Catch ex As Exception
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>MAINFREIGHT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            'Return ErrorResponse
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ""
        End Try
        'Return ErrorResponse
        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            sw.Write(ErrorResponse)
        End Using
        Return ""
    End Function

    Public Function prepareFreightShop(ByVal sxml As String) As String

        Dim RateSOAPActionURL As String = ""
        reqXML.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml)
        Dim Origin As New XmlDocument
        Origin.LoadXml(reqXML.GetElementsByTagName("Origin")(0).OuterXml)


        If RateSOAPActionURL = "" Or RateSOAPActionURL Is Nothing Then
            RateSOAPActionURL = "http://tempuri.org/IService/RateShipment"
        End If
        'Dim packcount As Integer = Convert.ToInt32(reqXML.GetElementsByTagName("PackageCount")(0).InnerText)
        Dim strRequest As String = ""
        Try
            strRequest = strRequest & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:tem=""http://tempuri.org/"" xmlns:main=""http://schemas.datacontract.org/2004/07/MainfreightRating.Model.Input"">" & vbCrLf
            strRequest = strRequest & "<soapenv:Header/>" & vbCrLf
            strRequest = strRequest & "<soapenv:Body>" & vbCrLf
            strRequest = strRequest & "<tem:RateShipment>" & vbCrLf
            strRequest = strRequest & "<tem:subscriptionKey>" & reqXML.GetElementsByTagName("MeterNumber")(0).InnerText & "</tem:subscriptionKey>" & vbCrLf
            strRequest = strRequest & "<tem:shipment>" & vbCrLf
            strRequest = strRequest & "<main:Accessorials>" & vbCrLf
            'strRequest = strRequest & "<main:AccessorialIn>" & vbCrLf
            Try
                If reqXML.GetElementsByTagName("LiftgateDelivery")(0).InnerText.ToUpper() = "TRUE" Then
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
            'strRequest = strRequest & "<main:Environment>Test</main:Environment>" & vbCrLf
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
            strRequest = strRequest & "<main:ServiceLevel>" & reqXML.GetElementsByTagName("ServiceType")(0).InnerText & "</main:ServiceLevel>" & vbCrLf
            'strRequest = strRequest & "<main:ServiceLevel>ThreeToFiveDay</main:ServiceLevel>" & vbCrLf
            strRequest = strRequest & "<main:ShipmentDate>" & reqXML.GetElementsByTagName("ShipDate")(0).InnerText & "T00:00:00</main:ShipmentDate>" & vbCrLf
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
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\XML\" & "Rate_Request_" + System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                    sw.Write(strRequest)
                End Using
            Catch ex As Exception

            End Try
        Catch ex As Exception
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>MAINFREIGHT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try
        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(RATEURL), HttpWebRequest)
            myRequest.PreAuthenticate = True
            myRequest.AllowAutoRedirect = True
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml;charset=UTF-8"
            myRequest.Headers.Add("SoapAction", RateSOAPActionURL)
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
                        Using sw As New StreamWriter(lookupfolder & "shipping\XML\" & "Rate_Response_" + System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.Write(responseXML)
                        End Using
                    Catch ex As Exception

                    End Try

                    Try
                        If myjsonresult.GetElementsByTagName("RateResults").Count > 0 Then
                            RateFreight = myjsonresult.SelectSingleNode("Envelope/Body/RateShipmentResponse/RateShipmentResult/RateResults/Result/Total").InnerText.ToString
                            Return ""
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If myjsonresult.GetElementsByTagName("ErrorMessage")(0).InnerText <> "" Then
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>MAINFREIGHT</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & myjsonresult.GetElementsByTagName("ErrorMessage")(0).InnerText
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Return ErrorResponse
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If myjsonresult.GetElementsByTagName("Beyond").Count > 0 Then
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>MAINFREIGHT</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & myjsonresult.GetElementsByTagName("Rule")(0).InnerText
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Return ErrorResponse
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

                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult> " & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>MAINFREIGHT</Carrier>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        Try
                            ErrorResponse = ErrorResponse & dkerrorXml.GetElementsByTagName("faultstring")(0).InnerText
                        Catch ex As Exception
                        End Try
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Return ErrorResponse
                    End Using
                Catch ex3 As Exception
                    ErrorResponse = "<ShipResult>" & dkerrorXml.InnerXml & "</ShipResult>"
                    Return ErrorResponse
                End Try
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>MAINFREIGHT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse '"<errorMessage>" & ex.Message & "</errorMessage>"
            End Try
        Catch ex As Exception
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>MAINFREIGHT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try
        Return ErrorResponse
    End Function
    Public Shared Function RemoveAllNamespaces(xmlDocument As String) As String
        Dim xmlDocumentWithoutNs As XElement = RemoveAllNamespaces(XElement.Parse(xmlDocument))
        Return xmlDocumentWithoutNs.ToString()
    End Function

    Private Shared Function RemoveAllNamespaces(xmlDocument As XElement) As XElement
        If Not xmlDocument.HasElements Then
            Dim xElement As New XElement(xmlDocument.Name.LocalName)
            xElement.Value = xmlDocument.Value
            For Each attribute As XAttribute In xmlDocument.Attributes()
                xElement.Add(attribute)
            Next
            Return xElement
        End If
        Return New XElement(xmlDocument.Name.LocalName, xmlDocument.Elements().[Select](Function(el) RemoveAllNamespaces(el)))
    End Function
    'Public Function removespecialcharacters(strvalue As String) As String
    '    Dim sshipto As String = ""
    '    sshipto = strvalue
    '    sshipto = sshipto.Replace("&", "")
    '    sshipto = sshipto.Replace("<", "")
    '    sshipto = sshipto.Replace(">", "")
    '    sshipto = sshipto.Replace("""", "")
    '    sshipto = sshipto.Replace("'", "")
    '    sshipto = sshipto.Replace(":", "")
    '    sshipto = sshipto.Replace(".", "")
    '    sshipto = sshipto.Replace("-", "")
    '    sshipto = sshipto.Replace(" ", "")
    '    Return sshipto
    'End Function
    Private Function RemovesplCharacters(ByVal pstrDate As [String]) As [String]
        Dim str As [String] = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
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

End Class