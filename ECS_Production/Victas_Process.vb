Imports System.IO
Imports System.Drawing
Imports GenCode128
Imports System.Drawing.Imaging
Imports System.Xml
Imports System.Net
Imports System.Web

Public Class Victas_Process
    Public strHostName As [String] = ""
    Public strRemoteFilePath As [String] = ""
    Public strUserID As [String] = ""
    Public strPassword As [String] = ""
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Dim MyXml As New XmlDocument
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim Result As String = "", StrReq As String = ""
    Dim ErrorResponse As String = "", errormsg As String = ""
    Dim htmlbolurl As String = Nothing
    Public labelurl() As String = Nothing
    Public labelurldata As String = "", xlabelurl As String = ""
    Dim ResultMs As String = ""
    Dim TotalVolume As Decimal = 0.0
    Dim TotalVolume1 As String = ""


    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String

        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)


            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            freight(0) = "0.0"

            Try
                ReDim Preserve labelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim strTrackingNo As String = ""

            Try
                strTrackingNo = Myxml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            Catch ex As Exception

            End Try
            If strTrackingNo.Trim() = "" Then
                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            End If
            For i As Integer = 0 To trackingno.Length - 1
                Try
                    Dim length As String = ""
                    Dim Width As String = ""
                    Dim Height As String = ""
                    Dim NetWeight As String = ""
                    Dim m As String = ""
                    length = Myxml.GetElementsByTagName("Length")(i).InnerText
                    Width = Myxml.GetElementsByTagName("Width")(i).InnerText
                    Height = Myxml.GetElementsByTagName("Height")(i).InnerText
                    Dim volumelen As String = length
                    Dim volumewid As String = Width
                    Dim volumeHei As String = Height
                    Dim Volume As Decimal = 0.0
                    Try
                        If (Myxml.GetElementsByTagName("DimensionUnit")(i).InnerText = "CM") Then
                            length = lengthCal(length)
                            volumelen = volumelen / 100
                            Width = lengthCal(Width)
                            volumewid = volumewid / 100
                            Height = lengthCal(Height)
                            volumeHei = volumeHei / 100
                            Volume = volumelen * volumewid * volumeHei
                        ElseIf (Myxml.GetElementsByTagName("DimensionUnit")(i).InnerText = "IN") Then
                            length = length * 0.0254
                            Width = Width * 0.0254
                            Height = Height * 0.0254
                            Volume = length * Width * Height
                        Else
                            Volume = length * Width * Height
                        End If
                        TotalVolume = TotalVolume + (Volume)
                    Catch ex As Exception

                    End Try
                Catch ex As Exception

                End Try
            Next

            If TotalVolume.ToString.Contains(".") Then
                TotalVolume = TotalVolume * 1000
                Dim s() As String = TotalVolume.ToString.Split(".")
                TotalVolume1 = lengthCal(s(0))
            Else
                TotalVolume1 = lengthCal(TotalVolume * 1000)
            End If
            For i As Integer = 0 To trackingno.Length - 1

                trackingno(i) = strTrackingNo
                Try
                    PrintPalletLabel(sxml, trackingno(i), i, trackingno.Length)
                    labelurl(i) = xlabelurl

                Catch ex As Exception
                    Return ex.Message
                End Try

            Next
            '......................Printing Documents.................................
            Try
                Dim Printfilename As String = ""
                For pakcount As Integer = 0 To trackingno.Length - 1
                    Try
                        Printfilename = labelpath & trackingno(pakcount) & "_" + pakcount.ToString() & ".JPG"
                        Dim bm As Image = Image.FromFile(Printfilename)
                        Dim ms_Final As New MemoryStream

                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                        bm.Dispose()
                        ms_Final.Dispose()
                        If finalImage_base64 <> "" Then

                            Try
                                Dim obj As New TOLL_Process()
                                obj.CarrierName = "VICTAS"
                                obj.ImageData = finalImage_base64
                                obj.PrintLabel("", "")
                            Catch ex As Exception

                            End Try
                        End If
                    Catch ex As Exception

                    End Try
                Next
            Catch ex As Exception

            End Try
            '...................Printing Docs....................................
            Dim BOLURL As String = ""

            Dim ResultMs As String = ""
            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & trackingno(0)
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>" + freight(0) + "</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & trackingno(pc) & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>" + freight(0) + "</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>" + freight(0) + "</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next

                ResultMs = ResultMs + "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using
            Catch ex As Exception
            End Try

            Return ResultMs
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<VictaspressRply>" + Environment.NewLine
            ErrorResponse = (ErrorResponse & "<Message_Type>ERROR</Message_Type>") + Environment.NewLine
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
            ErrorResponse = (ErrorResponse & "</VictaspressRply>") + Environment.NewLine
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ""
        End Try

    End Function

    Public Function Victas_EOD(ByVal strxml As String, ByVal tar As String) As String
        MyXml.LoadXml(strxml)
        Try
            Try
                strHostName = MyXml.GetElementsByTagName("FTPURL")(0).InnerText
                strUserID = MyXml.GetElementsByTagName("FTPUname")(0).InnerText
                strPassword = MyXml.GetElementsByTagName("FTPPassword")(0).InnerText
            Catch ex As Exception

            End Try
            Dim shipmentlist As XmlNodeList = MyXml.SelectNodes("/EODRequest/ShipmentDetails")

            Dim Request As String = ""
            Request = Request & "<ShipmentDetails>" & vbCrLf
            For i As Integer = 0 To shipmentlist.Count - 1
                Dim trackingno As String() = New [String](Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(i).InnerText) - 1) {}
                Dim freight As [String]() = New [String](Double.Parse(MyXml.GetElementsByTagName("PackageCount")(i).InnerText) - 1) {}
                Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(i).InnerText)
                Dim shipFrom As New XmlDocument
                shipFrom.LoadXml(MyXml.GetElementsByTagName("ShipFrom")(i).OuterXml)
                Dim shipTo As New XmlDocument
                shipTo.LoadXml(MyXml.GetElementsByTagName("ShipTo")(i).OuterXml)
                Request = Request & "<transport_instruction:transportInstructionMessage xmlns:transport_instruction=""urn:gs1:ecom:transport_instruction:xsd:3"" xmlns:p=""http://www.unece.org/cefact/namespaces/StandardBusinessDocumentHeader"">" & vbCrLf
                Request = Request & "<p:StandardBusinessDocumentHeader>" & vbCrLf
                Request = Request & "<p:HeaderVersion>1.0</p:HeaderVersion>" & vbCrLf
                Request = Request & "<p:Sender>" & vbCrLf
                Try
                    Request = Request & "<p:Identifier Authority=""GS1"">" & MyXml.GetElementsByTagName("SenderID")(0).InnerText & "</p:Identifier>" & vbCrLf

                Catch ex As Exception

                End Try
                Request = Request & "<p:ContactInformation>" & vbCrLf
                Request = Request & "<p:Contact>" & shipFrom.GetElementsByTagName("ShipFromContact")(0).InnerText & "</p:Contact>" & vbCrLf
                Request = Request & "</p:ContactInformation>" & vbCrLf
                Request = Request & "</p:Sender>" & vbCrLf
                Request = Request & "<p:Receiver>" & vbCrLf
                Request = Request & "<p:Identifier Authority=""GS1"">" & MyXml.GetElementsByTagName("RecieverID")(0).InnerText & "</p:Identifier>" & vbCrLf
                Request = Request & "</p:Receiver>" & vbCrLf
                Request = Request & "<p:DocumentIdentification>" & vbCrLf
                Request = Request & "<p:Standard>" & "GS1" & "</p:Standard>" & vbCrLf
                Request = Request & "<p:TypeVersion>" & "3.2" & "</p:TypeVersion>" & vbCrLf
                Request = Request & "<p:InstanceIdentifier>" & MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & "</p:InstanceIdentifier>" & vbCrLf
                Try
                    Request = Request & "<p:Type>" & MyXml.GetElementsByTagName("DocumentIdentificationType")(0).InnerText & "</p:Type>" & vbCrLf

                Catch ex As Exception

                End Try
                Request = Request & "<p:MultipleType>" & "false" & "</p:MultipleType>" & vbCrLf
                Request = Request & "<p:CreationDateAndTime>" & getDate(MyXml.GetElementsByTagName("ShipDate")(0).InnerText) & "</p:CreationDateAndTime>" & vbCrLf
                Request = Request & "</p:DocumentIdentification>" & vbCrLf
                Request = Request & "</p:StandardBusinessDocumentHeader>" & vbCrLf
                Request = Request & "<transportInstruction>" & vbCrLf
                Request = Request & "<creationDateTime>" & getDate(MyXml.GetElementsByTagName("ShipDate")(0).InnerText) & "</creationDateTime>" & vbCrLf
                Request = Request & "<documentStatusCode>" & "ORIGINAL" & "</documentStatusCode>" & vbCrLf
                Request = Request & "<avpList>" & vbCrLf
                Request = Request & "<eComStringAttributeValuePairList attributeName=""ShipVia"">" & "VTFE" & "</eComStringAttributeValuePairList>" & vbCrLf
                Request = Request & "</avpList>" & vbCrLf
                Request = Request & "<transportInstructionIdentification>" & vbCrLf
                Request = Request & "<entityIdentification>" & "" & "</entityIdentification>" & vbCrLf
                Request = Request & "</transportInstructionIdentification>" & vbCrLf
                Request = Request & "<transportInstructionFunction>" & "SHIPMENT" & "</transportInstructionFunction>" & vbCrLf
                Request = Request & "<transportInstructionShipment>" & vbCrLf
                Request = Request & "<gsin>" & MyXml.GetElementsByTagName("MeterNumber")(0).InnerText & "</gsin>" & vbCrLf
                Request = Request & "<additionalShipmentIdentification additionalShipmentIdentificationTypeCode=""shipmentNumber"">" & MyXml.GetElementsByTagName("DeliveryNo")(i).InnerText & "</additionalShipmentIdentification>" & vbCrLf
                Request = Request & "<additionalShipmentIdentification additionalShipmentIdentificationTypeCode=""shipmentDate"">" & MyXml.GetElementsByTagName("ShipDate")(0).InnerText & "</additionalShipmentIdentification>" & vbCrLf
                Request = Request & "<additionalShipmentIdentification additionalShipmentIdentificationTypeCode=""accountCode"">" & MyXml.GetElementsByTagName("AccountNo")(0).InnerText & "</additionalShipmentIdentification>" & vbCrLf
                Request = Request & "<receiver>" & vbCrLf
                Request = Request & "<gln>" & MyXml.GetElementsByTagName("RecieverID")(0).InnerText & "</gln>" & vbCrLf
                Request = Request & "<address>" & vbCrLf
                Request = Request & "<city>" & shipTo.GetElementsByTagName("ShipToCity")(0).InnerText & "</city>" & vbCrLf
                Request = Request & "<countryCode>" & shipTo.GetElementsByTagName("ShipToCountry")(0).InnerText & "</countryCode>" & vbCrLf
                Request = Request & "<postalCode>" & shipTo.GetElementsByTagName("ShipToZipCode")(0).InnerText & "</postalCode>" & vbCrLf
                Request = Request & "<state>" & shipTo.GetElementsByTagName("ShipToState")(0).InnerText & "</state>" & vbCrLf
                Request = Request & "<streetAddressOne>" & shipTo.GetElementsByTagName("ShipToAddressLine1")(0).InnerText & "</streetAddressOne>" & vbCrLf
                Request = Request & "</address>" & vbCrLf
                Request = Request & "<financialInstitutionInformation>" & vbCrLf
                Request = Request & "<financialInstitutionName>" & shipTo.GetElementsByTagName("ShipToCompanyName")(0).InnerText & "</financialInstitutionName>" & vbCrLf
                Request = Request & "</financialInstitutionInformation>" & vbCrLf
                Try
                    If MyXml.GetElementsByTagName("CustomerReferenceNumber")(i).InnerText.Trim() <> "" Then
                        Request = Request & "<reference>" & MyXml.GetElementsByTagName("CustomerReferenceNumber")(i).InnerText.Trim() & "</reference>" & vbCrLf
                    End If
                Catch ex As Exception
                End Try
                Request = Request & "</receiver>" & vbCrLf
                Request = Request & "<shipper>" & vbCrLf
                Try
                    Request = Request & "<gln>" & MyXml.GetElementsByTagName("SenderID")(0).InnerText & "</gln>" & vbCrLf

                Catch ex As Exception

                End Try
                Request = Request & "<address>" & vbCrLf
                Request = Request & "<city>" & shipFrom.GetElementsByTagName("ShipFromCity")(0).InnerText & "</city>" & vbCrLf
                Request = Request & "<countryCode>" & shipFrom.GetElementsByTagName("ShipFromCountry")(0).InnerText & "</countryCode>" & vbCrLf
                Request = Request & "<postalCode>" & shipFrom.GetElementsByTagName("ShipFromZipCode")(0).InnerText & "</postalCode>" & vbCrLf
                Request = Request & "<state>" & shipFrom.GetElementsByTagName("ShipFromState")(0).InnerText & "</state>" & vbCrLf
                Request = Request & "<streetAddressOne>" & shipFrom.GetElementsByTagName("ShipFromAddressLine1")(0).InnerText & "</streetAddressOne>" & vbCrLf
                Request = Request & "</address>" & vbCrLf
                Request = Request & "<financialInstitutionInformation>" & vbCrLf
                Request = Request & "<financialInstitutionName>" & shipFrom.GetElementsByTagName("ShipFromCompanyName")(0).InnerText & "</financialInstitutionName>" & vbCrLf
                Request = Request & "</financialInstitutionInformation>" & vbCrLf
                Request = Request & "</shipper>" & vbCrLf

                Dim packageTypeCount1 As Decimal = 0.0
                Dim packageTypeCount2 As Decimal = 0.0
                Dim packageTypeCount3 As Decimal = 0.0
                Dim packageTypeCount4 As Decimal = 0.0
                Dim packageTypeCount5 As Decimal = 0.0
                Dim packageTypeCount6 As Decimal = 0.0
                Dim packageTypeCount7 As Decimal = 0.0
                Dim packageTypeCount8 As Decimal = 0.0
                Dim packageTypeCount9 As Decimal = 0.0
                Dim packageTypeCount10 As Decimal = 0.0
                Dim packageTypeCount11 As Decimal = 0.0
                Dim packageTypeCount12 As Decimal = 0.0
                Dim packageTypeCount13 As Decimal = 0.0
                Dim packageTypeCount14 As Decimal = 0.0

                Dim packageTypeWeight1 As Decimal = 0.0
                Dim packageTypeWeight2 As Decimal = 0.0
                Dim packageTypeWeight3 As Decimal = 0.0
                Dim packageTypeWeight4 As Decimal = 0.0
                Dim packageTypeWeight5 As Decimal = 0.0
                Dim packageTypeWeight6 As Decimal = 0.0
                Dim packageTypeWeight7 As Decimal = 0.0
                Dim packageTypeWeight8 As Decimal = 0.0
                Dim packageTypeWeight9 As Decimal = 0.0
                Dim packageTypeWeight10 As Decimal = 0.0
                Dim packageTypeWeight11 As Decimal = 0.0
                Dim packageTypeWeight12 As Decimal = 0.0
                Dim packageTypeWeight13 As Decimal = 0.0
                Dim packageTypeWeight14 As Decimal = 0.0

                Dim packageTypTotaleWeight1 As Decimal = 0.0
                Dim packageTypTotaleWeight2 As Decimal = 0.0
                Dim packageTypTotaleWeight3 As Decimal = 0.0
                Dim packageTypTotaleWeight4 As Decimal = 0.0
                Dim packageTypTotaleWeight5 As Decimal = 0.0
                Dim packageTypTotaleWeight6 As Decimal = 0.0
                Dim packageTypTotaleWeight7 As Decimal = 0.0
                Dim packageTypTotaleWeight8 As Decimal = 0.0
                Dim packageTypTotaleWeight9 As Decimal = 0.0
                Dim packageTypTotaleWeight10 As Decimal = 0.0
                Dim packageTypTotaleWeight11 As Decimal = 0.0
                Dim packageTypTotaleWeight12 As Decimal = 0.0
                Dim packageTypTotaleWeight13 As Decimal = 0.0
                Dim packageTypTotaleWeight14 As Decimal = 0.0


                Dim packlist As XmlNodeList = shipmentlist(i).SelectNodes("Packagedetails")
                For j As Integer = 0 To packlist.Count - 1
                    If (packlist(j).SelectSingleNode("PackageType").InnerText = "Bag in Box") Then
                        packageTypeCount1 = packageTypeCount1 + 1
                        packageTypeWeight1 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight1 = packageTypTotaleWeight1 + packageTypeWeight1
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Bag") Then
                        packageTypeCount2 = packageTypeCount2 + 1
                        packageTypeWeight2 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight2 = packageTypTotaleWeight2 + packageTypeWeight2
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Box") Then
                        packageTypeCount3 = packageTypeCount3 + 1
                        packageTypeWeight3 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight3 = packageTypTotaleWeight3 + packageTypeWeight3
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Cage") Then
                        packageTypeCount4 = packageTypeCount4 + 1
                        packageTypeWeight4 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight4 = packageTypTotaleWeight4 + packageTypeWeight4
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Can") Then
                        packageTypeCount5 = packageTypeCount5 + 1
                        packageTypeWeight5 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight5 = packageTypTotaleWeight5 + packageTypeWeight5
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Carton") Then
                        packageTypeCount6 = packageTypeCount6 + 1
                        packageTypeWeight6 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight6 = packageTypTotaleWeight6 + packageTypeWeight6
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Case") Then
                        packageTypeCount7 = packageTypeCount7 + 1
                        packageTypeWeight7 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight7 = packageTypTotaleWeight7 + packageTypeWeight7
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Crate") Then
                        packageTypeCount8 = packageTypeCount8 + 1
                        packageTypeWeight8 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight8 = packageTypTotaleWeight8 + packageTypeWeight8
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Cylinder") Then
                        packageTypeCount9 = packageTypeCount9 + 1
                        packageTypeWeight9 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight9 = packageTypTotaleWeight9 + packageTypeWeight9
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Envelope") Then
                        packageTypeCount10 = packageTypeCount10 + 1
                        packageTypeWeight10 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight10 = packageTypTotaleWeight10 + packageTypeWeight10
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Pallet") Then
                        packageTypeCount11 = packageTypeCount11 + 1
                        packageTypeWeight11 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight11 = packageTypTotaleWeight11 + packageTypeWeight11
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Packed" Or packlist(j).SelectSingleNode("PackageType").InnerText = "unspecified") Then
                        packageTypeCount12 = packageTypeCount12 + 1
                        packageTypeWeight12 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight12 = packageTypTotaleWeight12 + packageTypeWeight12
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Skid") Then
                        packageTypeCount13 = packageTypeCount13 + 1
                        packageTypeWeight13 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight13 = packageTypTotaleWeight13 + packageTypeWeight13
                    ElseIf (packlist(j).SelectSingleNode("PackageType").InnerText = "Tube") Then
                        packageTypeCount14 = packageTypeCount14 + 1
                        packageTypeWeight14 = packlist(j).SelectSingleNode("WeightValue").InnerText
                        packageTypTotaleWeight14 = packageTypTotaleWeight14 + packageTypeWeight14
                    End If
                Next

                If (packageTypeCount1 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "BBG" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount1 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight1 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount2 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "BG" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount2 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight2 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount3 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "BX" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount3 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight3 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount4 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "CG" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount4 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight4 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount5 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "CNG" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount5 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight5 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount6 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "CT" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount6 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight6 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount7 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "CS" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount7 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight7 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount8 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "CR" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount8 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight8 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount9 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "CY" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount9 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight9 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount10 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "EN" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount10 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight10 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount11 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "PX" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount11 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight11 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount12 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "PUG" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount12 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight12 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount13 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "SKD" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount13 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight13 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If
                If (packageTypeCount14 > 0) Then
                    Request = Request & "<packageTotal>" & vbCrLf
                    Request = Request & "<packageTypeCode codeListVersion=""PackageType"">" & "TU" & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<totalPackageQuantity>" & packageTypeCount14 & "</totalPackageQuantity>" & vbCrLf
                    Request = Request & "<totalGrossWeight measurementUnitCode=""KGM"">" & packageTypTotaleWeight14 & "</totalGrossWeight>" & vbCrLf
                    Request = Request & "</packageTotal>" & vbCrLf
                End If

                For l As Integer = 0 To packlist.Count - 1
                    Request = Request & "<transportInstructionShipmentItem>" & vbCrLf
                    Request = Request & "<lineItemNumber>" & packlist(l).SelectSingleNode("ItemNo").InnerText & "</lineItemNumber>" & vbCrLf
                    Request = Request & "<logisticUnit>" & vbCrLf
                    Dim pal2 As Integer = l + 1
                    Try
                        If pal2.ToString().Length = 1 Then
                            Request = Request & "<sscc>" & (MyXml.GetElementsByTagName("DeliveryNo")(i).InnerText) & "00" & pal2.ToString() & "</sscc>" & vbCrLf
                        ElseIf pal2.ToString().Length = 2 Then
                            Request = Request & "<sscc>" & (MyXml.GetElementsByTagName("DeliveryNo")(i).InnerText) & "0" & pal2.ToString() & "</sscc>" & vbCrLf
                        Else
                            Request = Request & "<sscc>" & (MyXml.GetElementsByTagName("DeliveryNo")(i).InnerText) & pal2.ToString() & "</sscc>" & vbCrLf
                        End If
                    Catch ex As Exception
                    End Try
                    Request = Request & "<grossWeight measurementUnitCode=""KGM"">" & packlist(l).SelectSingleNode("WeightValue").InnerText & "</grossWeight>" & vbCrLf
                    Request = Request & "<tradeItemQuantity>" & 1 & "</tradeItemQuantity>" & vbCrLf
                    Request = Request & "<packageTypeCode>" & PackageTypeCodeValue(packlist(l).SelectSingleNode("PackageType").InnerText) & "</packageTypeCode>" & vbCrLf
                    Request = Request & "<length measurementUnitCode=""LC"">" & packlist(l).SelectSingleNode("Length").InnerText & "</length>" & vbCrLf
                    Request = Request & "<width measurementUnitCode=""LC"">" & packlist(l).SelectSingleNode("Width").InnerText & "</width>" & vbCrLf
                    Request = Request & "<height measurementUnitCode=""LC"">" & packlist(l).SelectSingleNode("Height").InnerText & "</height>" & vbCrLf
                    Request = Request & "</logisticUnit>" & vbCrLf
                    Request = Request & "</transportInstructionShipmentItem>" & vbCrLf
                Next
                Request = Request & "</transportInstructionShipment>" & vbCrLf
                Request = Request & "</transportInstruction>" & vbCrLf
                Request = Request & "</transport_instruction:transportInstructionMessage>" & vbCrLf
            Next
            Request = Request & "</ShipmentDetails>" & vbCrLf



            Dim strFileName As [String] = "VICTAS_" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".xml"
            If Request.ToString() <> "" Then
                Dim spath As String = Nothing
                spath = labelpath
                spath = spath & strFileName
                Dim flatfilename As String = ""
                Try
                    If File.Exists(spath) Then
                        File.Delete(spath)
                    End If
                    Dim fs As New FileStream(spath, FileMode.OpenOrCreate, FileAccess.Write)
                    flatfilename = fs.Name
                    Dim sw As New StreamWriter(fs)
                    Dim strEDIContent As [String] = Request.ToString()
                    sw.Write(strEDIContent)
                    sw.Flush()
                    sw.Close()
                    sw.Dispose()
                Catch ex As Exception
                End Try
                Try
                    Dim strFTPResult As [String] = ""
                    Try
                        strFTPResult = UploadFileToFTP(strFileName)
                    Catch ex As Exception
                    End Try

                    If strFTPResult <> "Success" Then
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Error>" & strFTPResult & "</Error>")
                        End Using
                        Return ""
                    End If
                Catch ex As Exception
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<Error>" & ex.Message & "</Error>")
                    End Using
                    Return ""
                End Try

            End If
        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Error>" & ex.Message & "</Error>")
            End Using
            Return ""
        End Try
        Dim strResultXML As String = ""
        strResultXML = strResultXML & "<EDIResponse>" + Environment.NewLine
        strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
        strResultXML = strResultXML & "<StatusMessage>EDI Processed Successfully</StatusMessage>" + Environment.NewLine
        strResultXML = strResultXML & "</EDIResponse>"
        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            sw.Write(strResultXML)
        End Using
        Return ""

    End Function


    Public Function UploadFileToFTP(ByVal strFileName As [String]) As [String]
        Try

            Dim localPath As String = labelpath '& "\"

            Dim strFTPPath As String = strHostName & strRemoteFilePath
            Dim requestFTPUploader As FtpWebRequest = DirectCast(WebRequest.Create("ftp://" & strFTPPath & "/" & strFileName), FtpWebRequest)
            requestFTPUploader.Credentials = New NetworkCredential(strUserID, strPassword)

            requestFTPUploader.Method = WebRequestMethods.Ftp.UploadFile

            Dim fileInfo As New FileInfo(localPath & Convert.ToString(strFileName))
            Dim fileStream As FileStream = fileInfo.OpenRead()

            Dim bufferLength As Integer = fileStream.Length
            Dim buffer As Byte() = New Byte(bufferLength - 1) {}

            Dim uploadStream As Stream = requestFTPUploader.GetRequestStream()
            Dim contentLength As Integer = fileStream.Read(buffer, 0, bufferLength)

            While contentLength <> 0
                uploadStream.Write(buffer, 0, contentLength)
                contentLength = fileStream.Read(buffer, 0, bufferLength)
            End While
            uploadStream.Close()
            fileStream.Close()

            requestFTPUploader = Nothing
            Return "Success"
        Catch ex As Exception
            Return "FTP Login Failed: " & ex.Message.ToString()
        End Try

    End Function


    Public Function PrintPalletLabel(ByVal strxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer) As String

        Dim spath As [String]
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(strxml)
        Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)

        Dim From As String = MyXml.GetElementsByTagName("Sender")(0).OuterXml
        Dim ToAddress As String = MyXml.GetElementsByTagName("Recipient")(0).OuterXml
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(From)
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(ToAddress)

        spath = labelpath
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".JPG"
        Dim strExportFile As String = ""
        Try
            strExportFile = (spath & sTrackNo & "_" + Palletno.ToString() & ".JPG")

        Catch ex As Exception

        End Try
        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception

        End Try
        Dim bmpImage As New Bitmap(3, 3)
        Dim MySmallFont As New Font("ARIAL", 55, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
        Dim MySmallFont1 As New Font("ARIAL", 64, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediuamFont As New Font("ARIAL", 80, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediuamFontRegular As New Font("ARIAL", 80, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediuamFont1 As New Font("ARIAL", 65, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)

        Dim MyMediuamFont2 As New Font("ARIAL", 68, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediuamFont1Regular As New Font("ARIAL", 68, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediuamFont2Regular As New Font("ARIAL", 100, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)

        Dim MyMediuamFont3 As New Font("ARIAL", 90, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)

        Dim MyMediuamFont3Regular As New Font("ARIAL", 70, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
        Dim MyLargeFont As New Font("ARIAL", 135, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyLargeFont1 As New Font("ARIAL", 115, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 6)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(2400, 3000))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try
        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 2397, 2997))
        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 80, 85, 1080, 190)
        MyGraphics.DrawString((shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + " " + (shipTo.GetElementsByTagName("City")(0).InnerText)), MyMediuamFont, New SolidBrush(Color.White), 80, 140)
        Dim imglogo1 As New Bitmap(1, 1)
        Try
            imglogo1 = DirectCast(System.Drawing.Image.FromFile(System.Windows.Forms.Application.StartupPath & "\V_logo_Dup2.png"), Bitmap) 'VTFELogo_1
        Catch ex As Exception
        End Try
        MyGraphics.DrawImage(imglogo1, 1450, 75, 870, 390)
        MyGraphics.DrawString("GINC: ", MyMediuamFont3, New SolidBrush(Color.Black), 80, 290)
        Try
            MyGraphics.DrawString((sTrackNo), MyMediuamFont2Regular, New SolidBrush(Color.Black), 330, 285)

        Catch ex As Exception

        End Try

        MyGraphics.DrawString("Gross Weight(Kg)", MySmallFont, New SolidBrush(Color.Black), 110, 430)
        MyGraphics.DrawString("Volume(m3)", MySmallFont, New SolidBrush(Color.Black), 650, 430)
        MyGraphics.DrawString("Item", MySmallFont, New SolidBrush(Color.Black), 1100, 430)
        MyGraphics.DrawString((System.DateTime.Now.ToString("dd/MM/yyyy")), MyMediuamFontRegular, New SolidBrush(Color.Black), 1895, 480)
        Try
            If MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText.Trim() <> "" Then
                MyGraphics.DrawString(MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText.Trim(), MyMediuamFontRegular, New SolidBrush(Color.Black), 1895, 640)
            End If
        Catch ex As Exception
        End Try
        Dim length As String = ""
        Dim Width As String = ""
        Dim Height As String = ""
        Dim NetWeight As String = ""
        Dim m As String = ""
        length = MyXml.GetElementsByTagName("Length")(Palletno).InnerText
        Width = MyXml.GetElementsByTagName("Width")(Palletno).InnerText
        Height = MyXml.GetElementsByTagName("Height")(Palletno).InnerText
        Dim volumelen As String = length
        Dim volumewid As String = Width
        Dim volumeHei As String = Height
        Dim Volume As Decimal = 0.0
        Try
            If (MyXml.GetElementsByTagName("DimensionUnit")(Palletno).InnerText = "CM") Then
                length = lengthCal(length)
                volumelen = volumelen / 100
                Width = lengthCal(Width)
                volumewid = volumewid / 100
                Height = lengthCal(Height)
                volumeHei = volumeHei / 100
                Volume = volumelen * volumewid * volumeHei
            ElseIf (MyXml.GetElementsByTagName("DimensionUnit")(Palletno).InnerText = "IN") Then
                length = length * 0.0254
                Width = Width * 0.0254
                Height = Height * 0.0254
                Volume = length * Width * Height
            Else
                Volume = length * Width * Height
            End If
        Catch ex As Exception

        End Try

        NetWeight = MyXml.GetElementsByTagName("WeightValue")(Palletno).InnerText

        If (MyXml.GetElementsByTagName("WeightUnits")(Palletno).InnerText.ToUpper = "LBS" Or MyXml.GetElementsByTagName("WeightUnits")(Palletno).InnerText.ToUpper = "LB") Then
            NetWeight = NetWeight * 2.205
        End If




        MyGraphics.DrawString(NetWeight, MyMediuamFontRegular, New SolidBrush(Color.Black), 200, 505)
        If (Volume.ToString.Length > "6") Then
            Volume = Volume.ToString.Substring(0, 5)
        Else
        End If
        MyGraphics.DrawString(Volume, MyMediuamFontRegular, New SolidBrush(Color.Black), 678, 505)
        Dim pal2 As Integer

        pal2 = Palletno + 1
        MyGraphics.DrawString(((pal2.ToString) + (" of " + (TotalPallets.ToString))), MyMediuamFontRegular, New SolidBrush(Color.Black), 1050, 505)
        Dim str As String = (MyXml.GetElementsByTagName("sscc")(0).InnerText) + "00" + pal2.ToString()


        MyGraphics.DrawString("From:", MyMediuamFont, New SolidBrush(Color.Black), 80, 600)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont1, New SolidBrush(Color.Black), 350, 615)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont1, New SolidBrush(Color.Black), 350, 685)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("City")(0).InnerText + ", " + (shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + " " + (shipFrom.GetElementsByTagName("PostalCode")(0).InnerText)), MySmallFont1, New SolidBrush(Color.Black), 355, 755)
        MyGraphics.DrawLine(mypen, 0, 840, 2400, 840)

        MyGraphics.DrawString("To:", MyMediuamFontRegular, New SolidBrush(Color.Black), 80, 860)
        Dim SendingDepot As String = SendRegion(strxml)
        Dim ReceivingDepot As String = ReceivRegion(strxml)
        Try
            If MyXml.GetElementsByTagName("SendingDepotCode")(0).InnerText.ToUpper.Trim() <> "" Then
                SendingDepot = MyXml.GetElementsByTagName("SendingDepotCode")(0).InnerText.Trim()
            End If
        Catch ex As Exception
        End Try
        Try
            If MyXml.GetElementsByTagName("ReceivingDepotCode")(0).InnerText.ToUpper.Trim() <> "" Then
                ReceivingDepot = MyXml.GetElementsByTagName("ReceivingDepotCode")(0).InnerText.Trim()
            End If
        Catch ex As Exception
        End Try
        MyGraphics.DrawString("Primary RC:  " + SendingDepot, MyMediuamFont3Regular, New SolidBrush(Color.Black), 1660, 860)
        MyGraphics.DrawString("Secondary RC:  " + ReceivingDepot, MyMediuamFont3Regular, New SolidBrush(Color.Black), 1575, 980)
        If (shipTo.GetElementsByTagName("CompanyName")(0).InnerText.Length > "35") Then
            MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText.Substring(0, 35), MyMediuamFont2, New SolidBrush(Color.Black), 80, 965)
        Else
            MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MyMediuamFont2, New SolidBrush(Color.Black), 80, 965)

        End If
        If (shipTo.GetElementsByTagName("StreetLine1")(0).InnerText.Length > "35") Then
            MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText.Substring(0, 35), MyMediuamFont2, New SolidBrush(Color.Black), 80, 1110)
        Else
            MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MyMediuamFont2, New SolidBrush(Color.Black), 80, 1110)

        End If
        MyGraphics.DrawString((shipTo.GetElementsByTagName("City")(0).InnerText), MyLargeFont1, New SolidBrush(Color.Black), 80, 1280)
        MyGraphics.DrawString((shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + " " + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText)), MyLargeFont, New SolidBrush(Color.Black), 80, 1440)
        'If () Then

        Dim BarCode As String = ""



        If (NetWeight.Contains(".")) Then
            NetWeight = NetWeight * 10
        End If

        Try
            'BarCode = "(00)" & MyXml.GetElementsByTagName("sscc")(Palletno).InnerText & "(91)" & "TransVirtual" & "(3102)" & (NetWeight) * 100 & "(3113)" & length & "(3123)" & Width & "(3133)" & Height & "(3302)" & (MyXml.GetElementsByTagName("TotalWeight")(0).InnerText) * 100 & "(3363)" & (TotalVolume) * 1000 & "(400)" & "(401)" & MyXml.GetElementsByTagName("ConsigmentNo")(0).InnerText & "(601)" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "(602)" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "(603)" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "(604)" & shipFrom.GetElementsByTagName("City")(0).InnerText & "(605)" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "(606)" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "(607)036(608)(609)(610)(621)" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "(622)" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "(623)" & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & "(624)" & shipTo.GetElementsByTagName("City")(0).InnerText & "(625)" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "(626)" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "(627)036(628)(629)(630)(640)(641)(642)(6432)" & (MyXml.GetElementsByTagName("Quantity")(0).InnerText) * 100 & PackageTypeCodeValue(MyXml.GetElementsByTagName("PackageType")(Palletno).InnerText)
            BarCode = "(00)" & MyXml.GetElementsByTagName("sscc")(0).InnerText & "(91)" & "TransVirtual" & "(3102)" & NetWeight & "(3113)" & length & "(3123)"
            BarCode = BarCode & Width & "(3133)" & Height & "(3302)" & (MyXml.GetElementsByTagName("TotalWeight")(0).InnerText) * 100 & "(3363)" & TotalVolume1
            BarCode = BarCode & "(400)" & "(401)" & MyXml.GetElementsByTagName("sscc")(0).InnerText & "(601)" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText
            BarCode = BarCode & "(602)" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "(603)" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "(604)"
            BarCode = BarCode & shipFrom.GetElementsByTagName("City")(0).InnerText & "(605)" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "(606)"
            BarCode = BarCode & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "(607)036(608)(609)(610)(621)" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText
            BarCode = BarCode & "(622)" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "(623)" & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & "(624)"
            BarCode = BarCode & shipTo.GetElementsByTagName("City")(0).InnerText & "(625)" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "(626)"
            BarCode = BarCode & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "(627)036(628)(629)(630)(640)(641)(642)(6432)" & (MyXml.GetElementsByTagName("Quantity")(0).InnerText) * 100
            BarCode = BarCode & PackageTypeCodeValue(MyXml.GetElementsByTagName("PackageType")(Palletno).InnerText)
        Catch ex As Exception

        End Try

        Dim imgbar3 As Bitmap
        imgbar3 = createBarcodeDataMat(BarCode, Palletno)

        Dim imglogo3 As New Bitmap(1, 1)
        Try
            imglogo3 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Datamat_" & Palletno & ".jpg"), Bitmap)
        Catch ex As Exception
        End Try
        MyGraphics.DrawImage(imglogo3, 1600, 1090, 700, 585)
        MyGraphics.DrawLine(mypen, 0, 1910, 2400, 1910)
        Try

            If (MyXml.GetElementsByTagName("Specialinstructions")(0).InnerText <> "") Then
                MyGraphics.DrawString("Special Instructions: " + MyXml.GetElementsByTagName("Specialinstructions")(0).InnerText, MyMediuamFont3Regular, New SolidBrush(Color.Black), 80, 1920)
            End If

        Catch ex As Exception

        End Try
        Dim Barcodeval1 As String = ""
        Try
            Barcodeval1 = "(401)" & str & "(421)" & MyXml.GetElementsByTagName("ISOCountryCode")(0).InnerText & shipTo.GetElementsByTagName("PostalCode")(0).InnerText

        Catch ex As Exception

        End Try
        Dim img As Bitmap
        img = DirectCast(Code128Rendering.MakeBarcodeImage(Barcodeval1, 2, True), System.Drawing.Bitmap)
        MyGraphics.DrawImage(img, 140, 2040, 2160, 370)
        Try
            MyGraphics.DrawString(("(401)" & (str) & "(421)" & (MyXml.GetElementsByTagName("ISOCountryCode")(0).InnerText) & (shipTo.GetElementsByTagName("PostalCode")(0).InnerText)), MyMediuamFontRegular, New SolidBrush(Color.Black), 640, 2410)

        Catch ex As Exception

        End Try

        'Try
        '    Dim Barcodeval2 As String = MyXml.GetElementsByTagName("sscc")(Palletno).InnerText
        '    Dim img1 As Bitmap
        '    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(Barcodeval2, 2, True), System.Drawing.Bitmap)
        '    MyGraphics.DrawImage(img1, 770, 2540, 900, 340)
        '    MyGraphics.DrawString((MyXml.GetElementsByTagName("sscc")(Palletno).InnerText), MyMediuamFontRegular, New SolidBrush(Color.Black), 935, 2880)
        'Catch ex As Exception

        'End Try

        Try

            Dim img1 As Bitmap
            img1 = DirectCast(Code128Rendering.MakeBarcodeImage(str, 2, True), System.Drawing.Bitmap)
            MyGraphics.DrawImage(img1, 770, 2540, 900, 340)
            MyGraphics.DrawString((str), MyMediuamFontRegular, New SolidBrush(Color.Black), 935, 2880)
        Catch ex As Exception

        End Try
        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(1200, 1800, Nothing, System.IntPtr.Zero)
        thimg.Save(strExportFile, ImageFormat.Jpeg)
        thimg.Dispose()

        Try
            xlabelurl = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception
        End Try
        Try
            Dim bm As Image = Image.FromFile(strExportFile)
            Dim ms_Final As New MemoryStream
            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)
            Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
            Dim finalImageBytes() As Byte = ms_Final.ToArray
            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
            label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
            bm.Dispose()
            ms_Final.Dispose()
        Catch ex As Exception

        End Try

        Try
            Try
                bmpImage.Dispose()
            Catch ex As Exception

            End Try
            Return label_image_byte_code
        Catch ex As Exception
            PrintDocument2.Dispose()
        End Try
        PrintDocument2.Dispose()
        Return ""
    End Function
    Public Function lengthCal(ByVal strxml As String) As String
        Try
            If (strxml.Length = 0) Then
                strxml = "0000" + strxml
                Return strxml
            ElseIf (strxml.Length = 1) Then
                strxml = "000" + strxml
                Return strxml
            ElseIf (strxml.Length = 2) Then
                strxml = "00" + strxml
                Return strxml
            ElseIf (strxml.Length = 3) Then
                strxml = "0" + strxml
                Return strxml
            ElseIf (strxml.Length = 4) Then
                Return strxml

            End If
        Catch ex As Exception

        End Try
    End Function


    Public Function PackageTypeCodeValue(ByVal strxml As String) As String
        Try


            If (strxml = "Bag in Box") Then
                Return "BBG"

            ElseIf (strxml = "Bag") Then
                Return "BG"

            ElseIf (strxml = "Box") Then
                Return "BX"

            ElseIf (strxml = "Cage") Then
                Return "CG"

            ElseIf (strxml = "Can") Then
                Return "CNG"

            ElseIf (strxml = "Carton") Then
                Return "CT"

            ElseIf (strxml = "Case") Then
                Return "CS"

            ElseIf (strxml = "Crate") Then
                Return "CR"

            ElseIf (strxml = "Cylinder") Then
                Return "CY"

            ElseIf (strxml = "Envelope") Then
                Return "EN"

            ElseIf (strxml = "Pallet") Then
                Return "PX"

            ElseIf (strxml = "Packed" Or strxml = "unspecified") Then
                Return "PUG"

            ElseIf (strxml = "Skid") Then
                Return "SKD"

            ElseIf (strxml = "Tube") Then
                Return "TU"
            Else
                Return "PX"
            End If
        Catch ex As Exception

        End Try
    End Function


    Function createBarcodeDataMat(ByVal TrackingNo As String, ByVal num As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.QRCode.QRCode
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap 'String '
        barcode = DirectCast(temp, Image)
        b.Data = TrackingNo
        Try
            b.drawBarcode(labelpath & "Datamat_" & num & ".jpg")
        Catch ex As Exception
        End Try
        Return barcode
    End Function


    Public Function SendRegion(ByVal str As String) As String
        Try


            MyXml.LoadXml(str)
            Dim returnstr As String = ""
            If (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "MONARTO SA") Then
                returnstr = "ADC"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText = "ADELAIDE SA") Then
                returnstr = "ADL"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "CANBERRA ACT") Then
                returnstr = "CB"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "MELBOURNE 1") Then
                returnstr = "M1"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "MELBOURNE 2") Then
                returnstr = "M2"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "NSW OUTER") Then
                returnstr = "NSWO"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "NSW REGIONAL") Then
                returnstr = "NSWR"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "ON FORWARDER") Then
                returnstr = "OFWD"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "SOUTH AUSTRALIA 1") Then
                returnstr = "SA1"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "SOUTH AUSTRALIA 2") Then
                returnstr = "SA2"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "SOUTH AUSTRALIA 3") Then
                returnstr = "SA3"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "SOUTH AUSTRALIA 4") Then
                returnstr = "SA4"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "SOUTH AUSTRALIA 5") Then
                returnstr = "SA5"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "SOUTHERN NSW") Then
                returnstr = "SNSW"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "TASMANIA 1") Then
                returnstr = "T1"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "TASMANIA 2") Then
                returnstr = "T2"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "TASMANIA 3") Then
                returnstr = "T3"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "VICTORIA 1") Then
                returnstr = "V1"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "VICTORIA 2") Then
                returnstr = "V2"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "VICTORIA 3") Then
                returnstr = "V3"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "VICTORIA METRO") Then
                returnstr = "VM"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "VICTORIA OUTER") Then
                returnstr = "VO"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("SendingDepot")(0).InnerText.ToUpper.Trim() = "VICTORIA REGIONAL") Then
                returnstr = "VR"
                Return returnstr
            End If
        Catch ex As Exception

        End Try
    End Function


    Public Function ReceivRegion(ByVal str As String) As String
        Try


            MyXml.LoadXml(str)
            Dim returnstr As String = ""
            If (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "MONARTO SA") Then
                returnstr = "ADC"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText = "ADELAIDE SA") Then
                returnstr = "ADL"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "CANBERRA ACT") Then
                returnstr = "CB"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "MELBOURNE 1") Then
                returnstr = "M1"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "MELBOURNE 2") Then
                returnstr = "M2"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "NSW OUTER") Then
                returnstr = "NSWO"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "NSW REGIONAL") Then
                returnstr = "NSWR"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "ON FORWARDER") Then
                returnstr = "OFWD"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "SOUTH AUSTRALIA 1") Then
                returnstr = "SA1"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "SOUTH AUSTRALIA 2") Then
                returnstr = "SA2"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "SOUTH AUSTRALIA 3") Then
                returnstr = "SA3"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "SOUTH AUSTRALIA 4") Then
                returnstr = "SA4"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "SOUTH AUSTRALIA 5") Then
                returnstr = "SA5"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "SOUTHERN NSW") Then
                returnstr = "SNSW"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "TASMANIA 1") Then
                returnstr = "T1"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "TASMANIA 2") Then
                returnstr = "T2"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "TASMANIA 3") Then
                returnstr = "T3"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "VICTORIA 1") Then
                returnstr = "V1"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "VICTORIA 2") Then
                returnstr = "V2"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "VICTORIA 3") Then
                returnstr = "V3"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "VICTORIA METRO") Then
                returnstr = "VM"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "VICTORIA OUTER") Then
                returnstr = "VO"
                Return returnstr
            ElseIf (MyXml.GetElementsByTagName("ReceivingDepot")(0).InnerText.ToUpper.Trim() = "VICTORIA REGIONAL") Then
                returnstr = "VR"
                Return returnstr
            End If
        Catch ex As Exception

        End Try
    End Function

    Public Function getDate(Optional dt As String = "") As String

        Dim year As String = Now.Year
        Dim month As String = Now.Month
        Dim day As String = Now.Day
        Dim hr As String = Now.Hour
        Dim mi As String = Now.Minute
        Dim se As String = Now.Second
        Dim Millise As String = Now.Millisecond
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
        If Val(Millise) < 10 Then
            Millise = "0" & Millise
        End If
        Return year & "-" & month & "-" & day & "T" & hr & ":" & mi & ":" & se & "." & Millise & "+10:00"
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


End Class