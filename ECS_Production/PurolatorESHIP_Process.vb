Imports System.Diagnostics
Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports Microsoft.VisualBasic

Public Class PurolatorESHIP_Process
    Dim strminweight As String = "FALSE"
    Public printername As String = ""
    Public DefaultPrinter As String = ""
    Public Const MAX_PATH = 260
    Public strpdfname As String = ""
    Dim strRespPdfLabel As String = ""
    Public packagePins() As String = Nothing
    Public Data() As String = Nothing
    Declare Function SearchTreeForFile Lib "IMAGEHLP.DLL" _
   (ByVal lpRootPath As String,
   ByVal lpInputName As String,
   ByVal lpOutputName As String) As Long
    Public labelpath As String
    Dim objList As New List(Of String)
    Public htmlpath As String = ""
    Public tars As String = ""


    Public Function preparePurolatorRequest(ByVal sxml As String, ByVal tar As String) As String
        Dim request As String = ""
        Dim response As String = ""
        Dim strPhoneNumber As String = ""
        Dim DocumentsList As New List(Of String)
        Dim puroDomesticCheckStatus As String = "false"

        tars = tar

        Try
            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(mxml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(mxml.GetElementsByTagName("Recipient")(0).OuterXml)


            request = "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:v2=""http://purolator.com/pws/datatypes/v2"">" + Environment.NewLine
            request = request & " <soapenv:Header>" + Environment.NewLine
            request = request & "<PWC>" & vbCrLf

            request = request & "<OriginalResponseRequired>1</OriginalResponseRequired>" & vbCrLf
            Try
                request = request & "<PrinterID>" & mxml.GetElementsByTagName("PrinterID")(0).InnerText & "</PrinterID>" & vbCrLf
            Catch ex As Exception
                request = request & "<PrinterID></PrinterID>" & vbCrLf
            End Try

            Try
                request = request & "<URL>" & mxml.GetElementsByTagName("URL")(0).InnerText & "</URL>" & vbCrLf
                request = request & "<LabelURL>" & mxml.GetElementsByTagName("LabelURL")(0).InnerText & "</LabelURL>" & vbCrLf
                request = request & "<FreightURL>" & mxml.GetElementsByTagName("FreightURL")(0).InnerText & "</FreightURL>" & vbCrLf
            Catch ex As Exception
            End Try

            request = request & "<LabelSOAPActionURL>" & mxml.GetElementsByTagName("LabelSOAPActionURL")(0).InnerText & "</LabelSOAPActionURL>" & vbCrLf
            request = request & "<FreightSOAPActionURL>" & mxml.GetElementsByTagName("FreightSOAPActionURL")(0).InnerText & "</FreightSOAPActionURL>" & vbCrLf
            Try
                request = request & "<SOAPActionURL>" & mxml.GetElementsByTagName("SOAPActionURL")(0).InnerText & "</SOAPActionURL>" & vbCrLf
            Catch ex As Exception
            End Try
            request = request & "<ContentType>text/xml;charset=UTF-8</ContentType>" & vbCrLf
            request = request & "<ProxyAddress></ProxyAddress>" & vbCrLf
            request = request & "<PortNo></PortNo>" & vbCrLf
            request = request & "<NetWorkID>" & mxml.GetElementsByTagName("UserID")(0).InnerText & "</NetWorkID>" & vbCrLf
            request = request & "<NetWorkPassword>" & mxml.GetElementsByTagName("Password")(0).InnerText & "</NetWorkPassword>" & vbCrLf
            request = request & "<VersionID></VersionID>" & vbCrLf
            request = request & "<PrintCommercialInvoice></PrintCommercialInvoice>" & vbCrLf
            If mxml.GetElementsByTagName("MeterNumber")(0).InnerText.Trim() <> "" Then
                request = request & "<UserToken>" & mxml.GetElementsByTagName("MeterNumber")(0).InnerText & "</UserToken>" + Environment.NewLine
            End If
            request = request & "</PWC>" & vbCrLf
            request = request & "<v2:RequestContext>" + Environment.NewLine
            request = request & "<v2:Version>2.0</v2:Version>" + Environment.NewLine
            request = request & "<v2:Language>en</v2:Language>" + Environment.NewLine
            request = request & "<v2:GroupID></v2:GroupID>" + Environment.NewLine
            request = request & "<v2:RequestReference>Purolator</v2:RequestReference>" + Environment.NewLine
            If mxml.GetElementsByTagName("MeterNumber")(0).InnerText.Trim() <> "" Then
                request = request & "<v2:UserToken>" & mxml.GetElementsByTagName("MeterNumber")(0).InnerText & "</v2:UserToken>" + Environment.NewLine
            End If
            request = request & "</v2:RequestContext>" + Environment.NewLine
            request = request & "</soapenv:Header>" + Environment.NewLine
            request = request & "<soapenv:Body>" + Environment.NewLine
            request = request & "<v2:CreateShipmentRequest>" + Environment.NewLine
            request = request & "<v2:Shipment>" + Environment.NewLine
            request = request & "<v2:SenderInformation>" + Environment.NewLine
            request = request & "<v2:Address>" & vbCrLf
            request = request & "<v2:Name>" & getValue(shipFrom.GetElementsByTagName("Contact")(0).InnerText) & "</v2:Name>" & vbCrLf
            Dim shipfromcompany As String = ""
            Try
                shipfromcompany = getValue(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText)
                If shipfromcompany.Length > 30 Then
                    shipfromcompany = shipfromcompany.Substring(0, 30)
                End If
            Catch ex As Exception

            End Try
            request = request & "<v2:Company>" & shipfromcompany & "</v2:Company>" & vbCrLf
            Try
                Dim st As String = getValue(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText)
                request = request & "<v2:StreetNumber></v2:StreetNumber>" & vbCrLf
                request = request & "<v2:StreetSuffix></v2:StreetSuffix>" & vbCrLf
                request = request & "<v2:StreetName>" & st & "</v2:StreetName>" & vbCrLf
            Catch ex As Exception

            End Try

            request = request & "<v2:StreetType></v2:StreetType>" & vbCrLf
            request = request & "<v2:StreetDirection></v2:StreetDirection>" & vbCrLf
            request = request & "<v2:Suite></v2:Suite>" & vbCrLf
            request = request & "<v2:Floor></v2:Floor>" & vbCrLf
            request = request & "<v2:StreetAddress2>" & getValue(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText) & "</v2:StreetAddress2>" & vbCrLf
            Try
                If shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText.Length > 25 Then
                    request = request & "<v2:StreetAddress3>" & getValue(shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText).Substring(0, 24) & "</v2:StreetAddress3>" & vbCrLf
                Else
                    request = request & "<v2:StreetAddress3>" & getValue(shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText) & "</v2:StreetAddress3>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            request = request & "<v2:City>" & getValue(shipFrom.GetElementsByTagName("City")(0).InnerText) & "</v2:City>" & vbCrLf
            request = request & "<v2:Province>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</v2:Province>" & vbCrLf
            request = request & "<v2:Country>" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "</v2:Country>" & vbCrLf
            request = request & "<v2:PostalCode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</v2:PostalCode>" & vbCrLf
            request = request & "<v2:PhoneNumber>" & vbCrLf
            strPhoneNumber = shipFrom.GetElementsByTagName("Phone")(0).InnerText
            strPhoneNumber = strPhoneNumber.Replace("-", "")
            request = request & "<v2:CountryCode>001</v2:CountryCode>" & vbCrLf
            Try
                request = request & "<v2:AreaCode>" & strPhoneNumber.Substring(0, 3) & "</v2:AreaCode>" & vbCrLf
            Catch ex As Exception
                request = request & "<v2:AreaCode></v2:AreaCode>" & vbCrLf
            End Try
            Try
                request = request & "<v2:Phone>" & strPhoneNumber.Substring(3) & "</v2:Phone>" & vbCrLf
            Catch ex As Exception
                request = request & "<v2:Phone></v2:Phone>" & vbCrLf
            End Try
            request = request & "<v2:Extension>0000</v2:Extension>" & vbCrLf
            request = request & "</v2:PhoneNumber>" & vbCrLf
            request = request & "</v2:Address>" & vbCrLf

            request = request & "<v2:TaxNumber></v2:TaxNumber>" & vbCrLf

            request = request & "</v2:SenderInformation>" + Environment.NewLine




            request = request & "<v2:ReceiverInformation>" + Environment.NewLine
            request = request & "<v2:Address>" & vbCrLf
            request = request & "<v2:Name>" & getValue(shipTo.GetElementsByTagName("Contact")(0).InnerText) & "</v2:Name>" & vbCrLf
            request = request & "<v2:Company>" & getValue(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</v2:Company>" & vbCrLf
            ' request = request & "<v2:Department>" & getValue(mxml.GetElementsByTagName("Contact")(1).InnerText) & "</v2:Department>" & vbCrLf


            Dim aptno As String = ""
            Dim stname As String = ""
            Dim StreetNumber As String = "."

            Try
                Dim st As String = getValue(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText)
                If st <> "" Then
                    st = LTrim(st)
                    st = st.Trim

                    If st.Contains("-") Then
                        Dim stt() As String = st.Split("-")
                        aptno = Convert.ToInt32(stt(0).Trim).ToString
                        stname = LTrim(stt(1))
                        Try
                            Dim sttname() As String = stname.Split(" ")
                            StreetNumber = sttname(0)
                            If StreetNumber <> "" Then
                                stname = LTrim(stname.Replace(StreetNumber, ""))
                            End If

                        Catch ex As Exception

                        End Try
                    ElseIf st.Contains(" ") Then
                        stname = st
                        Dim sttname() As String = stname.Split(" ")
                        StreetNumber = sttname(0)
                        If StreetNumber <> "" Then
                            stname = LTrim(stname.Replace(StreetNumber, ""))
                        End If
                    Else
                        stname = st
                    End If
                    request = request & "<v2:StreetNumber>" & StreetNumber & "</v2:StreetNumber>" & vbCrLf
                    request = request & "<v2:StreetSuffix></v2:StreetSuffix>" & vbCrLf
                    request = request & "<v2:StreetName>" & stname & "</v2:StreetName>" & vbCrLf
                    request = request & "<v2:Suite>" & aptno & "</v2:Suite>" & vbCrLf
                    'End If
                End If
            Catch ex As Exception
                request = request & "<v2:StreetNumber>.</v2:StreetNumber>" & vbCrLf
                request = request & "<v2:StreetSuffix></v2:StreetSuffix>" & vbCrLf
                request = request & "<v2:StreetName>" & getValue(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "</v2:StreetName>" & vbCrLf
                request = request & "<v2:Suite></v2:Suite>" & vbCrLf
            End Try
            request = request & "<v2:StreetType></v2:StreetType>" & vbCrLf
            request = request & "<v2:StreetDirection></v2:StreetDirection>" & vbCrLf

            request = request & "<v2:Floor></v2:Floor>" & vbCrLf
            request = request & "<v2:StreetAddress2>" & getValue(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText) & "</v2:StreetAddress2>" & vbCrLf

            Try
                If shipTo.GetElementsByTagName("StreetLine3")(0).InnerText.Length >= 25 Then
                    request = request & "<v2:StreetAddress3>" & getValue(shipTo.GetElementsByTagName("StreetLine3")(0).InnerText).Substring(0, 24) & "</v2:StreetAddress3>" & vbCrLf
                Else
                    request = request & "<v2:StreetAddress3>" & getValue(shipTo.GetElementsByTagName("StreetLine3")(0).InnerText) & "</v2:StreetAddress3>" & vbCrLf
                End If
            Catch ex As Exception

            End Try
            ' request = request & "<v2:StreetAddress3>" & getValue(shipTo.GetElementsByTagName("StreetLine3")(0).InnerText) & "</v2:StreetAddress3>" & vbCrLf
            request = request & "<v2:City>" & getValue(shipTo.GetElementsByTagName("City")(0).InnerText) & "</v2:City>" & vbCrLf
            request = request & "<v2:Province>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</v2:Province>" & vbCrLf
            request = request & "<v2:Country>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</v2:Country>" & vbCrLf
            request = request & "<v2:PostalCode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</v2:PostalCode>" & vbCrLf
            request = request & "<v2:PhoneNumber>" & vbCrLf
            strPhoneNumber = shipTo.GetElementsByTagName("Phone")(0).InnerText
            strPhoneNumber = strPhoneNumber.Replace("-", "")
            request = request & "<v2:CountryCode>001</v2:CountryCode>" & vbCrLf
            Try
                request = request & "<v2:AreaCode>" & strPhoneNumber.Substring(0, 3) & "</v2:AreaCode>" & vbCrLf
            Catch ex As Exception
                request = request & "<v2:AreaCode></v2:AreaCode>" & vbCrLf
            End Try
            Try
                request = request & "<v2:Phone>" & strPhoneNumber.Substring(3) & "</v2:Phone>" & vbCrLf
            Catch ex As Exception
                request = request & "<v2:Phone></v2:Phone>" & vbCrLf
            End Try
            request = request & "<v2:Extension>0000</v2:Extension>" & vbCrLf
            request = request & "</v2:PhoneNumber>" & vbCrLf
            request = request & "</v2:Address>" & vbCrLf

            request = request & "<v2:TaxNumber></v2:TaxNumber>" & vbCrLf
            request = request & "</v2:ReceiverInformation>" + Environment.NewLine
            '<!--Optional:-->
            request = request & "<v2:ShipmentDate>" & mxml.GetElementsByTagName("ShipDate")(0).InnerText & "</v2:ShipmentDate>" + Environment.NewLine
            request = request & "<v2:PackageInformation>" + Environment.NewLine
            request = request & "<v2:ServiceID>" & mxml.GetElementsByTagName("ServiceType")(0).InnerText & "</v2:ServiceID>" + Environment.NewLine
            '<!--Optional:-->
            request = request & "<v2:Description>Test</v2:Description>" & vbCrLf
            request = request & "<v2:TotalWeight>" & vbCrLf
            Try
                Dim strWeight As Double = 0.0

                Try
                    strWeight = Convert.ToDouble(mxml.GetElementsByTagName("TotalWeight")(0).InnerText)
                    If strWeight < 1.0 Then
                        strWeight = 1.0
                    End If
                Catch ex As Exception

                End Try
                If strminweight.ToUpper = "TRUE" Then
                    request = request & "<v2:Value>" & CInt(strWeight) & "</v2:Value>" & vbCrLf
                Else
                    request = request & "<v2:Value>" & CInt(mxml.GetElementsByTagName("TotalWeight")(0).InnerText) & "</v2:Value>" & vbCrLf
                End If

            Catch ex As Exception

            End Try

            request = request & "<v2:WeightUnit>lb</v2:WeightUnit>" & vbCrLf
            request = request & "</v2:TotalWeight>" & vbCrLf
            request = request & "<v2:TotalPieces>" & mxml.GetElementsByTagName("PackageCount")(0).InnerText & "</v2:TotalPieces>" & vbCrLf

            '<!--Optional:-->
            request = request & "<v2:PiecesInformation>" & vbCrLf
            For p As Integer = 0 To mxml.GetElementsByTagName("Packagedetails").Count - 1
                Dim pacxml As New XmlDocument
                pacxml.LoadXml(mxml.GetElementsByTagName("Packagedetails")(p).OuterXml)

                request = request & "<v2:Piece>" & vbCrLf
                request = request & "<v2:Weight>" & vbCrLf
                Dim strPWeight As Double = 0.0
                Try
                    strPWeight = Convert.ToDouble(mxml.GetElementsByTagName("WeightValue")(p).InnerText)
                    If strPWeight < 1.0 Then
                        strPWeight = 1.0
                    End If
                Catch ex As Exception

                End Try
                If strminweight.ToUpper = "TRUE" Then
                    request = request & "<v2:Value>" & strPWeight & "</v2:Value>" & vbCrLf
                Else
                    request = request & "<v2:Value>" & strPWeight & "</v2:Value>" & vbCrLf
                End If
                request = request & "<v2:WeightUnit>lb</v2:WeightUnit>" & vbCrLf
                request = request & "</v2:Weight>" & vbCrLf
                If pacxml.GetElementsByTagName("Length")(0).InnerText <> "" Then

                    request = request & "<v2:Length>" & vbCrLf
                    request = request & "<v2:Value>" & pacxml.GetElementsByTagName("Length")(0).InnerText & "</v2:Value>" & vbCrLf
                    request = request & "<v2:DimensionUnit>in</v2:DimensionUnit>" & vbCrLf
                    request = request & "</v2:Length>" & vbCrLf

                    request = request & "<v2:Width>" & vbCrLf
                    request = request & "<v2:Value>" & pacxml.GetElementsByTagName("Width")(0).InnerText & "</v2:Value>" & vbCrLf
                    request = request & "<v2:DimensionUnit>in</v2:DimensionUnit>" & vbCrLf
                    request = request & "</v2:Width>" & vbCrLf

                    request = request & "<v2:Height>" & vbCrLf
                    request = request & "<v2:Value>" & pacxml.GetElementsByTagName("Height")(0).InnerText & "</v2:Value>" & vbCrLf
                    request = request & "<v2:DimensionUnit>in</v2:DimensionUnit>" & vbCrLf
                    request = request & "</v2:Height>" & vbCrLf

                End If

                request = request & "</v2:Piece>" & vbCrLf
            Next
            request = request & "</v2:PiecesInformation>" & vbCrLf
            '<!--Optional:-->
            Try
                If mxml.GetElementsByTagName("PurolatorCommDGDeclaration")(0).InnerText.ToUpper = "TRUE" Then
                    request = request & "<v2:DangerousGoodsDeclarationDocumentIndicator>true</v2:DangerousGoodsDeclarationDocumentIndicator>" + Environment.NewLine
                Else
                    request = request & "<v2:DangerousGoodsDeclarationDocumentIndicator>false</v2:DangerousGoodsDeclarationDocumentIndicator>" + Environment.NewLine
                End If

            Catch ex As Exception

            End Try

            '<!--Optional:-->
            request = request & "<v2:OptionsInformation>" + Environment.NewLine
            request = request & "<v2:Options>" + Environment.NewLine
            '<!--Zero or more repetitions:-->
            Try
                If mxml.GetElementsByTagName("CountryCode")(0).InnerText = mxml.GetElementsByTagName("CountryCode")(1).InnerText Then
                    If mxml.GetElementsByTagName("SignatureRequired")(0).InnerText.ToUpper = "TRUE" Or puroDomesticCheckStatus.ToUpper() = "TRUE" Then
                        request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                        request = request & "<v2:ID>ResidentialSignatureDomestic</v2:ID>" + Environment.NewLine
                        request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                        request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                    End If
                End If

            Catch ex As Exception
            End Try

            Try
                If mxml.GetElementsByTagName("ShipSpecialHandling")(0).InnerText.ToUpper = "TRUE" Then
                    request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                    request = request & "<v2:ID>SpecialHandling</v2:ID>" + Environment.NewLine
                    request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                    request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                End If
            Catch ex As Exception
            End Try

            Try
                If mxml.GetElementsByTagName("CountryCode")(0).InnerText <> mxml.GetElementsByTagName("CountryCode")(1).InnerText Then
                    Try
                        If mxml.GetElementsByTagName("SignatureRequired")(0).InnerText.ToUpper = "TRUE" Or puroDomesticCheckStatus.ToUpper() = "TRUE" Then
                            request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                            request = request & "<v2:ID>ResidentialSignatureIntl</v2:ID>" + Environment.NewLine
                            request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                            request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                        End If
                    Catch ex As Exception

                    End Try

                End If

            Catch ex As Exception
            End Try

            Try
                If mxml.GetElementsByTagName("OriginSignatureNotRequired")(0).InnerText.ToUpper = "TRUE" Then
                    request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                    request = request & "<v2:ID>OriginSignatureNotRequired</v2:ID>" + Environment.NewLine
                    request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                    request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                End If
            Catch ex As Exception
            End Try

            Try
                If mxml.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper = "TRUE" Then
                    request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                    request = request & "<v2:ID>InsidePickup</v2:ID>" + Environment.NewLine
                    request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                    request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                End If
            Catch ex As Exception
            End Try

            Try
                If mxml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper = "TRUE" Then
                    request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                    request = request & "<v2:ID>SaturdayDelivery</v2:ID>" + Environment.NewLine
                    request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                    request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                End If
            Catch ex As Exception
            End Try

            Try
                If mxml.GetElementsByTagName("SaturdayPickup")(0).InnerText.ToUpper = "TRUE" Then
                    request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                    request = request & "<v2:ID>SaturdayPickup</v2:ID>" + Environment.NewLine
                    request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                    request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                End If
            Catch ex As Exception
            End Try

            Try
                If mxml.GetElementsByTagName("DeclaredValue")(0).InnerText <> "" Then
                    If mxml.GetElementsByTagName("DeclaredValue")(0).InnerText <> "0.00" Then
                        request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                        request = request & "<v2:ID>DeclaredValue</v2:ID>" + Environment.NewLine
                        request = request & "<v2:Value>" & mxml.GetElementsByTagName("DeclaredValue")(0).InnerText & "</v2:Value>" + Environment.NewLine
                        request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                    End If
                End If
            Catch ex As Exception
            End Try

            Try
                If mxml.GetElementsByTagName("DangerousGoods")(0).InnerText.ToUpper = "TRUE" Then
                    Try
                        request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                        request = request & "<v2:ID>DangerousGoods</v2:ID>" + Environment.NewLine
                        request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                        request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                    Catch ex As Exception

                    End Try
                    Try
                        request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                        request = request & "<v2:ID>DangerousGoodsClass</v2:ID>" + Environment.NewLine
                        request = request & "<v2:Value>" & mxml.GetElementsByTagName("DangerousGoodsClass")(0).InnerText & "</v2:Value>" + Environment.NewLine
                        request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                    Catch ex As Exception
                    End Try
                    Try
                        request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                        request = request & "<v2:ID>DangerousGoodsMode</v2:ID>" + Environment.NewLine
                        request = request & "<v2:Value>" & mxml.GetElementsByTagName("DangerousGoodsMode")(0).InnerText & "</v2:Value>" + Environment.NewLine
                        request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                    Catch ex As Exception
                    End Try

                End If
            Catch ex As Exception
            End Try


            Try
                If mxml.GetElementsByTagName("ChainOfSignature")(0).InnerText.ToUpper = "TRUE" Then
                    request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                    request = request & "<v2:ID>ChainOfSignature</v2:ID>" + Environment.NewLine
                    request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                    request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                End If
            Catch ex As Exception
            End Try

            Try
                If mxml.GetElementsByTagName("ExpressChequeAmount")(0).InnerText <> "" Then
                    Dim dblCODAmt As Double = 0
                    dblCODAmt = Double.Parse(mxml.GetElementsByTagName("ExpressChequeAmount")(0).InnerText)
                    If dblCODAmt > 0 Then
                        Try
                            If mxml.GetElementsByTagName("ExpressCheque")(0).InnerText.ToUpper = "TRUE" Then
                                request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                                request = request & "<v2:ID>ExpressCheque</v2:ID>" + Environment.NewLine
                                request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                                request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                            End If
                        Catch ex As Exception
                        End Try

                        Try
                            If mxml.GetElementsByTagName("ExpressChequeMethodOfPayment")(0).InnerText.ToUpper <> "" Then
                                request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                                request = request & "<v2:ID>ExpressChequeMethodOfPayment</v2:ID>" + Environment.NewLine
                                request = request & "<v2:Value>" & mxml.GetElementsByTagName("ExpressChequeMethodOfPayment")(0).InnerText & "</v2:Value>" + Environment.NewLine
                                request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                            End If
                        Catch ex As Exception
                        End Try

                        Try
                            If mxml.GetElementsByTagName("ExpressChequeAmount")(0).InnerText.ToUpper <> "" Then
                                request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                                request = request & "<v2:ID>ExpressChequeAmount</v2:ID>" + Environment.NewLine
                                request = request & "<v2:Value>" & mxml.GetElementsByTagName("ExpressChequeAmount")(0).InnerText & "</v2:Value>" + Environment.NewLine
                                request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                            End If
                        Catch ex As Exception
                        End Try


                    End If
                End If
            Catch ex As Exception

            End Try

            request = request & " </v2:Options>" + Environment.NewLine

            Try
                If mxml.GetElementsByTagName("ExpressChequeAmount")(0).InnerText <> "" Then
                    Dim dblCODAmt As Double = 0
                    dblCODAmt = Double.Parse(mxml.GetElementsByTagName("ExpressChequeAmount")(0).InnerText)
                    If dblCODAmt > 0 Then
                        If mxml.GetElementsByTagName("ExpressChequeMethodOfPayment")(0).InnerText.ToUpper <> "" Then
                            '<!--Optional:-->                        
                        End If
                    End If
                End If
            Catch ex As Exception

            End Try

            request = request & " </v2:OptionsInformation>"
            request = request & " </v2:PackageInformation>"

            Try
                If mxml.GetElementsByTagName("CountryCode")(0).InnerText <> mxml.GetElementsByTagName("CountryCode")(1).InnerText Then
                    '<!--Optional:-->
                    request = request & "<v2:InternationalInformation>" + Environment.NewLine
                    Try
                        If mxml.GetElementsByTagName("PurolatorCommDocsOnly")(0).InnerText.ToUpper() = "TRUE" Then
                            request = request & "<v2:DocumentsOnlyIndicator>true</v2:DocumentsOnlyIndicator>" + Environment.NewLine
                        Else
                            request = request & "<v2:DocumentsOnlyIndicator>false</v2:DocumentsOnlyIndicator>" + Environment.NewLine
                        End If
                    Catch ex As Exception
                        request = request & "<v2:DocumentsOnlyIndicator>false</v2:DocumentsOnlyIndicator>" + Environment.NewLine
                    End Try
                    '<!--Optional:-->
                    request = request & "<v2:ContentDetails>" + Environment.NewLine
                    '<!--Zero or more repetitions:-->
                    Dim contentcount As Integer = mxml.GetElementsByTagName("Commodities").Count
                    Dim CONTENT() As Purolator.ContentDetail
                    ReDim Preserve CONTENT(contentcount - 1)

                    For i As Integer = 0 To contentcount - 1

                        request = request & "<v2:ContentDetail>" + Environment.NewLine
                        request = request & "<v2:Description>" & mxml.GetElementsByTagName("Description")(i).InnerText & "</v2:Description>" + Environment.NewLine
                        request = request & "<v2:HarmonizedCode></v2:HarmonizedCode>" + Environment.NewLine
                        request = request & "<v2:CountryOfManufacture>" & mxml.GetElementsByTagName("CountryOfManufacture")(i).InnerText & "</v2:CountryOfManufacture>" + Environment.NewLine
                        request = request & "<v2:ProductCode>2</v2:ProductCode>" + Environment.NewLine
                        request = request & "<v2:UnitValue>" & mxml.GetElementsByTagName("UnitValue")(i).InnerText & "</v2:UnitValue>" + Environment.NewLine
                        request = request & "<v2:Quantity>" & mxml.GetElementsByTagName("Quantity")(i).InnerText & "</v2:Quantity>" + Environment.NewLine
                        '<!--Optional:-->
                        Try
                            If mxml.GetElementsByTagName("Docs")(i).InnerText.Contains("NAFTA") Then
                                request = request & "<v2:NAFTADocumentIndicator>true</v2:NAFTADocumentIndicator>" + Environment.NewLine

                            End If
                        Catch ex As Exception
                            request = request & "<v2:NAFTADocumentIndicator>false</v2:NAFTADocumentIndicator>" + Environment.NewLine
                        End Try

                        '<!--Optional:-->
                        Try
                            If mxml.GetElementsByTagName("Docs")(i).InnerText.Contains("FDA") Then
                                request = request & "<v2:FDADocumentIndicator>true</v2:FDADocumentIndicator>" + Environment.NewLine


                            End If
                        Catch ex As Exception
                            request = request & "<v2:FDADocumentIndicator>false</v2:FDADocumentIndicator>" + Environment.NewLine
                        End Try

                        '<!--Optional
                        Try
                            If mxml.GetElementsByTagName("Docs")(i).InnerText.Contains("FCC") Then
                                request = request & "<v2:FCCDocumentIndicator>true</v2:FCCDocumentIndicator>" + Environment.NewLine

                            End If
                        Catch ex As Exception
                            request = request & "<v2:FCCDocumentIndicator>true</v2:FCCDocumentIndicator>" + Environment.NewLine
                        End Try
                        '<!--Optional:-->
                        Try
                            If mxml.GetElementsByTagName("Docs")(i).InnerText.ToUpper.Contains("SENDER") Then
                                request = request & "<v2:SenderIsProducerIndicator>true</v2:SenderIsProducerIndicator>" + Environment.NewLine
                            End If
                        Catch ex As Exception
                            request = request & "<v2:SenderIsProducerIndicator>false</v2:SenderIsProducerIndicator>" + Environment.NewLine
                        End Try

                        '<!--Optional:-->
                        Try
                            If mxml.GetElementsByTagName("HarmonizedCode")(i).InnerText.Contains("textile") Then
                                request = request & "<v2:TextileIndicator>true</v2:TextileIndicator>" + Environment.NewLine
                                '<!--Optional:-->
                                Try
                                    Dim tex As String = mxml.GetElementsByTagName("HarmonizedCode")(i).InnerText
                                    Dim lastindex As Integer = tex.LastIndexOf(";")
                                    request = request & "<v2:TextileManufacturer>" & tex.Substring((lastindex + 1)) & "</v2:TextileManufacturer>" + Environment.NewLine
                                Catch ex As Exception
                                    request = request & "<v2:TextileManufacturer></v2:TextileManufacturer>" + Environment.NewLine
                                End Try

                            End If
                        Catch ex As Exception
                            request = request & "<v2:TextileIndicator>false</v2:TextileIndicator>" + Environment.NewLine
                            '<!--Optional:-->
                            request = request & "<v2:TextileManufacturer></v2:TextileManufacturer>" + Environment.NewLine
                        End Try

                        request = request & "</v2:ContentDetail>"
                    Next
                    request = request & "</v2:ContentDetails>"
                    '<!--Optional:-->
                    Try
                        If mxml.GetElementsByTagName("PurolatorCommBuyerChkFlag")(0).InnerText.ToUpper() = "TRUE" Then
                        End If
                    Catch ex As Exception

                    End Try
                    '<!--Optional:-->
                    Try
                        If mxml.GetElementsByTagName("PurolatorCommPrefCustromsBroker")(0).InnerText <> "" Then
                            request = request & "<v2:PreferredCustomsBroker>" & mxml.GetElementsByTagName("PurolatorCommPrefCustromsBroker")(0).InnerText & "</v2:PreferredCustomsBroker>" + Environment.NewLine
                        End If
                    Catch ex As Exception
                        request = request & "<v2:PreferredCustomsBroker></v2:PreferredCustomsBroker>" + Environment.NewLine
                    End Try

                    '<!--Optional:-->
                    request = request & "<v2:DutyInformation>" + Environment.NewLine
                    Try
                        If mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper = "SENDER" Then
                            request = request & "<v2:BillDutiesToParty>Sender</v2:BillDutiesToParty>" + Environment.NewLine
                        ElseIf mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper = "RECIPIENT" Or mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper = "COLLECT" Then
                            request = request & "<v2:BillDutiesToParty>Receiver</v2:BillDutiesToParty>" + Environment.NewLine
                        ElseIf mxml.GetElementsByTagName("DutiesPaymentType")(0).InnerText.ToUpper.Contains("THIRD") Then
                            request = request & "<v2:BillDutiesToParty>Buyer</v2:BillDutiesToParty>" + Environment.NewLine
                        End If
                    Catch ex As Exception
                        request = request & "<v2:BillDutiesToParty>Receiver</v2:BillDutiesToParty>" + Environment.NewLine
                    End Try

                    Try
                        If mxml.GetElementsByTagName("ReasonForExport")(0).InnerText = "Related" Then
                            request = request & "<v2:BusinessRelationship>Related</v2:BusinessRelationship>" + Environment.NewLine
                        Else
                            request = request & "<v2:BusinessRelationship>NotRelated</v2:BusinessRelationship>" + Environment.NewLine
                        End If
                    Catch ex As Exception
                        request = request & "<v2:BusinessRelationship>NotRelated</v2:BusinessRelationship>" + Environment.NewLine
                    End Try
                    Try
                        If mxml.GetElementsByTagName("CurrencyCode")(0).InnerText.ToUpper = "USD" Then
                            request = request & "<v2:Currency>USD</v2:Currency>" + Environment.NewLine
                        Else
                            request = request & "<v2:Currency>CAD</v2:Currency>" + Environment.NewLine
                        End If
                    Catch ex As Exception
                        request = request & "<v2:Currency>CAD</v2:Currency>" + Environment.NewLine
                    End Try
                    request = request & "</v2:DutyInformation>"
                    '<!--Optional:-->
                    Try
                        If mxml.GetElementsByTagName("ReasonForExport")(0).InnerText = "Temperary" Then
                            request = request & "<v2:ImportExportType>Temporary</v2:ImportExportType>" + Environment.NewLine
                        ElseIf mxml.GetElementsByTagName("ReasonForExport")(0).InnerText = "Repair/Return" Then
                            request = request & "<v2:ImportExportType>RepairReturn</v2:ImportExportType>" + Environment.NewLine
                        Else
                            request = request & "<v2:ImportExportType>Permanent</v2:ImportExportType>" + Environment.NewLine
                        End If
                    Catch ex As Exception
                        request = request & "<v2:ImportExportType>Permanent</v2:ImportExportType>" + Environment.NewLine
                    End Try
                    '<!--Optional:-->
                    Try
                        If mxml.GetElementsByTagName("PurolatorCommCommercialInvoice")(0).InnerText.ToUpper() = "TRUE" Then
                            request = request & "<v2:CustomsInvoiceDocumentIndicator>true</v2:CustomsInvoiceDocumentIndicator>" + Environment.NewLine
                            DocumentsList.Add("CustomsInvoiceThermal")
                        Else
                            request = request & "<v2:CustomsInvoiceDocumentIndicator>false</v2:CustomsInvoiceDocumentIndicator>" + Environment.NewLine
                        End If

                    Catch ex As Exception

                    End Try
                    request = request & "</v2:InternationalInformation>"
                End If
            Catch ex As Exception

            End Try
            Try
                If mxml.GetElementsByTagName("PurolatorCommReturnFlag")(0).InnerText.ToUpper() = "TRUE" Then
                    '<!--Optional:-->
                    request = request & "<v2:ReturnShipmentInformation>" + Environment.NewLine
                    request = request & "<v2:NumberOfReturnShipments>" & mxml.GetElementsByTagName("PackageCount")(0).InnerText & "</v2:NumberOfReturnShipments>" + Environment.NewLine
                    request = request & "<v2:ReturnShipment>" + Environment.NewLine
                    request = request & "<v2:SenderInformation>" + Environment.NewLine
                    request = request & "<v2:Address>" & vbCrLf
                    request = request & "<v2:Name>" & getValue(mxml.GetElementsByTagName("Contact")(0).InnerText) & "</v2:Name>" & vbCrLf
                    request = request & "<v2:Company>" & getValue(mxml.GetElementsByTagName("CompanyName")(0).InnerText) & "</v2:Company>" & vbCrLf
                    ' request = request & "<v2:Department>" & getValue(mxml.GetElementsByTagName("Contact")(0).InnerText) & "</v2:Department>" & vbCrLf
                    request = request & "<v2:StreetNumber>" & getValue(mxml.GetElementsByTagName("StreetLine1")(0).InnerText) & "</v2:StreetNumber>" & vbCrLf
                    request = request & "<v2:StreetSuffix></v2:StreetSuffix>" & vbCrLf
                    request = request & "<v2:StreetName>" & getValue(mxml.GetElementsByTagName("StreetLine2")(0).InnerText) & "</v2:StreetName>" & vbCrLf
                    request = request & "<v2:StreetType></v2:StreetType>" & vbCrLf
                    request = request & "<v2:StreetDirection></v2:StreetDirection>" & vbCrLf
                    request = request & "<v2:Suite></v2:Suite>" & vbCrLf
                    request = request & "<v2:Floor></v2:Floor>" & vbCrLf
                    request = request & "<v2:StreetAddress2>" & getValue(mxml.GetElementsByTagName("StreetLine2")(0).InnerText) & "</v2:StreetAddress2>" & vbCrLf
                    Try
                        If mxml.GetElementsByTagName("StreetLine3")(0).InnerText.Length > 25 Then
                            request = request & "<v2:StreetAddress3>" & getValue(mxml.GetElementsByTagName("StreetLine3")(0).InnerText).Substring(0, 24) & "</v2:StreetAddress3>" & vbCrLf
                        Else
                            request = request & "<v2:StreetAddress3>" & getValue(mxml.GetElementsByTagName("StreetLine3")(0).InnerText) & "</v2:StreetAddress3>" & vbCrLf
                        End If
                    Catch ex As Exception

                    End Try

                    request = request & "<v2:City>" & getValue(mxml.GetElementsByTagName("City")(0).InnerText) & "</v2:City>" & vbCrLf
                    request = request & "<v2:Province>" & mxml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</v2:Province>" & vbCrLf
                    request = request & "<v2:Country>" & mxml.GetElementsByTagName("CountryCode")(0).InnerText & "</v2:Country>" & vbCrLf
                    request = request & "<v2:PostalCode>" & mxml.GetElementsByTagName("PostalCode")(0).InnerText & "</v2:PostalCode>" & vbCrLf
                    request = request & "<v2:PhoneNumber>" & vbCrLf
                    strPhoneNumber = mxml.GetElementsByTagName("Phone")(0).InnerText
                    strPhoneNumber = strPhoneNumber.Replace("-", "")
                    request = request & "<v2:CountryCode>" & strPhoneNumber.Substring(0, 3) & "</v2:CountryCode>" & vbCrLf
                    request = request & "<v2:AreaCode>" & strPhoneNumber.Substring(3, 3) & "</v2:AreaCode>" & vbCrLf
                    request = request & "<v2:Phone>" & strPhoneNumber.Substring(6) & "</v2:Phone>" & vbCrLf
                    request = request & "<v2:Extension>0000</v2:Extension>" & vbCrLf
                    request = request & "</v2:PhoneNumber>" & vbCrLf
                    request = request & "</v2:Address>" & vbCrLf

                    request = request & "<v2:TaxNumber></v2:TaxNumber>" & vbCrLf
                    request = request & "</v2:SenderInformation>"
                    request = request & "<v2:ReceiverInformation>" + Environment.NewLine
                    request = request & "<v2:Address>" & vbCrLf
                    request = request & "<v2:Name>" & getValue(mxml.GetElementsByTagName("Contact")(1).InnerText) & "</v2:Name>" & vbCrLf
                    request = request & "<v2:Company>" & getValue(mxml.GetElementsByTagName("CompanyName")(1).InnerText) & "</v2:Company>" & vbCrLf
                    ' request = request & "<v2:Department>" & getValue(mxml.GetElementsByTagName("Contact")(1).InnerText) & "</v2:Department>" & vbCrLf
                    request = request & "<v2:StreetNumber>" & getValue(mxml.GetElementsByTagName("StreetLine1")(1).InnerText) & "</v2:StreetNumber>" & vbCrLf
                    request = request & "<v2:StreetSuffix></v2:StreetSuffix>" & vbCrLf
                    request = request & "<v2:StreetName>" & getValue(mxml.GetElementsByTagName("StreetLine2")(1).InnerText) & "</v2:StreetName>" & vbCrLf
                    request = request & "<v2:StreetType></v2:StreetType>" & vbCrLf
                    request = request & "<v2:StreetDirection></v2:StreetDirection>" & vbCrLf
                    request = request & "<v2:Suite></v2:Suite>" & vbCrLf
                    request = request & "<v2:Floor></v2:Floor>" & vbCrLf
                    request = request & "<v2:StreetAddress2>" & getValue(mxml.GetElementsByTagName("StreetLine2")(1).InnerText) & "</v2:StreetAddress2>" & vbCrLf
                    request = request & "<v2:StreetAddress3>" & getValue(mxml.GetElementsByTagName("StreetLine3")(1).InnerText) & "</v2:StreetAddress3>" & vbCrLf
                    request = request & "<v2:City>" & getValue(mxml.GetElementsByTagName("City")(1).InnerText) & "</v2:City>" & vbCrLf
                    request = request & "<v2:Province>" & mxml.GetElementsByTagName("StateOrProvinceCode")(1).InnerText & "</v2:Province>" & vbCrLf
                    request = request & "<v2:Country>" & mxml.GetElementsByTagName("CountryCode")(1).InnerText & "</v2:Country>" & vbCrLf
                    request = request & "<v2:PostalCode>" & mxml.GetElementsByTagName("PostalCode")(1).InnerText & "</v2:PostalCode>" & vbCrLf
                    request = request & "<v2:PhoneNumber>" & vbCrLf
                    strPhoneNumber = mxml.GetElementsByTagName("Phone")(1).InnerText
                    strPhoneNumber = strPhoneNumber.Replace("-", "")
                    request = request & "<v2:CountryCode>" & strPhoneNumber.Substring(0, 3) & "</v2:CountryCode>" & vbCrLf
                    request = request & "<v2:AreaCode>" & strPhoneNumber.Substring(3, 3) & "</v2:AreaCode>" & vbCrLf
                    request = request & "<v2:Phone>" & strPhoneNumber.Substring(6) & "</v2:Phone>" & vbCrLf
                    request = request & "<v2:Extension>0000</v2:Extension>" & vbCrLf
                    request = request & "</v2:PhoneNumber>" & vbCrLf
                    request = request & "</v2:Address>" & vbCrLf

                    request = request & "<v2:TaxNumber></v2:TaxNumber>" & vbCrLf
                    request = request & "</v2:ReceiverInformation>"
                    request = request & "<v2:PackageInformation>" + Environment.NewLine
                    request = request & "<v2:ServiceID>" & mxml.GetElementsByTagName("PurolatorCommReturnService")(0).InnerText & "</v2:ServiceID>" + Environment.NewLine
                    '<!--Optional:-->
                    request = request & "<v2:Description></v2:Description>" + Environment.NewLine
                    request = request & "<v2:TotalWeight>" + Environment.NewLine
                    request = request & "<v2:Value>" & mxml.GetElementsByTagName("TotalWeight")(0).InnerText & "</v2:Value>" + Environment.NewLine

                    If mxml.GetElementsByTagName("TotalWeightUnits")(0).InnerText = "LB" Then
                        request = request & "<v2:WeightUnit>lb</v2:WeightUnit>" + Environment.NewLine
                    Else
                        request = request & "<v2:WeightUnit>kg</v2:WeightUnit>" + Environment.NewLine
                    End If

                    request = request & "</v2:TotalWeight>"
                    request = request & "<v2:TotalPieces>" & mxml.GetElementsByTagName("NumberOfPackages")(0).InnerText & "</v2:TotalPieces>" + Environment.NewLine
                    '<!--Optional:-->
                    request = request & "<v2:PiecesInformation>" + Environment.NewLine

                    Dim Rpackagecount As Integer = mxml.GetElementsByTagName("Package").Count

                    For J As Integer = 0 To Rpackagecount - 1
                        Try
                            '<!--Zero or more repetitions:-->
                            request = request & "<v2:Piece>" + Environment.NewLine
                            request = request & "<v2:Weight>" + Environment.NewLine
                            request = request & "<v2:Value>" & mxml.GetElementsByTagName("Weight")(J).InnerText & "</v2:Value>" + Environment.NewLine
                            Try
                                If mxml.GetElementsByTagName("WeightUnits")(J).InnerText = "LB" Then
                                    request = request & "<v2:WeightUnit>lb</v2:WeightUnit>" + Environment.NewLine
                                Else
                                    request = request & "<v2:WeightUnit>kg</v2:WeightUnit>" + Environment.NewLine
                                End If
                            Catch ex As Exception

                            End Try
                            request = request & "</v2:Weight>"
                            Try
                                If mxml.GetElementsByTagName("Length")(J).InnerText <> "" And mxml.GetElementsByTagName("Length")(J).InnerText <> "0" Then
                                    '<!--Optional:-->
                                    request = request & "<v2:Length>" + Environment.NewLine
                                    request = request & "<v2:Value>" & mxml.GetElementsByTagName("Length")(J).InnerText & "</v2:Value>" + Environment.NewLine
                                    If mxml.GetElementsByTagName("DimensionUnits")(J).InnerText = "IN" Then
                                        request = request & "<v2:DimensionUnit>in</v2:DimensionUnit>" + Environment.NewLine
                                    Else
                                        request = request & "<v2:DimensionUnit>cm</v2:DimensionUnit>" + Environment.NewLine
                                    End If
                                    request = request & "</v2:Length>"
                                    '<!--Optional:-->
                                    request = request & "<v2:Width>" + Environment.NewLine
                                    request = request & "<v2:Value>" & mxml.GetElementsByTagName("Width")(J).InnerText & "</v2:Value>" + Environment.NewLine
                                    If mxml.GetElementsByTagName("DimensionUnits")(J).InnerText = "IN" Then
                                        request = request & "<v2:DimensionUnit>in</v2:DimensionUnit>" + Environment.NewLine
                                    Else
                                        request = request & "<v2:DimensionUnit>cm</v2:DimensionUnit>" + Environment.NewLine
                                    End If
                                    request = request & "</v2:Width>"
                                    '<!--Optional:-->
                                    request = request & "<v2:Height>" + Environment.NewLine
                                    request = request & "<v2:Value>" & mxml.GetElementsByTagName("Height")(J).InnerText & "</v2:Value>" + Environment.NewLine
                                    If mxml.GetElementsByTagName("DimensionUnits")(J).InnerText = "IN" Then
                                        request = request & "<v2:DimensionUnit>in</v2:DimensionUnit>" + Environment.NewLine
                                    Else
                                        request = request & "<v2:DimensionUnit>cm</v2:DimensionUnit>" + Environment.NewLine
                                    End If
                                    request = request & "</v2:Height>" + Environment.NewLine
                                End If
                            Catch ex As Exception

                            End Try

                            Try
                                If mxml.GetElementsByTagName("PuroRtnSpclHandling")(J).InnerText.ToUpper() = "YES" Then
                                    '<!--Optional:-->
                                    request = request & "<v2:Options>" + Environment.NewLine
                                    '<!--Zero or more repetitions:-->
                                    request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                                    request = request & "<v2:ID>SpecialHandling</v2:ID>" + Environment.NewLine
                                    request = request & "<v2:Value>true</v2:Value>" + Environment.NewLine
                                    request = request & "</v2:OptionIDValuePair>"
                                    request = request & "</v2:Options>"
                                End If
                            Catch ex As Exception

                            End Try
                            request = request & "</v2:Piece>"

                        Catch ex As Exception

                        End Try
                    Next

                    request = request & "</v2:PiecesInformation>"
                    '<!--Optional:-->
                    Try
                        If mxml.GetElementsByTagName("PurolatorCommDGDeclaration")(0).InnerText.ToUpper = "TRUE" Then
                            request = request & "<v2:DangerousGoodsDeclarationDocumentIndicator>true</v2:DangerousGoodsDeclarationDocumentIndicator>" + Environment.NewLine
                        Else
                            request = request & "<v2:DangerousGoodsDeclarationDocumentIndicator>false</v2:DangerousGoodsDeclarationDocumentIndicator>" + Environment.NewLine
                        End If

                    Catch ex As Exception

                    End Try
                    '<!--Optional:-->
                    request = request & "<v2:OptionsInformation>" + Environment.NewLine
                    request = request & "<v2:Options>" + Environment.NewLine
                    '<!--Zero or more repetitions:-->

                    Try
                        If mxml.GetElementsByTagName("PurolatorCommRtnRSR")(0).InnerText.ToUpper = "TRUE" Then
                            request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                            request = request & "<v2:ID>ResidentialSignatureDomestic</v2:ID>" + Environment.NewLine
                            request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                            request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                        End If
                    Catch ex As Exception
                    End Try

                    Try
                        If mxml.GetElementsByTagName("ShipSpecialHandling")(0).InnerText.ToUpper = "TRUE" Then
                            request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                            request = request & "<v2:ID>SpecialHandling</v2:ID>" + Environment.NewLine
                            request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                            request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                        End If
                    Catch ex As Exception
                    End Try

                    ''Try
                    ''    If mxml.GetElementsByTagName("ResidentialSignatureIntl")(0).InnerText.ToUpper = "TRUE" Then
                    ''        request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                    ''        request = request & "<v2:ID>ResidentialSignatureIntl</v2:ID>" + Environment.NewLine
                    ''        request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                    ''        request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                    ''    End If
                    ''Catch ex As Exception
                    ''End Try

                    Try
                        If mxml.GetElementsByTagName("PurolatorCommRtnONSR")(0).InnerText.ToUpper = "TRUE" Then
                            request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                            request = request & "<v2:ID>OriginSignatureNotRequired</v2:ID>" + Environment.NewLine
                            request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                            request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                        End If
                    Catch ex As Exception
                    End Try

                    Try
                        If mxml.GetElementsByTagName("PurolatorCommRtnHFSR")(0).InnerText.ToUpper = "TRUE" Then
                            request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                            request = request & "<v2:ID>HoldForPickup</v2:ID>" + Environment.NewLine
                            request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                            request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If mxml.GetElementsByTagName("ExpressChequeAmount")(0).InnerText <> "" Then
                            Dim dblCODAmt As Double = 0
                            dblCODAmt = Double.Parse(mxml.GetElementsByTagName("ExpressChequeAmount")(0).InnerText)
                            If dblCODAmt > 0 Then
                                Try
                                    If mxml.GetElementsByTagName("ExpressCheque")(0).InnerText.ToUpper = "TRUE" Then
                                        request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                                        request = request & "<v2:ID>ExpressCheque</v2:ID>" + Environment.NewLine
                                        request = request & "<v2:Value>TRUE</v2:Value>" + Environment.NewLine
                                        request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If mxml.GetElementsByTagName("ExpressChequeMethodOfPayment")(0).InnerText.ToUpper <> "" Then
                                        request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                                        request = request & "<v2:ID>ExpressChequeMethodOfPayment</v2:ID>" + Environment.NewLine
                                        request = request & "<v2:Value>" & mxml.GetElementsByTagName("ExpressChequeMethodOfPayment")(0).InnerText & "</v2:Value>" + Environment.NewLine
                                        request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                                    End If
                                Catch ex As Exception
                                End Try

                                Try
                                    If mxml.GetElementsByTagName("ExpressChequeAmount")(0).InnerText.ToUpper <> "" Then
                                        request = request & "<v2:OptionIDValuePair>" + Environment.NewLine
                                        request = request & "<v2:ID>ExpressChequeAmount</v2:ID>" + Environment.NewLine
                                        request = request & "<v2:Value>" & mxml.GetElementsByTagName("ExpressChequeAmount")(0).InnerText & "</v2:Value>" + Environment.NewLine
                                        request = request & "</v2:OptionIDValuePair>" + Environment.NewLine
                                    End If
                                Catch ex As Exception
                                End Try


                            End If
                        End If
                    Catch ex As Exception

                    End Try

                    request = request & "</v2:Options>"
                    Try
                        If mxml.GetElementsByTagName("ExpressChequeAmount")(0).InnerText <> "" Then
                            Dim dblCODAmt As Double = 0
                            dblCODAmt = Double.Parse(mxml.GetElementsByTagName("ExpressChequeAmount")(0).InnerText)
                            If dblCODAmt > 0 Then
                                If mxml.GetElementsByTagName("ExpressChequeMethodOfPayment")(0).InnerText.ToUpper <> "" Then
                                    '<!--Optional:-->
                                    request = request & "<v2:ExpressChequeAddress>" + Environment.NewLine
                                    request = request & "<v2:Name>" & mxml.GetElementsByTagName("ReturnContact")(0).InnerText & "</v2:Name>" + Environment.NewLine
                                    '<!--Optional:-->
                                    request = request & "<v2:Company>" & mxml.GetElementsByTagName("ReturnCompany")(0).InnerText & "</v2:Company>" + Environment.NewLine
                                    '<!--Optional:-->
                                    '  request = request & "<v2:Department>" & mxml.GetElementsByTagName("ReturnDepartment")(0).InnerText & "</v2:Department>" + Environment.NewLine
                                    request = request & "<v2:StreetNumber>" & mxml.GetElementsByTagName("ReturnStreetNumber")(0).InnerText & "</v2:StreetNumber>" + Environment.NewLine
                                    '<!--Optional:-->
                                    request = request & "<v2:StreetSuffix>" & mxml.GetElementsByTagName("ReturnStreetSuffix")(0).InnerText & "</v2:StreetSuffix>" + Environment.NewLine
                                    request = request & "<v2:StreetName>" & mxml.GetElementsByTagName("ReturnStreetName")(0).InnerText & "</v2:StreetName>" + Environment.NewLine
                                    '<!--Optional:-->
                                    request = request & "<v2:StreetType>" & mxml.GetElementsByTagName("ReturnStreetType")(0).InnerText & "</v2:StreetType>" + Environment.NewLine
                                    '<!--Optional:-->
                                    request = request & "<v2:StreetDirection>" & mxml.GetElementsByTagName("ReturnStreetDirection")(0).InnerText & "</v2:StreetDirection>" + Environment.NewLine
                                    '<!--Optional:-->
                                    request = request & "<v2:Suite>" & mxml.GetElementsByTagName("ReturnSuite")(0).InnerText & "</v2:Suite>" + Environment.NewLine
                                    '<!--Optional:-->
                                    request = request & "<v2:Floor>" & mxml.GetElementsByTagName("ReturnFloor")(0).InnerText & "</v2:Floor>" + Environment.NewLine
                                    '<!--Optional:-->
                                    request = request & "<v2:StreetAddress2>" & mxml.GetElementsByTagName("ReturnAdd2")(0).InnerText & "</v2:StreetAddress2>" + Environment.NewLine
                                    '<!--Optional:-->
                                    request = request & "<v2:StreetAddress3></v2:StreetAddress3>" + Environment.NewLine
                                    request = request & "<v2:City>" & mxml.GetElementsByTagName("ReturnCity")(0).InnerText & "</v2:City>" + Environment.NewLine
                                    request = request & "<v2:Province>" & mxml.GetElementsByTagName("ReturnState")(0).InnerText & "</v2:Province>" + Environment.NewLine
                                    request = request & "<v2:Country>" & mxml.GetElementsByTagName("ReturnCountry")(0).InnerText & "</v2:Country>" + Environment.NewLine
                                    request = request & "<v2:PostalCode>" & mxml.GetElementsByTagName("ReturnZipcode")(0).InnerText & "</v2:PostalCode>" + Environment.NewLine
                                    request = request & "<v2:PhoneNumber>" + Environment.NewLine
                                    strPhoneNumber = mxml.GetElementsByTagName("Phone")(0).InnerText
                                    strPhoneNumber = strPhoneNumber.Replace("-", "")
                                    request = request & "<v2:CountryCode>" & strPhoneNumber.Substring(0, 3) & "</v2:CountryCode>" & vbCrLf
                                    request = request & "<v2:AreaCode>" & strPhoneNumber.Substring(3, 3) & "</v2:AreaCode>" & vbCrLf
                                    request = request & "<v2:Phone>" & strPhoneNumber.Substring(6) & "</v2:Phone>" & vbCrLf
                                    request = request & "<v2:Extension>0000</v2:Extension>" & vbCrLf
                                    request = request & "</v2:PhoneNumber>" & vbCrLf
                                    ''<!--Optional:-->
                                    'request = request & "<v2:FaxNumber>" + Environment.NewLine
                                    'request = request & "<v2:CountryCode></v2:CountryCode>" + Environment.NewLine
                                    'request = request & "<v2:AreaCode></v2:AreaCode>" + Environment.NewLine
                                    'request = request & "<v2:Phone></v2:Phone>" + Environment.NewLine
                                    ''<!--Optional:-->
                                    'request = request & "<v2:Extension></v2:Extension>" + Environment.NewLine
                                    'request = request & " </v2:FaxNumber>"
                                    request = request & " </v2:ExpressChequeAddress>"
                                End If
                            End If
                        End If
                    Catch ex As Exception

                    End Try

                    request = request & "</v2:OptionsInformation>"
                    request = request & "</v2:PackageInformation>"
                    request = request & "<v2:PaymentInformation>" + Environment.NewLine
                    Try
                        If mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "SENDER" Then
                            request = request & "<v2:PaymentType>Sender</v2:PaymentType>" + Environment.NewLine
                        ElseIf mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "RECEIVER" Then
                            request = request & "<v2:PaymentType>Receiver</v2:PaymentType>" + Environment.NewLine
                        ElseIf mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "THIRDPARTY" Or mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "THIRD_PARTY" Then
                            request = request & "<v2:PaymentType>ThirdParty</v2:PaymentType>" + Environment.NewLine
                        End If
                    Catch ex As Exception
                        request = request & "<v2:PaymentType>Sender</v2:PaymentType>" + Environment.NewLine
                    End Try

                    request = request & "<v2:RegisteredAccountNumber>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</v2:RegisteredAccountNumber>" + Environment.NewLine
                    '<!--Optional:-->
                    request = request & "<v2:BillingAccountNumber>" & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</v2:BillingAccountNumber>" + Environment.NewLine
                    ''<!--Optional:-->
                    'request = request & "<v2:CreditCardInformation>" + Environment.NewLine
                    'request = request & "<v2:Type></v2:Type>" + Environment.NewLine
                    'request = request & "<v2:Number></v2:Number>" + Environment.NewLine
                    'request = request & "<v2:Name></v2:Name>" + Environment.NewLine
                    'request = request & "<v2:ExpiryMonth></v2:ExpiryMonth>" + Environment.NewLine
                    'request = request & "<v2:ExpiryYear></v2:ExpiryYear>" + Environment.NewLine
                    'request = request & "<v2:CVV></v2:CVV>" + Environment.NewLine
                    'request = request & "</v2:CreditCardInformation>"
                    request = request & "</v2:PaymentInformation>"
                    request = request & "<v2:PickupInformation>" + Environment.NewLine
                    Try
                        If mxml.GetElementsByTagName("PurolatorCommPickUpType")(0).InnerText = "Pre-Arranged Pickup" Then
                            request = request & "<v2:PickupType>PreScheduled</v2:PickupType>" + Environment.NewLine
                        Else
                            request = request & "<v2:PickupType>DropOff</v2:PickupType>" + Environment.NewLine
                        End If
                    Catch ex As Exception
                        request = request & "<v2:PickupType>DropOff</v2:PickupType>" + Environment.NewLine
                    End Try

                    request = request & "</v2:PickupInformation>"
                    '<!--Optional:-->
                    request = request & "<v2:NotificationInformation>" + Environment.NewLine
                    '<!--Optional:-->
                    Try
                        If mxml.GetElementsByTagName("EmailNotification")(0).InnerText.ToUpper() = "TRUE" Then
                            request = request & "<v2:ConfirmationEmailAddress>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</v2:ConfirmationEmailAddress>" + Environment.NewLine
                        Else
                            request = request & "<v2:ConfirmationEmailAddress></v2:ConfirmationEmailAddress>" + Environment.NewLine
                        End If

                    Catch ex As Exception
                        request = request & "<v2:ConfirmationEmailAddress></v2:ConfirmationEmailAddress>" + Environment.NewLine
                    End Try

                    '<!--Optional:-->
                    Try
                        If mxml.GetElementsByTagName("ASNMail1")(0).InnerText <> "" Then
                            request = request & "<v2:AdvancedShippingNotificationEmailAddress1>" & mxml.GetElementsByTagName("ASNMail1")(0).InnerText & "</v2:AdvancedShippingNotificationEmailAddress1>" + Environment.NewLine
                        Else
                            request = request & "<v2:AdvancedShippingNotificationEmailAddress1></v2:AdvancedShippingNotificationEmailAddress1>" + Environment.NewLine
                        End If

                    Catch ex As Exception
                        request = request & "<v2:AdvancedShippingNotificationEmailAddress1></v2:AdvancedShippingNotificationEmailAddress1>" + Environment.NewLine
                    End Try
                    '<!--Optional:-->
                    Try
                        If mxml.GetElementsByTagName("ASNMail2")(0).InnerText <> "" Then
                            request = request & "<v2:AdvancedShippingNotificationEmailAddress2>" & mxml.GetElementsByTagName("ASNMail2")(0).InnerText & "</v2:AdvancedShippingNotificationEmailAddress2>" + Environment.NewLine
                        Else
                            request = request & "<v2:AdvancedShippingNotificationEmailAddress2></v2:AdvancedShippingNotificationEmailAddress2>" + Environment.NewLine
                        End If

                    Catch ex As Exception
                        request = request & "<v2:AdvancedShippingNotificationEmailAddress2></v2:AdvancedShippingNotificationEmailAddress2>" + Environment.NewLine
                    End Try
                    '<!--Optional:-->
                    Try
                        If mxml.GetElementsByTagName("PurolatorCommASNMessage")(0).InnerText <> "" Then
                            request = request & "<v2:AdvancedShippingNotificationMessage>" & mxml.GetElementsByTagName("PurolatorCommASNMessage")(0).InnerText & "</v2:AdvancedShippingNotificationMessage>" + Environment.NewLine
                        Else
                            request = request & "<v2:AdvancedShippingNotificationMessage></v2:AdvancedShippingNotificationMessage>" + Environment.NewLine
                        End If

                    Catch ex As Exception
                        request = request & "<v2:AdvancedShippingNotificationMessage></v2:AdvancedShippingNotificationMessage>" + Environment.NewLine
                    End Try
                    request = request & "</v2:NotificationInformation>"
                    '<!--Optional:-->
                    request = request & "<v2:TrackingReferenceInformation>" + Environment.NewLine
                    '<!--Optional:-->
                    request = request & "<v2:Reference1>" & getValue(mxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText) & "</v2:Reference1>" + Environment.NewLine
                    '<!--Optional:-->
                    request = request & "<v2:Reference2>" & getValue(mxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText) & "</v2:Reference2>" + Environment.NewLine
                    '<!--Optional:-->
                    request = request & "<v2:Reference3>" & getValue(mxml.GetElementsByTagName("PONUMBER")(0).InnerText) & "</v2:Reference3>" + Environment.NewLine
                    '<!--Optional:-->
                    request = request & "<v2:Reference4></v2:Reference4>" + Environment.NewLine
                    request = request & "</v2:TrackingReferenceInformation>"
                    '<!--Optional:-->
                    request = request & "<v2:OtherInformation>" + Environment.NewLine
                    '<!--Optional:-->
                    request = request & "<v2:CostCentre></v2:CostCentre>" + Environment.NewLine
                    '<!--Optional:-->
                    request = request & "<v2:SpecialInstructions></v2:SpecialInstructions>" + Environment.NewLine
                    request = request & "</v2:OtherInformation>"
                    request = request & "</v2:ReturnShipment>"
                    request = request & "</v2:ReturnShipmentInformation>"

                End If
            Catch ex As Exception

            End Try
            request = request & "<v2:PaymentInformation>" + Environment.NewLine
            Try
                If mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "SENDER" Then
                    request = request & "<v2:PaymentType>Sender</v2:PaymentType>" + Environment.NewLine
                ElseIf mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "RECEIVER" Then
                    request = request & "<v2:PaymentType>Receiver</v2:PaymentType>" + Environment.NewLine
                ElseIf mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "THIRDPARTY" Or mxml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "THIRD_PARTY" Then
                    request = request & "<v2:PaymentType>ThirdParty</v2:PaymentType>" + Environment.NewLine
                End If
            Catch ex As Exception
                request = request & "<v2:PaymentType>Sender</v2:PaymentType>" + Environment.NewLine
            End Try

            request = request & "<v2:RegisteredAccountNumber>" & mxml.GetElementsByTagName("AccountNumber")(0).InnerText & "</v2:RegisteredAccountNumber>" + Environment.NewLine
            '<!--Optional:-->
            request = request & "<v2:BillingAccountNumber>" & mxml.GetElementsByTagName("PayerAccountNumber")(0).InnerText & "</v2:BillingAccountNumber>" + Environment.NewLine

            request = request & "</v2:PaymentInformation>"
            request = request & "<v2:PickupInformation>" + Environment.NewLine
            Try
                If mxml.GetElementsByTagName("PurolatorCommPickUpType")(0).InnerText = "Pre-Arranged Pickup" Then
                    request = request & "<v2:PickupType>PreScheduled</v2:PickupType>" + Environment.NewLine
                Else
                    request = request & "<v2:PickupType>DropOff</v2:PickupType>" + Environment.NewLine
                End If
            Catch ex As Exception
                request = request & "<v2:PickupType>DropOff</v2:PickupType>" + Environment.NewLine
            End Try
            request = request & "</v2:PickupInformation>"
            '<!--Optional:-->
            request = request & "<v2:NotificationInformation>" + Environment.NewLine
            '<!--Optional:-->
            Try
                If mxml.GetElementsByTagName("EmailNotification")(0).InnerText.ToUpper = "TRUE" Then 'ASNConfirmationMail
                    request = request & "<v2:ConfirmationEmailAddress>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</v2:ConfirmationEmailAddress>" + Environment.NewLine
                Else
                    request = request & "<v2:ConfirmationEmailAddress></v2:ConfirmationEmailAddress>" + Environment.NewLine
                End If

            Catch ex As Exception
                request = request & "<v2:ConfirmationEmailAddress></v2:ConfirmationEmailAddress>" + Environment.NewLine
            End Try

            '<!--Optional:-->
            Try
                If mxml.GetElementsByTagName("ASNMail1")(0).InnerText <> "" Then
                    request = request & "<v2:AdvancedShippingNotificationEmailAddress1>" & mxml.GetElementsByTagName("ASNMail1")(0).InnerText & "</v2:AdvancedShippingNotificationEmailAddress1>" + Environment.NewLine
                Else
                    request = request & "<v2:AdvancedShippingNotificationEmailAddress1></v2:AdvancedShippingNotificationEmailAddress1>" + Environment.NewLine
                End If

            Catch ex As Exception
                request = request & "<v2:AdvancedShippingNotificationEmailAddress1></v2:AdvancedShippingNotificationEmailAddress1>" + Environment.NewLine
            End Try
            '<!--Optional:-->
            Try
                If mxml.GetElementsByTagName("ASNMail2")(0).InnerText <> "" Then
                    request = request & "<v2:AdvancedShippingNotificationEmailAddress2>" & mxml.GetElementsByTagName("ASNMail2")(0).InnerText & "</v2:AdvancedShippingNotificationEmailAddress2>" + Environment.NewLine
                Else
                    request = request & "<v2:AdvancedShippingNotificationEmailAddress2></v2:AdvancedShippingNotificationEmailAddress2>" + Environment.NewLine
                End If

            Catch ex As Exception
                request = request & "<v2:AdvancedShippingNotificationEmailAddress2></v2:AdvancedShippingNotificationEmailAddress2>" + Environment.NewLine
            End Try
            '<!--Optional:-->
            Try
                If mxml.GetElementsByTagName("PurolatorCommASNMessage")(0).InnerText <> "" Then
                    request = request & "<v2:AdvancedShippingNotificationMessage>" & mxml.GetElementsByTagName("PurolatorCommASNMessage")(0).InnerText & "</v2:AdvancedShippingNotificationMessage>" + Environment.NewLine
                Else
                    request = request & "<v2:AdvancedShippingNotificationMessage></v2:AdvancedShippingNotificationMessage>" + Environment.NewLine
                End If

            Catch ex As Exception
                request = request & "<v2:AdvancedShippingNotificationMessage></v2:AdvancedShippingNotificationMessage>" + Environment.NewLine
            End Try
            request = request & "</v2:NotificationInformation>"
            '<!--Optional:-->
            request = request & "<v2:TrackingReferenceInformation>" + Environment.NewLine
            '<!--Optional:-->
            request = request & "<v2:Reference1>" & getValue(mxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText) & "</v2:Reference1>" + Environment.NewLine
            '<!--Optional:-->
            request = request & "<v2:Reference2>" & getValue(mxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText) & "</v2:Reference2>" + Environment.NewLine
            '<!--Optional:-->
            request = request & "<v2:Reference3>" & getValue(mxml.GetElementsByTagName("PONUMBER")(0).InnerText) & "</v2:Reference3>" + Environment.NewLine
            '<!--Optional:-->
            request = request & "<v2:Reference4></v2:Reference4>" + Environment.NewLine
            request = request & "</v2:TrackingReferenceInformation>"
            '<!--Optional:-->
            request = request & "<v2:OtherInformation>" + Environment.NewLine
            '<!--Optional:-->
            request = request & "<v2:CostCentre></v2:CostCentre>" + Environment.NewLine
            '<!--Optional:-->
            request = request & "<v2:SpecialInstructions></v2:SpecialInstructions>" + Environment.NewLine
            request = request & "</v2:OtherInformation>"
            request = request & "</v2:Shipment>"
            request = request & "<v2:PrinterType>Thermal</v2:PrinterType>"
            request = request & "</v2:CreateShipmentRequest>"
            request = request & "</soapenv:Body>"
            request = request & "</soapenv:Envelope>"

            response = processRequest(request, tar)

            Return response
        Catch ex As Exception
        End Try
    End Function
    'Public Function getValue(ByVal s As String)
    '    Try
    '        s = s.Replace("&", "")
    '        s = s.Replace(">", "")
    '        s = s.Replace("<", "")
    '        Return s
    '    Catch ex As Exception
    '    End Try
    '    Return s
    'End Function
    Public Function getValue(ByVal strvalue As String) As String
        Dim sshipto As String = ""
        sshipto = strvalue
        sshipto = sshipto.Replace("&", "&amp;")
        sshipto = sshipto.Replace("<", "&lt;")
        sshipto = sshipto.Replace(">", "&gt;")
        sshipto = sshipto.Replace("""", "&quot;")
        sshipto = sshipto.Replace("'", "&apos;")
        '  sshipto = sshipto.Replace(".", "")
        Return sshipto
    End Function
    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Dim strConfig As String = ""
        Dim strErrorResp As String = ""
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing

        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim SOAPActionURL As String = ""
        Dim TotalFreight As String = ""
        Try
            TotalFreight = processFreightRequest(sxml, tar)
        Catch ex As Exception

        End Try

        Dim ContentType As String = "application/x-www-form-urlencoded"

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument
        Try
            printername = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            strConfig = MyXml.GetElementsByTagName("PWC")(0).OuterXml
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception

            End Try
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")
        Catch ex As Exception

        End Try


        Try
            Dim myRequest As HttpWebRequest

            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try

            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)


            Try
                If proxyaddress <> "" Then
                    Dim pno As Integer = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    GlobalProxySelection.Select = pry
                    myRequest.Proxy = pry
                    Try
                        If networkid <> "" Then
                            myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception
            End Try 'Creat
            Try

                If networkid <> "" Then
                    myRequest.Credentials = New NetworkCredential(networkid, networkpassword)
                End If
                If SOAPActionURL <> "" Then
                    myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                End If
                If ContentType <> "" Then
                    myRequest.ContentType = ContentType
                End If

            Catch ex As Exception
            End Try
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            Try
                myRequest.ContentType = ContentType
            Catch ex As Exception
                myRequest.ContentType = "application/x-www-form-urlencoded"
            End Try

            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Dim myres As String = ""

            Try
                Dim myResponse As HttpWebResponse = Nothing

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)

                    Try
                        Dim ErrResponseXML As New XmlDocument
                        ErrResponseXML.LoadXml(MyXMLDocument.GetElementsByTagName("Error")(0).OuterXml)
                        Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>Purolator</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & ErrResponseXML.GetElementsByTagName("Description")(0).InnerText
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    Catch ex As Exception
                    End Try
                    Dim ResponseXML As New XmlDocument
                    Dim Purolator_NodeList As System.Xml.XmlNodeList
                    Try
                        If strErrorResp = "" Then
                            Dim resPin As String = MyXMLDocument.GetElementsByTagName("PiecePINs")(0).OuterXml
                            resPin = resPin.Replace("<PiecePINs xmlns=""http://purolator.com/pws/datatypes/v2"">", "<PiecePINs>")
                            ResponseXML.LoadXml(resPin)

                            Purolator_NodeList = ResponseXML.SelectNodes("PiecePINs/PIN")
                            If Purolator_NodeList.Count > 0 Then
                                packagePins = New [String](Purolator_NodeList.Count - 1) {}
                                For i As Integer = 0 To Purolator_NodeList.Count - 1
                                    packagePins(i) = ResponseXML.GetElementsByTagName("PIN")(i).InnerText
                                Next
                                Try

                                    If tar.ToUpper.Contains("ZPL") Then
                                        getPurolatorLabel_ZPL(strConfig)
                                    Else
                                        getPurolatorLabel(strConfig)
                                    End If


                                Catch ex As Exception

                                End Try
                                Try
                                    Dim strpdfname As String = ""
                                    myres = myres & "<Response>" & vbCrLf
                                    myres = myres & "<SIN>"
                                    myres = myres & ResponseXML.GetElementsByTagName("PIN")(0).InnerText
                                    myres = myres & "</SIN>" & vbCrLf
                                    myres = myres & "<TotalFreight>" + TotalFreight + "</TotalFreight>" & vbCrLf
                                    myres = myres & "<TotalDiscountedFreight>" + TotalFreight + "</TotalDiscountedFreight>" & vbCrLf
                                    For i As Integer = 0 To Purolator_NodeList.Count - 1
                                        myres = myres & "<Package>" & vbCrLf
                                        myres = myres & "<TrackingNumber>" & ResponseXML.GetElementsByTagName("PIN")(i).InnerText & "</TrackingNumber>" & vbCrLf
                                        myres = myres & "<Freight>" & TotalFreight & "</Freight>" & vbCrLf
                                        myres = myres & "<DiscountedFreight>" & TotalFreight & "</DiscountedFreight>" & vbCrLf
                                        myres = myres & "<DeliveryDate></DeliveryDate> " & vbCrLf
                                        myres = myres & "<LabelUrl></LabelUrl> " & vbCrLf
                                        myres = myres & "</Package>" & vbCrLf
                                    Next
                                    myres = myres & "</Response>" & vbCrLf

                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(myres)
                                    End Using
                                    Return ""
                                Catch ex As Exception
                                    Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                                    ErrorResponse = ErrorResponse & "<Error>"
                                    ErrorResponse = ErrorResponse & "<Carrier>Purolator</Carrier>"
                                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                    ErrorResponse = ErrorResponse & ex.Message.ToString()
                                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                    ErrorResponse = ErrorResponse & "</Error>"
                                    ErrorResponse = ErrorResponse & "</ShipResult>"
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(ErrorResponse)
                                    End Using
                                End Try
                            End If
                        Else
                            Return Result
                        End If
                    Catch ex As Exception
                        Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>Purolator</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & ex.Message.ToString()
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                    End Try
                    Return myres

                End If

            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>Purolator</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & dkerror.ToString()
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return dkerror
                End Using
            Catch ex As Exception
                Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>Purolator</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
            End Try

        Catch ex As Exception
            Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>Purolator</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
        End Try




        Return ""
    End Function
    Public Function processFreightRequest(ByVal sxml As String, ByVal tar As String) As String
        Dim strConfig As String = ""
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing

        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim SOAPActionURL As String = ""
        Dim ContentType As String = "application/x-www-form-urlencoded"

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument
        Try
            printername = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            strConfig = MyXml.GetElementsByTagName("PWC")(0).OuterXml
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("FreightURL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("FreightSOAPActionURL")(0).InnerText
            Catch ex As Exception

            End Try
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")
            sxml = sxml.Replace("v2:CreateShipmentRequest", "v2:GetFullEstimateRequest")
            sxml = sxml.Replace("<v2:PrinterType>Thermal</v2:PrinterType>", "<v2:ShowAlternativeServicesIndicator xmlns=""http://purolator.com/pws/datatypes/v2"">false</v2:ShowAlternativeServicesIndicator>")
            'sxml = sxml.Replace("<v2:Version>1.7</v2:Version>", "<v2:Version>1.4</v2:Version>")
        Catch ex As Exception

        End Try


        Try
            Dim myRequest As HttpWebRequest

            Try

                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try

            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)


            Try
                If proxyaddress <> "" Then
                    Dim pno As Integer = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    GlobalProxySelection.Select = pry
                    myRequest.Proxy = pry
                    Try
                        If networkid <> "" Then
                            myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception
            End Try 'Creat
            Try

                If networkid <> "" Then
                    myRequest.Credentials = New NetworkCredential(networkid, networkpassword)
                End If
                If SOAPActionURL <> "" Then
                    myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                End If
                If ContentType <> "" Then
                    myRequest.ContentType = ContentType
                End If

            Catch ex As Exception
            End Try
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            Try
                myRequest.ContentType = ContentType
            Catch ex As Exception
                myRequest.ContentType = "application/x-www-form-urlencoded"
            End Try

            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Dim myres As String = ""

            Try
                Dim myResponse As HttpWebResponse = Nothing

                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)

                    Dim Freifht As String = MyXMLDocument.GetElementsByTagName("TotalPrice")(0).InnerText
                    Return Freifht

                End If

            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim objXML As New XmlDocument
                objXML.Load(objHTTPRes.GetResponseStream())


                Return objXML.OuterXml


            Catch ex As Exception
            End Try

        Catch ex As Exception
            Return ex.Message.ToString
        End Try




        Return ""
    End Function

    Public Function getPurolatorLabel_ZPL(ByVal ConXml As String) As String
        Dim strConfig As String = ""
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim SOAPActionURL As String = ""
        Dim configXML As New XmlDocument
        Dim ContentType As String = "application/x-www-form-urlencoded"
        configXML.LoadXml(ConXml)

        Dim request As String = ""
        request = request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:v1=""http://purolator.com/pws/datatypes/v1"">" & vbCrLf
        request = request & "<soapenv:Header>" & vbCrLf
        request = request & "<v1:RequestContext>" & vbCrLf
        request = request & "<v1:Version>1.3</v1:Version>" & vbCrLf
        request = request & "<v1:Language>en</v1:Language>" & vbCrLf
        request = request & "<v1:GroupID>1111</v1:GroupID>" & vbCrLf
        request = request & "<v1:RequestReference>111111</v1:RequestReference>" & vbCrLf
        request = request & "<v1:UserToken>" + configXML.GetElementsByTagName("UserToken")(0).InnerText + "</v1:UserToken>" & vbCrLf
        request = request & "</v1:RequestContext>" & vbCrLf
        request = request & "</soapenv:Header>" & vbCrLf
        request = request & "<soapenv:Body>" & vbCrLf
        request = request & "<v1:GetDocumentsRequest>" & vbCrLf
        request = request & "<v1:OutputType>ZPL</v1:OutputType>"

        request = request & "<v1:Synchronous>true</v1:Synchronous>"
        request = request & "<v1:DocumentCriterium>" & vbCrLf
        For i As Integer = 0 To packagePins.Length - 1
            request = request & "<v1:DocumentCriteria>" & vbCrLf
            request = request & "<v1:PIN>" & vbCrLf
            request = request & "<v1:Value>" & packagePins(i).ToString() & "</v1:Value>" & vbCrLf
            request = request & "</v1:PIN>" & vbCrLf

            request = request & "<v1:DocumentTypes>" & vbCrLf
            request = request & "<v1:DocumentType>DomesticBillOfLadingThermal</v1:DocumentType>" & vbCrLf
            request = request & "</v1:DocumentTypes>" & vbCrLf
            request = request & "</v1:DocumentCriteria>" & vbCrLf
        Next

        request = request & "</v1:DocumentCriterium>" & vbCrLf
        request = request & "</v1:GetDocumentsRequest>" & vbCrLf
        request = request & "</soapenv:Body>" & vbCrLf
        request = request & "</soapenv:Envelope>" & vbCrLf


        Try

            ConXml = ""
            urlstring = configXML.GetElementsByTagName("LabelURL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("LabelSOAPActionURL")(0).InnerText
            Catch ex As Exception

            End Try
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText

        Catch ex As Exception

        End Try
        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)



            Try

                If networkid <> "" Then
                    myRequest.Credentials = New NetworkCredential(networkid, networkpassword)
                End If
                If SOAPActionURL <> "" Then
                    myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                End If
                If ContentType <> "" Then
                    myRequest.ContentType = ContentType
                End If

            Catch ex As Exception
            End Try
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            Try
                myRequest.ContentType = ContentType
            Catch ex As Exception
                myRequest.ContentType = "application/x-www-form-urlencoded"
            End Try

            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(request)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try

                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)

                    Dim str As String = MyXMLDocument.GetElementsByTagName("Data")(0).InnerText
                    Dim base64byte() As Byte = Convert.FromBase64String(str)
                    Dim TRN As String = MyXMLDocument.GetElementsByTagName("Value")(0).InnerText
                    printstr = labelpath & TRN & ".txt"

                    Try
                        objList.Add(htmlpath & TRN & ".txt")
                    Catch ex As Exception

                    End Try
                    Dim obj As FileStream = File.Create(printstr)
                    obj.Write(base64byte, 0, base64byte.Length)
                    obj.Close()
                    Dim labelzpl As String = ""
                    Try
                        Using sr As New StreamReader(printstr, True)
                            labelzpl = sr.ReadToEnd
                        End Using
                    Catch ex As Exception

                    End Try

                    Try
                        RawPrinterHelper.printgltl(globalprinter, labelzpl)
                    Catch ex As Exception

                    End Try
                    Return ""
                End If
            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim objXML As New XmlDocument
                objXML.Load(objHTTPRes.GetResponseStream())

                Return objXML.OuterXml


            Catch ex As Exception
            End Try

        Catch ex As Exception
        End Try
    End Function

    Public Function getPurolatorLabel(ByVal ConXml As String) As String
        Dim strConfig As String = ""
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim packagexml() As String = Nothing
        Dim sourcexml As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim SOAPActionURL As String = ""
        Dim configXML As New XmlDocument
        Dim ContentType As String = "application/x-www-form-urlencoded"
        configXML.LoadXml(ConXml)

        Dim request As String = ""
        request = request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:v1=""http://purolator.com/pws/datatypes/v1"">" & vbCrLf
        request = request & "<soapenv:Header>" & vbCrLf
        request = request & "<v1:RequestContext>" & vbCrLf
        request = request & "<v1:Version>1.3</v1:Version>" & vbCrLf
        request = request & "<v1:Language>en</v1:Language>" & vbCrLf
        request = request & "<v1:GroupID>1111</v1:GroupID>" & vbCrLf
        request = request & "<v1:RequestReference>111111</v1:RequestReference>" & vbCrLf
        request = request & "<v1:UserToken>" + configXML.GetElementsByTagName("UserToken")(0).InnerText + "</v1:UserToken>" & vbCrLf
        request = request & "</v1:RequestContext>" & vbCrLf
        request = request & "</soapenv:Header>" & vbCrLf
        request = request & "<soapenv:Body>" & vbCrLf
        request = request & "<v1:GetDocumentsRequest>" & vbCrLf
        'request = request & "<v1:OutputType>ZPL</v1:OutputType>"

        'request = request & "<v1:Synchronous>true</v1:Synchronous>"
        request = request & "<v1:DocumentCriterium>" & vbCrLf
        ' For i As Integer = 0 To packagePins.Length - 1
        request = request & "<v1:DocumentCriteria>" & vbCrLf
        request = request & "<v1:PIN>" & vbCrLf
        request = request & "<v1:Value>" & packagePins(0).ToString() & "</v1:Value>" & vbCrLf
        request = request & "</v1:PIN>" & vbCrLf

        request = request & "<v1:DocumentTypes>" & vbCrLf
        request = request & "<v1:DocumentType>DomesticBillOfLadingThermal</v1:DocumentType>" & vbCrLf
        request = request & "</v1:DocumentTypes>" & vbCrLf
        request = request & "</v1:DocumentCriteria>" & vbCrLf
        ' Next

        request = request & "</v1:DocumentCriterium>" & vbCrLf
        request = request & "</v1:GetDocumentsRequest>" & vbCrLf
        request = request & "</soapenv:Body>" & vbCrLf
        request = request & "</soapenv:Envelope>" & vbCrLf


        Try

            ConXml = ""
            urlstring = configXML.GetElementsByTagName("LabelURL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("LabelSOAPActionURL")(0).InnerText
            Catch ex As Exception

            End Try
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText

        Catch ex As Exception

        End Try
        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)


            Try
                If proxyaddress <> "" Then
                    Dim pno As Integer = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    GlobalProxySelection.Select = pry
                    myRequest.Proxy = pry
                    Try
                        If networkid <> "" Then
                            myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception
            End Try 'Creat
            Try

                If networkid <> "" Then
                    myRequest.Credentials = New NetworkCredential(networkid, networkpassword)
                End If
                If SOAPActionURL <> "" Then
                    myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                End If
                If ContentType <> "" Then
                    myRequest.ContentType = ContentType
                End If

            Catch ex As Exception
            End Try
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            Try
                myRequest.ContentType = ContentType
            Catch ex As Exception
                myRequest.ContentType = "application/x-www-form-urlencoded"
            End Try

            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.Default.GetBytes(request)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()


            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try

                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try

                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()

                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument
                    MyXMLDocument.LoadXml(Result)
                    Dim ResponseXML As New XmlDocument
                    Dim Purolator_NodeList As System.Xml.XmlNodeList
                    Try
                        ResponseXML.LoadXml(MyXMLDocument.GetElementsByTagName("Documents")(0).OuterXml)
                        Data = New [String](packagePins.Length - 1) {}
                        Dim strExportFile As String = ""
                        For i As Integer = 0 To packagePins.Length - 1
                            Try
                                strExportFile = labelpath & packagePins(i).ToString() & ".pdf"
                                Dim Data() As Byte = GetURLDataBin(ResponseXML.GetElementsByTagName("URL")(i).InnerText)
                                Try
                                    If Data.Length = 0 Then
                                        Threading.Thread.Sleep(6000)
                                        Data = GetURLDataBin(ResponseXML.GetElementsByTagName("URL")(i).InnerText)
                                    End If
                                Catch ex As Exception

                                End Try
                                Dim fstream As Stream = New FileStream(strExportFile, FileMode.Create)
                                Dim bw As New BinaryWriter(fstream)
                                bw.Write(Data)
                                bw.Close()
                                fstream.Close()
                                Try
                                    RunExecutable(strPdfEXE, "/t """ & strExportFile & """ """ & globalprinter & """")
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception
                            End Try
                        Next

                    Catch ex As Exception

                    End Try
                    Return ""


                End If



            Catch e As WebException

                Dim objHTTPRes As HttpWebResponse = e.Response


                Dim objXML As New XmlDocument
                objXML.Load(objHTTPRes.GetResponseStream())

                Return objXML.OuterXml


            Catch ex As Exception
            End Try

        Catch ex As Exception
        End Try
    End Function
    Public Function GetURLDataBin(ByVal URL As String,
    Optional ByRef UserName As String = "",
    Optional ByRef Password As String = "") As Byte()
        Dim Req As HttpWebRequest
        Dim SourceStream As System.IO.Stream
        Dim Response As HttpWebResponse
        Dim TempStream As New MemoryStream
        Try
            'Ignore bad https certificates - expired, untrusted, bad name, etc.   
            'ServicePointManager.CertificatePolicy = New MyAcceptCertificatePolicy

            'create a web request to the URL   
            Req = HttpWebRequest.Create(URL)


            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Request Header create with URL: " & URL)
                objWriter.Close()
            Catch ex As Exception

            End Try
            'Grrrrr.... HttpWebRequest does not know rfc   
            'you cannot use http://username:password@server:port/uri   
            'Set username and password if required   


            'get a response from web site   
            Response = Req.GetResponse()
            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Label Response")
                objWriter.Close()
            Catch ex1 As Exception

            End Try
            'Source stream with requested document   
            SourceStream = Response.GetResponseStream()

            'SourceStream has no ReadAll, so we must read data block-by-block   
            'Temporary Buffer and block size   
            Dim Buffer(4096) As Byte, BlockSize As Integer

            'Memory stream to store data   

            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0

            'return the document binary data   
            Return TempStream.ToArray()
        Catch ex As Exception
            ''' MsgBox(ex.Message)
            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Get Label Exception : :" & ex.Message)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Get Label Exception : :" & ex.InnerException.Message)
                objWriter.Close()
            Catch ex1 As Exception

            End Try
            ' MsgBox(ex.Message)
            'errdw("GetURLDataBin", ex.Message, URL)
        Finally
            'grrr... Using is great, but the command is not in VB.Net   
            'SourceStream.Close()
            'Response.Close()
        End Try
        Return TempStream.ToArray()
    End Function

    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            process.Start()
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("**************Printing started")
                objWriter.Close()
            Catch ex1 As Exception
            End Try
            Dim wtime As Integer = 3000
            Try
                Using sr As New StreamReader(lookupfolder & "shipping\ecs\PDFwaittime.txt")
                    wtime = sr.ReadLine
                End Using
            Catch ex As Exception

            End Try
            System.Threading.Thread.Sleep(wtime)
            Try
                process.Kill()
            Catch ex As Exception

            End Try

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

End Class