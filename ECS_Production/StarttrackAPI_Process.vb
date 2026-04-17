Imports Microsoft.VisualBasic
Imports System.Net
Imports System.IO
Imports System.Xml
Imports System.Drawing.Imaging
Imports System.Drawing
Imports GenCode128
Imports Newtonsoft.Json
Imports System.Text
Imports System.Diagnostics

Public Class StarttrackAPI_Process
    Public PDFToImg As String
    Dim strResponse As String = ""
    Dim Tariffname As String = ""
    Dim ContentType As String = "application/json"
    Dim strAccountNo As String = ""
    Dim Service As String = "Parcel Post"
    Dim strRespPdfLabel As String = ""
    Dim printerid As String = ""
    Dim username As String = ""
    Dim Password As String = ""
    Dim ManifestOrderID As String = ""
    Dim PdfManifestLabel As String = ""
    Dim ShipmentId() As String = Nothing
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Dim myRequest As HttpWebRequest = Nothing

    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim Result As String = "", StrReq As String = ""
    Dim ErrorResponse As String = "", errormsg As String = ""
    Dim htmlbolurl As String = Nothing
    Public labelurl() As String = Nothing
    Dim xTrackingNo As String = ""
    Public labelurldata As String = ""
    Dim Xlabelurl As String = ""
    Dim ResultMs As String = ""
    Dim BOLURL As String = ""
    Dim ECSLOG As String = "NO"
    Dim TrackingPDFNumber As String = ""
    Dim tempTar As String = ""
    Dim LabelErrorFlag As String = ""
    Public Sub New()

    End Sub

    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim jsonRequest As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim Respxml As String = ""
        Dim RequestUserID As String = ""
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim processURLOnly As String = ""
        Dim Tarriffname As String = ""
        Dim totalFrieght As String = "0.00"
        Dim ShipmentId As String = ""
        Dim Consolidate As String = ""
        Dim Myxml As New XmlDocument
        Myxml.LoadXml(sxml)
        tempTar = tar

        Dim URL As String = ""
        Try
            URL = Myxml.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            If tar.ToUpper.Contains("PROD") Then
                Tariffname = "PRODUCTION"
            Else
                Tariffname = ""

            End If
        Catch ex As Exception

        End Try

        If URL = "" Then
            URL = "https://digitalapi.auspost.com.au/test/shipping/v1/" ''"https://digitalapi.auspost.com.au/testbed/shipping/v1/"
        End If

        Dim strLTLTrackno As String = ""

        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)

        Try
            strAccountNo = Myxml.GetElementsByTagName("AccountNumber")(0).InnerText
        Catch ex As Exception
        End Try

        networkid = Myxml.GetElementsByTagName("UserID")(0).InnerText
        networkpassword = Myxml.GetElementsByTagName("Password")(0).InnerText

        Try
            SOAPActionURL = Myxml.GetElementsByTagName("SOAPActionURL")(0).InnerText
        Catch ex As Exception
        End Try

        Dim intCount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText.ToString())
        Dim ipackagecount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
        Dim trackingno As [String]() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Dim freight As [String]() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}


        Try
            ReDim Preserve labelurl(trackingno.Length - 1)
        Catch ex As Exception

        End Try
        If Myxml.GetElementsByTagName("ServiceCode")(0).InnerText.ToUpper = "FPP" Then
            Dim FppResponse As String = ""
            FppResponse = StrackTackFPP(sxml, tar)
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(FppResponse)
            End Using
            Return ""
            'Return FppResponse
        End If
        Try
            Consolidate = Myxml.GetElementsByTagName("Consolidate")(0).InnerText.ToUpper
        Catch ex As Exception
        End Try
        If Consolidate.ToUpper = "TRUE" Then
            Consolidate = "true"
        Else
            Consolidate = "false"
        End If
        Dim Requestxml As String = ""
        Try
            Requestxml = Requestxml & "<shipments  xmlns:json='http://james.newtonking.com/projects/json'>" & Environment.NewLine

            '<--------------- references----------------->
            '"shipment_reference""XYZ-001-01",
            '"customer_reference_1""Order 001",
            '"customer_reference_2":"SKU-1, SKU-2, SKU-3",
            'If Myxml.GetElementsByTagName("CUSTOMERREFERENCE").Count > 0 Then
            '    Requestxml = Requestxml & "<shipment_reference>" & Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & "</shipment_reference>" & vbCrLf
            'End If
            'If Myxml.GetElementsByTagName("INVOICENUMBER").Count > 0 Then
            '    Requestxml = Requestxml & "<customer_reference_1>" & Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText & "</customer_reference_1>" & vbCrLf
            'End If
            'If Myxml.GetElementsByTagName("PONUMBER").Count > 0 Then
            '    Requestxml = Requestxml & "<customer_reference_2>" & Myxml.GetElementsByTagName("PONUMBER")(0).InnerText & "</customer_reference_2>" & vbCrLf
            'End If

            If Myxml.GetElementsByTagName("CUSTOMERREFERENCE").Count > 0 Then
                'Requestxml = Requestxml & "<sender_references json:Array='true'>" ' & vbCrLf

                ' Requestxml = Requestxml & If(String.IsNullOrEmpty(Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText), If(String.IsNullOrEmpty(Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText), "", Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText), Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & If(String.IsNullOrEmpty(Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText), "", "," & Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText))
                If Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText <> "" Then
                    Requestxml = Requestxml & "<sender_references>"
                    Requestxml = Requestxml & Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText
                    Requestxml = Requestxml & "</sender_references>" & vbCrLf
                End If
                If Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText <> "" Then
                    Requestxml = Requestxml & "<sender_references>"
                    Requestxml = Requestxml & Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText
                    Requestxml = Requestxml & "</sender_references>" & vbCrLf
                End If
            End If



            '<--------------->
            Try
                If Myxml.GetElementsByTagName("EMAIL_TRACKING_ENABLED").Count > 0 Then
                    If Myxml.GetElementsByTagName("EMAIL_TRACKING_ENABLED")(0).InnerText.ToUpper = "TRUE" Then
                        Requestxml = Requestxml & "<email_tracking_enabled>true</email_tracking_enabled>" & vbCrLf
                    Else
                        Requestxml = Requestxml & "<email_tracking_enabled>false</email_tracking_enabled>" & vbCrLf
                    End If
                Else
                    Requestxml = Requestxml & "<email_tracking_enabled>false</email_tracking_enabled>" & vbCrLf
                End If
            Catch ex As Exception
                Requestxml = Requestxml & "<email_tracking_enabled>false</email_tracking_enabled>" & vbCrLf
            End Try
            Requestxml = Requestxml & "<consolidate>" & Consolidate & "</consolidate>" & vbCrLf

            Try
                If Myxml.GetElementsByTagName("RETURNSHIPMENT").Count > 0 Then
                    If Myxml.GetElementsByTagName("RETURNSHIPMENT")(0).InnerText.ToUpper = "TRUE" Then
                        Requestxml = Requestxml & "<movement_type>RETURN</movement_type>" & vbCrLf
                    End If
                End If
            Catch ex As Exception
            End Try


            Requestxml = Requestxml & "<from>" & vbCrLf
            Requestxml = Requestxml & "<name>" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</name>" & vbCrLf
            Requestxml = Requestxml & "<lines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</lines>" & vbCrLf
            Requestxml = Requestxml & "<suburb>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</suburb>" & vbCrLf
            Requestxml = Requestxml & "<state>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</state>" & vbCrLf
            Requestxml = Requestxml & "<postcode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</postcode>" & vbCrLf
            Requestxml = Requestxml & "<phone>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText.Trim() & "</phone>" & vbCrLf
            Requestxml = Requestxml & "<email>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</email>" & vbCrLf
            Requestxml = Requestxml & "</from>" & vbCrLf

            Requestxml = Requestxml & "<to>" & vbCrLf
            Requestxml = Requestxml & "<name>" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</name>" & vbCrLf
            Requestxml = Requestxml & "<business_name></business_name>" & vbCrLf
            Requestxml = Requestxml & "<lines>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</lines>" & vbCrLf
            Requestxml = Requestxml & "<suburb>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</suburb>" & vbCrLf
            Requestxml = Requestxml & "<state>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</state>" & vbCrLf
            Requestxml = Requestxml & "<postcode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</postcode>" & vbCrLf
            Requestxml = Requestxml & "<phone>" & shipTo.GetElementsByTagName("Phone")(0).InnerText.Trim() & "</phone>" & vbCrLf
            Requestxml = Requestxml & "<email>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</email>" & vbCrLf
            Requestxml = Requestxml & "<country>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</country>" & vbCrLf
            Try
                Requestxml = Requestxml & "<delivery_instructions>" + Myxml.GetElementsByTagName("SpecialInstructions")(0).InnerText + "</delivery_instructions>" & vbCrLf
            Catch ex As Exception
                Requestxml = Requestxml & "<delivery_instructions></delivery_instructions>" & vbCrLf
            End Try
            Requestxml = Requestxml & "</to>" & vbCrLf

            For i As Integer = 0 To ipackagecount - 1
                Dim pxml As New XmlDocument
                pxml.LoadXml(Myxml.GetElementsByTagName("Packagedetails")(i).OuterXml)
                Requestxml = Requestxml & "<items json:Array='true'>" & vbCrLf
                Try
                    If pxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText IsNot Nothing And pxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText IsNot String.Empty Then
                        Requestxml = Requestxml & "<item_reference>" + pxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText + "</item_reference>" & vbCrLf
                    Else
                        Requestxml = Requestxml & "<item_reference>" + strLTLTrackno + "</item_reference>" & vbCrLf
                    End If
                Catch ex As Exception
                    Requestxml = Requestxml & "<item_reference>" + strLTLTrackno + "</item_reference>" & vbCrLf
                End Try
                Requestxml = Requestxml & "<product_id>" + Myxml.GetElementsByTagName("ServiceCode")(0).InnerText + "</product_id>" & vbCrLf
                '<------------- dIM ------------?

                If Not String.IsNullOrEmpty(pxml.GetElementsByTagName("Length")(0).InnerText) Then
                    Requestxml = Requestxml & "<length>" + pxml.GetElementsByTagName("Length")(0).InnerText + "</length>" & vbCrLf
                Else
                    Requestxml = Requestxml & "<length>0</length>" & vbCrLf
                End If

                If Not String.IsNullOrEmpty(pxml.GetElementsByTagName("Height")(0).InnerText) Then
                    Requestxml = Requestxml & "<height>" + pxml.GetElementsByTagName("Height")(0).InnerText + "</height>" & vbCrLf
                Else
                    Requestxml = Requestxml & "<height>0</height>" & vbCrLf
                End If

                If Not String.IsNullOrEmpty(pxml.GetElementsByTagName("Width")(0).InnerText) Then
                    Requestxml = Requestxml & "<width>" + pxml.GetElementsByTagName("Width")(0).InnerText + "</width>" & vbCrLf
                Else
                    Requestxml = Requestxml & "<width>0</width>" & vbCrLf
                End If

                ' Requestxml = Requestxml & "<weight>" + pxml.GetElementsByTagName("WeightValue")(0).InnerText + "</weight>" & vbCrLf
                Try
                    If Myxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                        Requestxml = Requestxml & "<weight>" & FormatNumber((pxml.GetElementsByTagName("WeightValue")(0).InnerText) * 0.453, 2) & "</weight>" & vbCrLf   'Maximum weight must not exceed 10000 kg
                    Else
                        Requestxml = Requestxml & "<weight>" & pxml.GetElementsByTagName("WeightValue")(0).InnerText & "</weight>" & vbCrLf   'Maximum weight must not exceed 10000 kg
                    End If
                Catch ex As Exception
                    Requestxml = Requestxml & "<weight>" & pxml.GetElementsByTagName("WeightValue")(0).InnerText & "</weight>" & vbCrLf   'Maximum weight must not exceed 10000 kg
                End Try
                Try
                    Requestxml = Requestxml & "<packaging_type>" & pxml.GetElementsByTagName("pakageType")(0).InnerText & "</packaging_type>" & vbCrLf   'Maximum weight must not exceed 10000 kg

                Catch ex As Exception
                    Requestxml = Requestxml & "<packaging_type>PAL</packaging_type>" & vbCrLf

                End Try

                If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText) Then
                    Requestxml = Requestxml & "<classification_type>OTHER</classification_type>" & vbCrLf
                    Requestxml = Requestxml & "<commercial_value>true</commercial_value>" & vbCrLf
                    Requestxml = Requestxml & "<description_of_other>Pack</description_of_other>" & vbCrLf


                    For ic As Integer = 0 To Myxml.GetElementsByTagName("Commodities").Count - 1
                        Requestxml = Requestxml & "<item_contents>" & vbCrLf
                        Requestxml = Requestxml & "<country_of_origin>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("CountryOfManufacture").InnerText & "</country_of_origin>" & vbCrLf
                        Requestxml = Requestxml & "<description>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("Description").InnerText & "</description>" & vbCrLf
                        Requestxml = Requestxml & "<quantity>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("Quantity").InnerText & "</quantity>" & vbCrLf
                        Requestxml = Requestxml & "<tariff_code>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("HarmonizedCode").InnerText & "</tariff_code>" & vbCrLf
                        Requestxml = Requestxml & "<value>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("UnitPrice").InnerText & "</value>" & vbCrLf
                        Try
                            If Myxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                                Requestxml = Requestxml & "<weight>" & FormatNumber((Myxml.GetElementsByTagName("Commodities")(ic).Item("Weight").InnerText) * 0.453, 2) & "</weight>" & vbCrLf   'Maximum weight must not exceed 10000 kg
                            Else
                                Requestxml = Requestxml & "<weight>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("Weight").InnerText & "</weight>" & vbCrLf   'Maximum weight must not exceed 10000 kg
                            End If
                        Catch ex As Exception
                            Requestxml = Requestxml & "<weight>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("Weight").InnerText & "</weight>" & vbCrLf   'Maximum weight must not exceed 10000 kg
                        End Try
                        Requestxml = Requestxml & "</item_contents>" & vbCrLf
                    Next
                End If




                If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText = shipTo.GetElementsByTagName("CountryCode")(0).InnerText) Then


                    Try
                        If Myxml.GetElementsByTagName("AUTHORITY_TO_LEAVE").Count > 0 Then
                            If Myxml.GetElementsByTagName("AUTHORITY_TO_LEAVE")(0).InnerText.ToUpper = "TRUE" Then
                                Requestxml = Requestxml & "<authority_to_leave>true</authority_to_leave>" & vbCrLf
                            Else
                                Requestxml = Requestxml & "<authority_to_leave>false</authority_to_leave>" & vbCrLf
                            End If
                        Else
                            Requestxml = Requestxml & "<authority_to_leave>false</authority_to_leave>" & vbCrLf
                        End If
                    Catch ex As Exception
                        Requestxml = Requestxml & "<authority_to_leave>false</authority_to_leave>" & vbCrLf
                    End Try

                    Try
                        If Myxml.GetElementsByTagName("cover_amount")(i).InnerText <> "" Then

                            Requestxml = Requestxml & "<features>" & vbCrLf
                            Requestxml = Requestxml & "<COMMERCIAL_CLEARANCE>" & vbCrLf
                            Requestxml = Requestxml & "<attributes>" & vbCrLf

                            If Myxml.GetElementsByTagName("CurrencyCode").Count > 0 Then
                                If Not String.IsNullOrEmpty(Myxml.GetElementsByTagName("CurrencyCode")(0).InnerText) Then
                                    Requestxml = Requestxml & "<currency_code>" & Myxml.GetElementsByTagName("CurrencyCode")(0).InnerText & "</currency_code>" & vbCrLf
                                End If
                            End If
                            If Myxml.GetElementsByTagName("DeclaredValue").Count > 0 Then
                                If Not String.IsNullOrEmpty(Myxml.GetElementsByTagName("DeclaredValue")(0).InnerText) Then
                                    Requestxml = Requestxml & "<declared_shipping_cost>" & Myxml.GetElementsByTagName("DeclaredValue")(0).InnerText & "</declared_shipping_cost>" & vbCrLf
                                End If
                            End If

                            If Myxml.GetElementsByTagName("TOS").Count > 0 Then
                                If Not String.IsNullOrEmpty(Myxml.GetElementsByTagName("TOS")(0).InnerText) Then
                                    Requestxml = Requestxml & "<incoterms>" & Myxml.GetElementsByTagName("TOS")(0).InnerText & "</incoterms>" & vbCrLf
                                End If
                            End If

                            Requestxml = Requestxml & "</attributes>" & vbCrLf
                            Requestxml = Requestxml & "</COMMERCIAL_CLEARANCE>" & vbCrLf

                            Requestxml = Requestxml & "</features>" & vbCrLf
                        End If

                    Catch ex As Exception

                    End Try
                End If

                Requestxml = Requestxml & "</items>" & vbCrLf
            Next
            Requestxml = Requestxml & "</shipments>" & vbCrLf
        Catch ex As Exception

        End Try
        Try
            Dim MyXml1 As New XmlDocument
            MyXml1.LoadXml(Requestxml)
            jsonRequest = JsonConvert.SerializeXmlNode(MyXml1)
        Catch ex As Exception

        End Try

        Respxml = ProcessWebRequest(URL & "shipments", jsonRequest, strAccountNo, SOAPActionURL, networkid, networkpassword)

        Dim myresult As New XmlDocument()
        myresult.LoadXml(Respxml)
        Try
            If (myresult.GetElementsByTagName("errors").Count > 0) Then
                strResponse = ""
                strResponse = strResponse & "<errors>" & Environment.NewLine
                strResponse = strResponse & "<message>" & myresult.GetElementsByTagName("message")(0).InnerText & "</message>" & Environment.NewLine
                strResponse = strResponse & "</errors>" & Environment.NewLine
                'Return strResponse
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResponse)
                End Using
                Return ""
            End If
        Catch ex As Exception

        End Try

        Dim labelres As String = ""
        Dim resultlist As XmlNodeList = myresult.SelectNodes("rootNode/shipments/shipment_summary")
        Try
            totalFrieght = (Convert.ToDouble(resultlist(0).SelectSingleNode("total_cost").InnerText) + Convert.ToDouble(resultlist(0).SelectSingleNode("total_gst").InnerText)).ToString()
        Catch ex As Exception
            totalFrieght = "0.00"
        End Try

        For pakcount As Integer = 0 To ipackagecount - 1
            TrackingPDFNumber = myresult.GetElementsByTagName("consignment_id")(0).InnerText
            trackingno(pakcount) = myresult.GetElementsByTagName("consignment_id")(0).InnerText
            ShipmentId = myresult.GetElementsByTagName("shipment_id")(0).InnerText
        Next
        GetStraTrackLabelEXPPRM(myresult.GetElementsByTagName("shipment_id")(0).InnerText, labelpath, URL, Myxml.GetElementsByTagName("ServiceType")(0).InnerText, Tarriffname, Myxml)
        Try
            If LabelErrorFlag.Trim() <> "" Then
                Return ""
            End If
        Catch ex As Exception
        End Try
        '*************Printing Documents************************
        Try
            RunExecutable(strPdfEXE, "/t """ & labelurl(0) & """ """ & globalprinter & """")
        Catch ex As Exception
        End Try
        Try

            ResultMs = ""
            ResultMs = "<Response>" & Environment.NewLine
            ResultMs = ResultMs + " <SIN>" & trackingno(0) & "</SIN>" & vbCrLf
            ResultMs = ResultMs + "<TotalFreight>" + totalFrieght + "</TotalFreight>" & vbCrLf
            ResultMs = ResultMs + "<TotalDiscountedFreight>" + totalFrieght + "</TotalDiscountedFreight>" & vbCrLf


            For j As Integer = 0 To intCount - 1
                ResultMs = ResultMs + "<Package>" & vbCrLf
                Try
                    ResultMs = ResultMs + " <TrackingNumber>" & trackingno(j) & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs + " <ShipmentId>" & ShipmentId & "</ShipmentId>" & vbCrLf
                Catch ex As Exception
                    ResultMs = ResultMs + "<TrackingNumber></TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs + " <ShipmentId></ShipmentId>" & vbCrLf
                End Try
                Try
                    ResultMs = ResultMs & "<TotalFreight>" + totalFrieght + "</TotalFreight>" & vbCrLf
                    ResultMs = ResultMs & "<TotalDiscountedFreight>" + totalFrieght + "</TotalDiscountedFreight>" & vbCrLf
                Catch ex As Exception

                End Try
                ResultMs = ResultMs + "</Package>" & vbCrLf
            Next

            ResultMs = ResultMs + "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ResultMs)
            End Using
            Return ""
            'Return ResultMs
        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ex.Message.ToString())
            End Using
            Return ""
        End Try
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

    Public Function StrackTackFPP(ByVal fppxml As String, ByVal tar As String) As String
        Dim jsonRequest As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim Respxml As String = ""
        Dim RequestUserID As String = ""
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim processURLOnly As String = ""
        Dim Tarriffname As String = ""
        Dim totalFrieght As String = "0.00"

        Dim Consolidate As String = ""
        Dim Myxml As New XmlDocument
        Myxml.LoadXml(fppxml)


        Dim URL As String = ""
        Try
            URL = Myxml.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            If tar.ToUpper.Contains("PROD") Then
                Tariffname = "PRODUCTION"
            Else
                Tariffname = ""

            End If
        Catch ex As Exception

        End Try

        If URL = "" Then
            URL = "https://digitalapi.auspost.com.au/test/shipping/v1/" ''"https://digitalapi.auspost.com.au/testbed/shipping/v1/"
        End If

        Dim strLTLTrackno As String = ""

        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)

        Try
            strAccountNo = Myxml.GetElementsByTagName("AccountNumber")(0).InnerText
        Catch ex As Exception
        End Try

        networkid = Myxml.GetElementsByTagName("UserID")(0).InnerText
        networkpassword = Myxml.GetElementsByTagName("Password")(0).InnerText

        Try
            SOAPActionURL = Myxml.GetElementsByTagName("SOAPActionURL")(0).InnerText
        Catch ex As Exception
        End Try

        Dim intCount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText.ToString())
        Dim ipackagecount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
        Dim trackingno As [String]() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Dim freight As [String]() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}

        Try
            strLTLTrackno = Myxml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            ' xTrackingNo = Myxml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
        Catch ex As Exception

        End Try
        If strLTLTrackno = "" Then
            strLTLTrackno = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
        End If

        Try
            ReDim Preserve labelurl(trackingno.Length - 1)
        Catch ex As Exception

        End Try
        Try
            ReDim Preserve ShipmentId(trackingno.Length - 1)
        Catch ex As Exception

        End Try
        Try
            Consolidate = Myxml.GetElementsByTagName("Consolidate")(0).InnerText.ToUpper
        Catch ex As Exception
        End Try
        If Consolidate.ToUpper = "TRUE" Then
            Consolidate = "true"
        Else
            Consolidate = "false"
        End If
        For i As Integer = 0 To ipackagecount - 1
            Dim Requestxml As String = ""
            Try
                Requestxml = Requestxml & "<shipments  xmlns:json='http://james.newtonking.com/projects/json'>" & Environment.NewLine

                '<--------------- references----------------->
                '"shipment_reference""XYZ-001-01",
                '"customer_reference_1""Order 001",
                '"customer_reference_2":"SKU-1, SKU-2, SKU-3",
                'If Myxml.GetElementsByTagName("CUSTOMERREFERENCE").Count > 0 Then
                '    Requestxml = Requestxml & "<shipment_reference>" & Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & "</shipment_reference>" & vbCrLf
                'End If
                'If Myxml.GetElementsByTagName("INVOICENUMBER").Count > 0 Then
                '    Requestxml = Requestxml & "<customer_reference_1>" & Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText & "</customer_reference_1>" & vbCrLf
                'End If
                'If Myxml.GetElementsByTagName("PONUMBER").Count > 0 Then
                '    Requestxml = Requestxml & "<customer_reference_2>" & Myxml.GetElementsByTagName("PONUMBER")(0).InnerText & "</customer_reference_2>" & vbCrLf
                'End If

                If Myxml.GetElementsByTagName("CUSTOMERREFERENCE").Count > 0 Then
                    'Requestxml = Requestxml & "<sender_references json:Array='true'>" ' & vbCrLf

                    ' Requestxml = Requestxml & If(String.IsNullOrEmpty(Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText), If(String.IsNullOrEmpty(Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText), "", Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText), Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & If(String.IsNullOrEmpty(Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText), "", "," & Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText))
                    If Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText <> "" Then
                        Requestxml = Requestxml & "<sender_references>"
                        Requestxml = Requestxml & Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText
                        Requestxml = Requestxml & "</sender_references>" & vbCrLf
                    End If
                    If Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText <> "" Then
                        Requestxml = Requestxml & "<sender_references>"
                        Requestxml = Requestxml & Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText
                        Requestxml = Requestxml & "</sender_references>" & vbCrLf
                    End If
                End If



                '<--------------->
                Try
                    If Myxml.GetElementsByTagName("EMAIL_TRACKING_ENABLED").Count > 0 Then
                        If Myxml.GetElementsByTagName("EMAIL_TRACKING_ENABLED")(0).InnerText.ToUpper = "TRUE" Then
                            Requestxml = Requestxml & "<email_tracking_enabled>true</email_tracking_enabled>" & vbCrLf
                        Else
                            Requestxml = Requestxml & "<email_tracking_enabled>false</email_tracking_enabled>" & vbCrLf
                        End If
                    Else
                        Requestxml = Requestxml & "<email_tracking_enabled>false</email_tracking_enabled>" & vbCrLf
                    End If
                Catch ex As Exception
                    Requestxml = Requestxml & "<email_tracking_enabled>false</email_tracking_enabled>" & vbCrLf
                End Try
                Requestxml = Requestxml & "<consolidate>" & Consolidate & "</consolidate>" & vbCrLf

                Try
                    If Myxml.GetElementsByTagName("RETURNSHIPMENT").Count > 0 Then
                        If Myxml.GetElementsByTagName("RETURNSHIPMENT")(0).InnerText.ToUpper = "TRUE" Then
                            Requestxml = Requestxml & "<movement_type>RETURN</movement_type>" & vbCrLf
                        End If
                    End If
                Catch ex As Exception
                End Try


                Requestxml = Requestxml & "<from>" & vbCrLf
                Requestxml = Requestxml & "<name>" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</name>" & vbCrLf
                Requestxml = Requestxml & "<lines>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</lines>" & vbCrLf
                Requestxml = Requestxml & "<suburb>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</suburb>" & vbCrLf
                Requestxml = Requestxml & "<state>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</state>" & vbCrLf
                Requestxml = Requestxml & "<postcode>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</postcode>" & vbCrLf
                Requestxml = Requestxml & "<phone>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText.Trim() & "</phone>" & vbCrLf
                Requestxml = Requestxml & "<email>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</email>" & vbCrLf
                Requestxml = Requestxml & "</from>" & vbCrLf

                Requestxml = Requestxml & "<to>" & vbCrLf
                Requestxml = Requestxml & "<name>" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "</name>" & vbCrLf
                Requestxml = Requestxml & "<business_name></business_name>" & vbCrLf
                Requestxml = Requestxml & "<lines>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</lines>" & vbCrLf
                Requestxml = Requestxml & "<suburb>" & shipTo.GetElementsByTagName("City")(0).InnerText & "</suburb>" & vbCrLf
                Requestxml = Requestxml & "<state>" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</state>" & vbCrLf
                Requestxml = Requestxml & "<postcode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</postcode>" & vbCrLf
                Requestxml = Requestxml & "<phone>" & shipTo.GetElementsByTagName("Phone")(0).InnerText.Trim() & "</phone>" & vbCrLf
                Requestxml = Requestxml & "<email>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</email>" & vbCrLf
                Requestxml = Requestxml & "<country>" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "</country>" & vbCrLf
                Try
                    Requestxml = Requestxml & "<delivery_instructions>" + Myxml.GetElementsByTagName("SpecialInstructions")(0).InnerText + "</delivery_instructions>" & vbCrLf
                Catch ex As Exception
                    Requestxml = Requestxml & "<delivery_instructions></delivery_instructions>" & vbCrLf
                End Try
                Requestxml = Requestxml & "</to>" & vbCrLf

                ' For i As Integer = 0 To ipackagecount - 1
                Dim pxml As New XmlDocument
                pxml.LoadXml(Myxml.GetElementsByTagName("Packagedetails")(i).OuterXml)
                Requestxml = Requestxml & "<items json:Array='true'>" & vbCrLf
                Try
                    If pxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText IsNot Nothing And pxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText IsNot String.Empty Then
                        Requestxml = Requestxml & "<item_reference>" + pxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText + "</item_reference>" & vbCrLf
                    Else
                        Requestxml = Requestxml & "<item_reference>" + strLTLTrackno + "</item_reference>" & vbCrLf
                    End If
                Catch ex As Exception
                    Requestxml = Requestxml & "<item_reference>" + strLTLTrackno + "</item_reference>" & vbCrLf
                End Try
                Requestxml = Requestxml & "<product_id>" + Myxml.GetElementsByTagName("ServiceCode")(0).InnerText + "</product_id>" & vbCrLf
                '<------------- dIM ------------?

                If Not String.IsNullOrEmpty(pxml.GetElementsByTagName("Length")(0).InnerText) Then
                    Requestxml = Requestxml & "<length>" + pxml.GetElementsByTagName("Length")(0).InnerText + "</length>" & vbCrLf
                Else
                    Requestxml = Requestxml & "<length>0</length>" & vbCrLf
                End If

                If Not String.IsNullOrEmpty(pxml.GetElementsByTagName("Height")(0).InnerText) Then
                    Requestxml = Requestxml & "<height>" + pxml.GetElementsByTagName("Height")(0).InnerText + "</height>" & vbCrLf
                Else
                    Requestxml = Requestxml & "<height>0</height>" & vbCrLf
                End If

                If Not String.IsNullOrEmpty(pxml.GetElementsByTagName("Width")(0).InnerText) Then
                    Requestxml = Requestxml & "<width>" + pxml.GetElementsByTagName("Width")(0).InnerText + "</width>" & vbCrLf
                Else
                    Requestxml = Requestxml & "<width>0</width>" & vbCrLf
                End If

                ' Requestxml = Requestxml & "<weight>" + pxml.GetElementsByTagName("WeightValue")(0).InnerText + "</weight>" & vbCrLf
                Try
                    If Myxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                        Requestxml = Requestxml & "<weight>" & FormatNumber((pxml.GetElementsByTagName("WeightValue")(0).InnerText) * 0.453, 2) & "</weight>" & vbCrLf   'Maximum weight must not exceed 10000 kg
                    Else
                        Requestxml = Requestxml & "<weight>" & pxml.GetElementsByTagName("WeightValue")(0).InnerText & "</weight>" & vbCrLf   'Maximum weight must not exceed 10000 kg
                    End If
                Catch ex As Exception
                    Requestxml = Requestxml & "<weight>" & pxml.GetElementsByTagName("WeightValue")(0).InnerText & "</weight>" & vbCrLf   'Maximum weight must not exceed 10000 kg
                End Try
                Try
                    Requestxml = Requestxml & "<packaging_type>" & pxml.GetElementsByTagName("pakageType")(0).InnerText & "</packaging_type>" & vbCrLf   'Maximum weight must not exceed 10000 kg

                Catch ex As Exception
                    Requestxml = Requestxml & "<packaging_type>PAL</packaging_type>" & vbCrLf

                End Try

                If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText <> shipTo.GetElementsByTagName("CountryCode")(0).InnerText) Then
                    Requestxml = Requestxml & "<classification_type>OTHER</classification_type>" & vbCrLf
                    Requestxml = Requestxml & "<commercial_value>true</commercial_value>" & vbCrLf
                    Requestxml = Requestxml & "<description_of_other>Pack</description_of_other>" & vbCrLf


                    For ic As Integer = 0 To Myxml.GetElementsByTagName("Commodities").Count - 1
                        Requestxml = Requestxml & "<item_contents>" & vbCrLf
                        Requestxml = Requestxml & "<country_of_origin>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("CountryOfManufacture").InnerText & "</country_of_origin>" & vbCrLf
                        Requestxml = Requestxml & "<description>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("Description").InnerText & "</description>" & vbCrLf
                        Requestxml = Requestxml & "<quantity>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("Quantity").InnerText & "</quantity>" & vbCrLf
                        Requestxml = Requestxml & "<tariff_code>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("HarmonizedCode").InnerText & "</tariff_code>" & vbCrLf
                        Requestxml = Requestxml & "<value>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("UnitPrice").InnerText & "</value>" & vbCrLf
                        Try
                            If Myxml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper.StartsWith("LB") Then
                                Requestxml = Requestxml & "<weight>" & FormatNumber((Myxml.GetElementsByTagName("Commodities")(ic).Item("Weight").InnerText) * 0.453, 2) & "</weight>" & vbCrLf   'Maximum weight must not exceed 10000 kg
                            Else
                                Requestxml = Requestxml & "<weight>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("Weight").InnerText & "</weight>" & vbCrLf   'Maximum weight must not exceed 10000 kg
                            End If
                        Catch ex As Exception
                            Requestxml = Requestxml & "<weight>" & Myxml.GetElementsByTagName("Commodities")(ic).Item("Weight").InnerText & "</weight>" & vbCrLf   'Maximum weight must not exceed 10000 kg
                        End Try
                        Requestxml = Requestxml & "</item_contents>" & vbCrLf
                    Next
                End If




                If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText = shipTo.GetElementsByTagName("CountryCode")(0).InnerText) Then


                    Try
                        If Myxml.GetElementsByTagName("AUTHORITY_TO_LEAVE").Count > 0 Then
                            If Myxml.GetElementsByTagName("AUTHORITY_TO_LEAVE")(0).InnerText.ToUpper = "TRUE" Then
                                Requestxml = Requestxml & "<authority_to_leave>true</authority_to_leave>" & vbCrLf
                            Else
                                Requestxml = Requestxml & "<authority_to_leave>false</authority_to_leave>" & vbCrLf
                            End If
                        Else
                            Requestxml = Requestxml & "<authority_to_leave>false</authority_to_leave>" & vbCrLf
                        End If
                    Catch ex As Exception
                        Requestxml = Requestxml & "<authority_to_leave>false</authority_to_leave>" & vbCrLf
                    End Try

                    'Try
                    '    If Myxml.GetElementsByTagName("ALLOW_PARTIAL_DELIVERY").Count > 0 Then
                    '        If Myxml.GetElementsByTagName("ALLOW_PARTIAL_DELIVERY")(0).InnerText.ToUpper = "TRUE" Then

                    '            Requestxml = Requestxml & "<allow_partial_delivery>true</allow_partial_delivery>" & vbCrLf
                    '        Else
                    '            Requestxml = Requestxml & "<allow_partial_delivery>false</allow_partial_delivery>" & vbCrLf
                    '        End If
                    '    Else
                    '        Requestxml = Requestxml & "<allow_partial_delivery>false</allow_partial_delivery>" & vbCrLf
                    '    End If
                    'Catch ex As Exception
                    '    Requestxml = Requestxml & "<allow_partial_delivery>false</allow_partial_delivery>" & vbCrLf
                    'End Try

                    'Try
                    '    If Myxml.GetElementsByTagName("PARTIAL_DELIVERY_ALLOWED").Count > 0 Then
                    '        If Myxml.GetElementsByTagName("PARTIAL_DELIVERY_ALLOWED")(0).InnerText.ToUpper = "TRUE" Then

                    '            Requestxml = Requestxml & "<partial_delivery_allowed>true</partial_delivery_allowed>" & vbCrLf
                    '        Else
                    '            Requestxml = Requestxml & "<partial_delivery_allowed>false</partial_delivery_allowed>" & vbCrLf
                    '        End If
                    '    Else
                    '        Requestxml = Requestxml & "<partial_delivery_allowed>false</partial_delivery_allowed>" & vbCrLf
                    '    End If
                    'Catch ex As Exception
                    '    Requestxml = Requestxml & "<partial_delivery_allowed>false</partial_delivery_allowed>" & vbCrLf
                    'End Try
                    'Try
                    '    If Myxml.GetElementsByTagName("safe_drop_enabled").Count > 0 Then
                    '        If Myxml.GetElementsByTagName("safe_drop_enabled")(0).InnerText.ToUpper = "TRUE" Then

                    '            Requestxml = Requestxml & "<safe_drop_enabled>true</safe_drop_enabled>" & vbCrLf
                    '        Else
                    '            Requestxml = Requestxml & "<safe_drop_enabled>false</safe_drop_enabled>" & vbCrLf
                    '        End If
                    '    Else
                    '        Requestxml = Requestxml & "<safe_drop_enabled>false</safe_drop_enabled>" & vbCrLf
                    '    End If
                    'Catch ex As Exception
                    '    Requestxml = Requestxml & "<safe_drop_enabled>false</safe_drop_enabled>" & vbCrLf
                    'End Try


                    Try
                        If Myxml.GetElementsByTagName("cover_amount")(i).InnerText <> "" Then

                            Requestxml = Requestxml & "<features>" & vbCrLf
                            Requestxml = Requestxml & "<COMMERCIAL_CLEARANCE>" & vbCrLf
                            Requestxml = Requestxml & "<attributes>" & vbCrLf
                            'Requestxml = Requestxml & "<buyer>" & vbCrLf
                            'Requestxml = Requestxml & "<business_name>AP</business_name>" & vbCrLf
                            'Requestxml = Requestxml & "<buyer_code>12345</buyer_code>" & vbCrLf
                            'Requestxml = Requestxml & "<country>NZ</country>" & vbCrLf
                            'Requestxml = Requestxml & "<email>jane.buyer@citizen.com</email>" & vbCrLf
                            'Requestxml = Requestxml & "<lines>" & vbCrLf
                            'Requestxml = Requestxml & "<element>5 Main Street</element>" & vbCrLf
                            'Requestxml = Requestxml & "</lines>" & vbCrLf
                            'Requestxml = Requestxml & "<name>Jane Buyer</name>" & vbCrLf
                            'Requestxml = Requestxml & "<phone>1234567890</phone>" & vbCrLf
                            'Requestxml = Requestxml & "<postcode>6012</postcode>" & vbCrLf
                            'Requestxml = Requestxml & "<suburb>KARORI</suburb>" & vbCrLf
                            'Requestxml = Requestxml & "</buyer>" & vbCrLf
                            If Myxml.GetElementsByTagName("CurrencyCode").Count > 0 Then
                                If Not String.IsNullOrEmpty(Myxml.GetElementsByTagName("CurrencyCode")(0).InnerText) Then
                                    Requestxml = Requestxml & "<currency_code>" & Myxml.GetElementsByTagName("CurrencyCode")(0).InnerText & "</currency_code>" & vbCrLf
                                End If
                            End If
                            If Myxml.GetElementsByTagName("DeclaredValue").Count > 0 Then
                                If Not String.IsNullOrEmpty(Myxml.GetElementsByTagName("DeclaredValue")(0).InnerText) Then
                                    Requestxml = Requestxml & "<declared_shipping_cost>" & Myxml.GetElementsByTagName("DeclaredValue")(0).InnerText & "</declared_shipping_cost>" & vbCrLf
                                End If
                            End If

                            If Myxml.GetElementsByTagName("TOS").Count > 0 Then
                                If Not String.IsNullOrEmpty(Myxml.GetElementsByTagName("TOS")(0).InnerText) Then
                                    Requestxml = Requestxml & "<incoterms>" & Myxml.GetElementsByTagName("TOS")(0).InnerText & "</incoterms>" & vbCrLf
                                End If
                            End If


                            'Requestxml = Requestxml & "<offshore_return>" & vbCrLf
                            'Requestxml = Requestxml & "<business_name>AP</business_name>" & vbCrLf
                            'Requestxml = Requestxml & "<country>NZ</country>" & vbCrLf
                            'Requestxml = Requestxml & "<email>john.citizen@citizen.com</email>" & vbCrLf
                            'Requestxml = Requestxml & "<lines>" & vbCrLf
                            'Requestxml = Requestxml & "<element>1 High Street</element>" & vbCrLf
                            'Requestxml = Requestxml & "</lines>" & vbCrLf
                            'Requestxml = Requestxml & "<name>John Citizen</name>" & vbCrLf
                            'Requestxml = Requestxml & "<phone>0401234567</phone>" & vbCrLf
                            'Requestxml = Requestxml & "<postcode>6012</postcode>" & vbCrLf
                            'Requestxml = Requestxml & "<suburb>KARORI</suburb>" & vbCrLf
                            'Requestxml = Requestxml & "</offshore_return>" & vbCrLf
                            Requestxml = Requestxml & "</attributes>" & vbCrLf
                            Requestxml = Requestxml & "</COMMERCIAL_CLEARANCE>" & vbCrLf

                            'Requestxml = Requestxml & "<TRANSIT_COVER>" & vbCrLf
                            'Requestxml = Requestxml & "<attributes>" & vbCrLf
                            'Requestxml = Requestxml & "<cover_amount>1</cover_amount>" & vbCrLf
                            'Requestxml = Requestxml & "</attributes>" & vbCrLf
                            'Requestxml = Requestxml & "</TRANSIT_COVER>" & vbCrLf
                            Requestxml = Requestxml & "</features>" & vbCrLf
                        End If

                    Catch ex As Exception

                    End Try
                End If

                Requestxml = Requestxml & "</items>" & vbCrLf
                ' Next
                Requestxml = Requestxml & "</shipments>" & vbCrLf
            Catch ex As Exception

            End Try
            Try
                Dim MyXml1 As New XmlDocument
                MyXml1.LoadXml(Requestxml)
                jsonRequest = JsonConvert.SerializeXmlNode(MyXml1)
            Catch ex As Exception
            End Try

            ContentType = "application/json"
            Respxml = ProcessWebRequest(URL & "shipments", jsonRequest, strAccountNo, SOAPActionURL, networkid, networkpassword)

            Dim myresult As New XmlDocument()
            myresult.LoadXml(Respxml)
            Try
                If (myresult.GetElementsByTagName("errors").Count > 0) Then
                    strResponse = ""
                    strResponse = strResponse & "<errors>" & Environment.NewLine
                    strResponse = strResponse & "<message>" & myresult.GetElementsByTagName("message")(0).InnerText & "</message>" & Environment.NewLine
                    strResponse = strResponse & "</errors>" & Environment.NewLine
                    'Return strResponse
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strResponse)
                    End Using
                    Return ""
                End If
            Catch ex As Exception
            End Try
            Dim labelres As String = ""
            Dim resultlist As XmlNodeList = myresult.SelectNodes("rootNode/shipments/shipment_summary")
            Try
                totalFrieght = (Convert.ToDouble(resultlist(0).SelectSingleNode("total_cost").InnerText) + Convert.ToDouble(resultlist(0).SelectSingleNode("total_gst").InnerText)).ToString()
            Catch ex As Exception
                totalFrieght = "0.00"
            End Try


            ' For pakcount As Integer = 0 To ipackagecount - 1
            TrackingPDFNumber = myresult.GetElementsByTagName("consignment_id")(0).InnerText
            trackingno(i) = myresult.GetElementsByTagName("consignment_id")(0).InnerText
            ShipmentId(i) = myresult.GetElementsByTagName("shipment_id")(0).InnerText
            'Next
            GetAuspostLabel(myresult.GetElementsByTagName("shipment_id")(0).InnerText, labelpath, URL, Myxml.GetElementsByTagName("ServiceType")(0).InnerText, Tarriffname, Myxml)
            Try
                If LabelErrorFlag.Trim() <> "" Then
                    Return ""
                End If
            Catch ex As Exception
            End Try
            labelurl(i) = Xlabelurl ' labelurl(0)
        Next
        '*************Printing Documents************************
        Try
            For i As Integer = 0 To labelurl.Length - 1
                RunExecutable(strPdfEXE, "/t """ & labelurl(i) & """ """ & globalprinter & """")
            Next
        Catch ex As Exception
        End Try
        Try
            ResultMs = ""
            ResultMs = "<Response>" & Environment.NewLine
            ResultMs = ResultMs + " <SIN>" & trackingno(0) & "</SIN>" & vbCrLf
            ResultMs = ResultMs + "<TotalFreight>" + totalFrieght + "</TotalFreight>" & vbCrLf
            ResultMs = ResultMs + "<TotalDiscountedFreight>" + totalFrieght + "</TotalDiscountedFreight>" & vbCrLf
            For j As Integer = 0 To intCount - 1
                ResultMs = ResultMs + "<Package>" & vbCrLf
                Try
                    ResultMs = ResultMs + " <TrackingNumber>" & trackingno(j) & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs + " <ShipmentId>" & ShipmentId(j) & "</ShipmentId>" & vbCrLf
                Catch ex As Exception
                    ResultMs = ResultMs + "<TrackingNumber></TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs + " <ShipmentId></ShipmentId>" & vbCrLf
                End Try
                Try
                    ResultMs = ResultMs & "<TotalFreight>" + totalFrieght + "</TotalFreight>" & vbCrLf
                    ResultMs = ResultMs & "<TotalDiscountedFreight>" + totalFrieght + "</TotalDiscountedFreight>" & vbCrLf
                Catch ex As Exception
                End Try
                ResultMs = ResultMs + "</Package>" & vbCrLf
            Next

            ResultMs = ResultMs + "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ResultMs)
            End Using
            Return ""
            'Return ResultMs
        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function GetStraTrackLabelEXPPRM(ByVal ShimentID As String, ByVal labelPath As String, ByVal strurl As String, ByVal service As String, ByVal Tariffname As String, ByVal MyXml As XmlDocument) As String
        Dim strreq As String = ""
        Dim spath As String = labelPath
        Dim strExportFile As String = labelPath
        Try
            strreq = strreq & "{" & vbCrLf
            strreq = strreq & """preferences""" & ": [" & vbCrLf
            strreq = strreq & "{" & vbCrLf
            strreq = strreq & """type""" & ":" & """PRINT""" & "," & vbCrLf
            strreq = strreq & """groups""" & ": [" & vbCrLf
            strreq = strreq & "{" & vbCrLf
            strreq = strreq & """group""" & ":""" & service & """," & vbCrLf
            strreq = strreq & """layout""" & ":" & """A4-1pp""" & "," & vbCrLf
            strreq = strreq & """branded""" & ": true," & vbCrLf
            strreq = strreq & """left_offset""" & ": 0," & vbCrLf
            strreq = strreq & """top_offset""" & ": 0" & vbCrLf
            strreq = strreq & "}" & vbCrLf
            strreq = strreq & "]" & vbCrLf
            strreq = strreq & "}" & vbCrLf
            strreq = strreq & "]," & vbCrLf
            strreq = strreq & """shipments""" & ": [" & vbCrLf
            strreq = strreq & "{" & vbCrLf
            strreq = strreq & """shipment_id""" & ":""" & ShimentID & """" & vbCrLf
            strreq = strreq & "}" & vbCrLf
            strreq = strreq & "]" & vbCrLf
            strreq = strreq & "}" & vbCrLf


            Dim Result As String = ProcessWebRequest(strurl & "labels", strreq, MyXml.GetElementsByTagName("AccountNumber")(0).InnerText, "Label", MyXml.GetElementsByTagName("UserID")(0).InnerText, MyXml.GetElementsByTagName("Password")(0).InnerText)
            'Dim Adddata As String = "{ Result : ["
            'Result = Adddata & Result & "]}"
            Dim myresult As New XmlDocument()
            myresult.LoadXml(Result)

            If (myresult.GetElementsByTagName("Error").Count > 0) Then
                strResponse = myresult.GetElementsByTagName("ErrorMessage")(0).InnerText

            Else
                If (myresult.GetElementsByTagName("message").Count > 0) Then
                    Dim myresultlabel As New XmlDocument()
                    Try
                        Dim strlabelurl As String = strurl & "shipments/" & ShimentID & ""
                        'Try
                        '    objLog.Log(DateTime.Now.ToString("hh.mm.ss.ffffff") & " sleep Time Start: ")
                        'Catch ex As Exception

                        'End Try
                        System.Threading.Thread.Sleep(5000)
                        'Try
                        '    objLog.Log(DateTime.Now.ToString("hh.mm.ss.ffffff") & " sleep End: and Get PDF Request")
                        'Catch ex As Exception

                        'End Try
                        ContentType = "text/plain"
                        Dim Resultlabel As String = ProcessWebRequest(strlabelurl, "", MyXml.GetElementsByTagName("AccountNumber")(0).InnerText, "GetLabelPdf", MyXml.GetElementsByTagName("UserID")(0).InnerText, MyXml.GetElementsByTagName("Password")(0).InnerText)
                        myresultlabel.LoadXml(Resultlabel)

                        Try
                            Dim pricelist As XmlNodeList = myresultlabel.SelectNodes("rootNode/shipments/items")
                            For j As Integer = 0 To 0
                                Dim strCheckflag As String = ""
                                Try

                                    For i As Integer = 0 To 3
                                        Try
                                            If pricelist(0).SelectSingleNode("label/status").InnerText.ToUpper() = "AVAILABLE" Then
                                                strCheckflag = "TRUE"
                                                Exit For
                                            Else
                                                System.Threading.Thread.Sleep(6000)
                                                ContentType = "application/pdf"
                                                Resultlabel = ProcessWebRequest(strlabelurl, "", strAccountNo, "GetPdf", username, Password)
                                                myresultlabel.RemoveAll()
                                                myresultlabel.LoadXml(Resultlabel)
                                                pricelist = myresultlabel.SelectNodes("shipments/items")
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    Next

                                    Try
                                        Using sw As New System.IO.StreamWriter(labelPath & "STARTRACK_Resp_Label_Status.xml", True)
                                            sw.WriteLine(Resultlabel)
                                        End Using
                                    Catch ex As Exception
                                    End Try
                                Catch ex As Exception

                                End Try
                                Try
                                    If strCheckflag = "TRUE" Then
                                        Try

                                            Try
                                                strExportFile = labelPath & TrackingPDFNumber & ".txt"
                                                Try
                                                    Dim Data() As Byte = GetURLDataBin(pricelist(j).SelectSingleNode("label/label_url").InnerText)
                                                    Dim fstream As Stream = New FileStream(strExportFile, FileMode.Create)
                                                    Dim bw As New BinaryWriter(fstream)
                                                    bw.Write(Data)
                                                    bw.Close()
                                                    fstream.Close()

                                                    Try
                                                        Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(strExportFile)

                                                        Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                                                        doc2.Options.CompressContentStreams = True
                                                        doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                                                        doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage

                                                        For pagenumber As Integer = 1 To (form.PageCount + 1) - 1


                                                            Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                                                            page.Width = 400
                                                            page.Height = 600
                                                            Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                                            form.PageNumber = pagenumber
                                                            Try

                                                                Dim rect1 As New PdfSharp.Drawing.XRect(5, 10, form.PixelWidth + 100, form.PixelHeight + 150) '+ 210'680 + 500
                                                                graph1.DrawImage(form, rect1)

                                                            Catch ex As Exception
                                                                Dim rect1 As New PdfSharp.Drawing.XRect(5, 10, 386, 580)
                                                                graph1.DrawImage(form, rect1)
                                                            End Try

                                                        Next

                                                        ' strExportFile = labelPath & ShimentID & "_" & j & ".pdf"'
                                                        strExportFile = labelPath & TrackingPDFNumber & ".pdf"
                                                        labelurl(j) = strExportFile
                                                        doc2.Save(strExportFile)

                                                    Catch ex As Exception

                                                    End Try
                                                    Try
                                                        Dim pdfBytes As Byte() = File.ReadAllBytes(strExportFile)
                                                        Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)
                                                        strRespPdfLabel = strRespPdfLabel & "<PDFImageData>" & pdfBase64 & "</PDFImageData>"

                                                    Catch ex As Exception
                                                    End Try

                                                Catch ex As Exception

                                                End Try
                                            Catch ex As Exception

                                            End Try



                                        Catch ex As Exception

                                        End Try
                                    Else
                                        Try
                                            Dim RequestXML As String = "<Request>"
                                            RequestXML = RequestXML + "<Carrier>STARTRACK</Carrier>"
                                            RequestXML = RequestXML + "<UserID>" & MyXml.GetElementsByTagName("UserID")(0).InnerText & "</UserID>"
                                            RequestXML = RequestXML + "<Password>" & MyXml.GetElementsByTagName("Password")(0).InnerText & "</Password>"
                                            RequestXML = RequestXML + "<AccountNumber>" & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>"
                                            RequestXML = RequestXML + "<MeterNumber></MeterNumber>"
                                            RequestXML = RequestXML + "<ShipDate></ShipDate>"
                                            RequestXML = RequestXML + "<URL>" & strurl & "shipments/</URL>"
                                            RequestXML = RequestXML + "<TrackingNumber>" & ShimentID & "</TrackingNumber>"
                                            RequestXML = RequestXML + "</Request>"
                                            Dim res As String = ExceptionLabelvoidStarTrack(RequestXML, "VOID_" & tempTar)
                                            If res.Contains("Shipement Voided sucessfully") Then
                                                ErrorResponse = "<ShipResult>" & Environment.NewLine
                                                ErrorResponse = ErrorResponse & "<Error>"
                                                ErrorResponse = ErrorResponse & "<Carrier>STARTRACK</Carrier>"
                                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                                ErrorResponse = ErrorResponse & "Unable to produce the label, please reprocess the shipment again.."
                                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                                ErrorResponse = ErrorResponse & "</Error>"
                                                ErrorResponse = ErrorResponse & "</ShipResult>"
                                                LabelErrorFlag = "true"
                                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tempTar, True)
                                                    sw.Write(ErrorResponse)
                                                End Using
                                                Return ""
                                            End If
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception

                                End Try
                            Next



                        Catch ex As Exception

                        End Try

                    Catch ex As Exception

                    End Try
                End If
            End If
        Catch ex As Exception
        End Try

    End Function
    Public Function ExceptionLabelvoidStarTrack(ByVal sXML As String, ByVal tar As String) As String

        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sXML)
            Dim ErrorMsg As String = ""
            Dim strStarTrackXML As String = "", voidURL As String = "", Result As String = ""
            Dim myRequest As HttpWebRequest = Nothing
            Dim MyXMLDocument As XmlDocument = Nothing
            Dim URL As String = ""
            Try
                URL = myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            If URL.Trim() = "" Then
                URL = "https://digitalapi.auspost.com.au/test/shipping/v1/shipments/"
            End If
            For i As Integer = 0 To myxml.GetElementsByTagName("TrackingNumber").Count - 1
                If i = myxml.GetElementsByTagName("TrackingNumber").Count - 1 Then
                    strStarTrackXML = strStarTrackXML + myxml.GetElementsByTagName("TrackingNumber")(i).InnerText
                Else
                    strStarTrackXML = strStarTrackXML + myxml.GetElementsByTagName("TrackingNumber")(i).InnerText + ","
                End If

            Next
            URL = URL + strStarTrackXML
            Dim AuthHeader As String = ""

            AuthHeader = myxml.GetElementsByTagName("UserID")(0).InnerText + ":" + myxml.GetElementsByTagName("Password")(0).InnerText
            Dim bytesToEncode As Byte() = System.Text.Encoding.UTF8.GetBytes(AuthHeader)
            Dim encodedAuthHeaderText As String = Convert.ToBase64String(bytesToEncode)


            myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)

            myRequest.AllowAutoRedirect = False
            myRequest.Method = "DELETE"
            myRequest.ContentType = "application/json"
            myRequest.Host = "digitalapi.auspost.com.au"

            myRequest.Headers.Add("Authorization", "Basic " + encodedAuthHeaderText)
            myRequest.Headers.Add("account-number", myxml.GetElementsByTagName("AccountNumber")(0).InnerText)
            myRequest.Headers.Add("AUSPOST-PARTNER-ID", "PROCESSWEAV-3071")
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.OK Then
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                Result = readStream.ReadToEnd()
                If Result.Trim() = "" Then
                    ErrorMsg = "<Response>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "<Status>Sucess</Status>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "<StatusMessage>Shipement Voided sucessfully</StatusMessage>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "</Response>"
                    Return ErrorMsg
                End If
                Dim errorxml As XmlDocument = New XmlDocument
                Result = "{ ""rootNode"": {" + Result.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                errorxml = DirectCast(JsonConvert.DeserializeXmlNode(Result), XmlDocument)
                ErrorMsg = "<Response>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<ErrorMessage>" & errorxml.GetElementsByTagName("message")(0).InnerText & "</ErrorMessage>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "</Response>"
                Return ErrorMsg
            End If
        Catch we As WebException
            Dim response As HttpWebResponse = we.Response
            Try
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim errorxml As XmlDocument = New XmlDocument
                    dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    errorxml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                    Dim ErrorMsg As String = ""
                    ErrorMsg = "<Response>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "<ErrorMessage>" & errorxml.GetElementsByTagName("message")(0).InnerText & "</ErrorMessage>" + Environment.NewLine
                    ErrorMsg = ErrorMsg + "</Response>"
                    Return ErrorMsg
                End Using
            Catch ex As Exception
                Dim ErrorMsg As String = ""
                ErrorMsg = "<Response>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "<ErrorMessage>" & ex.Message.ToString() & "</ErrorMessage>" + Environment.NewLine
                ErrorMsg = ErrorMsg + "</Response>"
                Return ErrorMsg
            End Try
        Catch ex As Exception
            Dim ErrorMsg As String = ""
            ErrorMsg = "<Response>" + Environment.NewLine
            ErrorMsg = ErrorMsg + "<Status>Error</Status>" + Environment.NewLine
            ErrorMsg = ErrorMsg + "<ErrorMessage>" & ex.Message.ToString() & "</ErrorMessage>" + Environment.NewLine
            ErrorMsg = ErrorMsg + "</Response>"
            Return ErrorMsg
        End Try
        Return ""
    End Function

    Public Function GetAuspostLabel(ByVal ShimentID As String, ByVal labelPath As String, ByVal strurl As String, ByVal service As String, ByVal Tariffname As String, ByVal MyXml As XmlDocument) As String
        Dim strreq As String = ""
        Dim spath As String = labelPath
        Dim strExportFile As String = labelPath
        Try
            strreq = strreq & "{" & vbCrLf
            strreq = strreq & """preferences""" & ": [" & vbCrLf
            strreq = strreq & "{" & vbCrLf
            strreq = strreq & """type""" & ":" & """PRINT""" & "," & vbCrLf
            strreq = strreq & """groups""" & ": [" & vbCrLf
            strreq = strreq & "{" & vbCrLf
            strreq = strreq & """group""" & ":""" & service & """," & vbCrLf
            strreq = strreq & """layout""" & ":" & """A4-1pp""" & "," & vbCrLf
            strreq = strreq & """branded""" & ": true," & vbCrLf
            strreq = strreq & """left_offset""" & ": 0," & vbCrLf
            strreq = strreq & """top_offset""" & ": 0" & vbCrLf
            strreq = strreq & "}" & vbCrLf
            strreq = strreq & "]" & vbCrLf
            strreq = strreq & "}" & vbCrLf
            strreq = strreq & "]," & vbCrLf
            strreq = strreq & """shipments""" & ": [" & vbCrLf
            strreq = strreq & "{" & vbCrLf
            strreq = strreq & """shipment_id""" & ":""" & ShimentID & """" & vbCrLf
            strreq = strreq & "}" & vbCrLf
            strreq = strreq & "]" & vbCrLf
            strreq = strreq & "}" & vbCrLf
            Dim Result As String = ProcessWebRequest(strurl & "labels", strreq, MyXml.GetElementsByTagName("AccountNumber")(0).InnerText, "Label", MyXml.GetElementsByTagName("UserID")(0).InnerText, MyXml.GetElementsByTagName("Password")(0).InnerText)
            'Dim Adddata As String = "{ Result : ["
            'Result = Adddata & Result & "]}"
            Dim myresult As New XmlDocument()
            myresult.LoadXml(Result)
            If (myresult.GetElementsByTagName("Error").Count > 0) Then
                strResponse = myresult.GetElementsByTagName("ErrorMessage")(0).InnerText

            Else
                If (myresult.GetElementsByTagName("message").Count > 0) Then
                    Dim myresultlabel As New XmlDocument()
                    Try
                        Dim strlabelurl As String = strurl & "shipments/" & ShimentID & ""
                        System.Threading.Thread.Sleep(5000)
                        ContentType = "text/plain"
                        Dim Resultlabel As String = ProcessWebRequest(strlabelurl, "", MyXml.GetElementsByTagName("AccountNumber")(0).InnerText, "GetLabelPdf", MyXml.GetElementsByTagName("UserID")(0).InnerText, MyXml.GetElementsByTagName("Password")(0).InnerText)
                        myresultlabel.LoadXml(Resultlabel)
                        Try
                            Dim pricelist As XmlNodeList = myresultlabel.SelectNodes("rootNode/shipments/items")
                            For j As Integer = 0 To pricelist.Count - 1
                                Dim strCheckflag As String = ""
                                Try

                                    For i As Integer = 0 To 3
                                        Try
                                            If pricelist(0).SelectSingleNode("label/status").InnerText.ToUpper() = "AVAILABLE" Then
                                                strCheckflag = "TRUE"
                                                Exit For
                                            Else
                                                System.Threading.Thread.Sleep(6000)
                                                ContentType = "application/pdf"
                                                Resultlabel = ProcessWebRequest(strlabelurl, "", strAccountNo, "GetPdf", username, Password)
                                                myresultlabel.RemoveAll()
                                                myresultlabel.LoadXml(Resultlabel)
                                                pricelist = myresultlabel.SelectNodes("shipments/items")
                                            End If
                                        Catch ex As Exception
                                        End Try
                                    Next

                                    Try
                                        Using sw As New System.IO.StreamWriter(labelPath & "STARTRACK_Resp_Label_Status.xml", True)
                                            sw.WriteLine(Resultlabel)
                                        End Using
                                    Catch ex As Exception
                                    End Try
                                Catch ex As Exception
                                End Try
                                Try
                                    If strCheckflag = "TRUE" Then
                                        Try

                                            Try
                                                strExportFile = labelPath & TrackingPDFNumber & "_" & j & ".pdf"
                                                Try
                                                    Dim Data() As Byte = GetURLDataBin(pricelist(j).SelectSingleNode("label/label_url").InnerText)
                                                    Dim fstream As Stream = New FileStream(strExportFile, FileMode.Create)
                                                    Dim bw As New BinaryWriter(fstream)
                                                    bw.Write(Data)
                                                    bw.Close()
                                                    fstream.Close()
                                                    Try
                                                        Dim form As PdfSharp.Drawing.XPdfForm = PdfSharp.Drawing.XPdfForm.FromFile(strExportFile)

                                                        Dim doc2 As New PdfSharp.Pdf.PdfDocument()
                                                        doc2.Options.CompressContentStreams = True
                                                        doc2.Options.ColorMode = PdfSharp.Pdf.PdfColorMode.Undefined
                                                        doc2.PageLayout = PdfSharp.Pdf.PdfPageLayout.SinglePage

                                                        For pagenumber As Integer = 1 To (form.PageCount + 1) - 1
                                                            Dim page As PdfSharp.Pdf.PdfPage = doc2.Pages.Add()
                                                            page.Width = 400
                                                            page.Height = 600
                                                            Dim graph1 As PdfSharp.Drawing.XGraphics = PdfSharp.Drawing.XGraphics.FromPdfPage(page)
                                                            form.PageNumber = pagenumber
                                                            Try
                                                                Dim rect1 As New PdfSharp.Drawing.XRect(5, 10, form.PixelWidth + 100, form.PixelHeight + 150) '+ 210'680 + 500
                                                                graph1.DrawImage(form, rect1)
                                                            Catch ex As Exception
                                                                Dim rect1 As New PdfSharp.Drawing.XRect(5, 10, 386, 580)
                                                                graph1.DrawImage(form, rect1)
                                                            End Try
                                                        Next
                                                        strExportFile = labelPath & TrackingPDFNumber & "_" & j & ".pdf"
                                                        Xlabelurl = strExportFile
                                                        doc2.Save(strExportFile)
                                                    Catch ex As Exception
                                                    End Try
                                                    Try
                                                        Dim pdfBytes As Byte() = File.ReadAllBytes(strExportFile)
                                                        Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)
                                                        strRespPdfLabel = strRespPdfLabel & "<PDFImageData>" & pdfBase64 & "</PDFImageData>"
                                                    Catch ex As Exception
                                                    End Try
                                                Catch ex As Exception
                                                End Try
                                            Catch ex As Exception
                                            End Try
                                        Catch ex As Exception
                                        End Try
                                    Else
                                        Try
                                            Dim RequestXML As String = "<Request>"
                                            RequestXML = RequestXML + "<Carrier>STARTRACK</Carrier>"
                                            RequestXML = RequestXML + "<UserID>" & MyXml.GetElementsByTagName("UserID")(0).InnerText & "</UserID>"
                                            RequestXML = RequestXML + "<Password>" & MyXml.GetElementsByTagName("Password")(0).InnerText & "</Password>"
                                            RequestXML = RequestXML + "<AccountNumber>" & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & "</AccountNumber>"
                                            RequestXML = RequestXML + "<MeterNumber></MeterNumber>"
                                            RequestXML = RequestXML + "<ShipDate></ShipDate>"
                                            RequestXML = RequestXML + "<URL>" & strurl & "shipments/</URL>"
                                            For i As Integer = 0 To ShipmentId.Length - 1
                                                RequestXML = RequestXML + "<TrackingNumber>" & ShipmentId(i) & "</TrackingNumber>"
                                            Next

                                            RequestXML = RequestXML + "</Request>"
                                            Dim res As String = ExceptionLabelvoidStarTrack(RequestXML, "VOID_" & tempTar)
                                            If res.Contains("Shipement Voided sucessfully") Then
                                                ErrorResponse = "<ShipResult>" & Environment.NewLine
                                                ErrorResponse = ErrorResponse & "<Error>"
                                                ErrorResponse = ErrorResponse & "<Carrier>STARTRACK</Carrier>"
                                                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                                                ErrorResponse = ErrorResponse & "Unable to produce the label, please reprocess the shipment again.."
                                                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                                                ErrorResponse = ErrorResponse & "</Error>"
                                                ErrorResponse = ErrorResponse & "</ShipResult>"
                                                LabelErrorFlag = "true"
                                                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tempTar, True)
                                                    sw.Write(ErrorResponse)
                                                End Using
                                                Return ""
                                            End If
                                        Catch ex As Exception

                                        End Try
                                    End If
                                Catch ex As Exception
                                End Try
                            Next
                        Catch ex As Exception
                        End Try
                    Catch ex As Exception
                    End Try
                End If
            End If
        Catch ex As Exception
        End Try

    End Function
    Private Function PrintPDFDocs(ByVal sxml As String)
        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create("http://localhost/PDFServices/PDFprocess.ashx"), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml;charset=UTF-8"
            Dim RequestStream1 As Stream = myRequest.GetRequestStream()
            Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
            Dim SomeBytes() As Byte = encoding.GetBytes(sxml)
            RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream1.Close()
            Try
                RequestStream1.Dispose()
            Catch ex As Exception

            End Try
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
                    Return Result
                End If

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try

        Return ""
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

            'Grrrrr.... HttpWebRequest does not know rfc   
            'you cannot use http://username:password@server:port/uri   
            'Set username and password if required   
            If Len(UserName) > 0 Then
                Req.Credentials = New NetworkCredential(UserName, Password)
            End If

            'get a response from web site   
            Response = Req.GetResponse()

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
            ' MsgBox(ex.Message)
            'errdw("GetURLDataBin", ex.Message, URL)
        Finally
            'grrr... Using is great, but the command is not in VB.Net   
            'SourceStream.Close()
            'Response.Close()
        End Try
        Return TempStream.ToArray()
    End Function


    Public Function ProcessWebRequest(ByVal Strurl As String, ByVal Strreq As String, ByVal AccountNo As String, ByVal SoapAction As String, ByVal strUsername As String, ByVal strpassword As String) As String
        Dim strError As String = ""
        Try
            Dim encoding As New ASCIIEncoding()

            Dim objRequest As HttpWebRequest = DirectCast(WebRequest.Create(Strurl), HttpWebRequest)

            Dim mywriter As StreamWriter = Nothing
            Dim AuthHeader As String = ""

            AuthHeader = strUsername + ":" + strpassword

            Dim bytesToEncode As Byte() = System.Text.Encoding.UTF8.GetBytes(AuthHeader)
            Dim encodedAuthHeaderText As String = Convert.ToBase64String(bytesToEncode)

            If (SoapAction = "GetPdf" Or SoapAction = "GetManifestPdf" Or SoapAction = "TRACK" Or SoapAction = "GetLabelPdf") Then
                objRequest.Method = "GET"
            ElseIf (SoapAction = "ManifestID") Then
                objRequest.Method = "PUT"

            ElseIf (SoapAction = "Delete") Then
                objRequest.Method = "DELETE"
            Else
                objRequest.Method = "POST"

            End If

            objRequest.Host = "digitalapi.auspost.com.au"

            objRequest.Headers.Add("Authorization", "Basic " + encodedAuthHeaderText)
            objRequest.Headers.Add("account-number", AccountNo)
            objRequest.Headers.Add("AUSPOST-PARTNER-ID", "PROCESSWEAV-3071")

            objRequest.ContentType = ContentType

            If (SoapAction <> "GetPdf" And SoapAction <> "Delete" And SoapAction <> "GetManifestPdf" And SoapAction <> "TRACK" And SoapAction <> "GetLabelPdf") Then
                Dim data() As Byte
                data = encoding.GetBytes(Strreq)

                objRequest.ContentLength = data.Length
                Dim newStream As Stream = objRequest.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()
            End If
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim objResponse As HttpWebResponse = CType(objRequest.GetResponse(), HttpWebResponse)
            Dim ReceiveStream As Stream
            Dim encode As Encoding

            If objResponse.StatusCode = HttpStatusCode.OK Or objResponse.StatusCode = HttpStatusCode.Created Then
                ReceiveStream = objResponse.GetResponseStream()
                encode = System.Text.Encoding.GetEncoding("utf-8")
                Try
                    If SoapAction = "GetManifestPdf" Then
                        Dim spath As String = labelpath
                        Dim strExportFile As String = ""

                        spath = spath & ManifestOrderID & ".pdf"
                        ' strExportFile = strExportFile & "\AusPost\AusPost\" & ManifestOrderID & ".pdf"

                        Dim Buffer(4096) As Byte, BlockSize As Integer
                        Dim TempStream As New MemoryStream
                        Dim TempStream1 As Byte()
                        Do
                            BlockSize = ReceiveStream.Read(Buffer, 0, 4096)
                            If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
                        Loop While BlockSize > 0

                        'return the document binary data  
                        TempStream1 = TempStream.ToArray()
                        File.WriteAllBytes(spath, TempStream1)
                        ReceiveStream.Close()
                        objResponse.Close()
                    End If
                Catch ex As Exception

                End Try
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                'Read the result

                Dim responseXML As String = ""
                responseXML = readStream.ReadToEnd()
                If (SoapAction <> "GetPdf") Then
                    responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                End If

                Dim myjsonresult As XmlDocument = New XmlDocument()
                Try
                    myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                    strResponse = myjsonresult.InnerXml
                Catch ex As Exception
                    strResponse = responseXML
                End Try
                Return strResponse

            End If

        Catch webExcp As System.Net.WebException
            strError = webExcp.Message
            Dim response As HttpWebResponse = webExcp.Response
            Try
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Dim errorxml As XmlDocument = New XmlDocument
                    dkerror = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    errorxml = DirectCast(JsonConvert.DeserializeXmlNode(dkerror), XmlDocument)
                    If (errorxml.GetElementsByTagName("errors").Count > 0) Then

                        Return errorxml.OuterXml
                    End If
                End Using
            Catch ex3 As Exception
                strResponse = ""
                strResponse = strResponse & "<errors>" & Environment.NewLine
                strResponse = strResponse & "<message>" & strError & "</message>" & Environment.NewLine
                strResponse = strResponse & "</errors>" & Environment.NewLine
                Return strResponse
            End Try

        Catch ex As Exception
            strResponse = ""
            strResponse = strResponse & "<errors>" & Environment.NewLine
            strResponse = strResponse & "<message>" & strError & "</message>" & Environment.NewLine
            strResponse = strResponse & "</errors>" & Environment.NewLine
            Return strResponse
        End Try

        Return strResponse

    End Function
    Public Function GetManifestID(ByVal strresultxml As String, ByVal tar As String) As String
        Dim strreq As String = ""
        Dim count As Integer = 0
        Dim MyXML As New XmlDocument
        MyXML.LoadXml(strresultxml)
        Dim OrderURL As String = ""
        Try
            Try
                username = MyXML.GetElementsByTagName("UserID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                Password = MyXML.GetElementsByTagName("Password")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                printerid = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                OrderURL = MyXML.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            count = MyXML.GetElementsByTagName("ShipmentDetails").Count


            Dim shipmentslist As XmlNodeList = MyXML.SelectNodes("/EODRequest/ShipmentDetails")

            strreq = strreq & "{" & vbCrLf
            If (MyXML.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText <> "") Then
                strreq = strreq & """order_reference""" & ":""" & MyXML.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText & """," & vbCrLf
            End If
            'If (MyXML.GetElementsByTagName("PaymentMethod")(0).InnerText <> "") Then
            '    strreq = strreq & """payment_method""" & ":""" & MyXML.GetElementsByTagName("PaymentMethod")(0).InnerText & """," & vbCrLf
            'End If
            strreq = strreq & """shipments""" & ": [" & vbCrLf
            For i As Integer = 0 To MyXML.GetElementsByTagName("ShipmentDetails").Count - 1
                Dim Packlistlist As XmlNodeList = shipmentslist(i).SelectNodes("Packagedetails")
                strreq = strreq & "{" & vbCrLf
                strreq = strreq & """shipment_id""" & ":" & """" & Packlistlist(0).SelectSingleNode("TrackingNo").InnerText & """" & vbCrLf
                If (i <> count - 1) Then
                    strreq = strreq & "}," & vbCrLf
                Else
                    strreq = strreq & "}" & vbCrLf
                End If
            Next
            strreq = strreq & "]" & vbCrLf
            strreq = strreq & "}" & vbCrLf


            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "STARTRACK_Manifest_REQUEST_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                    sw.WriteLine(strreq)
                End Using
            Catch ex As Exception
            End Try

            Dim Result As String = ProcessWebRequest(OrderURL & "orders", strreq, MyXML.GetElementsByTagName("AccountNo")(0).InnerText, "ManifestID", username, Password) 'MyXML.GetElementsByTagName("URL")(0).InnerText 
            Dim myresult As New XmlDocument()
            myresult.LoadXml(Result)

            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "STARTRACK_Manifest_RESPONSE_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                    sw.WriteLine(Result)
                End Using
            Catch ex As Exception
            End Try

            If (myresult.GetElementsByTagName("errors").Count > 0) Then
                strResponse = ""
                strResponse = strResponse & "<errors>" & Environment.NewLine
                strResponse = strResponse & "<message>" & myresult.GetElementsByTagName("message")(0).InnerText & "</message>" & Environment.NewLine
                strResponse = strResponse & "</errors>" & Environment.NewLine
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResponse)
                End Using
                Return ""
                'Return Result
            ElseIf (myresult.GetElementsByTagName("order_id")(0).InnerText <> "") Then
                GetManifestReport(strresultxml, myresult.GetElementsByTagName("order_id")(0).InnerText, labelpath)

                strResponse = ""
                strResponse = strResponse & "<StarTarckRply>" + Environment.NewLine
                strResponse = strResponse & "<Message_Type>SUCCESS</Message_Type>" + Environment.NewLine
                strResponse = strResponse & "<ManifestNumber>" & myresult.GetElementsByTagName("order_id")(0).InnerText & "</ManifestNumber>" & Environment.NewLine
                strResponse = strResponse & "<Status> Manifest Processed Successfully</Status>" + Environment.NewLine
                strResponse = strResponse & PdfManifestLabel & Environment.NewLine
                strResponse = strResponse & "</StarTarckRply>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResponse)
                End Using
                Return ""
                'Return strResponse
            End If

        Catch ex As Exception
            strResponse = ""
            strResponse = strResponse & "<errors>" & Environment.NewLine
            strResponse = strResponse & "<message>" & ex.Message & "</message>" & Environment.NewLine
            strResponse = strResponse & "</errors>" & Environment.NewLine
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strResponse)
            End Using
            Return ""
            'Return strResponse
        End Try
        Return strResponse
    End Function
    Public Sub GetManifestReport(ByVal strresultxml As String, ByVal OrderID As String, ByVal Labelpath As String)
        Dim MyXML1 As New XmlDocument
        MyXML1.LoadXml(strresultxml)
        Dim GetManifestReportURL As String = ""
        Try
            username = MyXML1.GetElementsByTagName("UserID")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            Password = MyXML1.GetElementsByTagName("Password")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            GetManifestReportURL = MyXML1.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try
        Dim spath As String = Labelpath
        Dim strExportFile As String = ""
        ManifestOrderID = OrderID
        Dim Filename As String = ""
        Try
            Dim strurl As String = GetManifestReportURL & "accounts/" & MyXML1.GetElementsByTagName("AccountNo")(0).InnerText & "/orders/" & OrderID & "/summary"

            Dim Result As String = ProcessWebRequest(strurl, "", MyXML1.GetElementsByTagName("AccountNo")(0).InnerText, "GetManifestPdf", username, Password)



            Try
                Filename = Labelpath & ManifestOrderID & ".pdf"
                Dim pdfBytes As Byte() = File.ReadAllBytes(Filename)
                Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)
                PdfManifestLabel = PdfManifestLabel & "<PDFImageData>" & pdfBase64 & "</PDFImageData>"

                strResponse = strResponse.Replace("</Label>", strRespPdfLabel & "</Label>")
                strResponse = strResponse.Replace("><", ">" & vbCrLf & "<")
            Catch ex As Exception
            End Try
            '*************Printing Documents************************
            Try
                RunExecutable(strPdfEXE, "/t """ & Filename & """ """ & globalLaserPrinter & """")
            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try


    End Sub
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
