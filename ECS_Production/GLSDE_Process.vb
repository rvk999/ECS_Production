Imports System.Net
Imports System.IO
Imports System.Xml
Imports System.Threading
Imports System.Net.Sockets
Imports System.Text.RegularExpressions
Imports System.Text

Public Class GLSDE_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Dim MyXml As New XmlDocument
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim Result As String = "", StrReq As String = ""
    Dim ErrorResponse As String = "", errormsg As String = ""
    Dim htmlbolurl As String = Nothing
    Public labelurl() As String = Nothing
    Dim xTrackingNo As String = ""
    Public labelurldata As String = ""
    Dim ResultMs As String = ""
    Dim strResponse As String = ""
    Dim ReturnGLSTrackID As String = ""
    Dim returnTrak() As String = Nothing
    Dim Servicetype() As String = Nothing
    Dim ServiceCode As String = ""



    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim GLSTrackID As String = ""
        Dim ReturnGLSTrackID As String = ""
        Dim Myxml As New XmlDocument
        Myxml.LoadXml(sxml)


        Dim URL As String = ""

        Try
            URL = Myxml.GetElementsByTagName("URL")(0).InnerText
        Catch ex As Exception

        End Try
        If URL = "" Then
            URL = ""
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

        Dim intCount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText.ToString())
        Dim ipackagecount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
        Dim trackingno As [String]() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Dim freight As [String]() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}

        freight(0) = "0.0"
        Try
            ReDim Preserve labelurl(trackingno.Length - 1)
        Catch ex As Exception

        End Try

        Dim strRequest As String = ""
        Dim Reason As String = "", reasonContent As String = ""
        Dim packagecount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
        Dim parcelnos As [String]() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        Dim returnparcelnos As [String]() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
        returnTrak = New [String](packagecount - 1) {}
        Try

            Try
                Servicetype = Myxml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
            Catch ex As Exception
            End Try
            Try
                ServiceCode = Myxml.GetElementsByTagName("GLSDEServices")(0).InnerText
            Catch ex As Exception
            End Try
            For i As Integer = 0 To packagecount - 1
                strRequest = ""
                strRequest = strRequest & "\\\\\GLS\\\\\"
                'strRequest = strRequest & "T021:zebrazpl200|"                                                                                                                                        'Printer-name
                Try
                    If Myxml.GetElementsByTagName("GLSPrinterType")(0).InnerText.Trim() <> "" Then
                        strRequest = strRequest & "T021:" + Myxml.GetElementsByTagName("GLSPrinterType")(0).InnerText + "|"
                    Else
                        strRequest = strRequest & "T021:zebrazpl200|"
                    End If
                Catch ex As Exception
                    strRequest = strRequest & "T021:zebrazpl200|"
                End Try
                Try
                    strRequest = strRequest & "T050:|"
                    strRequest = strRequest & "T051:|"
                Catch ex As Exception
                End Try
               
                strRequest = strRequest & "T100:" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "|"                                                                                    'Consignee Country code

                'Service code for Exchange(DR), Exchange+Cash Service(CR),Express and Euro Express(Product Types :T8, T9, T1, TE, TN, S1, SE)
                If (ServiceCode <> "IdentPIN Service" And ServiceCode <> "Deposit Service" And Myxml.GetElementsByTagName("GLSDEDGFlag")(0).InnerText.ToUpper() <> "TRUE") Then
                    If (Servicetype(0).ToString().Contains("Express Parcel") <> True And Myxml.GetElementsByTagName("Serviceflag")(0).InnerText <> "") Then
                        strRequest = strRequest & "T200:" & Myxml.GetElementsByTagName("Serviceflag")(0).InnerText & "|"
                    ElseIf (Myxml.GetElementsByTagName("GLSDEProducttype")(0).InnerText <> "") Then
                        strRequest = strRequest & "T200:" & Myxml.GetElementsByTagName("GLSDEProducttype")(0).InnerText & "|"
                    End If
                End If
                '*******Service Flag for HAZARDOUS Material**********
                If (Myxml.GetElementsByTagName("GLSDEDGFlag")(0).InnerText.ToUpper() = "TRUE") Then
                    strRequest = strRequest & "T201:H|"
                End If
                '********Cash service, Delivery at cash service***************
                If (Myxml.GetElementsByTagName("GLSDGCODFlag")(0).InnerText.ToUpper() = "TRUE" And ServiceCode <> "Exchange Service") Then
                    strRequest = strRequest & "T203:C|"                                                     'Product Code
                End If
                If (Servicetype(0).ToString().Contains("Express Parcel") = True) Then
                    strRequest = strRequest & "T204:T|"
                End If

                'Small-Parcel Flag for 1,2 Kg For Euro Business Parcel from DE to NL (Netherlands)
                If (shipFrom.GetElementsByTagName("CountryCode")(0).InnerText = "DE" And shipTo.GetElementsByTagName("CountryCode")(0).InnerText = "NL") Then
                    If (Servicetype(0).ToString() = "Euro Business Parcel" And Convert.ToDouble(Myxml.GetElementsByTagName("WeightValue")(i).InnerText) <= 2) Then
                        strRequest = strRequest & "T205:S|"
                    End If
                End If

                Try
                    'Deposit Service***********
                    If (Myxml.GetElementsByTagName("Serviceflag")(0).InnerText = "DEP") Then
                        strRequest = strRequest & "T206:" & Myxml.GetElementsByTagName("ProductFlag")(0).InnerText & "|"        'Product flag (BP or EBP)                                           
                        strRequest = strRequest & "T207:" & Myxml.GetElementsByTagName("Serviceflag")(0).InnerText & "|"        'Service Flag(DEP )
                    End If
                Catch ex As Exception
                End Try

                ''Incoterms(10-50) for Euro Business Parcel From DE to CH(Switzerland)
                Try
                    If Myxml.GetElementsByTagName("GLSDEIncoterms")(0).InnerText <> "" Then
                        strRequest = strRequest & "T210:" & Myxml.GetElementsByTagName("GLSDEIncoterms")(0).InnerText & "|"
                    End If
                Catch ex As Exception
                End Try
                '************Cash Information**********
                Try
                    If (Myxml.GetElementsByTagName("GLSDGCODFlag")(0).InnerText.ToUpper() = "TRUE") Then
                        strRequest = strRequest & "T220:" & Myxml.GetElementsByTagName("GLSCODvalue")(0).InnerText.Replace(".", ",") & "|"
                        strRequest = strRequest & "T221:" & Myxml.GetElementsByTagName("GLSDECODCurrency")(0).InnerText & "|"
                        Reason = Myxml.GetElementsByTagName("GLSReasonCODTrans")(0).InnerText
                        reasonContent = Myxml.GetElementsByTagName("GLSDEContentReas")(0).InnerText
                    End If
                Catch ex As Exception
                End Try
                strRequest = strRequest & "T8700:" & Myxml.GetElementsByTagName("LoationCode")(0).InnerText & "|"                                                                                     ' Location code of the inbound GLS depot
                strRequest = strRequest & "T330:" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "|"                                                                                    'Consignee Zip Code
                strRequest = strRequest & "T400:" & Myxml.GetElementsByTagName("ParcelNo")(i).InnerText & "|"


                strRequest = strRequest & "T530:" & Myxml.GetElementsByTagName("WeightValue")(i).InnerText.Replace(".", ",") & "|"                                                               'Parcel Weight
                'strRequest = strRequest & "T545:" & Convert.ToDateTime(Myxml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("dd.MM.yyyy") & "|"                               'Shipping Date  - dd.MM.yyyy
                Try
                    Dim dttime As DateTime = DateTime.Parse(Myxml.GetElementsByTagName("ShipDate")(0).InnerText)
                    strRequest = strRequest & "T545:" & dttime.ToString("dd.MM.yyyy") & "|"
                Catch ex As Exception
                    strRequest = strRequest & "T545:" & DateTime.Now.ToString("dd.MM.yyyy") & "|"
                End Try

                '..............................DG Description...........................
                Try
                    If Myxml.GetElementsByTagName("GLSDEDGFlag")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "T730:" & Myxml.GetElementsByTagName("GLSDEDGTEXT")(0).InnerText & "|"
                    End If
                Catch ex As Exception

                End Try
                'For Exchange Service,Cash Service,Deposit Service and HAZARDOUS GOODS
                Try

                    If (ServiceCode <> "" And Myxml.GetElementsByTagName("GLSDGCODFlag")(0).InnerText.ToUpper() <> "TRUE") Then
                        strRequest = strRequest & "T750:" & ServiceCode.Replace(" ", "-") & "|"
                    ElseIf (ServiceCode = "DeliveryAtWork Service" And Myxml.GetElementsByTagName("GLSDGCODFlag")(0).InnerText.ToUpper() <> "TRUE") Then
                        strRequest = strRequest & "T750:Delivery At Work Cash-Service|"
                        'Reason for cash service
                    ElseIf (Myxml.GetElementsByTagName("GLSDGCODFlag")(0).InnerText.ToUpper() = "TRUE" And ServiceCode = "" And Myxml.GetElementsByTagName("GLSDEDGFlag")(0).InnerText.ToUpper() <> "TRUE") Then
                        strRequest = strRequest & "T750:CASH-SERVICE|"
                        'strRequest = strRequest & "T751:" & Reason & "|"
                        strRequest = strRequest & "T752:Verwendungszweck:|"
                        strRequest = strRequest & "T753:" & reasonContent & "|"
                    ElseIf (Myxml.GetElementsByTagName("ServiceType")(0).InnerText.Contains("Express Parcel") = True) Then
                        strRequest = strRequest & "T750:EXPRESS-SERVICE|"
                    ElseIf Myxml.GetElementsByTagName("GLSDEDGFlag")(0).InnerText.ToUpper() = "TRUE" Then
                        strRequest = strRequest & "T750:HAZARDOUS GOODS|"
                    End If
                Catch ex As Exception
                End Try


                ''For Exchange Service, For Exhange+Cash Service
                If (ServiceCode.Contains("Exchange Service")) And Myxml.GetElementsByTagName("GLSDGCODFlag")(0).InnerText.ToUpper() <> "TRUE" Then
                    strRequest = strRequest & "T751:Zustellung nur gegen" & vbCrLf & " Abholung|"
                    strRequest = strRequest & "T752:" & "von Paket: " & "|"

                    '**********Additonal line of predetermined location**********
                ElseIf (ServiceCode = "Deposit Service") Then
                    Try
                        strRequest = strRequest & "T751:" & Myxml.GetElementsByTagName("GLSPredetLoc1")(0).InnerText & "|"
                        strRequest = strRequest & "T752:" & Myxml.GetElementsByTagName("GLSPredetLoc2")(0).InnerText & "|"
                    Catch ex As Exception
                    End Try
                End If

                '****For Express Service Alternative Delivery********* 
                If (Servicetype(0).ToString().Contains("Express Parcel") = True) Then
                    Try
                        If (Myxml.GetElementsByTagName("GLSAlternatflag")(0).InnerText.ToUpper() = "TRUE") Then
                            strRequest = strRequest & "T753:alternative delivery accepted: YES|"
                        Else
                            strRequest = strRequest & "T753:alternative delivery accepted: NO|"
                        End If
                    Catch ex As Exception

                    End Try

                    strRequest = strRequest & "T762:J|"
                End If

                ''Delivery At Work Service
                If (ServiceCode = "DeliveryAtWork Service") Then
                    strRequest = strRequest & "T751:consignee: " & Myxml.GetElementsByTagName("GLSDEdelconsname")(0).InnerText & "|"
                    strRequest = strRequest & "T752:building: " & Myxml.GetElementsByTagName("GLSDEdelbuilding")(0).InnerText & "|"
                    strRequest = strRequest & "T753:floor: " & Myxml.GetElementsByTagName("GLSDEdelFloor")(0).InnerText & "|"
                    strRequest = strRequest & "T754:room number:" & Myxml.GetElementsByTagName("GLSDEdelroomno")(0).InnerText & "|"
                    strRequest = strRequest & "T755:phonenumber:" & Myxml.GetElementsByTagName("GLSDEDelPhno")(0).InnerText & "|"
                    strRequest = strRequest & "T756:alternative consignee:" & Myxml.GetElementsByTagName("GLSDEAlterConname")(0).InnerText & "|"
                End If


                'Exchange+Cash service
                If (ServiceCode.Contains("Exchange Service")) Then
                    strRequest = strRequest & "T750:Exchange-Service|"
                    strRequest = strRequest & "T751:Cash-Service|"
                    strRequest = strRequest & "T752:Zustellung nur gegen Abholung und Nachnahme|"
                    strRequest = strRequest & "T753:Re. 875|"
                    strRequest = strRequest & "T754:purpose|"
                    strRequest = strRequest & "T755:" & reasonContent & "|"
                    strRequest = strRequest & "T756:" & "Abholpaket: " & "|"
                End If

                strRequest = strRequest & "T800:Absender" & "|"
                strRequest = strRequest & "T805:" & Myxml.GetElementsByTagName("AccountNumber")(0).InnerText & "|"                                                                             'GLS-Customer Number
                strRequest = strRequest & "T809:Firma" & "|"
                strRequest = strRequest & "T810:" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "|"                                                                    'consignor name 1  
                strRequest = strRequest & "T811:" & shipFrom.GetElementsByTagName("Contact")(0).InnerText & "|"                                                                        'consignor name 2


                strRequest = strRequest & "T820:" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "|"                                                                   'consignor street
                strRequest = strRequest & "T821:" & shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "|"                                                                        'Consignor Country Code
                strRequest = strRequest & "T822:" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "|"                                                                        'Consignor Zip Code
                strRequest = strRequest & "T823:" & shipFrom.GetElementsByTagName("City")(0).InnerText & "|"                                                                           'Consignor Place

                strRequest = strRequest & "T853:ID-Nr.:|"                                                                                                                                     'labelling of ID-number
                'Parcel ID-Number (Delivery/Invoice Number)
                strRequest = strRequest & "T854:" & Myxml.GetElementsByTagName("PoNumber")(0).InnerText & "|"
                strRequest = strRequest & "T859:Firma|"                                                                                                                                       'Consignee Address
                strRequest = strRequest & "T860:" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "|"                                                                        'consignee name 1
                strRequest = strRequest & "T861:" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "|"                                                                            'consignee name 2
                strRequest = strRequest & "T862:" & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & "|"                                                                       ' Consignee name3
                strRequest = strRequest & "T863:" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "|"                                                                       'consignee street and –house number
                strRequest = strRequest & "T864:" & shipTo.GetElementsByTagName("City")(0).InnerText & "|"                                                                               'consignee place

                ''****For Pick&Return Service - pickup address************
                Try
                    If (ServiceCode = "Pick&Return Service") Then
                        strRequest = strRequest & "T900:" & Pickup.GetElementsByTagName("ContactCompany")(0).InnerText & "|"
                        strRequest = strRequest & "T901:" & Pickup.GetElementsByTagName("ContactName")(0).InnerText & "|"                                                                        'consignee name 1
                        strRequest = strRequest & "T902:" & Myxml.GetElementsByTagName("GLSDEPickupname")(0).InnerText & "|"                                                                            'consignee name 2
                        strRequest = strRequest & "T903:" & Myxml.GetElementsByTagName("GLSDEPickupStreHouseno")(0).InnerText & "|"                                                                       ' Consignee name3
                        strRequest = strRequest & "T904:" & Myxml.GetElementsByTagName("GLSDEpickupCountry")(0).InnerText & "|"                                                                       'consignee street and –house number
                        strRequest = strRequest & "T905:" & Myxml.GetElementsByTagName("GLSDEPickupZip")(0).InnerText & "|"                                                                               'consignee place
                        strRequest = strRequest & "T906:" & Myxml.GetElementsByTagName("GLSDEPickupCity")(0).InnerText & "|"                                                                            'consignee name 2
                        strRequest = strRequest & "T907:" & Pickup.GetElementsByTagName("PickupDate")(0).InnerText & "|"                                                                           ' Consignee name3
                        strRequest = strRequest & "T908:" & Pickup.GetElementsByTagName("ContactPhone")(0).InnerText & "|"                                                                       'consignee street and –house number
                        strRequest = strRequest & "T909:" & Myxml.GetElementsByTagName("GLSDEPickupAddInfo")(0).InnerText & "|"
                    End If
                Catch ex As Exception
                End Try

                strRequest = strRequest & "T8904:" & (i + 1).ToString().PadLeft(3, "0") & "|"                                                                                                    'Parcel in consignment
                strRequest = strRequest & "T8905:" & Myxml.GetElementsByTagName("PackageCount")(0).InnerText.PadLeft(3, "0") & "|"                                                               'Quantity of parcels in consignment
                ''strRequest = strRequest & "T8906:Comment|"
                strRequest = strRequest & "T8914:" & Myxml.GetElementsByTagName("UserID")(0).InnerText & "|"                                                                              'GLS Contact ID
                strRequest = strRequest & "T8915:" & Myxml.GetElementsByTagName("Password")(0).InnerText & "|"
                'GLS Customer ID

                '************IdentPin Service**************
                Try
                    If (ServiceCode = "IdentPIN Service") Then
                        strRequest = strRequest & "T1616:" & Myxml.GetElementsByTagName("GLSPINno")(0).InnerText & "|"                                                                              'PinNo
                        strRequest = strRequest & "T1635:" & Myxml.GetElementsByTagName("GLSBirthDate")(0).InnerText & "|"                                                                             'Date of Birth(yyyyMMdd)
                    End If
                Catch ex As Exception
                End Try
                '***********ShopDelivery Services**************
                Try
                    If (ServiceCode = "ShopDelivery Service") Then
                        strRequest = strRequest & "T1229:" & shipTo.GetElementsByTagName("Email")(0).InnerText & "|"                                                                              'Consignee E-Mail Address
                        strRequest = strRequest & "T1230:" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "|"                                                                                  'Mobile Number of Consignee
                        strRequest = strRequest & "T1231:" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "|"                                                                                 'Consignor E-Mail Address
                        strRequest = strRequest & "T8237:" & Myxml.GetElementsByTagName("GLSParcelShopID")(0).InnerText & "|"                                                                           'GLS Parcel Shop ID
                    End If
                Catch ex As Exception
                End Try
                strRequest = strRequest & "/////GLS/////"
                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\" & tar, True, System.Text.Encoding.GetEncoding(&H6FAF))
                        sw.Write(strRequest)
                    End Using
                Catch ex As Exception

                End Try
                Dim clientSocket As System.Net.Sockets.TcpClient = New System.Net.Sockets.TcpClient()
                clientSocket.Connect(Myxml.GetElementsByTagName("IPaddress")(0).InnerText, Myxml.GetElementsByTagName("PortNo")(0).InnerText)

                Try
                    Dim Result As String = ""
                    Dim serverStream As NetworkStream = clientSocket.GetStream()
                    Dim outStream As Byte() = System.Text.Encoding.GetEncoding(&H6FAF).GetBytes(strRequest + "$")
                    serverStream.Write(outStream, 0, outStream.Length)
                    serverStream.Flush()

                    Thread.Sleep(5000)

                    Dim inStream As Byte() = New Byte(CInt(clientSocket.ReceiveBufferSize)) {}
                    serverStream.Read(inStream, 0, CInt(clientSocket.ReceiveBufferSize))
                    Dim returndata As String = System.Text.Encoding.GetEncoding("iso-8859-1").GetString(inStream)

                    'serverStream.Read(inStream, 0, CInt(clientSocket.ReceiveBufferSize))
                    'Dim returndata As String = System.Text.Encoding.ASCII.GetString(inStream, 0, inStream.Length)


                    Result = returndata
                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\response_" & tar, True, System.Text.Encoding.GetEncoding("iso-8859-1"))
                            sw.Write(Result)
                        End Using
                    Catch ex As Exception

                    End Try
                    Dim GLSResp As String() = Result.Split("|")
                    If Result.Contains("RESULT:E000") Then

                        GLSTrackID = Array.Find(GLSResp, Function(element) element.StartsWith("T8913:", StringComparison.Ordinal)) 'GLS Track ID
                        If GLSTrackID IsNot Nothing Then
                            GLSTrackID = GLSTrackID.Replace("T8913:", "")
                        End If
                        Try
                            If (Myxml.GetElementsByTagName("GLSReturnflag")(0).InnerText.ToUpper() = "TRUE") Then
                                If (ServiceCode <> "Pick&Return Service") Then
                                    Dim returnShip As String = DOGLSDEReturnprocess(sxml, i, tar)
                                End If
                            End If
                        Catch ex As Exception
                        End Try

                        If (GLSTrackID <> "") Then
                            If (Myxml.GetElementsByTagName("GLSDEDGFlag")(0).InnerText.ToUpper() = "TRUE") Then
                                'Cut the label data from given response 
                                Dim Index As Integer = Result.LastIndexOf("^XZ")
                                Dim ZPLdata As String = Result.Substring(0, Index + 3)

                                ''Seperate the Return and Accept labels
                                Dim Arrlabeldata() As String
                                Arrlabeldata = Regex.Split(ZPLdata, "\~JO")
                                Dim Shiplabel As String = Arrlabeldata(1).ToString()
                                Dim Hazmatlabel As String = Arrlabeldata(2).ToString()
                                Shiplabel = ZPLdata.Replace("^XA", "^XA^CI28^AZN")
                                'Try
                                '    Dim LHStartIndex As Integer = Shiplabel.IndexOf("^LH")
                                '    Dim LHLastText As Integer = Shiplabel.IndexOf("^", LHStartIndex + 1)
                                '    Dim LHtext As String = Shiplabel.Substring(LHStartIndex, LHLastText - LHStartIndex)
                                '    Shiplabel = Shiplabel.Replace(LHtext, "^LH0,0")
                                'Catch ex As Exception

                                'End Try
                                Hazmatlabel = ZPLdata.Replace("^XA", "^XA^CI28^AZN")
                                'Try
                                '    Dim LHStartIndex As Integer = Hazmatlabel.IndexOf("^LH")
                                '    Dim LHLastText As Integer = Hazmatlabel.IndexOf("^", LHStartIndex + 1)
                                '    Dim LHtext As String = Hazmatlabel.Substring(LHStartIndex, LHLastText - LHStartIndex)
                                '    Hazmatlabel = Hazmatlabel.Replace(LHtext, "^LH0,0")
                                'Catch ex As Exception

                                'End Try
                                ''Saving the data
                                Dim strExportFile As String = (labelpath & GLSTrackID & ".TXT")
                                Dim printstr As [String] = strExportFile
                                Try
                                    Dim fileExists As Boolean = File.Exists(printstr)

                                    Using writer As New StreamWriter(printstr, True)
                                        If Not fileExists Then
                                            writer.WriteLine(Shiplabel)
                                        End If
                                    End Using
                                    label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & Shiplabel & "</ImageData>" & vbCrLf
                                    Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & strExportFile & "</LabelUrl>" & vbCrLf
                                Catch ex As Exception
                                End Try

                                Dim strExportFile1 As String = (labelpath & GLSTrackID & "_Hazmat" & ".TXT")
                                Dim Hazprintstr As [String] = strExportFile1
                                Try
                                    Dim fileExists As Boolean = File.Exists(Hazprintstr)

                                    Using writer As New StreamWriter(Hazprintstr, True)
                                        If Not fileExists Then
                                            writer.WriteLine(Hazmatlabel)
                                        End If
                                    End Using
                                    label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & Hazmatlabel & "</ImageData>" & vbCrLf
                                    Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & strExportFile1 & "</LabelUrl>" & vbCrLf
                                Catch ex As Exception
                                End Try
                            Else
                                'Cut the label data from given response 
                                Dim Index As Integer = Result.LastIndexOf("^XZ")
                                Dim ZPLdata As String = Result.Substring(0, Index + 3)
                                ZPLdata = ZPLdata.Replace("~JO", "")
                                ZPLdata = ZPLdata.Replace("^XA", "^XA^CI28^AZN")
                                'Try
                                '    Dim LHStartIndex As Integer = ZPLdata.IndexOf("^LH")
                                '    Dim LHLastText As Integer = ZPLdata.IndexOf("^", LHStartIndex + 1)
                                '    Dim LHtext As String = ZPLdata.Substring(LHStartIndex, LHLastText - LHStartIndex)
                                '    ZPLdata = ZPLdata.Replace(LHtext, "^LH0,0")
                                'Catch ex As Exception

                                'End Try


                                ''Saving the data
                                Dim strExportFile As String = (labelpath & GLSTrackID & ".TXT")
                                Dim printstr As [String] = strExportFile
                                Try
                                    Dim fileExists As Boolean = File.Exists(printstr)

                                    Using writer As New StreamWriter(printstr, True, System.Text.Encoding.GetEncoding("iso-8859-1"))
                                        If Not fileExists Then
                                            writer.WriteLine(ZPLdata)
                                        End If
                                    End Using
                                    label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & ZPLdata & "</ImageData>" & vbCrLf
                                    Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & strExportFile & "</LabelUrl>" & vbCrLf
                                Catch ex As Exception
                                End Try
                            End If
                            trackingno(i) = GLSTrackID
                        End If
                    Else
                        Dim ErrorCode As String = ""
                        Dim errormsg As String = ""
                        Dim errordata As String = Array.Find(GLSResp, Function(element) element.StartsWith("MSG:", StringComparison.Ordinal))
                        If errordata IsNot Nothing And errordata.Contains("MSG:Y") Then
                            errormsg = Array.Find(GLSResp, Function(element) element.StartsWith("T712:", StringComparison.Ordinal))
                        End If
                        If errormsg IsNot Nothing Then
                            errormsg = errormsg.Replace("T712:", "")
                            Try
                                ErrorCode = Array.Find(GLSResp, Function(element) element.StartsWith("T711:", StringComparison.Ordinal))
                                If ErrorCode IsNot Nothing Then
                                    Dim ecode As String() = ErrorCode.Split(":")
                                    ErrorCode = ecode(1).ToString()
                                    If ErrorCode.Trim() <> "" Then
                                        errormsg = ErrorCode + " :" + errormsg
                                    End If
                                End If
                            Catch ex As Exception

                            End Try
                        End If


                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<Response>" + Environment.NewLine
                        ErrorResponse = (ErrorResponse & "<Message_Type>ERROR</Message_Type>") + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & errormsg + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                        ErrorResponse = (ErrorResponse & "</Response>") + Environment.NewLine
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ErrorResponse
                    End If
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<GLSDEpressRply>" + Environment.NewLine
                    ErrorResponse = (ErrorResponse & "<Message_Type>ERROR</Message_Type>") + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                    ErrorResponse = (ErrorResponse & "</GLSDEpressRply>") + Environment.NewLine
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ErrorResponse
                End Try
            Next
            If (trackingno.Length = packagecount And trackingno(0).ToString() <> "") Then
                ' Printing.................
                Try
                    If File.Exists(labelpath & GLSTrackID & ".TXT") Then
                        For j As Integer = 0 To intCount - 1
                            If j > 0 Then
                                Thread.Sleep(3000)
                            End If
                            Try
                                Try
                                    Dim contents As String = ""
                                    Using reader As TextReader = New StreamReader(labelpath & trackingno(j).ToString() & ".TXT")
                                        contents = reader.ReadToEnd()
                                    End Using
                                    File.Delete(labelpath & trackingno(j).ToString() & ".TXT")
                                    Using writer As New System.IO.StreamWriter(labelpath & trackingno(j).ToString() & ".TXT", True, System.Text.Encoding.UTF8)
                                        writer.Write(contents)
                                    End Using

                                Catch ex As Exception

                                End Try
                                Dim filstream As New IO.FileStream(labelpath & trackingno(j).ToString() & ".TXT", FileMode.Open)
                                'read from file
                                Dim bufstream As New IO.BufferedStream(filstream)      'read from FILE
                                Dim encodingString As String
                                Dim _detectedEncoding As Encoding
                                ' _detectedEncoding = Encoding.GetEncoding("iso-8859-1")

                                '_detectedEncoding = Encoding.GetEncoding("iso-8859-1")
                                _detectedEncoding = Encoding.UTF8

                                filstream.Seek(0, SeekOrigin.Begin)
                                Dim stream_reader As IO.StreamReader = Nothing
                                Try
                                    stream_reader = New IO.StreamReader(filstream, _detectedEncoding, True)
                                Catch ex As Exception
                                    'do something
                                Finally
                                    encodingString = stream_reader.ReadToEnd
                                    stream_reader.Close()                  ' clean up
                                End Try
                                '&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&                                    
                                RawPrinterHelper.printgltl(globalprinter, encodingString)
                            Catch ex As Exception

                            End Try
                        Next

                    End If
                Catch ex As Exception

                End Try
                ResultMs = ""
                ResultMs = "<Response>" & Environment.NewLine
                ResultMs = ResultMs + " <SIN>" & trackingno(0).ToString() & "</SIN>" & vbCrLf
                ResultMs = ResultMs + "<TotalFreight>" & freight(0) & "</TotalFreight>" & vbCrLf
                ResultMs = ResultMs + "<TotalDiscountedFreight>" & freight(0) & "</TotalDiscountedFreight>" & vbCrLf


                For j As Integer = 0 To intCount - 1
                    ResultMs = ResultMs + "<Package>" & vbCrLf
                    ResultMs = ResultMs + " <TrackingNumber>" & trackingno(j).ToString() & "</TrackingNumber>" & vbCrLf
                    Try
                        strResponse = strResponse & "<ReturnTrackingNumber>" & returnTrak(j).ToString() & "</ReturnTrackingNumber>" & vbCrLf
                    Catch ex As Exception
                    End Try
                    Try
                        ResultMs = ResultMs & "<TotalFreight>" & freight(0) & "</TotalFreight>" & vbCrLf
                        ResultMs = ResultMs & "<TotalDiscountedFreight>" & freight(0) & "</TotalDiscountedFreight>" & vbCrLf
                    Catch ex As Exception
                    End Try
                    ResultMs = ResultMs + "</Package>" & vbCrLf
                Next
                Dim BOLURL As String = ""
                Dim isReturn As String = ""

                ResultMs = ResultMs & label_image_byte_code & vbCrLf
                ResultMs = ResultMs & Imagedata_Tags & vbCrLf
            End If

            'ResultMs = ResultMs & "<BOLUrl>" & BOLURL & "</BOLUrl>" & vbCrLf
            ResultMs = ResultMs + "</Response>" & vbCrLf
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ResultMs)
            End Using
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = ErrorResponse & "<GLSDEpressRply>" + Environment.NewLine
            ErrorResponse = (ErrorResponse & "<Message_Type>ERROR</Message_Type>") + Environment.NewLine
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message + Environment.NewLine
            ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
            ErrorResponse = (ErrorResponse & "</GLSDEpressRply>") + Environment.NewLine
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
        End Try
        Return ""
    End Function

    Public Function DOGLSDEReturnprocess(ByVal strxml As String, ByVal Packcountno As Integer, ByVal tar As String) As String
        Dim strRequest As String = ""
        MyXml.LoadXml(strxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        Dim packagecount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)

        Try


            ''  For i As Integer = 0 To packagecount - 1
            strRequest = ""
            strRequest = strRequest & "\\\\\GLS\\\\\"
            strRequest = strRequest & "T021:zebrazpl200|"                                                                                                                                        'Printer-name
            strRequest = strRequest & "T100:" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "|"                                                                                    'Consignee Country code
            strRequest = strRequest & "T330:" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "|"                                                                                    'Consignee Zip Code
            strRequest = strRequest & "T750:" & MyXml.GetElementsByTagName("ServiceType")(0).InnerText.Replace(" ", "-") & "|"

            ''***For Exchange Service , Exchange+Cash ****
            ''******No need for InterCompany Service****
            If (ServiceCode <> "Intercompany Service") Then

            End If

            '******No need for InterCompany Service****
            If (ServiceCode <> "Intercompany Service") Then
                'strRequest = strRequest & "T772:RefNr.: " & MyXml.GetElementsByTagName("ParcelNo")(0).InnerText & "|"
            End If

            strRequest = strRequest & "T773:Datum:________" & "|"
            strRequest = strRequest & "T774:Unterschrift:________" & "|"
            '
            strRequest = strRequest & "T800:Absender" & "|"
            strRequest = strRequest & "T805:" & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & "|"
            strRequest = strRequest & "T809:Firma" & "|" 'GLS-Customer Number
            strRequest = strRequest & "T810:" & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & "|"                                                                    'consignor name 1  
            strRequest = strRequest & "T811:" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "|"                                                                        'consignor name 2
            '' strRequest = strRequest & "T812:Customer systems|"
            strRequest = strRequest & "T820:" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "|"                                                                   'consignor street
            strRequest = strRequest & "T821:" & shipTo.GetElementsByTagName("CountryCode")(0).InnerText & "|"                                                                        'Consignor Country Code
            strRequest = strRequest & "T822:" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "|"                                                                        'Consignor Zip Code
            strRequest = strRequest & "T823:" & shipTo.GetElementsByTagName("City")(0).InnerText & "|"                                                                           'Consignor Place
            strRequest = strRequest & "T853:ID-Nr.:|"                                                                                                                                     'labelling of ID-number
            'strRequest = strRequest & "T854:" & MyXml.GetElementsByTagName("PONo")(0).InnerText & "|"                                                                                     'Parcel ID-Number (Delivery/Invoice Number)
            strRequest = strRequest & "T859:Firma|"                                                                                                                                       'Consignee Address
            strRequest = strRequest & "T860:" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "|"                                                                        'consignee name 1
            strRequest = strRequest & "T861:" & shipFrom.GetElementsByTagName("Contact")(0).InnerText & "|"                                                                            'consignee name 2
            strRequest = strRequest & "T863:" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "|"                                                                       'consignee street and –house number
            strRequest = strRequest & "T864:" & shipFrom.GetElementsByTagName("City")(0).InnerText & "|"                                                                               'consignee place
            'GLS Customer ID
            strRequest = strRequest & "/////GLS/////"
            Dim clientSocket As System.Net.Sockets.TcpClient = New System.Net.Sockets.TcpClient()
            clientSocket.Connect(MyXml.GetElementsByTagName("IPaddress")(0).InnerText, MyXml.GetElementsByTagName("PortNo")(0).InnerText)

            Try
                Dim Result As String = ""
                Dim serverStream As NetworkStream = clientSocket.GetStream()
                Dim outStream As Byte() = System.Text.Encoding.GetEncoding("iso-8859-1").GetBytes(strRequest + "$")
                serverStream.Write(outStream, 0, outStream.Length)
                serverStream.Flush()

                Thread.Sleep(5000)

                Dim inStream As Byte() = New Byte(10025) {}
                serverStream.Read(inStream, 0, CInt(clientSocket.ReceiveBufferSize))
                Dim returndata As String = System.Text.Encoding.GetEncoding("iso-8859-1").GetString(inStream)
                Result = returndata

                Dim GLSResp As String() = Result.Split("|")
                If Result.Contains("RESULT:E002") Then
                    Try
                        ReturnGLSTrackID = Array.Find(GLSResp, Function(element) element.StartsWith("T520:", StringComparison.Ordinal)) 'GLS Track ID
                        If ReturnGLSTrackID IsNot Nothing Then
                            ReturnGLSTrackID = ReturnGLSTrackID.Replace("T520:", "")
                        End If
                        Dim Index As Integer = Result.LastIndexOf("^XZ")
                        Dim ZPLdata As String = Result.Substring(0, Index + 3)


                        ''Seperate the Return and Accept labels
                        Dim Arrlabeldata() As String
                        Arrlabeldata = Regex.Split(ZPLdata, "\~JO")
                        Dim Returnlabel As String = Arrlabeldata(0).ToString()
                        Dim Acceptlabel As String = Arrlabeldata(1).ToString()
                        Dim strExportFile As String = (labelpath & "Return_" & ReturnGLSTrackID & ".TXT")
                        Dim printstr As [String] = strExportFile
                        Try
                            Dim fileExists As Boolean = File.Exists(printstr)

                            Using writer As New StreamWriter(printstr, True)
                                If Not fileExists Then
                                    writer.WriteLine(Returnlabel)
                                End If
                            End Using

                        Catch ex As Exception

                        End Try

                        'Accept lable
                        Dim strExportFile1 As String = (labelpath & "Accept_" & ReturnGLSTrackID & ".TXT")
                        Dim Acceprintstr As [String] = strExportFile1
                        Try
                            Dim fileExists As Boolean = File.Exists(Acceprintstr)

                            Using writer As New StreamWriter(Acceprintstr, True)
                                If Not fileExists Then
                                    writer.WriteLine(Acceptlabel)
                                End If
                            End Using

                        Catch ex As Exception
                        End Try

                        If (ReturnGLSTrackID <> "") Then
                            returnTrak(Packcountno) = ReturnGLSTrackID
                        Else
                            ResultMs = ""
                            Dim Errmsg As String = Array.Find(GLSResp, Function(element) element.StartsWith("MSG:", StringComparison.Ordinal)) 'Outbound Sort flag
                            ' error message from carrier
                            Dim ErrorResponse As String = ""
                            ErrorResponse = ErrorResponse & "<Result>" & vbCrLf
                            ErrorResponse = ErrorResponse & "<Message_Type>Error</Message_Type>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>Error in Shipment Data</ErrorMessage>"
                            ErrorResponse = ErrorResponse & "</Result>"
                            ResultMs = ResultMs & ErrorResponse

                        End If
                    Catch ex As Exception

                    End Try
                Else
                    Dim Errmsg As String = Array.Find(GLSResp, Function(element) element.StartsWith("MSG:", StringComparison.Ordinal)) 'Outbound Sort flag
                    If Errmsg IsNot Nothing Then
                        Errmsg = Errmsg.Replace("MSG:", "")
                    End If
                    Dim ErrorResponse As String = ""
                    ResultMs = "'"
                    If Errmsg.ToUpper() = "Y" Then
                        Dim strErr As String = Array.Find(GLSResp, Function(element) element.StartsWith("T712:", StringComparison.Ordinal))
                        If strErr IsNot Nothing Then
                            strErr = strErr.Replace("T712:", "")
                        End If                                                ' error message from carrier

                        ErrorResponse = ErrorResponse & "<Result>" & vbCrLf
                        ErrorResponse = ErrorResponse & "<Message_Type>Error</Message_Type>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>" & strErr & "</ErrorMessage>"
                        ErrorResponse = ErrorResponse & "</Result>"
                        ResultMs = ResultMs & ErrorResponse
                    End If
                End If
            Catch ex As Exception
                Dim ErrorResponse As String = ""
                ResultMs = ""
                ErrorResponse = ErrorResponse & "<Result>" & vbCrLf
                ErrorResponse = ErrorResponse & "<Message_Type>Error</Message_Type>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>" & ex.Message & "</ErrorMessage>"
                ErrorResponse = ErrorResponse & "</Result>"
                ResultMs = ResultMs & ErrorResponse
            End Try
            '' Next
            If (returnTrak.Length = packagecount And returnTrak(0).ToString() <> "") Then
                ResultMs = ""
                ResultMs = "<Response>" & vbCrLf
                ResultMs = ResultMs & "<Result>" & vbCrLf
                ResultMs = ResultMs & "<Message_Type>SUCCESS</Message_Type>" + Environment.NewLine
                ResultMs = ResultMs & "<MasterTracking>" & returnTrak(0).ToString() & "</MasterTracking>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>0.00</TotalFreight>" & vbCrLf
                For p As Integer = 0 To packagecount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & returnTrak(p).ToString() & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<ReturnTrackingNumber>" & returnTrak(p).ToString() & "</ReturnTrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>0.00</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<DeliveryDate></DeliveryDate>" & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next
                ResultMs = ResultMs & "</Response>"
            End If

        Catch ex As Exception
            Dim sErrorMsg As String = ""
            ResultMs = ""
            ErrorResponse = ErrorResponse & "<Result>" & vbCrLf
            ErrorResponse = ErrorResponse & "<Message_Type>Error</Message_Type>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>" & ex.Message & "</ErrorMessage>"
            ErrorResponse = ErrorResponse & "</Result>"
            ResultMs = ResultMs & ErrorResponse
        End Try
        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & "Return_" & tar, True)
            sw.Write(ResultMs)
        End Using
        Return ResultMs
    End Function

    Private Function RemovesplCharacters(pstrDate As String) As String
        Dim str As String = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str & pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function

End Class

