Imports System.IO
Imports System.Text
Imports System.Net
Imports System.Xml
Imports System.Drawing.Printing
Imports System.Drawing.Imaging
Imports System.Drawing
Imports GenCode128

Public Class PITTOHIOFREIGHT_PROCESS
    Public UCC128Label As String = ""
    Dim quantity As String = ""
    Dim Tracking As String = ""
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Dim label_image_byte_code As String = ""

    Public ShipURL As String = ""
    Public RateURL As String = ""
    Public PickupURL As String = ""
    Public ProductionFlag As String = ""
    Dim org_label_image_byte_code As String = ""
    Dim org_bol_image_byte_code As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Dim Imagedata_Tags As String = ""
    Public labelurl() As String = Nothing
    Dim htmlbolurl As String = Nothing
    Public labelurldata As String = ""
    Public BOLDisable As String = ""
    Public Org_bol As String = ""
    Public Org_label As String = "YES"
    Public Carrier_BOL As String = "YES"
    Public CarrierBOLURL As String = ""
    Dim NoGenericLabel As String = ""
    Dim NoGenericBol As String = ""
    ' Dim objLog As New WriteLog()
    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Dim MyXml As New XmlDocument()
        MyXml.LoadXml(sxml)
        Dim myResponse As HttpWebResponse = Nothing
        Dim Result As [String], ResultXML As [String] = ""
        Dim RateQuery As [String] = ""
        Dim FreightCost As [String] = ""
        Dim strShipResult As [String] = ""
        Dim ReplyXML As String = Nothing
        Dim Org_bol As String = ""
        Dim Org_label As String = ""
        Dim Pickup_Call As String = ""

        Dim reqXML As New XmlDocument
        reqXML.LoadXml(sxml)


        Try
            NoGenericLabel = System.Configuration.ConfigurationManager.AppSettings("NoGenericLabel")
        Catch ex As Exception

        End Try
        If NoGenericLabel = "" Or NoGenericLabel = Nothing Then
            NoGenericLabel = ""
        End If
        Try
            NoGenericBol = System.Configuration.ConfigurationManager.AppSettings("NoGenericBol")
        Catch ex As Exception

        End Try
        If NoGenericBol = "" Or NoGenericBol = Nothing Then
            NoGenericBol = ""
        End If


        Try
            If MyXml.GetElementsByTagName("Org_label").Count > 0 Then
                Org_label = MyXml.GetElementsByTagName("Org_label")(0).InnerText
            End If
        Catch ex As Exception

        End Try
        Try
            If MyXml.GetElementsByTagName("Org_bol").Count > 0 Then
                Org_bol = MyXml.GetElementsByTagName("Org_bol")(0).InnerText
            End If
        Catch ex As Exception

        End Try
        Try
            If MyXml.GetElementsByTagName("PICKUP").Count > 0 Then
                Pickup_Call = MyXml.GetElementsByTagName("PICKUP")(0).InnerText
            End If
        Catch ex As Exception

        End Try

        Try
            RateURL = MyXml.GetElementsByTagName("RateURL")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            If RateURL = "" Then
                RateURL = System.Configuration.ConfigurationManager.AppSettings("XPITTOHIO")
            End If
        Catch ex As Exception
            RateURL = ""
        End Try

        If RateURL = "" Or RateURL Is Nothing Then
            RateURL = "http://works.pittohio.com/mypittohio/b2bratecalc.asp?"
        End If

        Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(reqXML.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(reqXML.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim Origin As New XmlDocument
            Try
                Origin.LoadXml(reqXML.GetElementsByTagName("Origin")(0).OuterXml)
            Catch ex As Exception

            End Try
            Dim SoldTo As New XmlDocument
            Try
                SoldTo.LoadXml(reqXML.GetElementsByTagName("SoldTo")(0).OuterXml)
            Catch ex As Exception

            End Try
            Dim PaymentXml As New XmlDocument
            PaymentXml.LoadXml(reqXML.GetElementsByTagName("Paymentinformation")(0).OuterXml)
            Dim PicupXml As New XmlDocument
            Try
                PicupXml.LoadXml(reqXML.GetElementsByTagName("PickupInformation")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim IntXml As New XmlDocument
            Try
                IntXml.LoadXml(reqXML.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim SplServicesXml As New XmlDocument
            Try
                SplServicesXml.LoadXml(reqXML.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim FreightShipDetailxml As New XmlDocument
            Try
                FreightShipDetailxml.LoadXml(reqXML.GetElementsByTagName("FreightShipmentDetail")(0).OuterXml)
            Catch ex As Exception

            End Try

            Try
                ProductionFlag = MyXml.GetElementsByTagName("ProductionFlag")(0).InnerText
            Catch ex As Exception
            End Try

            Dim Packlist As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
            Try
                Dim Accessorialist As XmlNodeList = reqXML.SelectNodes("Request/Accessorials")
            Catch ex As Exception

            End Try
            Dim trackingno As [String]() = New [String](Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}


            RateQuery = "uid=" & MyXml.GetElementsByTagName("UserID")(0).InnerText & "&"
            RateQuery = RateQuery & "pwd=" & MyXml.GetElementsByTagName("Password")(0).InnerText & "&"
            RateQuery = RateQuery & "shipcity=" & removespecialcharacters(shipFrom.GetElementsByTagName("City")(0).InnerText) & "&"
            RateQuery = RateQuery & "shipstate=" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "&"
            RateQuery = RateQuery & "shipzip=" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "&"


            RateQuery = RateQuery & "conscity=" & removespecialcharacters(shipTo.GetElementsByTagName("City")(0).InnerText) & "&"
            RateQuery = RateQuery & "consstate=" & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "&"
            RateQuery = RateQuery & "conszip=" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "&"

            Dim PayTerms As String = ""
            Try
                If PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "SENDER" Then
                    PayTerms = "P"
                ElseIf PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "RECIPIENT" Then
                    PayTerms = "I"
                ElseIf PaymentXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "THIRDPARTY" Then
                    PayTerms = "3"
                Else
                    PayTerms = "P"

                End If
            Catch ex As Exception
                PayTerms = "P"
            End Try
            RateQuery = RateQuery & "PayTerms=" & PayTerms & "&"
            RateQuery = RateQuery & "ShipDate=" & MyXml.GetElementsByTagName("ShipDate")(0).InnerText & "&"
            Try

                Dim itemno As Integer = 1
                For itemcount As Integer = 0 To Packlist.Count - 1
                    RateQuery = RateQuery & "Weight" & itemno & "="
                    RateQuery = RateQuery + MyXml.GetElementsByTagName("WeightValue")(itemcount).InnerText + "&"
                    RateQuery = RateQuery & "Class" & itemno & "="
                    RateQuery = RateQuery + MyXml.GetElementsByTagName("Class")(itemcount).InnerText + "&"
                    itemno += 1
                Next
            Catch ex As Exception
            End Try
            Dim acceres = ""
            Try
                If MyXml.GetElementsByTagName("CodAmount")(0).InnerText <> "" Then
                    RateQuery = RateQuery & "cod=" & MyXml.GetElementsByTagName("Cod")(0).InnerText & "&"
                End If
            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("ConstructionSiteDel")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_CSD=Y&"
                End If
            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("ConventionSiteDel")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_CNV=Y&"
                End If
            Catch ex As Exception

            End Try



            Try
                If MyXml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y") Or MyXml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("T") Then
                    ' If MyXml.GetElementsByTagName("HazardousMaterial")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_HAZ=Y&"
                End If
            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("HeatTrack")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_DNF=Y&"
                End If
            Catch ex As Exception

            End Try


            Try
                If MyXml.GetElementsByTagName("HeatTrackProtectFromFreeze")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_PFF=Y&"
                End If

            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("HolidayDelCharge")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_HOL=Y&"
                End If


            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_IDL=Y&"
                End If
            Catch ex As Exception

            End Try

            Try

                If MyXml.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_LGD=Y&"
                End If
            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_LAD=Y&"
                End If
            Catch ex As Exception

            End Try
            Try

                If MyXml.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_LAP=Y&"
                End If


            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("MineSiteDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_MSD=Y&"
                End If
            Catch ex As Exception

            End Try
            Try
                If MyXml.GetElementsByTagName("DeliveryNotification")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_MNC=Y&"
                End If
            Catch ex As Exception

            End Try
            '' longest dimension 
            'Dim dblDim As [Double] = 0.0
            'Try
            '    dblDim = Convert.ToDouble(reqXML.GetElementsByTagName("Length")(0).InnerText.ToString().Trim())
            '    dblDim = Math.Ceiling(dblDim / 12)
            'Catch ex As Exception

            'End Try
            'Try
            '    If MyXml.GetElementsByTagName("OverLength")(0).InnerText.ToUpper() = "TRUE" And dblDim >= 8 Then
            '        RateQuery = RateQuery & "Acc_OVR=Y&"
            '        RateQuery = RateQuery & "frtlen=" & dblDim & "&"
            '    End If
            'Catch ex As Exception

            'End Try
            'Try
            '    If MyXml.GetElementsByTagName("OverLength")(0).InnerText.ToUpper() = "TRUE" Then
            '        RateQuery = RateQuery & "Acc_OVR=Y&"
            '    End If
            'Catch ex As Exception
            'End Try

            ' longest dimension 

            Dim Noofitems As Integer = 1
            Dim dblTDim As [Double] = 8
            Try
                Dim packnodelist1 As XmlNodeList = reqXML.SelectNodes("Request/Packagedetails")
                If reqXML.GetElementsByTagName("OverLength")(0).InnerText.ToUpper.ToString() = "TRUE" Then
                    For i As Integer = 0 To packnodelist1.Count - 1
                        Noofitems = packnodelist1(i).SelectSingleNode("NumberOfBoxes").InnerText
                        Dim dblDim As [Double] = 0.0
                        dblDim = Convert.ToDouble(packnodelist1(i).SelectSingleNode("Length").InnerText.ToString().Trim()) ' * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Width").InnerText.ToString().Trim()) * Convert.ToDouble(packnodelist1(0).SelectSingleNode("Height").InnerText.ToString().Trim())
                        dblDim = dblDim / 12
                        dblDim = Noofitems * (dblDim)
                        dblDim = Math.Ceiling(dblDim).ToString()
                        If dblDim > dblTDim Then
                            dblTDim = dblDim
                        End If
                    Next
                    If dblTDim >= 8 Then
                        RateQuery = RateQuery & "Acc_OVR=Y&"
                        RateQuery = RateQuery & "frtlen=" & dblTDim & "&"
                    End If
                End If

            Catch ex As Exception

            End Try

            Try
                If MyXml.GetElementsByTagName("PublicSelfStorage")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_PSS=Y&"
                End If
            Catch ex As Exception
            End Try
            Try
                If MyXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_RES=Y&"
                End If
            Catch ex As Exception
            End Try
            Try
                If MyXml.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_REP=Y&"
                End If
            Catch ex As Exception
            End Try

            Try
                If MyXml.GetElementsByTagName("ConstructionSideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "Acc_REP=Y&"
                End If
            Catch ex As Exception
            End Try

            If ProductionFlag.ToUpper = "TRUE" Or tar.ToUpper.Contains("TRUE") Then
                RateQuery = RateQuery & "test=N&"
            Else
                RateQuery = RateQuery & "test=Y&"
            End If
            Try
                If MyXml.GetElementsByTagName("POGLFlag")(0).InnerText.ToUpper() = "TRUE" Then
                    RateQuery = RateQuery & "POGL=Y"
                End If
            Catch ex As Exception
            End Try

            ' objLog.ECSLog(RateURL & RateQuery, "Request_PITTOHIO_Shiprate " & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".TXT")

            Try
                Dim myRequest As HttpWebRequest = DirectCast(HttpWebRequest.Create(RateURL & RateQuery), HttpWebRequest)
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "GET"
                myRequest.ContentType = "application/x-www-form-urlencoded"
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim readStream As New StreamReader(ReceiveStream)
                Result = readStream.ReadToEnd()
                Dim MyXMLDocument As New System.Xml.XmlDocument()
                MyXMLDocument.LoadXml(Result)
                '     objLog.ECSLog(RateURL & RateQuery, "Response_PITTOHIO_Shiprate" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".xml")
                Try
                    If MyXMLDocument.GetElementsByTagName("B2BRateCalc")(0).InnerText <> "" Then
                        ' System.Xml.XmlNodeList xmlnode = default(System.Xml.XmlNodeList);
                        Dim FreightXML As XmlNodeList = MyXMLDocument.SelectNodes("B2BRateCalc/Error")
                        If FreightXML.Count > 0 Then
                            strShipResult = ""
                            strShipResult = "<ShipResult>" & Environment.NewLine
                            strShipResult = strShipResult & "<Carrier>PITTOHIO</Carrier>"
                            strShipResult = strShipResult & "<Error>"
                            strShipResult = strShipResult & "<ErrorMessage>"
                            strShipResult = strShipResult & FreightXML(0).SelectSingleNode("ErrorMessage").InnerText
                            strShipResult = strShipResult & "</ErrorMessage>" + Environment.NewLine
                            strShipResult = strShipResult & "</Error>"
                            strShipResult = strShipResult & "</ShipResult>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(strShipResult)
                            End Using
                            Return ""
                        Else

                            FreightCost = MyXMLDocument.GetElementsByTagName("TotalCharges")(0).InnerText
                            Dim BOLResult As String = ""
                            Dim bolid As String = ""
                            If tar.ToUpper.Contains("ORGINBOL") Or Carrier_BOL.ToUpper.Contains("YES") Then
                                Try
                                    BOLResult = ProcessPITTOHIOBOL(sxml, tar)
                                    Dim MyXMLDocument1 As New System.Xml.XmlDocument()
                                    MyXMLDocument.LoadXml(BOLResult)
                                    Dim BolXML As XmlNodeList = MyXMLDocument.SelectNodes("ShipResult/Error")
                                    If BolXML.Count > 0 Then
                                        strShipResult = ""
                                        strShipResult = "<ShipResult>" & Environment.NewLine
                                        strShipResult = strShipResult & "<Carrier>PITTOHIO</Carrier>"
                                        strShipResult = strShipResult & "<Error>"
                                        strShipResult = strShipResult & "<ErrorMessage>"
                                        strShipResult = strShipResult & BolXML(0).SelectSingleNode("ErrorMessage").InnerText
                                        strShipResult = strShipResult & "</ErrorMessage>" + Environment.NewLine
                                        strShipResult = strShipResult & "</Error>"
                                        strShipResult = strShipResult & "</ShipResult>"
                                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                            sw.Write(strShipResult)
                                        End Using
                                        Return ""
                                    Else
                                        bolid = MyXMLDocument.GetElementsByTagName("BillOfLadingId")(0).InnerText
                                    End If
                                Catch ex As Exception
                                    strShipResult = ""
                                    strShipResult = "<ShipResult>" & Environment.NewLine
                                    strShipResult = strShipResult & "<Carrier>PITTOHIO</Carrier>"
                                    strShipResult = strShipResult & "<Error>"
                                    strShipResult = strShipResult & "<ErrorMessage>"
                                    strShipResult = strShipResult & ex.Message.ToString
                                    strShipResult = strShipResult & "</ErrorMessage>" + Environment.NewLine
                                    strShipResult = strShipResult & "</Error>"
                                    strShipResult = strShipResult & "</ShipResult>"
                                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                        sw.Write(strShipResult)
                                    End Using
                                    Return ""
                                End Try
                            End If
                            Dim strLTLTrackno As String = ""
                            Try
                                strLTLTrackno = MyXml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
                            Catch ex As Exception
                            End Try
                            If strLTLTrackno = "" Then
                                strLTLTrackno = bolid
                            End If
                            If strLTLTrackno = "" Then
                                strLTLTrackno = removespecialcharacters(System.DateTime.Now.ToString("MM-dd-yyyy HHmm : ss.ff"))
                            End If
                            Try
                                ReDim Preserve labelurl(trackingno.Length - 1)
                            Catch ex As Exception

                            End Try

                            ReplyXML = ReplyXML & "<Response>" + Environment.NewLine
                            ReplyXML = ReplyXML & "<SIN>" & strLTLTrackno & "</SIN>" + Environment.NewLine
                            ReplyXML = ReplyXML & "<TotalFreight>" & FreightCost & "</TotalFreight>" + Environment.NewLine
                            ReplyXML = ReplyXML & "<TotalDiscountedFreight>" & FreightCost & "</TotalDiscountedFreight>" + Environment.NewLine

                            For pakcount As Integer = 0 To Packlist.Count - 1
                                ReplyXML = ReplyXML & "<Package>" + Environment.NewLine
                                ReplyXML = ReplyXML & "<TrackingNumber>" & strLTLTrackno & "</TrackingNumber>"
                                ReplyXML = ReplyXML & "<TotalFreight>0.00</TotalFreight>"
                                ReplyXML = ReplyXML & "<TotalDiscountedFreight>0.00</TotalDiscountedFreight>"
                                ReplyXML = ReplyXML & "</Package>" + Environment.NewLine
                            Next
                            If tar.Contains("XCARRIER") Then
                                'XFORMSANDLABELS
                                ReplyXML = ReplyXML & "<XFORMSANDLABELS>"
                                Try
                                    If NoGenericLabel.ToUpper() = "TRUE" Then
                                    ElseIf labelurl Is Nothing Then
                                    Else
                                        Try
                                            labelurldata = ""
                                            labelurldata = ""
                                            labelurldata = "<DOCUMENT>"
                                            labelurldata = labelurldata & "<PROVIDER>PITTOHIO</PROVIDER>"
                                            labelurldata = labelurldata & "<DOCUMENTTYPE>Label</DOCUMENTTYPE>"
                                            labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>PITTOHIO Label</DOCUMENTDESCRIPTION>"
                                            labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>" & labelurl.Length & "</NUMBEROFDOCUMENTS>"
                                            For x As Integer = 0 To labelurl.Length - 1
                                                labelurldata = labelurldata & "<DOCUMENTURL>" & labelurl(x) & "</DOCUMENTURL>"
                                            Next
                                            labelurldata = labelurldata & "</DOCUMENT>"
                                        Catch ex As Exception
                                            labelurldata = ""
                                        End Try
                                        ReplyXML = ReplyXML & labelurldata
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    labelurldata = ""
                                    If tar.ToUpper.Contains("ORGINBOL") Or Carrier_BOL.ToUpper.Contains("YES") Then
                                        labelurldata = ""
                                        labelurldata = "<DOCUMENT>"
                                        labelurldata = labelurldata & "<PROVIDER>PITTOHIO</PROVIDER>"
                                        labelurldata = labelurldata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                                        labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>BOL</DOCUMENTDESCRIPTION>"
                                        labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                                        labelurldata = labelurldata & "<DOCUMENTURL>" & CarrierBOLURL & "</DOCUMENTURL>"
                                        labelurldata = labelurldata & "</DOCUMENT>"
                                    ElseIf NoGenericBol.ToUpper() = "TRUE" Then
                                    ElseIf htmlbolurl Is Nothing Then
                                    Else
                                        labelurldata = ""
                                        labelurldata = "<DOCUMENT>"
                                        labelurldata = labelurldata & "<PROVIDER>GENERIC</PROVIDER>"
                                        labelurldata = labelurldata & "<DOCUMENTTYPE>Form</DOCUMENTTYPE>"
                                        labelurldata = labelurldata & "<DOCUMENTDESCRIPTION>BOL</DOCUMENTDESCRIPTION>"
                                        labelurldata = labelurldata & "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                                        labelurldata = labelurldata & "<DOCUMENTURL>" & htmlbolurl & "</DOCUMENTURL>"
                                        labelurldata = labelurldata & "</DOCUMENT>"
                                    End If
                                    ReplyXML = ReplyXML + labelurldata
                                Catch ex As Exception
                                    labelurldata = ""
                                End Try
                                ReplyXML = ReplyXML & "</XFORMSANDLABELS>"
                            Else
                                If Org_label.ToUpper = "YES" Then
                                    ReplyXML = ReplyXML & label_image_byte_code
                                End If
                                If Org_bol.ToUpper = "YES" Then
                                    ReplyXML = ReplyXML & org_bol_image_byte_code
                                End If
                                ReplyXML = ReplyXML & Imagedata_Tags
                            End If
                            '  ReplyXML = ReplyXML & "<BOLUrl></BOLUrl>"
                            ReplyXML = ReplyXML + "</Response>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ReplyXML)
                            End Using
                            Return ""
                        End If
                    End If

                Catch webExcp As System.Net.WebException
                    Dim response As HttpWebResponse = webExcp.Response
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        strShipResult = ""
                        '    objLog.ECSLog(RateURL & RateQuery, "Response_PITTOHIO_Shiprate" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".xml")
                        strShipResult = "<ShipResult>" & Environment.NewLine
                        strShipResult = strShipResult & "<Carrier>PITTOHIO</Carrier>"
                        strShipResult = strShipResult & "<Error>"
                        strShipResult = strShipResult & "<ErrorMessage>"
                        strShipResult = strShipResult & "BAD Request"
                        strShipResult = strShipResult & "</ErrorMessage>" + Environment.NewLine
                        strShipResult = strShipResult & "</Error>"
                        strShipResult = strShipResult & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(strShipResult)
                        End Using
                        Return ""

                    End Using
                End Try
            Catch ex As Exception
                strShipResult = ""
                strShipResult = "<ShipResult>" & Environment.NewLine
                strShipResult = strShipResult & "<Carrier>PITTOHIO</Carrier>"
                strShipResult = strShipResult & "<Error>"
                strShipResult = strShipResult & "<ErrorMessage>"
                strShipResult = strShipResult & ex.Message.ToString()
                strShipResult = strShipResult & "</ErrorMessage>" + Environment.NewLine
                strShipResult = strShipResult & "</Error>"
                strShipResult = strShipResult & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strShipResult)
                End Using
                Return ""
            End Try
        Catch ex As Exception
            strShipResult = ""
            strShipResult = "<ShipResult>" & Environment.NewLine
            strShipResult = strShipResult & "<Carrier>PITTOHIO</Carrier>"
            strShipResult = strShipResult & "<Error>"
            strShipResult = strShipResult & "<ErrorMessage>"
            strShipResult = strShipResult & ex.Message.ToString()
            strShipResult = strShipResult & "</ErrorMessage>" + Environment.NewLine
            strShipResult = strShipResult & "</Error>"
            strShipResult = strShipResult & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strShipResult)
            End Using
            Return ""
        End Try
        Return strShipResult

    End Function





    Private Sub PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer)

        Dim spath As [String]
        Dim MyXml As New XmlDocument

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        spath = labelpath
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".JPG"
        Dim strExportFile As String = (spath & sTrackNo & "_" + Palletno.ToString() & ".JPG")
        'String destFile = (spath + (sTrackNo + ".jpg"));
        Dim img As Bitmap
        'img = createBarcode(sTrackNo)
        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

        Dim bmpImage As New Bitmap(1, 1)

        Dim MySmallFont As New Font("Zurich LtCn BT", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyMediumFont As New Font("Zurich LtCn BT", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyHeaderFont As New Font("Zurich LtCn BT", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyHeaderFontTop As New Font("Zurich LtCn BT", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyFont As New Font("Zurich LtCn BT", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim MyHeaderFontDG As New Font("Zurich LtCn BT", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        ' // Create the bmpImage again with the correct size for the text and font.
        bmpImage = New Bitmap(bmpImage, New Size(800, 1000))
        ' // Add the colors to the new bitmap. 
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 799, 999))
        MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText + " LTL", MyHeaderFontTop, New SolidBrush(Color.Black), 30, 20)
        Dim pal2 As Integer
        pal2 = Palletno + 1

        MyGraphics.DrawString(((pal2.ToString) + (" of " + (TotalPallets.ToString))), MyHeaderFont, New SolidBrush(Color.Black), 650, 20)
        MyGraphics.DrawLine(mypen, 0, 70, 800, 70)
        MyGraphics.DrawString("Shipper", MyHeaderFont, New SolidBrush(Color.Black), 20, 100)
        Dim shipdate As DateTime = Convert.ToDateTime(MyXml.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
        MyGraphics.DrawString(("Ship Date  " + shipdate.ToString("MM/dd/yyyy")), MyMediumFont, New SolidBrush(Color.Black), 500, 100)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 130)

        'Refference fields

        'MyGraphics.DrawString(("Ref 1  " + Req["TxtPono"].ToString()), MyMediumFont, new SolidBrush(Color.Black), 500, 130);
        'MyGraphics.DrawString(("Ref 2  " + SetMiscValue("MiscField2Value")), MyMediumFont, new SolidBrush(Color.Black), 500, 160);




        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 160)

        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 190)
        ' MyGraphics.DrawString("Customer Reference  " + Req["TxtPono"], MyMediumFont, new SolidBrush(Color.Black), 500, 190);
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 220)
        MyGraphics.DrawString((shipFrom.GetElementsByTagName("City")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipFrom.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipFrom.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 20, 250)
        MyGraphics.DrawLine(mypen, 0, 290, 800, 290)
        MyGraphics.DrawString("Ship To", MyHeaderFont, New SolidBrush(Color.Black), 20, 310)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 340)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 370)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 400)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 430)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 460)
        MyGraphics.DrawString((shipTo.GetElementsByTagName("City")(0).InnerText + (" " + (shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipTo.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 20, 490)
        MyGraphics.DrawLine(mypen, 0, 530, 800, 530)
        MyGraphics.DrawString("Shipping Notes ", MySmallFont, New SolidBrush(Color.Black), 20, 550)

        MyGraphics.DrawString("PO #", MySmallFont, New SolidBrush(Color.Black), 20, 550)

        Try
            Dim sdggoodsnote As String = ""
            Dim sdggoods As String = ""
            ' MyGraphics.DrawString(MyXml.GetElementsByTagName("DGgoodschk")[0].InnerText, MyHeaderFont, new SolidBrush(Color.Black), 240, 500);
            If MyXml.GetElementsByTagName("DGgoodschk")(0).InnerText = "True" Then
                sdggoods = "DG"
                MyGraphics.DrawString(sdggoods, MyHeaderFont, New SolidBrush(Color.Black), 240, 550)
                If MyXml.GetElementsByTagName("DGgoodsNote")(0).InnerText <> "" Then
                    sdggoodsnote = MyXml.GetElementsByTagName("DGgoodsNote")(0).InnerText
                    MyGraphics.DrawString(sdggoodsnote, MyHeaderFontDG, New SolidBrush(Color.Black), 20, 580)
                End If


            End If
        Catch ex As Exception
        End Try

        ' MyGraphics.DrawString("", MyFont, new SolidBrush(Color.Black), 20, 570);
        MyGraphics.DrawLine(mypen, 0, 640, 800, 640)
        'MyGraphics.DrawString("Bill of Lading ", MyHeaderFont, new SolidBrush(Color.Black), 50, 670);
        'MyGraphics.DrawString(sBolNo, MyHeaderFont, new SolidBrush(Color.Black), 200, 670);

        MyGraphics.DrawString("Pro Number", MyHeaderFont, New SolidBrush(Color.Black), 50, 700)
        MyGraphics.DrawString(sTrackNo, MyHeaderFont, New SolidBrush(Color.Black), 240, 700)

        MyGraphics.DrawLine(mypen, 0, 740, 800, 740)
        If sTrackNo.Length < 10 Then
            '  MyGraphics.DrawString(sTrackNo, MyHeaderFont, new SolidBrush(Color.Black), 240, 870);
            MyGraphics.DrawImage(img, 140, 770, 550, 200)
        Else
            '   MyGraphics.DrawString(sTrackNo, MyHeaderFont, new SolidBrush(Color.Black), 240, 870);
            MyGraphics.DrawImage(img, 100, 750, 650, 220)
        End If
        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(700, 1100, Nothing, System.IntPtr.Zero)
        thimg.Save(strExportFile, ImageFormat.Jpeg)
        thimg.Dispose()

        Try

            Dim bm As Image = Image.FromFile(strExportFile)
            'Dim bm As System.Web.UI.WebControls.Image = System.Web.UI.WebControls.Image.FromFile(strExportFile)
            Dim ms_Final As New MemoryStream

            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
            Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
            Dim finalImageBytes() As Byte = ms_Final.ToArray
            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
            label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
            'response = response & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
            bm.Dispose()
            ms_Final.Dispose()
        Catch ex As Exception

        End Try
        Try
            Try
                bmpImage.Dispose()
            Catch ex As Exception
            End Try

            printstr = strExportFile
            Dim sPrinterID As String = ""
            Try
                sPrinterID = MyXml.GetElementsByTagName("PRINTERID")(0).InnerText
            Catch ex As Exception

            End Try
            If Not sPrinterID Is Nothing Then

                carrier = "PITTOHIO"
                Try
                    printstr = strExportFile
                    Using PrintDocument2 As New Printing.PrintDocument
                        AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID ' printerid
                        Try
                            PrintDocument2.Print()
                        Catch ex As Exception
                        End Try

                    End Using
                Catch ex As Exception
                End Try
            End If
        Catch ex As Exception
            PrintDocument2.Dispose()
        End Try
        PrintDocument2.Dispose()




    End Sub


    Public Function createBarcode(ByVal TrackingNo As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.Linear.Linear

        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap
        barcode = DirectCast(temp, Image)

        b.Data = TrackingNo

        b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128

        Try
            'If type <> BarcodeLib.TYPE.UNSPECIFIED Then
            '    barcode = b.Encode(type, TrackingNo, Color.Black, Color.White)
            'End If
            'generate the label with the data below the image
            'barcode = b.Generate_Labels(barcode)
            'b.SaveImage(spath, BarcodeLib.SaveTypes.JPG)
            barcode = b.drawBarcode()
        Catch ex As Exception
        End Try

        Return barcode
    End Function
    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        e.Graphics.DrawImage(im, 0, 0, 390, CInt(labellength))
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub

    Public Function GetURLDataBin(ByVal URL As String,
      Optional ByRef UserName As String = "",
      Optional ByRef Password As String = "") As Byte()
        Dim Req As HttpWebRequest
        Dim SourceStream As System.IO.Stream
        Dim Response As HttpWebResponse
        Dim TempStream As New MemoryStream
        Try
            'create a web request to the URL   
            Req = HttpWebRequest.Create(URL)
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
        Finally
        End Try
        Return TempStream.ToArray()
    End Function
    Public Function ProcessPITTOHIOBOL(ByVal sxml As String, ByVal tar As String) As String
        Dim strBOLURL As String = ""
        Dim strBOLDownloadURL As String = ""
        Dim BOLFileName As String = ""
        Dim BillOfLadingId As String = ""
        Dim MyXml As New XmlDocument()
        MyXml.LoadXml(sxml)


        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)

        Dim shipto As New XmlDocument
        shipto.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)

        Dim payment As New XmlDocument
        Try
            payment.LoadXml(MyXml.GetElementsByTagName("Paymentinformation")(0).OuterXml)
        Catch ex As Exception
        End Try

        If strBOLURL = "" Then
            strBOLURL = "https://works.pittohio.com/WebServices/RestServices/api/B2BBillOfLading/PostBol?"
        End If


        If strBOLDownloadURL = "" Then
            strBOLDownloadURL = "https://works.pittohio.com/WebServices/RestServices/api/B2BBillOfLading/pdf/"
        End If

        Dim ShipQuery As String = ""

        Dim strPaymentType As String = ""
        Try
            strPaymentType = MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper()
        Catch ex As Exception

        End Try

        ShipQuery = ShipQuery & "<BillOfLadingParams xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"">" & vbCrLf
        'ShipQuery = ShipQuery & "<soapenv:Header>" & vbCrLf
        'ShipQuery = ShipQuery & "<dat:MessageId/>" & vbCrLf
        'ShipQuery = ShipQuery & "<dat:AuthenticationTicket>" & AuthenticationTicket & "</dat:AuthenticationTicket>" & vbCrLf

        ShipQuery = ShipQuery & "<EmailAddress>" & MyXml.GetElementsByTagName("UserID")(0).InnerText & "</EmailAddress>" & vbCrLf
        ShipQuery = ShipQuery & "<Password>" & MyXml.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbCrLf


        ' ShipQuery = ShipQuery & "</soapenv:Header>" & vbCrLf
        '  ShipQuery = ShipQuery & "<soapenv:Body>" & vbCrLf


        ShipQuery = ShipQuery & "<BillOfLading>" & vbCrLf

        ShipQuery = ShipQuery & "<ShipperName>" & shipFrom.GetElementsByTagName("CompanyName")(0).InnerText & "</ShipperName>" & vbCrLf
        ShipQuery = ShipQuery & "<ShipperAddress>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</ShipperAddress>" & vbCrLf
        ShipQuery = ShipQuery & "<ShipperAddress2>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</ShipperAddress2>" & vbCrLf
        'ShipQuery = ShipQuery & "<cen:Address3>" & removeSplcharactersXML(GetExactString(shipTo.GetElementsByTagName("StreetLine3")(0).InnerText, 30)) & "</cen:Address3>" & vbCrLf
        ' ShipQuery = ShipQuery & "<cen:AddressType>Receiver</cen:AddressType>" & vbCrLf
        'ShipQuery = ShipQuery & "<cen:CellPhone>" & GetExactString(shipTo.GetElementsByTagName("Phone")(0).InnerText, 15) & "</cen:CellPhone>" & vbCrLf
        ShipQuery = ShipQuery & "<ShipperCity>" & shipFrom.GetElementsByTagName("City")(0).InnerText & "</ShipperCity>" & vbCrLf
        ShipQuery = ShipQuery & "<ShipperState>" & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</ShipperState>" & vbCrLf
        ShipQuery = ShipQuery & "<ShipperZip>" & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText & "</ShipperZip>" & vbCrLf
        ShipQuery = ShipQuery & "<ShipperContactPhone>" & shipFrom.GetElementsByTagName("Phone")(0).InnerText & "</ShipperContactPhone>" & vbCrLf
        ShipQuery = ShipQuery & "<ShipperContactFax></ShipperContactFax>" & vbCrLf
        ShipQuery = ShipQuery & "<ShipperContactEmail>" & shipFrom.GetElementsByTagName("Email")(0).InnerText & "</ShipperContactEmail>" & vbCrLf
        ShipQuery = ShipQuery & "<ShipperContactName>" & shipFrom.GetElementsByTagName("Contact")(0).InnerText & "</ShipperContactName>" & vbCrLf
        ShipQuery = ShipQuery & "<ConsigneeName>" & shipto.GetElementsByTagName("CompanyName")(0).InnerText & "</ConsigneeName>" & vbCrLf
        ShipQuery = ShipQuery & "<ConsigneeAddress>" & shipto.GetElementsByTagName("StreetLine1")(0).InnerText & "</ConsigneeAddress>" & vbCrLf
        ShipQuery = ShipQuery & "<ConsigneeAddress2>" & shipto.GetElementsByTagName("StreetLine2")(0).InnerText & "</ConsigneeAddress2>" & vbCrLf
        ShipQuery = ShipQuery & "<ConsigneeCity>" & shipto.GetElementsByTagName("City")(0).InnerText & "</ConsigneeCity>" & vbCrLf
        ShipQuery = ShipQuery & "<ConsigneeState>" & shipto.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</ConsigneeState>" & vbCrLf
        ShipQuery = ShipQuery & "<ConsigneeZip>" & shipto.GetElementsByTagName("PostalCode")(0).InnerText & "</ConsigneeZip>" & vbCrLf

        ShipQuery = ShipQuery & "<ConsigneeContactPhone>" & shipto.GetElementsByTagName("Phone")(0).InnerText & "</ConsigneeContactPhone>" & vbCrLf
        ShipQuery = ShipQuery & "<ConsigneeContactFax></ConsigneeContactFax>" & vbCrLf
        ShipQuery = ShipQuery & "<ConsigneeContactEmail>" & shipto.GetElementsByTagName("Email")(0).InnerText & "</ConsigneeContactEmail>" & vbCrLf
        ShipQuery = ShipQuery & "<ConsigneeContactName>" & shipto.GetElementsByTagName("Contact")(0).InnerText & "</ConsigneeContactName>" & vbCrLf

        If strPaymentType.ToUpper.Contains("THIRD") Then
            ShipQuery = ShipQuery & "<ThirdPartyName>" & payment.GetElementsByTagName("CompanyName")(0).InnerText & "</ThirdPartyName>" & vbCrLf
            ShipQuery = ShipQuery & "<ThirdPartyAddress>" & payment.GetElementsByTagName("StreetLine1")(0).InnerText & "</ThirdPartyAddress>" & vbCrLf
            ShipQuery = ShipQuery & "<ThirdPartyAddress2>" & payment.GetElementsByTagName("StreetLine2")(0).InnerText & "</ThirdPartyAddress2>" & vbCrLf
            ShipQuery = ShipQuery & "<ThirdPartyCity>" & payment.GetElementsByTagName("City")(0).InnerText & "</ThirdPartyCity>" & vbCrLf
            ShipQuery = ShipQuery & "<ThirdPartyState>" & payment.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "</ThirdPartyState>" & vbCrLf
            ShipQuery = ShipQuery & "<ThirdPartyZip>" & payment.GetElementsByTagName("PostalCode")(0).InnerText & "</ThirdPartyZip>" & vbCrLf
            ShipQuery = ShipQuery & "<ThirdPartyContactPhone></ThirdPartyContactPhone>" & vbCrLf
            ShipQuery = ShipQuery & "<ThirdPartyContactFax></ThirdPartyContactFax>" & vbCrLf
            ShipQuery = ShipQuery & "<ThirdPartyContactEmail></ThirdPartyContactEmail>" & vbCrLf
            ShipQuery = ShipQuery & "<ThirdPartyContactName></ThirdPartyContactName>" & vbCrLf
        End If
        ShipQuery = ShipQuery & "<SpecialInstructions></SpecialInstructions>" & vbCrLf

        ShipQuery = ShipQuery & "<BolNumber></BolNumber>" & vbCrLf
        ShipQuery = ShipQuery & "<PoNumber>" & MyXml.GetElementsByTagName("PoNumber")(0).InnerText & "</PoNumber>" & vbCrLf
        '  ShipQuery = ShipQuery & "<EmergencyContactInfo>" & PWC.GetElementsByTagName("EmergencyContactInfo")(0).InnerText & "</EmergencyContactInfo>" & vbCrLf
        ShipQuery = ShipQuery & "<RequesterName>" & shipto.GetElementsByTagName("Contact")(0).InnerText & "</RequesterName>" & vbCrLf
        ShipQuery = ShipQuery & "<RequesterPhone>" & shipto.GetElementsByTagName("Phone")(0).InnerText & "</RequesterPhone>" & vbCrLf
        ShipQuery = ShipQuery & "<RequesterEmail>" & shipto.GetElementsByTagName("Email")(0).InnerText & "</RequesterEmail>" & vbCrLf
        If strPaymentType = "SENDER" Or strPaymentType = "PREPAID" Then
            ShipQuery = ShipQuery & "<RequesterRole>SHIPPER</RequesterRole>" & vbCrLf
        Else
            ShipQuery = ShipQuery & "<RequesterRole>CONSIGNEE</RequesterRole>" & vbCrLf
        End If
        If strPaymentType = "SENDER" Or strPaymentType = "PREPAID" Then
            ShipQuery = ShipQuery & "<PaymentTerms>PPD</PaymentTerms>" & vbCrLf
        ElseIf strPaymentType = "RECIPIENT" Or strPaymentType = "COLLECT" Then
            ShipQuery = ShipQuery & "<PaymentTerms>COL</PaymentTerms>" & vbCrLf
        Else
            ShipQuery = ShipQuery & "<PaymentTerms>NA</PaymentTerms>" & vbCrLf
        End If
        ' ShipQuery = ShipQuery & "<PaymentTerms>" & shipto.GetElementsByTagName("PaymentType")(0).InnerText & "</PaymentTerms>" & vbCrLf
        ShipQuery = ShipQuery & "<ShipmentDate>" & MyXml.GetElementsByTagName("ShipDate")(0).InnerText & "</ShipmentDate>" & vbCrLf

        ShipQuery = ShipQuery & "<Details>" & vbCrLf
        Dim PackList As XmlNodeList = MyXml.SelectNodes("Request/Packagedetails")
        If PackList.Count > 0 Then
            For i As Integer = 0 To PackList.Count - 1
                ShipQuery = ShipQuery & "<BillOfLadingDetail>" & vbCrLf
                'PrintShipReq = PrintShipReq & "<cen:OrderLines/>" & vbCrLf
                ShipQuery = ShipQuery & "<Pieces>" & PackList(i).SelectSingleNode("NumberOfBoxes").InnerText & "</Pieces>" & vbCrLf
                ShipQuery = ShipQuery & "<PackageType>" & PackList(i).SelectSingleNode("PackageType").InnerText & "</PackageType>" & vbCrLf
                ShipQuery = ShipQuery & "<Weight>" & PackList(i).SelectSingleNode("WeightValue").InnerText & "</Weight>" & vbCrLf
                If PackList(i).SelectSingleNode("HazMat").InnerText.ToUpper = "TRUE" Then
                    ShipQuery = ShipQuery & "<Hazmat>true</Hazmat>" & vbCrLf
                Else
                    ShipQuery = ShipQuery & "<Hazmat>false</Hazmat>" & vbCrLf
                End If
                ShipQuery = ShipQuery & "<Description>" & PackList(i).SelectSingleNode("Description").InnerText & "</Description>" & vbCrLf
                ShipQuery = ShipQuery & "<Class>" & PackList(i).SelectSingleNode("Class").InnerText & "</Class>" & vbCrLf
                ShipQuery = ShipQuery & "</BillOfLadingDetail>" & vbCrLf
            Next
        End If

        ShipQuery = ShipQuery & "</Details>" & vbCrLf
        ShipQuery = ShipQuery & "</BillOfLading>" & vbCrLf
        ShipQuery = ShipQuery & "</BillOfLadingParams>" & vbCrLf


        '  objLog.ECSLog(ShipQuery, "Request_PITTOHIO_BOL" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".xml")


        Dim xmlResponse As New System.Xml.XmlDocument()
        Dim strBOLresult As String = ""
        Try
            Dim myRequest As HttpWebRequest = Nothing
            myRequest = DirectCast(HttpWebRequest.Create(strBOLURL), HttpWebRequest)
            myRequest.PreAuthenticate = True
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml;charset=utf-8"
            Dim strxml1 = ShipQuery
            Dim RequestStream As Stream = myRequest.GetRequestStream()
            Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(strxml1)
            RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream.Close()
            ' Send Request and get Response
            ' System.Threading.Thread.Sleep(5000)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
            If myResponse.StatusCode = HttpStatusCode.OK Then
                Dim RecieveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream As New StreamReader(RecieveStream, encode)
                strBOLresult = readStream.ReadToEnd()
                xmlResponse.LoadXml(strBOLresult)
                '     objLog.ECSLog(strBOLresult, "Response_PITTOHIO_BOL" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".xml")
            End If
            Dim sErrorMsg As String = ""
            If xmlResponse.GetElementsByTagName("Errors").Count > 0 Then
                If xmlResponse.GetElementsByTagName("Errors")(0).InnerText <> "" Then
                    sErrorMsg = "<ShipResult>" & Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
                    sErrorMsg = sErrorMsg & "<ErrorMessage> " & xmlResponse.GetElementsByTagName("Errors")(0).InnerText & "</ErrorMessage>" & Environment.NewLine
                    sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
                    sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
                    Return sErrorMsg
                End If
            End If
            Try
                BillOfLadingId = xmlResponse.GetElementsByTagName("BillOfLadingId")(0).InnerText
            Catch ex As Exception
            End Try

            If tar.ToUpper.Contains("ORGINBOL") Or Carrier_BOL.ToUpper.Contains("YES") Then
                Try
                    BOLFileName = labelpath & "BOL_" & BillOfLadingId & ".pdf"
                    Dim Data() As Byte = GetURLDataBin(strBOLDownloadURL & BillOfLadingId & "?email=" & MyXml.GetElementsByTagName("UserID")(0).InnerText & "&pwd=" & MyXml.GetElementsByTagName("Password")(0).InnerText & "")
                    Dim fstream As Stream = New FileStream(BOLFileName, FileMode.Create)
                    Dim bw As New BinaryWriter(fstream)
                    bw.Write(Data)
                    bw.Close()
                    fstream.Close()
                Catch ex As Exception
                    ex.Message.ToString()
                End Try
                Try
                    CarrierBOLURL = htmlpath & "BOL_" & BillOfLadingId & ".pdf"
                Catch ex As Exception
                End Try
                Dim PDFImageData As String = ""
                Try
                    Imagedata_Tags = Imagedata_Tags & "<BOLUrl>" & CarrierBOLURL & "</BOLUrl>" & vbCrLf
                    Dim fs As New FileStream(labelpath & "BOL_" & BillOfLadingId & ".pdf", FileMode.Open, FileAccess.Read)
                    Dim filebytes As Byte() = New Byte(fs.Length - 1) {}
                    fs.Read(filebytes, 0, Convert.ToInt32(fs.Length))
                    Dim encodedData As String = ""
                    Try
                        PDFImageData = Convert.ToBase64String(filebytes, Base64FormattingOptions.InsertLineBreaks)
                    Catch ex As Exception
                    End Try
                    org_bol_image_byte_code = org_bol_image_byte_code & vbCrLf & "<PDFImageData>" & PDFImageData & "</PDFImageData>" & vbCrLf
                Catch ex As Exception
                End Try

            End If

            sErrorMsg = ""
            sErrorMsg = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<BillOfLadingId> " & BillOfLadingId & "</BillOfLadingId>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg
        Catch ex As Exception
            ex.Message.ToString()
        End Try

    End Function
    Public Function removespecialcharacters(ByVal strvalue As String) As String
        Dim sshiptophone As String = ""
        sshiptophone = strvalue
        sshiptophone = sshiptophone.Replace("&", "&amp;")
        sshiptophone = sshiptophone.Replace("<", "&lt;")
        sshiptophone = sshiptophone.Replace(">", "&gt;")
        sshiptophone = sshiptophone.Replace("""", "&quot;")
        sshiptophone = sshiptophone.Replace("'", "&apos;")
        sshiptophone = sshiptophone.Replace(".", "")
        sshiptophone = sshiptophone.Replace("-", "")
        sshiptophone = sshiptophone.Replace(":", "")
        Return sshiptophone
    End Function

End Class
