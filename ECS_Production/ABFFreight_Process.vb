Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.Drawing.Imaging
Imports System.Drawing
Imports GenCode128
Imports System.Net
Imports System.IO
Public Class ABFFreight_Process
    Public labelpath As String = ""
    Public strABFAcctNo As [String]
    Dim strReqesterType As String = ""
    Public RATESOAPACTION As String = ""
    Public RATEURL As String = ""
    Public BOLSOAPACTION As String = ""
    Public BOLURL As String = ""
    Dim strLTLTrackno As String = ""
    Public Org_bol As String = ""
    Public Org_label As String = "YES"

    Public Sub New()
    End Sub
    Public Function ProcessRequest(ByVal sxml As String, ByVal tar As String) As String
        Dim response As String = ""
        Try
            Dim count As Integer = 0
            Dim flag As Boolean = Nothing
            response = ProcessABFRequest(sxml, tar)
            Return response
        Catch ex As Exception

        End Try
        Return response
    End Function
    Public Function ProcessABFRequest(ByVal sxml As String, ByVal tar As String) As String

        Dim NoGenericLabel As String = ""
        Dim NoGenericBol As String = ""
        Dim strproNumber As String = ""
        Dim MyXml As New XmlDocument


        Try
            MyXml.LoadXml(sxml)
            Try
                RATEURL = MyXml.GetElementsByTagName("RATEURL")(0).InnerText
            Catch ex As Exception
            End Try

            If RATEURL = "" Then
                RATEURL = "http://www.abfs.com/xml/aquotexml.asp?"
            End If

            Try
                BOLURL = MyXml.GetElementsByTagName("BOLURL")(0).InnerText
            Catch ex As Exception
            End Try

            If BOLURL = "" Then
                BOLURL = "https://www.abfs.com/xml/bolxml.asp?"
            End If


            Dim Pickup_Call As String = ""
            If MyXml.GetElementsByTagName("PICKUP").Count > 0 Then
                Pickup_Call = MyXml.GetElementsByTagName("PICKUP")(0).InnerText
            End If

            If Pickup_Call = "" Then
                Pickup_Call = "NO"
            End If

            Dim configXML As New XmlDocument
            Dim DG_Document As String = ""
            Try
                configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            Catch ex As Exception

            End Try

            Dim trackingno As [String]() = New [String](Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim intCount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText.ToString())
            Dim sBOLno As [String] = ""
            '  Dim Tracking As [String] = ""
            Dim responseXML As [String] = ""
            Dim strFreight As [String] = "0.00"
            Dim strDocumentXML As String = ""
            Dim ABFDocumentPDF As String = ""
            Dim BolResponse As String = ""
            Dim sErrorMsg As String = ""
            Dim BOLResult As String = ""
            Dim myXmlDocument As New XmlDocument()
            Try
                strFreight = GetABFRate(sxml)
                myXmlDocument.LoadXml(strFreight)
                Dim Error_NodeList As XmlNodeList = myXmlDocument.SelectNodes("ShipResult/Error")
                If Error_NodeList.Count > 0 Then
                    Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>ABF</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & Error_NodeList(0).SelectSingleNode("ErrorMessage").InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ""
                Else
                    Dim Result_NodeList As XmlNodeList = myXmlDocument.SelectNodes("ShipResult")
                    freight(0) = Result_NodeList(0).SelectSingleNode("TotalCharges").InnerText

                End If
            Catch ex As Exception
                freight(0) = "0.00"
            End Try

            Try
                strLTLTrackno = MyXml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            Catch ex As Exception
            End Try

            Dim BOLDocument As New XmlDocument()
            Try
                BOLResult = createABFBOL(sxml, strLTLTrackno, tar)
                BOLDocument.LoadXml(BOLResult)
            Catch ex As Exception

            End Try

            If BOLDocument.GetElementsByTagName("Error").Count > 0 Then
                Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>ABF</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & BOLDocument.GetElementsByTagName("ErrorMessage")(0).InnerText
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ""
            Else
                strproNumber = BOLDocument.GetElementsByTagName("ProNumber")(0).InnerText
            End If
            Try
                trackingno(0) = strproNumber
            Catch ex As Exception

            End Try
            Dim strShipResult As String = "<Response>" & Environment.NewLine
            strShipResult = strShipResult + " <SIN>" & trackingno(0) & "</SIN>" & vbCrLf
            strShipResult = strShipResult + "<TotalFreight>" & freight(0).ToString() & "</TotalFreight>" & vbCrLf
            strShipResult = strShipResult + "<TotalDiscountedFreight>" & freight(0).ToString() & "</TotalDiscountedFreight>" & vbCrLf

            For j As Integer = 0 To intCount - 1
                strShipResult = strShipResult + "<Package>" & vbCrLf
                Try
                    strShipResult = strShipResult + " <TrackingNumber>" & trackingno(0) & "</TrackingNumber>" & vbCrLf
                Catch ex As Exception
                    strShipResult = strShipResult + "<TrackingNumber></TrackingNumber>" & vbCrLf
                End Try
                Try
                    strShipResult = strShipResult & "<TotalFreight>0</TotalFreight>" & vbCrLf
                    strShipResult = strShipResult & "<TotalDiscountedFreight>0</TotalDiscountedFreight>" & vbCrLf
                Catch ex As Exception
                End Try
                strShipResult = strShipResult + "</Package>" & vbCrLf
            Next
            strShipResult = strShipResult + "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strShipResult)
            End Using
            Return ""

        Catch ex As Exception
            Dim ErrorResponse As String = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>ABF</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ""
        End Try
        Return ""
    End Function
    Public Function createABFBOL(ByVal sxml As String, ByVal trackingno As String, ByVal tar As String) As String
        Try

            Dim MyXml As New XmlDocument()
            MyXml.LoadXml(sxml)
            Dim totWeight As Double = 0.0
            Dim strLTLClass As String = ""
            Dim myResponse As HttpWebResponse = Nothing
            Dim ResultXML As [String] = ""
            Dim arrDimensions As [String]() = Nothing
            '  Dim dblDim As [Double] = 0.0
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim paymentInformation As New XmlDocument
            paymentInformation.LoadXml(MyXml.GetElementsByTagName("Paymentinformation")(0).OuterXml)
            'Try
            '    dblDim = Convert.ToDouble(MyXml.GetElementsByTagName("Length")(0).InnerText) * Convert.ToDouble(MyXml.GetElementsByTagName("Width")(0).InnerText) * Convert.ToDouble(MyXml.GetElementsByTagName("Height")(0).InnerText)
            '    dblDim = dblDim / 1728

            'Catch ex As Exception
            'End Try

            Dim ShipQuery As [String] = "DL="
            ShipQuery = ShipQuery + "2" + "&"
            ShipQuery = ShipQuery + "ID="
            ShipQuery = ShipQuery + MyXml.GetElementsByTagName("MeterNumber")(0).InnerText + "&"
            ShipQuery = ShipQuery + "Test="
            Dim strService As String()
            strService = MyXml.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
            Dim ShipMode As String = ""
            Try
                ShipMode = MyXml.GetElementsByTagName("ShipMode")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If ShipMode.ToUpper().Contains("PROD") Then
                    ShipQuery = ShipQuery + "N" + "&"
                Else
                    ShipQuery = ShipQuery + "Y" + "&"
                End If
            Catch ex As Exception
                ShipQuery = ShipQuery + "Y" + "&"
            End Try
            Try
                ShipQuery = ShipQuery + "RequesterType="
                If MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "SENDER" Then
                    ShipQuery = ShipQuery + "1" + "&"
                End If
                If MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "RECIPIENT" Or MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "COLLECT" Then
                    ShipQuery = ShipQuery + "2" + "&"
                End If
                If MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "THIRDPARTY" Then
                    ShipQuery = ShipQuery + "3" + "&"
                End If
            Catch ex As Exception
            End Try
            ShipQuery = ShipQuery + "PayTerms="
            If MyXml.GetElementsByTagName("PaymentType")(0).InnerText = "SENDER" Then
                ShipQuery = ShipQuery + "P" + "&"
            ElseIf MyXml.GetElementsByTagName("PaymentType")(0).InnerText = "RECIPIENT" Then
                ShipQuery = ShipQuery + "C" + "&"
            Else
                ShipQuery = ShipQuery + "C" + "&"
            End If
            ShipQuery = ShipQuery + "RequesterName="
            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("CompanyName")(0).InnerText + "&"
            ShipQuery = ShipQuery + "RequesterPhone="
            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("Phone")(0).InnerText + "&"
            ShipQuery = ShipQuery + "RequesterPhoneExt="
            ShipQuery = ShipQuery + "" + "&"
            ShipQuery = ShipQuery + "RequesterEmail="
            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("Email")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ShipContact="
            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("Contact")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ShipName="
            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("CompanyName")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ShipAddress="
            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ShipCity="
            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("City")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ShipState="
            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ShipZip="
            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") + "&"
            ShipQuery = ShipQuery + "ShipCountry="
            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("CountryCode")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ShipPhone="
            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("Phone")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ShipEmail="
            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("Email")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ConsContact="
            ShipQuery = ShipQuery + shipTo.GetElementsByTagName("Contact")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ConsName="
            ShipQuery = ShipQuery + shipTo.GetElementsByTagName("CompanyName")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ConsAddress="
            ShipQuery = ShipQuery + shipTo.GetElementsByTagName("StreetLine1")(0).InnerText + " " + shipTo.GetElementsByTagName("StreetLine2")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ConsCity="
            ShipQuery = ShipQuery + shipTo.GetElementsByTagName("City")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ConsState="
            ShipQuery = ShipQuery + shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ConsZip="
            ShipQuery = ShipQuery + shipTo.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") + "&"
            ShipQuery = ShipQuery + "ConsCountry="
            ShipQuery = ShipQuery + shipTo.GetElementsByTagName("CountryCode")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ConsPhone="
            ShipQuery = ShipQuery + shipTo.GetElementsByTagName("Phone")(0).InnerText + "&"
            ShipQuery = ShipQuery + "ConsEmail="
            ShipQuery = ShipQuery + shipTo.GetElementsByTagName("Email")(0).InnerText + "&"
            If MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper() = "THIRDPARTY" Then
                ShipQuery = ShipQuery + "TPBZip="
                ShipQuery = ShipQuery + paymentInformation.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") + "&"
                ShipQuery = ShipQuery + "TPBCountry="
                ShipQuery = ShipQuery + paymentInformation.GetElementsByTagName("CountryCode")(0).InnerText + "&"
                ShipQuery = ShipQuery + "TPBPhone="
                ShipQuery = ShipQuery + paymentInformation.GetElementsByTagName("Phone")(0).InnerText + "&"
            End If
            Dim totalpackages As String = ""
            Dim numofBoxs As String = ""
            Try
                Dim strLpackType As [String] = "", strLpackTypeCode As [String] = ""
                Dim Itemxmlnode As System.Xml.XmlNodeList = Nothing
                Itemxmlnode = MyXml.GetElementsByTagName("Packagedetails")
                totalpackages = Itemxmlnode.Count.ToString
                Dim itemno As Integer = 1
                Dim itemno1 As Integer = 1
                Dim HItemNo As Integer = 1
                For itemcount As Integer = 0 To Itemxmlnode.Count - 1
                    Dim dblDim As [Double] = 0.0
                    Try
                        strLpackType = MyXml.GetElementsByTagName("PackageType")(itemcount).InnerText.ToString().Trim

                        Try
                            numofBoxs = MyXml.GetElementsByTagName("NumberOfBoxes")(itemcount).InnerText.Trim()
                        Catch ex As Exception
                            numofBoxs = "1"
                        End Try

                        If strLpackType.ToUpper.StartsWith("BAG") Then
                            strLpackTypeCode = "BAG"
                        ElseIf strLpackType.ToUpper.StartsWith("BALE") Then
                            strLpackTypeCode = "BL"
                        ElseIf strLpackType.ToUpper.StartsWith("BARREL") Then
                            strLpackTypeCode = "BRL"
                        ElseIf strLpackType.ToUpper.StartsWith("BASKET") Then
                            strLpackTypeCode = "BSK"
                        ElseIf strLpackType.ToUpper.StartsWith("BOX") Then
                            strLpackTypeCode = "BX"
                        ElseIf strLpackType.ToUpper.StartsWith("BUCKET") Then
                            strLpackTypeCode = "BKT"



                        ElseIf strLpackType.ToUpper.StartsWith("BULKHEAD") Then
                            strLpackTypeCode = "BKT"
                        ElseIf strLpackType.ToUpper.StartsWith("BUNDLE") Then
                            strLpackTypeCode = "BDL"
                        ElseIf strLpackType.ToUpper.StartsWith("CARBOY") Then
                            strLpackTypeCode = "CRB"
                        ElseIf strLpackType.ToUpper.StartsWith("CARTON") Then
                            strLpackTypeCode = "CTN"
                        ElseIf strLpackType.ToUpper.StartsWith("CASE") Then
                            strLpackTypeCode = "CS"
                        ElseIf strLpackType.ToUpper.StartsWith("CHEST") Then
                            strLpackTypeCode = "CHT"
                        ElseIf strLpackType.ToUpper.StartsWith("COIL") Then
                            strLpackTypeCode = "CL"
                        ElseIf strLpackType.ToUpper.StartsWith("CRATE") Then
                            strLpackTypeCode = "CRT"
                        ElseIf strLpackType.ToUpper.StartsWith("CYLINDER") Then
                            strLpackTypeCode = "CYL"
                        ElseIf strLpackType.ToUpper.StartsWith("DRUM") Then
                            strLpackTypeCode = "DR"
                        ElseIf strLpackType.ToUpper.StartsWith("FIRKIN") Then
                            strLpackTypeCode = "FIR"
                        ElseIf strLpackType.ToUpper.StartsWith("HAMPER") Then
                            strLpackTypeCode = "HMP"
                        ElseIf strLpackType.ToUpper.StartsWith("HOGSHEAD") Then
                            strLpackTypeCode = "HHD"
                        ElseIf strLpackType.ToUpper.StartsWith("KEG") Then
                            strLpackTypeCode = "KEG"
                        ElseIf strLpackType.ToUpper.StartsWith("PACKAGE") Then
                            strLpackTypeCode = "PKG"
                        ElseIf strLpackType.ToUpper.StartsWith("PAIL") Then
                            strLpackTypeCode = "PL"
                        ElseIf strLpackType.ToUpper.StartsWith("PALLET") Then
                            strLpackTypeCode = "PLT"
                        ElseIf strLpackType.ToUpper.StartsWith("PIECE") Then
                            strLpackTypeCode = "PC"
                        ElseIf strLpackType.ToUpper.StartsWith("RACK") Then
                            strLpackTypeCode = "RK"
                        ElseIf strLpackType.ToUpper.StartsWith("REEL") Then
                            strLpackTypeCode = "REL"
                        ElseIf strLpackType.ToUpper.StartsWith("ROLL") Then
                            strLpackTypeCode = "RL"

                        ElseIf strLpackType.ToUpper.StartsWith("SKID") Then
                            strLpackTypeCode = "SKD"
                        ElseIf strLpackType.ToUpper.StartsWith("SLIP SHEET") Then
                            strLpackTypeCode = "SLP"
                        ElseIf strLpackType.ToUpper.StartsWith("TOTE") Then
                            strLpackTypeCode = "TOTE"



                        ElseIf strLpackType.ToUpper.StartsWith("TRUNK") Then
                            strLpackTypeCode = "TRK"
                        ElseIf strLpackType.ToUpper.StartsWith("TUBE") Then
                            strLpackTypeCode = "TB"
                        End If
                    Catch ex As Exception
                    End Try

                    Try
                        If strLpackTypeCode = "" Then
                            strLpackTypeCode = strLpackType.ToUpper
                        End If
                    Catch ex As Exception

                    End Try
                    ShipQuery = ShipQuery + "HN" + itemno.ToString() + "="
                    ShipQuery = ShipQuery + itemno1.ToString() + "&"
                    ShipQuery = ShipQuery + "HT" + itemno.ToString() + "="
                    ShipQuery = ShipQuery + strLpackTypeCode + "&"
                    ShipQuery = ShipQuery + "PN" + itemno.ToString() + "="
                    ShipQuery = ShipQuery + numofBoxs + "&"
                    ShipQuery = ShipQuery + "PT" + itemno.ToString() + "="
                    ShipQuery = ShipQuery + strLpackTypeCode + "&"
                    ShipQuery = ShipQuery + "WT" + itemno.ToString() + "="
                    'ShipQuery = ShipQuery + MyXml.GetElementsByTagName("WeightValue")(itemcount).InnerText + "&"
                    Dim WeightValue As Integer = 0
                    Try
                        WeightValue = Math.Round(Double.Parse(MyXml.GetElementsByTagName("WeightValue")(itemcount).InnerText), 0)
                    Catch ex As Exception
                        WeightValue = MyXml.GetElementsByTagName("WeightValue")(itemcount).InnerText
                    End Try
                    ShipQuery = ShipQuery + WeightValue.ToString() + "&"
                    ShipQuery = ShipQuery + "CL" + itemno.ToString() + "="
                    ShipQuery = ShipQuery + MyXml.GetElementsByTagName("Class")(itemcount).InnerText + "&"
                    strLTLClass = MyXml.GetElementsByTagName("Class")(itemcount).InnerText
                    ShipQuery = ShipQuery + "CBType" + itemno.ToString() + "=" + "&"

                    If MyXml.GetElementsByTagName("NMFCCode")(itemcount).InnerText <> "" Then
                        Dim arrNMFCNo As [String]() = Nothing
                        arrNMFCNo = New [String](1) {}
                        arrNMFCNo = MyXml.GetElementsByTagName("NMFCCode")(itemcount).InnerText.Split("-"c)
                        If arrNMFCNo.Length <= 2 Then
                            ShipQuery = ShipQuery + "NMFC" + itemno.ToString() + "="
                            ShipQuery = ShipQuery + arrNMFCNo(0) + "&"
                            ShipQuery = ShipQuery + "SUB" + itemno.ToString() + "="
                            ShipQuery = ShipQuery + arrNMFCNo(1) + "&"
                        ElseIf arrNMFCNo.Length <= 1 Then
                            ShipQuery = ShipQuery + "NMFC" + itemno.ToString() + "="
                            ShipQuery = ShipQuery + arrNMFCNo(0) + "&"
                            ShipQuery = ShipQuery + "SUB" + itemno.ToString() + "="
                            ShipQuery = ShipQuery + "00" + "&"
                        Else
                            ShipQuery = ShipQuery + "NMFC" + itemno.ToString() + "="
                            ShipQuery = ShipQuery + "&"
                            ShipQuery = ShipQuery + "SUB" + itemno.ToString() + "="
                            ShipQuery = ShipQuery + "&"
                        End If
                    End If

                    Try
                        ShipQuery = ShipQuery + "CB" + itemno.ToString() + "="
                        Try
                            dblDim = Convert.ToDouble(MyXml.GetElementsByTagName("Length")(itemcount).InnerText) * Convert.ToDouble(MyXml.GetElementsByTagName("Width")(itemcount).InnerText) * Convert.ToDouble(MyXml.GetElementsByTagName("Height")(itemcount).InnerText)
                            dblDim = dblDim / 1728
                        Catch ex As Exception
                        End Try

                        Try
                            ShipQuery = ShipQuery + Math.Round(dblDim, 0).ToString + "&"
                        Catch ex As Exception
                            ShipQuery = ShipQuery + "&"
                        End Try

                    Catch ex As Exception

                    End Try
                    Dim NMFCDISC As [String] = ""
                    ShipQuery = ShipQuery + "Desc" + itemno.ToString() + "="
                    ShipQuery = ShipQuery + NMFCDISC + "&"

                    '********   Added Ashok hazmat Ship details    ***
                    Try
                        If MyXml.GetElementsByTagName("HazMat")(itemcount).InnerText.ToUpper.Contains("Y") Then
                            ShipQuery = ShipQuery + "HZ" + itemno.ToString() + "="
                            ShipQuery = ShipQuery + "Y" + "&"
                            ShipQuery = ShipQuery + "HZCL" + itemno.ToString() + "="
                            ShipQuery = ShipQuery + MyXml.GetElementsByTagName("HazardClass")(itemcount).InnerText + "&"
                            ShipQuery = ShipQuery + "HZUN" + itemno.ToString() + "="
                            ShipQuery = ShipQuery + MyXml.GetElementsByTagName("Id")(itemcount).InnerText + "&"
                            ShipQuery = ShipQuery + "HZContact" + itemno.ToString() + "="
                            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("Contact")(0).InnerText + "&"
                            ShipQuery = ShipQuery + "HZPH" + itemno.ToString() + "="
                            ShipQuery = ShipQuery + shipFrom.GetElementsByTagName("Phone")(0).InnerText + "&"
                            ShipQuery = ShipQuery + "HZPropName" + itemno.ToString() + "="
                            ShipQuery = ShipQuery + MyXml.GetElementsByTagName("ProperShippingName")(itemcount).InnerText + "&"
                        End If

                    Catch ex As Exception

                    End Try

                    itemno = itemno + 1
                Next
            Catch ex As Exception
            End Try
            '******************Added Mastanvali Auto assinging pro number****************************
            Try
                Dim AutoAssingpro As String = ""
                Try
                    AutoAssingpro = MyXml.GetElementsByTagName("ABFAutoAssingPronumber")(0).InnerText
                Catch ex As Exception

                End Try
                If AutoAssingpro.Trim().ToUpper() = "TRUE" Then
                    ShipQuery = ShipQuery + "ProAutoAssign="
                    ShipQuery = ShipQuery + "Y&"
                End If
            Catch ex As Exception

            End Try
            Try

                Try
                    ShipQuery = ShipQuery + "Instructions="
                    ShipQuery = ShipQuery + MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText + "&"

                Catch ex As Exception
                    ShipQuery = ShipQuery + "&"
                End Try
                ShipQuery = ShipQuery + "Bol="
                ShipQuery = ShipQuery + MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText + "&"
                ShipQuery = ShipQuery + "PO1" + "="
                ShipQuery = ShipQuery + MyXml.GetElementsByTagName("PoNumber")(0).InnerText + "&"
                ShipQuery = ShipQuery + "POPiece1" + "=" + totalpackages + "&"
                ShipQuery = ShipQuery + "POWeight1" + "="
                ShipQuery = ShipQuery + MyXml.GetElementsByTagName("TotalWeight")(0).InnerText + "&"
                'ShipQuery = ShipQuery + "TotalCube="
                'ShipQuery = ShipQuery + Math.Round(dblDim, 3).ToString + "&"
            Catch ex As Exception
                ShipQuery = ShipQuery + "&"
            End Try
            Try
                Try
                    ShipQuery = ShipQuery + "PkupCopyShip=Y&"
                    ShipQuery = ShipQuery + "PkupCopyAdd=ADDITIONALPICKUPCOPY@ABF.COM&"
                    ShipQuery = ShipQuery + "BolCopyShip=Y&"
                    ShipQuery = ShipQuery + "BolCopyAdd=ADDITIONALBOLCOPY@ABF.COM&"
                    'ShipQuery = ShipQuery + "Acc_ARR=Y&"
                    Dim ABFArrivalNotification As String = ""
                    Try
                        ABFArrivalNotification = MyXml.GetElementsByTagName("ABFArrivalNotification")(0).InnerText
                    Catch ex As Exception

                    End Try
                    Try
                        If ABFArrivalNotification.Trim() = "N" Then
                            ShipQuery = ShipQuery + "Acc_ARR=&"
                        Else
                            ShipQuery = ShipQuery + "Acc_ARR=Y&"
                        End If
                    Catch ex As Exception
                        ShipQuery = ShipQuery + "Acc_ARR=Y&"
                    End Try
                    ShipQuery = ShipQuery + "PickupDate="
                    ShipQuery = ShipQuery + MyXml.GetElementsByTagName("ShipDate")(0).InnerText + "&"
                Catch ex As Exception
                End Try

                Try
                    If System.DateTime.Today.ToString("HH :mm") = "00:00" Then
                        ShipQuery = ShipQuery + "AT="
                        Dim Temp_date As [String] = System.DateTime.Today.AddHours(1).ToString("HH :mm")
                        ShipQuery = ShipQuery + Temp_date + "&"
                        Dim Temp_todate As DateTime = DateTime.Parse(Temp_date)
                        ShipQuery = ShipQuery + "TO="
                        ShipQuery = ShipQuery + Temp_todate.AddMinutes(30).ToString("HH:mm") + "&"
                    Else
                        ShipQuery = ShipQuery + "AT="
                        ShipQuery = ShipQuery + System.DateTime.Today.ToString("HH:mm") + "&"
                        ShipQuery = ShipQuery + "TO="
                        ShipQuery = ShipQuery + System.DateTime.Today.AddMinutes(30).ToString("HH:mm") + "&"
                    End If
                Catch ex As Exception
                End Try
                ShipQuery = ShipQuery + "Acc_IPU="
                If MyXml.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper() = "TRUE" Then
                    ShipQuery = ShipQuery + "Y" + "&"
                Else
                    ShipQuery = ShipQuery + "" + "&"
                End If

                ShipQuery = ShipQuery & "Acc_GRD_DEL="
                If MyXml.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    ShipQuery = ShipQuery & "Y" & "&"
                Else
                    ShipQuery = ShipQuery & "" & "&"
                End If

                ShipQuery = ShipQuery & "Acc_GRD_PU="
                If MyXml.GetElementsByTagName("LiftGatePickup")(0).InnerText.ToUpper() = "TRUE" Then
                    ShipQuery = ShipQuery & "Y" & "&"
                Else
                    ShipQuery = ShipQuery & "" & "&"
                End If

                ShipQuery = ShipQuery + "Acc_LAP="
                If MyXml.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper() = "TRUE" Then
                    ShipQuery = ShipQuery + "Y" + "&"

                    ShipQuery = ShipQuery + "LAstrLpackTypeCode="
                    Try
                        If MyXml.GetElementsByTagName("LimitedAccessPickustrLpackTypeCode")(0).InnerText = "Church" Then
                            ShipQuery = ShipQuery + "C" + "&"
                        ElseIf MyXml.GetElementsByTagName("LimitedAccessPickustrLpackTypeCode")(0).InnerText = "Military Site" Then
                            ShipQuery = ShipQuery + "M" + "&"
                        ElseIf MyXml.GetElementsByTagName("LimitedAccessPickustrLpackTypeCode")(0).InnerText = "School" Then
                            ShipQuery = ShipQuery + "S" + "&"
                        ElseIf MyXml.GetElementsByTagName("LimitedAccessPickustrLpackTypeCode")(0).InnerText = "Mini Storage" Then
                            ShipQuery = ShipQuery + "U" + "&"
                        ElseIf MyXml.GetElementsByTagName("LimitedAccessPickustrLpackTypeCode")(0).InnerText = "Other" Then
                            ShipQuery = ShipQuery + "O" + "&"
                        End If
                    Catch ex As Exception
                        ShipQuery = ShipQuery + "O" + "&"
                    End Try

                Else
                    ShipQuery = ShipQuery + "" + "&"
                End If

                ShipQuery = ShipQuery + "Acc_RPU="
                If MyXml.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper() = "TRUE" Then
                    ShipQuery = ShipQuery + "Y" + "&"
                Else
                    ShipQuery = ShipQuery + "" + "&"
                End If

                ShipQuery = ShipQuery + "Acc_CSD="
                If MyXml.GetElementsByTagName("ConstructionSideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    ShipQuery = ShipQuery + "Y" + "&"
                Else
                    ShipQuery = ShipQuery + "" + "&"
                End If
                ShipQuery = ShipQuery + "Acc_IDEL="
                If MyXml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    ShipQuery = ShipQuery + "Y" + "&"
                Else
                    ShipQuery = ShipQuery + "" + "&"
                End If

                ShipQuery = ShipQuery + "Acc_LAD="
                If MyXml.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    ShipQuery = ShipQuery + "Y" + "&"
                    Try
                        ShipQuery = ShipQuery + "LADType="
                        If MyXml.GetElementsByTagName("LimitedAccessDeliveryType")(0).InnerText = "Church" Then
                            ShipQuery = ShipQuery + "C" + "&"
                        ElseIf MyXml.GetElementsByTagName("LimitedAccessDeliveryType")(0).InnerText = "Military Site" Then
                            ShipQuery = ShipQuery + "M" + "&"
                        ElseIf MyXml.GetElementsByTagName("LimitedAccessDeliveryType")(0).InnerText = "School" Then
                            ShipQuery = ShipQuery + "S" + "&"
                        ElseIf MyXml.GetElementsByTagName("LimitedAccessDeliveryType")(0).InnerText = "Mini Storage" Then
                            ShipQuery = ShipQuery + "U" + "&"
                        ElseIf MyXml.GetElementsByTagName("LimitedAccessDeliveryType")(0).InnerText = "Other" Then
                            ShipQuery = ShipQuery + "O" + "&"
                        End If
                    Catch ex As Exception
                        ShipQuery = ShipQuery + "O" + "&"
                    End Try
                Else
                    ShipQuery = ShipQuery + "" + "&"
                End If
                ShipQuery = ShipQuery + "Acc_RDEL="
                If MyXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    ShipQuery = ShipQuery + "Y" + "&"
                Else
                    ShipQuery = ShipQuery + "" + "&"
                End If

                ShipQuery = ShipQuery + "Acc_FLATBD="
                If MyXml.GetElementsByTagName("FlatbedDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                    ShipQuery = ShipQuery + "Y" + "&"
                Else
                    ShipQuery = ShipQuery + "" + "&"
                End If
                ShipQuery = ShipQuery + "Acc_BLKH="
                If MyXml.GetElementsByTagName("SecureShipmentDriver")(0).InnerText.ToUpper() = "TRUE" Then
                    ShipQuery = ShipQuery + "Y" + "&"
                Else
                    ShipQuery = ShipQuery + "" + "&"
                End If

                ShipQuery = ShipQuery + "FileFormat="
                ShipQuery = ShipQuery + "A" + "&"
                ShipQuery = ShipQuery + "InkJetPrinter="
                ShipQuery = ShipQuery + "Y" + "&"
            Catch ex As Exception
            End Try

            Dim myRequest As HttpWebRequest = DirectCast(HttpWebRequest.Create(BOLURL + ShipQuery), HttpWebRequest)

            myRequest.AllowAutoRedirect = False
            myRequest.Method = "GET"
            myRequest.ContentType = "application/x-www-form-urlencoded"
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            myResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
            ' Dim ReceiveStream As Stream
            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
            Dim readStream As New StreamReader(ReceiveStream)
            ResultXML = readStream.ReadToEnd()

            Dim MyXMLDocument As New System.Xml.XmlDocument()
            MyXMLDocument.LoadXml(ResultXML)


            Dim FreightXML As XmlNodeList = MyXMLDocument.SelectNodes("ABF/ERROR")
            If FreightXML.Count > 0 Then

                Dim strShipResult As String = "<ShipResult>" + Environment.NewLine
                strShipResult = strShipResult + "<Error>"
                strShipResult = strShipResult + "<Carrier>ABF</Carrier>"
                strShipResult = strShipResult + "<ErrorMessage>"
                strShipResult = strShipResult + "ABF Document" + FreightXML(0).SelectSingleNode("ERRORMESSAGE").InnerText
                strShipResult = strShipResult + "</ErrorMessage>" + Environment.NewLine
                strShipResult = strShipResult + "</Error>"
                strShipResult = strShipResult + "</ShipResult>"
                Return strShipResult
            Else

                Dim strPRONUMBER As String = MyXMLDocument.GetElementsByTagName("PRONUMBER")(0).InnerText

                If strLTLTrackno = "" Then
                    strLTLTrackno = strPRONUMBER
                End If

                If strLTLTrackno = "" Then
                    strLTLTrackno = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
                End If

                If strPRONUMBER = "" Then
                    strPRONUMBER = strLTLTrackno
                End If
                Try

                    Dim Data() As Byte = GetURLDataBin(MyXMLDocument.GetElementsByTagName("DOCUMENT")(0).InnerText)
                    Dim fstream As Stream = New FileStream(labelpath & "BOL_" & strPRONUMBER & ".pdf", FileMode.Create)
                    Dim bw As New BinaryWriter(fstream)
                    bw.Write(Data)
                    bw.Close()
                    fstream.Close()
                Catch ex As Exception
                End Try
                Try
                    If File.Exists(labelpath & "BOL_" & strPRONUMBER & ".pdf") Then
                        Dim obj As New ConWayFreight_Process()
                        obj.RunExecutable(strPdfEXE, "/t """ & labelpath & "BOL_" & strPRONUMBER & ".pdf" & """ """ & globalLaserPrinter & """")
                    End If
                Catch ex As Exception
                End Try
                Dim strShipResult As String = "<EcsReportResponse>" + Environment.NewLine
                strShipResult = strShipResult + "<DOCUMENT>"
                strShipResult = strShipResult + "<PROVIDER>CARRIER</PROVIDER>"
                strShipResult = strShipResult + "<DOCUMENTTYPE>Report</DOCUMENTTYPE>"
                strShipResult = strShipResult + "<DOCUMENTDESCRIPTION>BOL</DOCUMENTDESCRIPTION>"
                strShipResult = strShipResult + "<NUMBEROFDOCUMENTS>1</NUMBEROFDOCUMENTS>"
                strShipResult = strShipResult + "<ProNumber>" & strPRONUMBER & "</ProNumber>"
                strShipResult = strShipResult + "<DOCUMENTURL></DOCUMENTURL>"
                strShipResult = strShipResult + "</DOCUMENT>"
                strShipResult = strShipResult + "</EcsReportResponse>"
                Return strShipResult
            End If
        Catch ex As Exception
            Dim strShipResult As String = "<ShipResult>" + Environment.NewLine
            strShipResult = strShipResult + "<Error>"
            strShipResult = strShipResult + "<Carrier>ABF</Carrier>"
            strShipResult = strShipResult + "<ErrorMessage>"
            strShipResult = strShipResult + "ABF Document" + ex.Message
            strShipResult = strShipResult + "</ErrorMessage>" + Environment.NewLine
            strShipResult = strShipResult + "</Error>"
            strShipResult = strShipResult + "</ShipResult>"
            Return ""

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
            Req = HttpWebRequest.Create(URL)
            If Len(UserName) > 0 Then
                Req.Credentials = New NetworkCredential(UserName, Password)
            End If
            Response = Req.GetResponse()
            SourceStream = Response.GetResponseStream()
            Dim Buffer(4096) As Byte, BlockSize As Integer
            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0
            Return TempStream.ToArray()
        Catch ex As Exception
        Finally
        End Try
        Return TempStream.ToArray()
    End Function

    Public Function GetABFRate(ByVal sxml As String) As [String]
        Try

            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)



            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim PaymentXml As New XmlDocument
            PaymentXml.LoadXml(MyXml.GetElementsByTagName("Paymentinformation")(0).OuterXml)

            Dim PicupXml As New XmlDocument
            PicupXml.LoadXml(MyXml.GetElementsByTagName("PickupInformation")(0).OuterXml)

            Dim IntXml As New XmlDocument
            Try
                IntXml.LoadXml(MyXml.GetElementsByTagName("InternationalDetail")(0).OuterXml)
            Catch ex As Exception

            End Try


            Dim SpXml As New XmlDocument
            Try
                SpXml.LoadXml(MyXml.GetElementsByTagName("SpecialServices")(0).OuterXml)
            Catch ex As Exception

            End Try



            Dim freightshipxml As New XmlDocument
            Try
                freightshipxml.LoadXml(MyXml.GetElementsByTagName("FreightShipmentDetail")(0).OuterXml)
            Catch ex As Exception
            End Try


            Dim refxml As New XmlDocument
            Try
                refxml.LoadXml(MyXml.GetElementsByTagName("Referencedetails")(0).OuterXml)
            Catch ex As Exception
            End Try



            Dim myResponse As HttpWebResponse = Nothing
            Dim Result As [String], ResultXML As [String] = ""
            Dim arrDimensions As [String]() = Nothing
            Dim arrDate As [String]() = Nothing
            Dim iPackageCount As Integer = Integer.Parse(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)


            'Account Information
            Dim dblDim As [Double] = 0.0
            Dim RateQuery As [String] = ""
            RateQuery = "DL="
            RateQuery = RateQuery + "2" + "&"
            RateQuery = RateQuery + "ID="
            RateQuery = RateQuery + MyXml.GetElementsByTagName("MeterNumber")(0).InnerText + "&"

            'Shipper Information

            RateQuery = RateQuery + "ShipAff="
            If MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "SENDER" Then
                RateQuery = RateQuery + "Y" + "&"
            Else
                RateQuery = RateQuery + "" + "&"
            End If

            RateQuery = RateQuery + "ShipPay="
            If MyXml.GetElementsByTagName("PaymentType")(0).InnerText.ToUpper = "SENDER" Then
                RateQuery = RateQuery + "Y" + "&"
            Else
                RateQuery = RateQuery + "" + "&"
            End If

            RateQuery = RateQuery + "ShipName="
            RateQuery = RateQuery + shipFrom.GetElementsByTagName("Contact")(0).InnerText + "&"
            RateQuery = RateQuery + "ShipNamePlus="
            RateQuery = RateQuery + shipFrom.GetElementsByTagName("Contact")(0).InnerText + "&"
            RateQuery = RateQuery + "ShipAddr="
            RateQuery = RateQuery + shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText + "&"
            RateQuery = RateQuery + "ShipCity="
            RateQuery = RateQuery + shipFrom.GetElementsByTagName("City")(0).InnerText + "&"
            '"Dallas"
            RateQuery = RateQuery + "ShipState="
            RateQuery = RateQuery + shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + "&"
            '"TX"
            RateQuery = RateQuery + "ShipZip="
            RateQuery = RateQuery + shipFrom.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") + "&"
            '"75201"     
            RateQuery = RateQuery + "ShipCountry="
            RateQuery = RateQuery + shipFrom.GetElementsByTagName("CountryCode")(0).InnerText + "&"
            '"US" 
            RateQuery = RateQuery + "ShipAcct="
            RateQuery = RateQuery + strABFAcctNo + "&"

            'Consignee Information

            Try
                strReqesterType = MyXml.GetElementsByTagName("RequesterType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If strReqesterType <> "" Then
                    RateQuery = RateQuery + "ConsAff="
                    If strReqesterType = "Consignee" Or strReqesterType.ToUpper = "COLLECT" Then
                        RateQuery = RateQuery + "Y" + "&"
                    Else
                        RateQuery = RateQuery + "" + "&"
                    End If
                    RateQuery = RateQuery + "ConsPay="
                    If strReqesterType = "RECIPIENT" Or strReqesterType.ToUpper = "COLLECT" Then
                        RateQuery = RateQuery + "Y" + "&"
                    Else
                        RateQuery = RateQuery + "" + "&"
                    End If
                Else
                    RateQuery = RateQuery + "ConsAff="
                    RateQuery = RateQuery + "" + "&"
                    RateQuery = RateQuery + "ConsPay="
                    RateQuery = RateQuery + "" + "&"

                End If
            Catch ex As Exception

            End Try


            RateQuery = RateQuery + "ConsName="
            RateQuery = RateQuery + shipTo.GetElementsByTagName("Contact")(0).InnerText + "&"
            RateQuery = RateQuery + "ConsAddr="
            RateQuery = RateQuery + shipTo.GetElementsByTagName("StreetLine1")(0).InnerText + "&"
            RateQuery = RateQuery + "ConsCity="
            RateQuery = RateQuery + shipTo.GetElementsByTagName("City")(0).InnerText + "&"
            '"Tulsa"
            RateQuery = RateQuery + "ConsState="
            RateQuery = RateQuery + shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + "&"
            '"OK"
            RateQuery = RateQuery + "ConsZip="
            RateQuery = RateQuery + shipTo.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") + "&"
            '"74104"      
            RateQuery = RateQuery + "ConsCountry="
            RateQuery = RateQuery + shipTo.GetElementsByTagName("CountryCode")(0).InnerText + "&"
            '"US"      
            RateQuery = RateQuery + "ConsAcct="
            RateQuery = RateQuery + strABFAcctNo + "&"
            Try
                strReqesterType = MyXml.GetElementsByTagName("RequesterType")(0).InnerText
            Catch ex As Exception

            End Try
            If strReqesterType <> "" Then

                RateQuery = RateQuery + "TPBAff="
                If MyXml.GetElementsByTagName("RequesterType")(0).InnerText = "ThirdParty" Then
                    RateQuery = RateQuery + "Y" + "&"
                Else
                    RateQuery = RateQuery + "" + "&"
                End If
                RateQuery = RateQuery + "TPBPay="
                If MyXml.GetElementsByTagName("PaymentType")(0).InnerText = "THIRD_PARTY" Then
                    RateQuery = RateQuery + "Y" + "&"
                Else
                    RateQuery = RateQuery + "" + "&"
                End If

                RateQuery = RateQuery + "TPBZip="
                If MyXml.GetElementsByTagName("RequesterType")(0).InnerText = "ThirdParty" Then
                    RateQuery = RateQuery + PaymentXml.GetElementsByTagName("PostalCode")(0).InnerText.Replace(" ", "") + "&"
                Else
                    RateQuery = RateQuery + "" + "&"
                End If

                '"74104"  
                RateQuery = RateQuery + "TPBCountry="
                If MyXml.GetElementsByTagName("RequesterType")(0).InnerText = "ThirdParty" Then
                    RateQuery = RateQuery + PaymentXml.GetElementsByTagName("CountryCode")(0).InnerText + "&"
                Else
                    RateQuery = RateQuery + "" + "&"
                End If

                '"US"
                RateQuery = RateQuery + "TPBAcct="
                If MyXml.GetElementsByTagName("RequesterType")(0).InnerText = "ThirdParty" Then
                    RateQuery = RateQuery + PaymentXml.GetElementsByTagName("PayerAccountNumber")(0).InnerText + "&"
                Else
                    RateQuery = RateQuery + "" + "&"
                End If
            Else
                RateQuery = RateQuery + "TPBAff="
                RateQuery = RateQuery + "" + "&"
                RateQuery = RateQuery + "TPBPay="
                RateQuery = RateQuery + "" + "&"
                RateQuery = RateQuery + "TPBZip="
                RateQuery = RateQuery + "" + "&"
                '"74104"  
                RateQuery = RateQuery + "TPBCountry="
                RateQuery = RateQuery + "" + "&"
                '"US"
                RateQuery = RateQuery + "TPBAcct="
                RateQuery = RateQuery + "" + "&"

            End If
            '"US"
            'Commodity Lines
            Try
                Dim Itemxmlnode As System.Xml.XmlNodeList = Nothing
                Itemxmlnode = MyXml.GetElementsByTagName("Packagedetails")
                Dim itemno As Integer = 1
                For itemcount As Integer = 0 To Itemxmlnode.Count - 1


                    RateQuery = RateQuery & "Wgt" & itemno & "="
                    Dim WeightValue As Integer = 0
                    Try
                        WeightValue = Math.Round(Double.Parse(MyXml.GetElementsByTagName("WeightValue")(itemcount).InnerText), 0)
                    Catch ex As Exception
                        WeightValue = MyXml.GetElementsByTagName("WeightValue")(itemcount).InnerText
                    End Try
                    RateQuery = RateQuery + WeightValue.ToString() + "&"
                    RateQuery = RateQuery & "Class" & itemno & "="
                    RateQuery = RateQuery + MyXml.GetElementsByTagName("Class")(itemcount).InnerText + "&"


                    RateQuery = RateQuery & "UnitNo" & itemno & "="
                    RateQuery = RateQuery + MyXml.GetElementsByTagName("NumberOfBoxes")(itemcount).InnerText + "&"
                    RateQuery = RateQuery & "UnitType" & itemno & "="
                    Dim strLpackType As String = ""
                    Dim strLpackTypeCode As String = ""
                    Try
                        strLpackType = MyXml.GetElementsByTagName("PackageType")(itemcount).InnerText.ToString().Trim



                        If strLpackType.ToUpper.StartsWith("BAG") Then
                            strLpackTypeCode = "BAG"
                        ElseIf strLpackType.ToUpper.StartsWith("BALE") Then
                            strLpackTypeCode = "BL"
                        ElseIf strLpackType.ToUpper.StartsWith("BARREL") Then
                            strLpackTypeCode = "BRL"
                        ElseIf strLpackType.ToUpper.StartsWith("BASKET") Then
                            strLpackTypeCode = "BSK"
                        ElseIf strLpackType.ToUpper.StartsWith("BOX") Then
                            strLpackTypeCode = "BX"
                        ElseIf strLpackType.ToUpper.StartsWith("BUCKET") Then
                            strLpackTypeCode = "BKT"



                        ElseIf strLpackType.ToUpper.StartsWith("BULKHEAD") Then
                            strLpackTypeCode = "BKT"
                        ElseIf strLpackType.ToUpper.StartsWith("BUNDLE") Then
                            strLpackTypeCode = "BDL"
                        ElseIf strLpackType.ToUpper.StartsWith("CARBOY") Then
                            strLpackTypeCode = "CRB"
                        ElseIf strLpackType.ToUpper.StartsWith("CARTON") Then
                            strLpackTypeCode = "CTN"
                        ElseIf strLpackType.ToUpper.StartsWith("CASE") Then
                            strLpackTypeCode = "CS"
                        ElseIf strLpackType.ToUpper.StartsWith("CHEST") Then
                            strLpackTypeCode = "CHT"
                        ElseIf strLpackType.ToUpper.StartsWith("COIL") Then
                            strLpackTypeCode = "CL"
                        ElseIf strLpackType.ToUpper.StartsWith("CRATE") Then
                            strLpackTypeCode = "CRT"
                        ElseIf strLpackType.ToUpper.StartsWith("CYLINDER") Then
                            strLpackTypeCode = "CYL"
                        ElseIf strLpackType.ToUpper.StartsWith("DRUM") Then
                            strLpackTypeCode = "DR"
                        ElseIf strLpackType.ToUpper.StartsWith("FIRKIN") Then
                            strLpackTypeCode = "FIR"
                        ElseIf strLpackType.ToUpper.StartsWith("HAMPER") Then
                            strLpackTypeCode = "HMP"
                        ElseIf strLpackType.ToUpper.StartsWith("HOGSHEAD") Then
                            strLpackTypeCode = "HHD"
                        ElseIf strLpackType.ToUpper.StartsWith("KEG") Then
                            strLpackTypeCode = "KEG"
                        ElseIf strLpackType.ToUpper.StartsWith("PACKAGE") Then
                            strLpackTypeCode = "PKG"
                        ElseIf strLpackType.ToUpper.StartsWith("PAIL") Then
                            strLpackTypeCode = "PL"
                        ElseIf strLpackType.ToUpper.StartsWith("PALLET") Then
                            strLpackTypeCode = "PLT"
                        ElseIf strLpackType.ToUpper.StartsWith("PIECE") Then
                            strLpackTypeCode = "PC"
                        ElseIf strLpackType.ToUpper.StartsWith("RACK") Then
                            strLpackTypeCode = "RK"
                        ElseIf strLpackType.ToUpper.StartsWith("REEL") Then
                            strLpackTypeCode = "REL"
                        ElseIf strLpackType.ToUpper.StartsWith("ROLL") Then
                            strLpackTypeCode = "RL"

                        ElseIf strLpackType.ToUpper.StartsWith("SKID") Then
                            strLpackTypeCode = "SKD"
                        ElseIf strLpackType.ToUpper.StartsWith("SLIP SHEET") Then
                            strLpackTypeCode = "SLP"
                        ElseIf strLpackType.ToUpper.StartsWith("TOTE") Then
                            strLpackTypeCode = "TOTE"



                        ElseIf strLpackType.ToUpper.StartsWith("TRUNK") Then
                            strLpackTypeCode = "TRK"
                        ElseIf strLpackType.ToUpper.StartsWith("TUBE") Then
                            strLpackTypeCode = "TB"
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If strLpackTypeCode = "" Then
                            strLpackTypeCode = strLpackType.ToUpper
                        End If
                    Catch ex As Exception

                    End Try

                    RateQuery = RateQuery + strLpackTypeCode + "&"
                    Try
                        If MyXml.GetElementsByTagName("NMFCCode")(itemcount).InnerText <> "" Then
                            Dim arrNMFCNo As [String]() = Nothing
                            arrNMFCNo = New [String](1) {}
                            arrNMFCNo = MyXml.GetElementsByTagName("NMFCCode")(itemcount).InnerText.Split("-"c)
                            If arrNMFCNo.Length <= 2 Then
                                RateQuery = RateQuery + "NMFCItem" + itemno.ToString() + "="
                                RateQuery = RateQuery + arrNMFCNo(0) + "&"
                                RateQuery = RateQuery + "NMFCSub" + itemno.ToString() + "="
                                RateQuery = RateQuery + arrNMFCNo(1) + "&"
                            ElseIf arrNMFCNo.Length <= 1 Then
                                RateQuery = RateQuery + "NMFCItem" + itemno.ToString() + "="
                                RateQuery = RateQuery + arrNMFCNo(0) + "&"
                                RateQuery = RateQuery + "NMFCSub" + itemno.ToString() + "="
                                RateQuery = RateQuery + "00" + "&"
                            Else
                                RateQuery = RateQuery + "NMFCItem" + itemno.ToString() + "="
                                RateQuery = RateQuery + "&"
                                RateQuery = RateQuery + "NMFCSub" + itemno.ToString() + "="
                                RateQuery = RateQuery + "&"
                            End If
                        End If

                    Catch ex As Exception

                    End Try


                    itemno += 1
                Next
            Catch ex As Exception
            End Try

            'Shipment Specifics
            Try
                arrDate = New [String](2) {}
                arrDate = MyXml.GetElementsByTagName("ShipDate")(0).InnerText.Split("-"c)
                RateQuery = RateQuery & "ShipMonth="
                'ShipDate
                RateQuery = RateQuery + arrDate(1).ToString().Trim() + "&"
                RateQuery = RateQuery & "ShipDay="
                RateQuery = RateQuery + arrDate(2).ToString().Trim() + "&"
                RateQuery = RateQuery & "ShipYear="
                RateQuery = RateQuery + arrDate(0).ToString().Trim() + "&"
                If MyXml.GetElementsByTagName("Length")(0).InnerText <> "" Then
                    '   arrDimensions = New [String](2) {}
                    ' arrDimensions = MyXml.GetElementsByTagName("Dimensions")(0).InnerText.Split("X"c)
                    'RateQuery = RateQuery + "FrtLng=";
                    'RateQuery = RateQuery + arrDimensions[0].ToString().Trim() + "&";
                    'RateQuery = RateQuery + "FrtWdth=";
                    'RateQuery = RateQuery + arrDimensions[1].ToString().Trim() + "&";
                    'RateQuery = RateQuery + "FrtHght=";
                    'RateQuery = RateQuery + arrDimensions[2].ToString().Trim() + "&";

                    dblDim = Convert.ToDouble(MyXml.GetElementsByTagName("Length")(0).InnerText.ToString().Trim()) * Convert.ToDouble(MyXml.GetElementsByTagName("Width")(0).InnerText.ToString().Trim()) * Convert.ToDouble(MyXml.GetElementsByTagName("Height")(0).InnerText.ToString().Trim())
                    dblDim = dblDim / 1728

                    RateQuery = RateQuery & "Cube="
                    RateQuery = RateQuery + Math.Ceiling(dblDim).ToString() + "&"
                End If


                RateQuery = RateQuery & "FrtLWHType="
                If MyXml.GetElementsByTagName("DimensionUnit")(0).InnerText.ToUpper.Contains("IN") Then
                    RateQuery = RateQuery & "IN" & "&"
                Else
                    RateQuery = RateQuery & MyXml.GetElementsByTagName("DimensionUnit")(0).InnerText & "&"
                End If

                'Additional Options
                RateQuery = RateQuery & "Acc_GRD_PU="
                Try
                    If MyXml.GetElementsByTagName("LiftGatePickup")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try

                RateQuery = RateQuery & "Acc_IPU="
                Try
                    If MyXml.GetElementsByTagName("InsidePickup")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try

                RateQuery = RateQuery & "Acc_LAP="
                Try
                    If MyXml.GetElementsByTagName("LimitedAccessPickup")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                        RateQuery = RateQuery & "LAPType="
                        Try
                            If MyXml.GetElementsByTagName("LimitedAccessPickupType")(0).InnerText = "Church" Then
                                RateQuery = RateQuery & "C" & "&"
                            ElseIf MyXml.GetElementsByTagName("LimitedAccessPickupType")(0).InnerText = "Military Site" Then
                                RateQuery = RateQuery & "M" & "&"
                            ElseIf MyXml.GetElementsByTagName("LimitedAccessPickupType")(0).InnerText = "School" Then
                                RateQuery = RateQuery & "S" & "&"
                            ElseIf MyXml.GetElementsByTagName("LimitedAccessPickupType")(0).InnerText = "Mini Storage" Then
                                RateQuery = RateQuery & "U" & "&"
                            ElseIf MyXml.GetElementsByTagName("LimitedAccessPickupType")(0).InnerText = "Other" Then
                                RateQuery = RateQuery & "O" & "&"
                            End If
                        Catch ex As Exception
                            RateQuery = RateQuery & "O" & "&"
                        End Try
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try

                RateQuery = RateQuery & "Acc_RPU="
                Try
                    If MyXml.GetElementsByTagName("ResidentialPickup")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try

                'RateQuery = RateQuery & "Acc_CSD="
                'If MyXml.GetElementsByTagName("ConstrSiteDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                '    RateQuery = RateQuery & "Y" & "&"
                'Else
                '    RateQuery = RateQuery & "" & "&"
                'End If

                RateQuery = RateQuery & "Acc_GRD_DEL="
                Try
                    If MyXml.GetElementsByTagName("LiftGateDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try

                RateQuery = RateQuery & "Acc_IDEL="
                Try
                    If MyXml.GetElementsByTagName("InsideDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If

                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try

                RateQuery = RateQuery & "Acc_LAD="
                Try
                    If MyXml.GetElementsByTagName("LimitedAccessDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                        RateQuery = RateQuery & "LADType="
                        Try
                            If MyXml.GetElementsByTagName("LimitedAccessDeliveryType")(0).InnerText = "Church" Then
                                RateQuery = RateQuery & "C" & "&"
                            ElseIf MyXml.GetElementsByTagName("LimitedAccessDeliveryType")(0).InnerText = "Military Site" Then
                                RateQuery = RateQuery & "M" & "&"
                            ElseIf MyXml.GetElementsByTagName("LimitedAccessDeliveryType")(0).InnerText = "School" Then
                                RateQuery = RateQuery & "S" & "&"
                            ElseIf MyXml.GetElementsByTagName("LimitedAccessDeliveryType")(0).InnerText = "Mini Storage" Then
                                RateQuery = RateQuery & "U" & "&"
                            ElseIf MyXml.GetElementsByTagName("LimitedAccessDeliveryType")(0).InnerText = "Other" Then
                                RateQuery = RateQuery & "O" & "&"
                            End If
                        Catch ex As Exception
                            RateQuery = RateQuery & "O" & "&"
                        End Try
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try
                RateQuery = RateQuery & "Acc_RDEL="
                Try
                    If MyXml.GetElementsByTagName("ResidentialDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try

                'RateQuery = RateQuery & "Acc_FLATBD="
                'If MyXml.GetElementsByTagName("FlatbedDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                '    RateQuery = RateQuery & "Y" & "&"
                'Else
                '    RateQuery = RateQuery & "" & "&"
                'End If

                RateQuery = RateQuery & "Acc_NFOT="
                Try
                    If MyXml.GetElementsByTagName("DoNotStack")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try

                RateQuery = RateQuery & "Acc_ARR="
                Try
                    If MyXml.GetElementsByTagName("ArrivalNotification")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try

                RateQuery = RateQuery & "Acc_CAP="
                Try
                    If MyXml.GetElementsByTagName("CapacityLoad")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try

                Try
                    If MyXml.GetElementsByTagName("CODAmount")(0).InnerText > 0 Then
                        RateQuery = RateQuery & "Acc_COD="
                        RateQuery = RateQuery & "Y" & "&"
                        RateQuery = RateQuery & "CODAmount="
                        RateQuery = RateQuery + MyXml.GetElementsByTagName("CODAmount")(0).InnerText + "&"
                    End If
                Catch ex As Exception

                End Try

                RateQuery = RateQuery & "Acc_OD="
                Try
                    Dim overd As String = ""
                    Try
                        overd = MyXml.GetElementsByTagName("OverLength")(0).InnerText.ToUpper()
                    Catch ex As Exception
                    End Try
                    Try
                        If overd.Trim() = "" Then
                            overd = MyXml.GetElementsByTagName("Oversize")(0).InnerText.ToUpper()
                        End If
                    Catch ex As Exception
                    End Try

                    If overd.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                        RateQuery = RateQuery & "ODLongestSide=" & MyXml.GetElementsByTagName("Length")(0).InnerText.ToString().Trim() & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try


                RateQuery = RateQuery & "Acc_FRE="
                Try
                    If MyXml.GetElementsByTagName("FreezeProtection")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try

                Try

                    RateQuery = RateQuery & "Acc_SS="
                    If MyXml.GetElementsByTagName("SingleShipment")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If

                    RateQuery = RateQuery & "Acc_SEG="
                    If MyXml.GetElementsByTagName("SortAndSegregate")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If

                    RateQuery = RateQuery & "Acc_TRPACK="
                    If MyXml.GetElementsByTagName("TruckPackBoxes")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If

                    RateQuery = RateQuery & "Acc_BLKH="
                    If MyXml.GetElementsByTagName("SecureShipDivider")(0).InnerText.ToUpper() = "TRUE" Then
                        RateQuery = RateQuery & "Y" & "&"
                    Else
                        RateQuery = RateQuery & "" & "&"
                    End If


                Catch ex As Exception

                End Try



                Try
                    If MyXml.GetElementsByTagName("TimeKeeper")(0).InnerText.ToUpper() = "Y" Then
                        RateQuery = RateQuery + "TimeKeeper="
                        RateQuery = RateQuery + MyXml.GetElementsByTagName("TimeKeeper")(0).InnerText + "&"

                        RateQuery = RateQuery + "DeliveryDateType="
                        RateQuery = RateQuery + MyXml.GetElementsByTagName("DeliveryDateType")(0).InnerText + "&"
                        Try
                            If MyXml.GetElementsByTagName("DeliveryDateType")(0).InnerText.ToUpper() = "BY" Or MyXml.GetElementsByTagName("DeliveryDateType")(0).InnerText.ToUpper() = "ON" Then
                                RateQuery = RateQuery + "DeliveryDate="
                                RateQuery = RateQuery + DateTime.Parse(MyXml.GetElementsByTagName("DeliveryDate")(0).InnerText.ToString()).ToString("MM/dd/yyyy") + "&"
                            Else
                                RateQuery = RateQuery + "DeliveryDateMin="
                                RateQuery = RateQuery + DateTime.Parse(MyXml.GetElementsByTagName("DeliveryDateMin")(0).InnerText.ToString()).ToString("MM/dd/yyyy") + "&"
                                RateQuery = RateQuery + "DeliveryDateMax="
                                RateQuery = RateQuery + DateTime.Parse(MyXml.GetElementsByTagName("DeliveryDateMax")(0).InnerText.ToString()).ToString("MM/dd/yyyy") + "&"
                            End If
                        Catch ex As Exception
                            RateQuery = RateQuery + "" + "&"
                        End Try

                        RateQuery = RateQuery + "DeliveryTimeType="
                        RateQuery = RateQuery + MyXml.GetElementsByTagName("DeliveryTimeType")(0).InnerText + "&"
                        Try
                            If MyXml.GetElementsByTagName("DeliveryTimeType")(0).InnerText.ToUpper() = "BY" Then
                                RateQuery = RateQuery + "DeliveryTime="
                                RateQuery = RateQuery + MyXml.GetElementsByTagName("DeliveryTime")(0).InnerText + "&"
                            Else
                                RateQuery = RateQuery + "DeliveryTimeMin="
                                RateQuery = RateQuery + MyXml.GetElementsByTagName("DeliveryTimeMin")(0).InnerText + "&"
                                RateQuery = RateQuery + "DeliveryTimeMax="
                                RateQuery = RateQuery + MyXml.GetElementsByTagName("DeliveryTimeMax")(0).InnerText + "&"
                            End If
                        Catch ex As Exception
                            RateQuery = RateQuery + "" + "&"
                        End Try
                    End If
                Catch ex As Exception
                    RateQuery = RateQuery & "" & "&"
                End Try


            Catch ex As Exception
            End Try

            Try
                RateQuery = RateQuery & "Acc_HAZ="
                Dim HamatVAL As String = "N"
                Try
                    If MyXml.GetElementsByTagName("DgGoods")(0).InnerText.ToUpper() = "TRUE" Then
                        HamatVAL = "Y"
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXml.GetElementsByTagName("HazMat")(0).InnerText.ToUpper.Contains("Y") Then
                        HamatVAL = "Y"
                    End If
                Catch ex As Exception

                End Try
                RateQuery = RateQuery + HamatVAL + "&"
            Catch ex As Exception

            End Try

            Dim myRequest As HttpWebRequest = DirectCast(HttpWebRequest.Create(RATEURL + RateQuery), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "GET"
            myRequest.ContentType = "application/x-www-form-urlencoded"
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            myResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)
            'Dim ReceiveStream As Stream
            Dim ReceiveStream As Stream = myResponse.GetResponseStream()
            Dim readStream As New StreamReader(ReceiveStream)
            Result = readStream.ReadToEnd()

            Dim MyXMLDocument As New System.Xml.XmlDocument()
            MyXMLDocument.LoadXml(Result)

            ' addquery(Result)
            Dim FreightXML As XmlNodeList = MyXMLDocument.SelectNodes("ABF/ERROR")
            If FreightXML.Count > 0 Then

                Dim strShipResult As String = "<ShipResult>" + Environment.NewLine
                strShipResult = strShipResult + "<Error>"
                strShipResult = strShipResult + "<Carrier>ABF</Carrier>"
                strShipResult = strShipResult + "<ErrorMessage>"
                strShipResult = strShipResult + FreightXML(0).SelectSingleNode("ERRORMESSAGE").InnerText
                strShipResult = strShipResult + "</ErrorMessage>" + Environment.NewLine
                strShipResult = strShipResult + "</Error>"
                strShipResult = strShipResult + "</ShipResult>"
                Return strShipResult
            Else

                Dim strShipResult As String = "<ShipResult>" + Environment.NewLine
                strShipResult = strShipResult + "<TotalCharges>"
                strShipResult = strShipResult + MyXMLDocument.GetElementsByTagName("CHARGE")(0).InnerText
                'strShipResult = strShipResult + "4.4"
                strShipResult = strShipResult + "</TotalCharges>"
                strShipResult = strShipResult + "</ShipResult>"
                Return strShipResult
            End If



        Catch ex As Exception
            Dim strShipResult As String = "<ShipResult>" + Environment.NewLine
            strShipResult = strShipResult + "<Error>"
            strShipResult = strShipResult + "<Carrier>ABF</Carrier>"
            strShipResult = strShipResult + "<ErrorMessage>"
            strShipResult = strShipResult + "ABF Freight" + ex.Message
            strShipResult = strShipResult + "</ErrorMessage>" + Environment.NewLine
            strShipResult = strShipResult + "</Error>"
            strShipResult = strShipResult + "</ShipResult>"
            Return strShipResult

        End Try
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
    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        e.Graphics.DrawImage(im, 0, 0, 390, CInt(labellength))
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub

    Protected Overrides Sub Finalize()
        MyBase.Finalize()
    End Sub
End Class
