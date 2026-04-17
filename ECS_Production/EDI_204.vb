Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.IO
Imports System.Net
Imports System.Net.Security
Imports System.Security.Cryptography.X509Certificates
Imports System.Text
Imports Renci.SshNet

Public Class EDI_204
    Dim strResultXML As String
    Dim xmlDoc As XmlDocument
    Dim MyXml As New XmlDocument


    Public Function ProcessEDI204(ByVal strShipxml As String, ByVal tar As String)
        Dim strResult As [String] = ""
        Dim strXML As String =
        strResultXML = ""
        Dim FTPUserid As String = ""
        Dim FTPPassword As String = ""
        Dim FTPURL As String = ""
        Dim strTariffname As String = ""
        Try
            xmlDoc = New System.Xml.XmlDocument()
            Dim strResponse As String = ""
            xmlDoc.LoadXml(strShipxml)
            Dim StrPath = labelpath
            'StringReader stringReader = new StringReader(strXMLDoc);
            'xmlDoc.LoadXml(strShipxml)

            'String strFileName = DateTime.Now.ToString("yyyyMMddhhmmss") + "_" + RemoveStar(xmlDoc.GetElementsByTagName("ConsolidatedID")[0].InnerText) + ".TMP";
            Dim strFileName As [String] = "204_" & DateTime.Now.ToString("yyyyMMddhhmmss") & ".edi"
            'Dim strPath As [String] = HttpContext.Current.Server.MapPath("BatchFiles") & "\" & strFileName
            'try
            '{
            '    File.Create(strPath);
            '}
            'catch (Exception ex) { }


            FTPUserid = xmlDoc.GetElementsByTagName("FTPUserID")(0).InnerText
            FTPPassword = xmlDoc.GetElementsByTagName("FTPPwd")(0).InnerText
            FTPURL = xmlDoc.GetElementsByTagName("FTPUrl")(0).InnerText



            Dim dtCurrentDate As New DateTime()
            dtCurrentDate = DateTime.Now
            Dim iIncludedSegments As Integer = 0
            Dim strContent As New StringBuilder()



            'ISA Module
            strContent.Append(("ISA*00*          *00*          *ZZ*" & RemoveStar(xmlDoc.GetElementsByTagName("GSReceiverID")(0).InnerText.PadRight(15)) & "*" & RemoveStar(xmlDoc.GetElementsByTagName("ISAReceiverQualifierID")(0).InnerText) & "*" & RemoveStar(xmlDoc.GetElementsByTagName("ISAReceiverID")(0).InnerText.PadRight(15)) & "*" & dtCurrentDate.ToString("yyMMdd") & "*" & dtCurrentDate.ToString("hhmm") & "*U*00401*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText) & "*0*" & RemoveStar(xmlDoc.GetElementsByTagName("Environment")(0).InnerText) & "*>") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            'GS Module
            strContent.Append(("GS*SM*" & RemoveStar(xmlDoc.GetElementsByTagName("GSReceiverID")(0).InnerText) & "*" & RemoveStar(xmlDoc.GetElementsByTagName("ISAReceiverID")(0).InnerText) & "*" & dtCurrentDate.ToString("yyyyMMdd") & "*" & dtCurrentDate.ToString("hhmm") & "*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText) & "*X*004010") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            'ST -Transaction Header (MANDATORY)								
            strContent.Append(("ST*204*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'B2- Shipment Begining Segment (MANDATORY)							
            strContent.Append(("B2**" & RemoveStar(xmlDoc.GetElementsByTagName("SCACCode")(0).InnerText) & "**" & RemoveStar(xmlDoc.GetElementsByTagName("ShipmentID")(0).InnerText) & "**" & RemoveStar(xmlDoc.GetElementsByTagName("PaymentType")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'B2A--Set Purpose
            strContent.Append(("B2A*00*" & "LT") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            'L11*55455*CO~
            Try
                If xmlDoc.GetElementsByTagName("PurchaseOrderNo")(0).InnerText.Trim() <> "" Then
                    strContent.Append(("L11*" + xmlDoc.GetElementsByTagName("PurchaseOrderNo")(0).InnerText + "*" & "PO") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1
                End If
            Catch ex As Exception

            End Try


            Try
                Dim dt As New DateTime()
                dt = Convert.ToDateTime(xmlDoc.GetElementsByTagName("RespondByDate")(0).InnerText)

                'G62*64*20100528*1*1000~
                strContent.Append(("G62*64*" & dt.ToString("yyyyMMdd") & "*1*" & dt.ToString("HHMM")) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                iIncludedSegments = iIncludedSegments + 1

            Catch ex As Exception

            End Try



            'MS3*RBTW*B**M~
            strContent.Append(("MS3*" & RemoveStar(xmlDoc.GetElementsByTagName("SCACCode")(0).InnerText) & "*B**" & RemoveStar(xmlDoc.GetElementsByTagName("TransportMode")(0).InnerText) & "") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            'NTE*ZZZ*THESE ARE HEADER NOTES.~
            If xmlDoc.GetElementsByTagName("TransportMode")(0).InnerText.ToUpper() = "SC" Then

            End If
            strContent.Append(("NTE*ZZZ*" & RemoveStar(xmlDoc.GetElementsByTagName("ShipperAgentFreeFormText")(0).InnerText) & "") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1


            'N1---Shipper Name
            'strContent.Append(("N1*BT*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/CompanyName").InnerText & "*ZZ*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/IdentificationCode").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            strContent.Append(("N1*BT*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/CompanyName").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'N3 - Address Information (MANDATORY)								
            strContent.Append(("N3*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/Address1").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'N4 - Location - SH - Ship From Location  (MANDATORY)								
            strContent.Append(("N4*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/City").InnerText) & "*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/State").InnerText) & "*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/ZipCode").InnerText) & "*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/Country").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            'G61--Contact Information
            strContent.Append(("G61*CN*" & xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/Contact").InnerText & "*TE*" & xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/PhoneNo").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            'N7**123456*********FT~
            strContent.Append(("N7**" & RemoveStar(xmlDoc.GetElementsByTagName("EquipementNumber")(0).InnerText) & "*********" & RemoveStar(xmlDoc.GetElementsByTagName("Equipementcode")(0).InnerText) & "") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            Dim xmlListPack As XmlNodeList = Nothing
            xmlListPack = xmlDoc.SelectNodes("ConsolidatedEDI/ConsolidatedMainInfo/LoadGoods")
            Dim CommodityCount As Integer = 0
            Dim StopCount As Integer = 0
            For iPackCount As Integer = 0 To xmlListPack.Count - 1
                Try
                    StopCount = StopCount + 1
                    'for loop ends
                    strContent.Append(("S5*" & (StopCount).ToString() & "*" & xmlListPack.Item(iPackCount)("LoadType").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1

                    Try
                        Dim dt As New DateTime()
                        dt = Convert.ToDateTime(xmlListPack.Item(iPackCount)("ShipOnDateAfter").InnerText)

                        'G62*64*20100528*1*1000~
                        strContent.Append(("G62*37*" & dt.ToString("yyyyMMdd") & "*I*" & dt.ToString("HHMM")) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                        iIncludedSegments = iIncludedSegments + 1

                    Catch ex As Exception

                    End Try

                    Try
                        Dim dt As New DateTime()
                        dt = Convert.ToDateTime(xmlListPack.Item(iPackCount)("ShipOnDateBefore").InnerText)

                        'G62*64*20100528*1*1000~
                        strContent.Append(("G62*38*" & dt.ToString("yyyyMMdd") & "*K*" & dt.ToString("HHMM")) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                        iIncludedSegments = iIncludedSegments + 1

                    Catch ex As Exception

                    End Try

                    Dim xmlAddress As XmlNodeList = Nothing
                    xmlAddress = xmlListPack(iPackCount).SelectNodes("ShipFromDetails")

                    'N1---Shipper Name
                    strContent.Append(("N1*SF*" & RemoveStar(xmlAddress.Item(0)("CompanyName").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1
                    'N3 - Address Information (MANDATORY)								
                    strContent.Append(("N3*" & RemoveStar(xmlAddress.Item(0)("Address1").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1
                    'N4 - Location - SH - Ship From Location  (MANDATORY)								
                    strContent.Append(("N4*" & RemoveStar(xmlAddress.Item(0)("City").InnerText) & "*" & RemoveStar(xmlAddress.Item(0)("State").InnerText) & "*" & RemoveStar(xmlAddress.Item(0)("ZipCode").InnerText) & "*" & RemoveStar(xmlAddress.Item(0)("Country").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1

                    'G61--Contact Information
                    strContent.Append(("G61*CN*" & xmlAddress.Item(0)("Contact").InnerText & "*TE*" & xmlAddress.Item(0)("PhoneNo").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1


                    Dim xmlListLineItems As XmlNodeList = Nothing
                    xmlListLineItems = xmlListPack(iPackCount).SelectNodes("PackageDetails/Package")


                    For iLineCount As Integer = 0 To xmlListLineItems.Count - 1
                        CommodityCount = CommodityCount + 1
                        Try

                            ' L5*1*OUTFITS, CLEANING STEAM*222222*N*PLT~
                            strContent.Append(("L5*" & (CommodityCount).ToString() & "*" & RemoveStar(xmlListLineItems.Item(iLineCount)("CommodityName").InnerText) & "*" & RemoveStar(xmlListLineItems.Item(iLineCount)("NMFCCOde").InnerText) & "*N*" & xmlListLineItems.Item(iLineCount)("PackageType").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                            iIncludedSegments = iIncludedSegments + 1


                            strContent.Append(("AT8*G*L*" & RemoveStar(xmlListLineItems.Item(iLineCount)("GrossWeight").InnerText) & "*" & xmlListLineItems.Item(iLineCount)("Quantity").InnerText & "*" & xmlListLineItems.Item(iLineCount)("NoOfPallets").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                            iIncludedSegments = iIncludedSegments + 1


                        Catch ex As Exception

                        End Try
                    Next


                Catch ex As Exception

                End Try
            Next

            Dim xmlListPackUnload As XmlNodeList = Nothing
            xmlListPack = xmlDoc.SelectNodes("ConsolidatedEDI/ConsolidatedMainInfo/UnloadGoods")
            Dim CommodityCountUN As Integer = 0
            For iPackCount As Integer = 0 To xmlListPack.Count - 1
                Try
                    StopCount = StopCount + 1
                    'for loop ends
                    strContent.Append(("S5*" & (StopCount).ToString() & "*" & xmlListPack.Item(iPackCount)("LoadType").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1

                    Try
                        ' L11*444*PO~
                        If xmlListPack.Item(iPackCount)("OrderNumber").InnerText.Trim() <> "" Then
                            strContent.Append(("L11*" & xmlListPack.Item(iPackCount)("OrderNumber").InnerText & "*CO") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                            iIncludedSegments = iIncludedSegments + 1

                        End If

                    Catch ex As Exception

                    End Try

                    Try
                        Dim dt As New DateTime()
                        dt = Convert.ToDateTime(xmlListPack.Item(iPackCount)("DeliveryOnDateAfter").InnerText)

                        strContent.Append(("G62*53*" & dt.ToString("yyyyMMdd") & "*G*" & dt.ToString("HHMM")) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                        iIncludedSegments = iIncludedSegments + 1

                    Catch ex As Exception

                    End Try

                    Try
                        Dim dt As New DateTime()
                        dt = Convert.ToDateTime(xmlListPack.Item(iPackCount)("DeliveryOnDateBefore").InnerText)

                        'G62*64*20100528*1*1000~
                        strContent.Append(("G62*54*" & dt.ToString("yyyyMMdd") & "*K*" & dt.ToString("HHMM")) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                        iIncludedSegments = iIncludedSegments + 1

                    Catch ex As Exception

                    End Try

                    Dim xmlAddress As XmlNodeList = Nothing
                    xmlAddress = xmlListPack(iPackCount).SelectNodes("ShipTODetails")

                    'N1---Shipper Name
                    strContent.Append(("N1*ST*" & RemoveStar(xmlAddress.Item(0)("CompanyName").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1
                    'N3 - Address Information (MANDATORY)								
                    strContent.Append(("N3*" & RemoveStar(xmlAddress.Item(0)("Address1").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1
                    'N4 - Location - SH - Ship From Location  (MANDATORY)								
                    strContent.Append(("N4*" & RemoveStar(xmlAddress.Item(0)("City").InnerText) & "*" & RemoveStar(xmlAddress.Item(0)("State").InnerText) & "*" & RemoveStar(xmlAddress.Item(0)("ZipCode").InnerText) & "*" & RemoveStar(xmlAddress.Item(0)("Country").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1

                    'G61--Contact Information
                    strContent.Append(("G61*IC*" & xmlAddress.Item(0)("Contact").InnerText & "*TE*" & xmlAddress.Item(0)("PhoneNo").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1



                    Dim xmlListLineItems As XmlNodeList = Nothing
                    xmlListLineItems = xmlListPack(iPackCount).SelectNodes("PackageDetails/Package")


                    For iLineCount As Integer = 0 To xmlListLineItems.Count - 1
                        CommodityCountUN = CommodityCountUN + 1
                        Try

                            ' L5*1*OUTFITS, CLEANING STEAM*222222*N*PLT~
                            strContent.Append(("L5*" & (CommodityCountUN).ToString() & "*" & RemoveStar(xmlListLineItems.Item(iLineCount)("CommodityName").InnerText) & "*" & RemoveStar(xmlListLineItems.Item(iLineCount)("NMFCCOde").InnerText) & "*N*" & xmlListLineItems.Item(iLineCount)("PackageType").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                            iIncludedSegments = iIncludedSegments + 1


                            strContent.Append(("AT8*G*L*" & RemoveStar(xmlListLineItems.Item(iLineCount)("GrossWeight").InnerText) & "*" & xmlListLineItems.Item(iLineCount)("Quantity").InnerText & "*" & xmlListLineItems.Item(iLineCount)("NoOfPallets").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                            iIncludedSegments = iIncludedSegments + 1


                        Catch ex As Exception

                        End Try
                    Next


                Catch ex As Exception

                End Try
            Next


            strContent.Append(("L3*" & RemoveStar(xmlDoc.GetElementsByTagName("TotalWeight")(0).InnerText) & "*G") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append(("SE*" & iIncludedSegments & "*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            strContent.Append(("GE*1*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            strContent.Append(("IEA*1*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)

            Try
                EDI204log("EDI created Successfully")
            Catch ex1 As Exception

            End Try

            If strContent.ToString() <> "" Then
                Dim spath As String = Nothing
                'spath = "{0}\Dohrn\"
                spath = labelpath


                Try
                    If (Not System.IO.Directory.Exists(StrPath)) Then
                        System.IO.Directory.CreateDirectory(StrPath)
                    End If
                    If (Not System.IO.Directory.Exists(StrPath)) Then
                        System.IO.Directory.CreateDirectory(StrPath)
                    End If


                Catch ex As Exception

                End Try
                'spath = [String].Format(spath)
                spath = spath & strFileName
                '"BSE00008"
                Dim flatfilename As String = ""
                Try
                    If File.Exists(spath) Then


                        File.Delete(spath)
                    End If
                    'else
                    '{
                    Dim fs As New FileStream(spath, FileMode.OpenOrCreate, FileAccess.Write)
                    flatfilename = fs.Name
                    Dim sw As New StreamWriter(fs)
                    'BinaryWriter br = new BinaryWriter(fs);
                    Dim strEDIContent As [String] = strContent.ToString()

                    sw.Write(strEDIContent)
                    sw.Flush()
                    sw.Close()
                    sw.Dispose()
                    'br.Write(strEDIContent);
                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception
                    End Try
                Catch ex As Exception

                    strResultXML = ""
                    strResultXML = strResultXML & "<CHRobinsonReply>" + Environment.NewLine
                    strResultXML = strResultXML & "<Message_Type>Error</Message_Type>" + Environment.NewLine
                    strResultXML = strResultXML & "<Error>" + Environment.NewLine
                    strResultXML = strResultXML & "<ErrorMessage>"
                    strResultXML = strResultXML & ex.Message
                    strResultXML = strResultXML & "</ErrorMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</Error>" + Environment.NewLine
                    strResultXML = strResultXML & "</CHRobinsonReply>"

                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(strResultXML)
                        End Using
                        Return ""
                    Catch ex1 As Exception

                    End Try
                End Try
                Try

                    strResultXML = FTPUploadfile(flatfilename, FTPUserid, FTPPassword, FTPURL, "", "")
                    Try
                        EDI204log("EDI Upload Successfully")
                    Catch ex1 As Exception

                    End Try
                Catch ex As Exception

                End Try

                strResultXML = ""
                strResultXML = strResultXML & "<CHRobinsonReply>" + Environment.NewLine
                strResultXML = strResultXML & "<Message_Type>SUCCESS</Message_Type>" + Environment.NewLine
                strResultXML = strResultXML & "<Status>Test: Manifest Uploaded Successfully</Status>" + Environment.NewLine
                strResultXML = strResultXML & "</CHRobinsonReply>"

                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strResultXML)
                    End Using
                    Return ""
                Catch ex1 As Exception

                End Try
            End If

        Catch ex As Exception
            strResultXML = ""
            strResultXML = strResultXML & "<CHRobinsonReply>" + Environment.NewLine
            strResultXML = strResultXML & "<Message_Type>Error</Message_Type>" + Environment.NewLine
            strResultXML = strResultXML & "<Error>" + Environment.NewLine
            strResultXML = strResultXML & "<ErrorMessage>"
            strResultXML = strResultXML & ex.Message
            strResultXML = strResultXML & "</ErrorMessage>" + Environment.NewLine
            strResultXML = strResultXML & "</Error>" + Environment.NewLine
            strResultXML = strResultXML & "</CHRobinsonReply>"
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResultXML)
                End Using
                Return ""
            Catch ex1 As Exception

            End Try
        End Try

        Try
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strResultXML)
            End Using
            Return ""
        Catch ex1 As Exception

        End Try
        Return ""
    End Function
    Public Function Cancel204EDI(ByVal strShipxml As String, ByVal tar As String)
        Dim strResult As [String] = ""
        Dim strXML As String =
        strResultXML = ""
        Dim FTPUserid As String = ""
        Dim FTPPassword As String = ""
        Dim FTPURL As String = ""
        Dim strTariffname As String = ""
        Try
            xmlDoc = New System.Xml.XmlDocument()
            Dim strResponse As String = ""
            xmlDoc.LoadXml(strShipxml)
            Dim StrPath = labelpath
            'StringReader stringReader = new StringReader(strXMLDoc);
            'xmlDoc.LoadXml(strShipxml)

            'String strFileName = DateTime.Now.ToString("yyyyMMddhhmmss") + "_" + RemoveStar(xmlDoc.GetElementsByTagName("ConsolidatedID")[0].InnerText) + ".TMP";
            Dim strFileName As [String] = "204_" & DateTime.Now.ToString("yyyyMMddhhmmss") & ".edi"
            'Dim strPath As [String] = HttpContext.Current.Server.MapPath("BatchFiles") & "\" & strFileName
            'try
            '{
            '    File.Create(strPath);
            '}
            'catch (Exception ex) { }


            FTPUserid = xmlDoc.GetElementsByTagName("FTPUserID")(0).InnerText
            FTPPassword = xmlDoc.GetElementsByTagName("FTPPwd")(0).InnerText
            FTPURL = xmlDoc.GetElementsByTagName("FTPUrl")(0).InnerText



            Dim dtCurrentDate As New DateTime()
            dtCurrentDate = DateTime.Now
            Dim iIncludedSegments As Integer = 0
            Dim strContent As New StringBuilder()



            'ISA Module
            strContent.Append(("ISA*00*          *00*          *ZZ*" & RemoveStar(xmlDoc.GetElementsByTagName("GSReceiverID")(0).InnerText.PadRight(15)) & "*" & RemoveStar(xmlDoc.GetElementsByTagName("ISAReceiverQualifierID")(0).InnerText) & "*" & RemoveStar(xmlDoc.GetElementsByTagName("ISAReceiverID")(0).InnerText.PadRight(15)) & "*" & dtCurrentDate.ToString("yyMMdd") & "*" & dtCurrentDate.ToString("hhmm") & "*U*00401*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText) & "*0*" & RemoveStar(xmlDoc.GetElementsByTagName("Environment")(0).InnerText) & "*>") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            'GS Module
            strContent.Append(("GS*SM*" & RemoveStar(xmlDoc.GetElementsByTagName("GSReceiverID")(0).InnerText) & "*" & RemoveStar(xmlDoc.GetElementsByTagName("ISAReceiverID")(0).InnerText) & "*" & dtCurrentDate.ToString("yyyyMMdd") & "*" & dtCurrentDate.ToString("hhmm") & "*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText) & "*X*004010") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            'ST -Transaction Header (MANDATORY)								
            strContent.Append(("ST*204*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'B2- Shipment Begining Segment (MANDATORY)							
            strContent.Append(("B2**" & RemoveStar(xmlDoc.GetElementsByTagName("SCACCode")(0).InnerText) & "**" & RemoveStar(xmlDoc.GetElementsByTagName("ShipmentID")(0).InnerText) & "**" & RemoveStar(xmlDoc.GetElementsByTagName("PaymentType")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'B2A--Set Purpose
            strContent.Append(("B2A*01*" & "LT") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            'L11*55455*CO~
            Try
                If xmlDoc.GetElementsByTagName("PurchaseOrderNo")(0).InnerText.Trim() <> "" Then
                    strContent.Append(("L11*" + xmlDoc.GetElementsByTagName("PurchaseOrderNo")(0).InnerText + "*" & "PO") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1
                End If
            Catch ex As Exception

            End Try


            Try
                Dim dt As New DateTime()
                dt = Convert.ToDateTime(xmlDoc.GetElementsByTagName("RespondByDate")(0).InnerText)

                'G62*64*20100528*1*1000~
                strContent.Append(("G62*64*" & dt.ToString("yyyyMMdd") & "*1*" & dt.ToString("HHMM")) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                iIncludedSegments = iIncludedSegments + 1

            Catch ex As Exception

            End Try



            'MS3*RBTW*B**M~
            strContent.Append(("MS3*" & RemoveStar(xmlDoc.GetElementsByTagName("SCACCode")(0).InnerText) & "*B**" & RemoveStar(xmlDoc.GetElementsByTagName("TransportMode")(0).InnerText) & "") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            'NTE*ZZZ*THESE ARE HEADER NOTES.~
            If xmlDoc.GetElementsByTagName("TransportMode")(0).InnerText.ToUpper() = "SC" Then

            End If
            strContent.Append(("NTE*ZZZ*" & RemoveStar(xmlDoc.GetElementsByTagName("ShipperAgentFreeFormText")(0).InnerText) & "") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1


            'N1---Shipper Name
            'strContent.Append(("N1*BT*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/CompanyName").InnerText & "*ZZ*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/IdentificationCode").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            strContent.Append(("N1*BT*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/CompanyName").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'N3 - Address Information (MANDATORY)								
            strContent.Append(("N3*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/Address1").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            'N4 - Location - SH - Ship From Location  (MANDATORY)								
            strContent.Append(("N4*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/City").InnerText) & "*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/State").InnerText) & "*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/ZipCode").InnerText) & "*" & RemoveStar(xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/Country").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            'G61--Contact Information
            strContent.Append(("G61*CN*" & xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/Contact").InnerText & "*TE*" & xmlDoc.SelectSingleNode("ConsolidatedEDI/ConsolidatedMainInfo/BillToDetails/PhoneNo").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            'N7**123456*********FT~
            strContent.Append(("N7**" & RemoveStar(xmlDoc.GetElementsByTagName("EquipementNumber")(0).InnerText) & "*********" & RemoveStar(xmlDoc.GetElementsByTagName("Equipementcode")(0).InnerText) & "") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1

            Dim xmlListPack As XmlNodeList = Nothing
            xmlListPack = xmlDoc.SelectNodes("ConsolidatedEDI/ConsolidatedMainInfo/LoadGoods")
            Dim CommodityCount As Integer = 0
            Dim StopCount As Integer = 0
            For iPackCount As Integer = 0 To xmlListPack.Count - 1
                Try
                    StopCount = StopCount + 1
                    'for loop ends
                    strContent.Append(("S5*" & (StopCount).ToString() & "*" & xmlListPack.Item(iPackCount)("LoadType").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1

                    Try
                        Dim dt As New DateTime()
                        dt = Convert.ToDateTime(xmlListPack.Item(iPackCount)("ShipOnDateAfter").InnerText)

                        'G62*64*20100528*1*1000~
                        strContent.Append(("G62*37*" & dt.ToString("yyyyMMdd") & "*I*" & dt.ToString("HHMM")) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                        iIncludedSegments = iIncludedSegments + 1

                    Catch ex As Exception

                    End Try

                    Try
                        Dim dt As New DateTime()
                        dt = Convert.ToDateTime(xmlListPack.Item(iPackCount)("ShipOnDateBefore").InnerText)

                        'G62*64*20100528*1*1000~
                        strContent.Append(("G62*38*" & dt.ToString("yyyyMMdd") & "*K*" & dt.ToString("HHMM")) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                        iIncludedSegments = iIncludedSegments + 1

                    Catch ex As Exception

                    End Try

                    Dim xmlAddress As XmlNodeList = Nothing
                    xmlAddress = xmlListPack(iPackCount).SelectNodes("ShipFromDetails")

                    'N1---Shipper Name
                    strContent.Append(("N1*SF*" & RemoveStar(xmlAddress.Item(0)("CompanyName").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1
                    'N3 - Address Information (MANDATORY)								
                    strContent.Append(("N3*" & RemoveStar(xmlAddress.Item(0)("Address1").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1
                    'N4 - Location - SH - Ship From Location  (MANDATORY)								
                    strContent.Append(("N4*" & RemoveStar(xmlAddress.Item(0)("City").InnerText) & "*" & RemoveStar(xmlAddress.Item(0)("State").InnerText) & "*" & RemoveStar(xmlAddress.Item(0)("ZipCode").InnerText) & "*" & RemoveStar(xmlAddress.Item(0)("Country").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1

                    'G61--Contact Information
                    strContent.Append(("G61*CN*" & xmlAddress.Item(0)("Contact").InnerText & "*TE*" & xmlAddress.Item(0)("PhoneNo").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1


                    Dim xmlListLineItems As XmlNodeList = Nothing
                    xmlListLineItems = xmlListPack(iPackCount).SelectNodes("PackageDetails/Package")


                    For iLineCount As Integer = 0 To xmlListLineItems.Count - 1
                        CommodityCount = CommodityCount + 1
                        Try

                            ' L5*1*OUTFITS, CLEANING STEAM*222222*N*PLT~
                            strContent.Append(("L5*" & (CommodityCount).ToString() & "*" & RemoveStar(xmlListLineItems.Item(iLineCount)("CommodityName").InnerText) & "*" & RemoveStar(xmlListLineItems.Item(iLineCount)("NMFCCOde").InnerText) & "*N*" & xmlListLineItems.Item(iLineCount)("PackageType").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                            iIncludedSegments = iIncludedSegments + 1


                            strContent.Append(("AT8*G*L*" & RemoveStar(xmlListLineItems.Item(iLineCount)("GrossWeight").InnerText) & "*" & xmlListLineItems.Item(iLineCount)("Quantity").InnerText & "*" & xmlListLineItems.Item(iLineCount)("NoOfPallets").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                            iIncludedSegments = iIncludedSegments + 1


                        Catch ex As Exception

                        End Try
                    Next


                Catch ex As Exception

                End Try
            Next

            Dim xmlListPackUnload As XmlNodeList = Nothing
            xmlListPack = xmlDoc.SelectNodes("ConsolidatedEDI/ConsolidatedMainInfo/UnloadGoods")
            Dim CommodityCountUN As Integer = 0
            For iPackCount As Integer = 0 To xmlListPack.Count - 1
                Try
                    StopCount = StopCount + 1
                    'for loop ends
                    strContent.Append(("S5*" & (StopCount).ToString() & "*" & xmlListPack.Item(iPackCount)("LoadType").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1

                    Try
                        ' L11*444*PO~
                        If xmlListPack.Item(iPackCount)("OrderNumber").InnerText.Trim() <> "" Then
                            strContent.Append(("L11*" & xmlListPack.Item(iPackCount)("OrderNumber").InnerText & "*CO") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                            iIncludedSegments = iIncludedSegments + 1

                        End If

                    Catch ex As Exception

                    End Try

                    Try
                        Dim dt As New DateTime()
                        dt = Convert.ToDateTime(xmlListPack.Item(iPackCount)("DeliveryOnDateAfter").InnerText)

                        strContent.Append(("G62*53*" & dt.ToString("yyyyMMdd") & "*G*" & dt.ToString("HHMM")) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                        iIncludedSegments = iIncludedSegments + 1

                    Catch ex As Exception

                    End Try

                    Try
                        Dim dt As New DateTime()
                        dt = Convert.ToDateTime(xmlListPack.Item(iPackCount)("DeliveryOnDateBefore").InnerText)

                        'G62*64*20100528*1*1000~
                        strContent.Append(("G62*54*" & dt.ToString("yyyyMMdd") & "*K*" & dt.ToString("HHMM")) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                        iIncludedSegments = iIncludedSegments + 1

                    Catch ex As Exception

                    End Try

                    Dim xmlAddress As XmlNodeList = Nothing
                    xmlAddress = xmlListPack(iPackCount).SelectNodes("ShipTODetails")

                    'N1---Shipper Name
                    strContent.Append(("N1*ST*" & RemoveStar(xmlAddress.Item(0)("CompanyName").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1
                    'N3 - Address Information (MANDATORY)								
                    strContent.Append(("N3*" & RemoveStar(xmlAddress.Item(0)("Address1").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1
                    'N4 - Location - SH - Ship From Location  (MANDATORY)								
                    strContent.Append(("N4*" & RemoveStar(xmlAddress.Item(0)("City").InnerText) & "*" & RemoveStar(xmlAddress.Item(0)("State").InnerText) & "*" & RemoveStar(xmlAddress.Item(0)("ZipCode").InnerText) & "*" & RemoveStar(xmlAddress.Item(0)("Country").InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1

                    'G61--Contact Information
                    strContent.Append(("G61*IC*" & xmlAddress.Item(0)("Contact").InnerText & "*TE*" & xmlAddress.Item(0)("PhoneNo").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                    iIncludedSegments = iIncludedSegments + 1



                    Dim xmlListLineItems As XmlNodeList = Nothing
                    xmlListLineItems = xmlListPack(iPackCount).SelectNodes("PackageDetails/Package")


                    For iLineCount As Integer = 0 To xmlListLineItems.Count - 1
                        CommodityCountUN = CommodityCountUN + 1
                        Try

                            ' L5*1*OUTFITS, CLEANING STEAM*222222*N*PLT~
                            strContent.Append(("L5*" & (CommodityCountUN).ToString() & "*" & RemoveStar(xmlListLineItems.Item(iLineCount)("CommodityName").InnerText) & "*" & RemoveStar(xmlListLineItems.Item(iLineCount)("NMFCCOde").InnerText) & "*N*" & xmlListLineItems.Item(iLineCount)("PackageType").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                            iIncludedSegments = iIncludedSegments + 1


                            strContent.Append(("AT8*G*L*" & RemoveStar(xmlListLineItems.Item(iLineCount)("GrossWeight").InnerText) & "*" & xmlListLineItems.Item(iLineCount)("Quantity").InnerText & "*" & xmlListLineItems.Item(iLineCount)("NoOfPallets").InnerText) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
                            iIncludedSegments = iIncludedSegments + 1


                        Catch ex As Exception

                        End Try
                    Next


                Catch ex As Exception

                End Try
            Next


            strContent.Append(("L3*" & RemoveStar(xmlDoc.GetElementsByTagName("TotalWeight")(0).InnerText) & "*G") + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            iIncludedSegments = iIncludedSegments + 1
            iIncludedSegments = iIncludedSegments + 1
            strContent.Append(("SE*" & iIncludedSegments & "*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            strContent.Append(("GE*1*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)
            strContent.Append(("IEA*1*" & RemoveStar(xmlDoc.GetElementsByTagName("ControlerNo")(0).InnerText)) + xmlDoc.GetElementsByTagName("Seperator")(0).InnerText + Environment.NewLine)

            Try
                EDI204log("EDI created Successfully")
            Catch ex1 As Exception

            End Try

            If strContent.ToString() <> "" Then
                Dim spath As String = Nothing
                'spath = "{0}\Dohrn\"
                spath = labelpath


                Try
                    If (Not System.IO.Directory.Exists(StrPath)) Then
                        System.IO.Directory.CreateDirectory(StrPath)
                    End If
                    If (Not System.IO.Directory.Exists(StrPath)) Then
                        System.IO.Directory.CreateDirectory(StrPath)
                    End If


                Catch ex As Exception

                End Try
                spath = [String].Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"))
                spath = spath & strFileName
                '"BSE00008"
                Dim flatfilename As String = ""
                Try
                    If File.Exists(spath) Then


                        File.Delete(spath)
                    End If
                    'else
                    '{
                    Dim fs As New FileStream(spath, FileMode.OpenOrCreate, FileAccess.Write)
                    flatfilename = fs.Name
                    Dim sw As New StreamWriter(fs)
                    'BinaryWriter br = new BinaryWriter(fs);
                    Dim strEDIContent As [String] = strContent.ToString()

                    sw.Write(strEDIContent)
                    sw.Flush()
                    sw.Close()
                    sw.Dispose()
                    'br.Write(strEDIContent);
                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception
                    End Try
                Catch ex As Exception

                    strResultXML = ""
                    strResultXML = strResultXML & "<CHRobinsonReply>" + Environment.NewLine
                    strResultXML = strResultXML & "<Message_Type>Error</Message_Type>" + Environment.NewLine
                    strResultXML = strResultXML & "<Error>" + Environment.NewLine
                    strResultXML = strResultXML & "<ErrorMessage>"
                    strResultXML = strResultXML & ex.Message
                    strResultXML = strResultXML & "</ErrorMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</Error>" + Environment.NewLine
                    strResultXML = strResultXML & "</CHRobinsonReply>"

                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(strResultXML)
                        End Using
                        Return ""
                    Catch ex1 As Exception

                    End Try
                End Try
                Try

                    strResultXML = FTPUploadfile(flatfilename, FTPUserid, FTPPassword, FTPURL, "", "")

                Catch ex As Exception
                    Try
                        EDI204log(ex.Message)
                    Catch ex1 As Exception

                    End Try
                End Try

                strResultXML = ""
                strResultXML = strResultXML & "<CHRobinsonReply>" + Environment.NewLine
                strResultXML = strResultXML & "<Message_Type>SUCCESS</Message_Type>" + Environment.NewLine
                strResultXML = strResultXML & "<Status>Test: Manifest Uploaded Successfully</Status>" + Environment.NewLine
                strResultXML = strResultXML & "</CHRobinsonReply>"

                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strResultXML)
                    End Using
                    Return ""
                Catch ex1 As Exception

                End Try
            End If

        Catch ex As Exception
            strResultXML = ""
            strResultXML = strResultXML & "<CHRobinsonReply>" + Environment.NewLine
            strResultXML = strResultXML & "<Message_Type>Error</Message_Type>" + Environment.NewLine
            strResultXML = strResultXML & "<Error>" + Environment.NewLine
            strResultXML = strResultXML & "<ErrorMessage>"
            strResultXML = strResultXML & ex.Message
            strResultXML = strResultXML & "</ErrorMessage>" + Environment.NewLine
            strResultXML = strResultXML & "</Error>" + Environment.NewLine
            strResultXML = strResultXML & "</CHRobinsonReply>"
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResultXML)
                End Using
                Return ""
            Catch ex1 As Exception

            End Try
        End Try

        Try
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strResultXML)
            End Using
            Return ""
        Catch ex1 As Exception

        End Try
        Return ""
    End Function
    Public Function FTPUploadfile2(filename As String, Userid As String, Password As String, FTPURL As String, proxyurl As String, proxyport As String) As String

        Try
            'FTP Server URL.


            'FTP Folder name. Leave blank if you want to upload to root folder.
            Dim ftpFolder As String = ""

            Dim fileInfo As New FileInfo(filename)
            Dim fileStream As FileStream = fileInfo.OpenRead()

            Dim bufferLength As Integer = fileStream.Length
            Dim fileBytes As Byte() = New Byte(bufferLength - 1) {}
            fileStream.Read(fileBytes, 0, bufferLength)
            'Read the FileName and convert it to Byte array.
            Dim ftp As String = FTPURL & ftpFolder & fileInfo.Name
            Try
                'Create FTP Request.
                Dim request As FtpWebRequest = DirectCast(WebRequest.Create(ftp), FtpWebRequest)
                request.Method = WebRequestMethods.Ftp.UploadFile

                'Enter FTP Server credentials.
                request.Credentials = New NetworkCredential(Userid, Password)
                request.ContentLength = fileBytes.Length
                request.UsePassive = True
                request.UseBinary = True
                request.ServicePoint.ConnectionLimit = fileBytes.Length
                request.EnableSsl = False

                Using requestStream As Stream = request.GetRequestStream()
                    requestStream.Write(fileBytes, 0, fileBytes.Length)
                    requestStream.Close()
                End Using

                Dim response As FtpWebResponse = DirectCast(request.GetResponse(), FtpWebResponse)
                Dim status As String = response.StatusDescription

                response.Close()
                If status.StartsWith("226 File receive OK") Then
                    strResultXML = ""
                    strResultXML = strResultXML & "<DohrnReply>" + Environment.NewLine
                    strResultXML = strResultXML & "<Message_Type>SUCCESS</Message_Type>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>Manifest File Uploaded Successfully</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "</DohrnReply>"

                    Return strResultXML
                End If


            Catch ex As WebException
                Throw New Exception(TryCast(ex.Response, FtpWebResponse).StatusDescription)
            End Try
        Catch ex As Exception

        End Try
        Return ""
    End Function
    Public Function FTPUploadfile(filename As String, Userid As String, Password As String, FTPURL As String, proxyurl As String, proxyport As String) As String
        Dim sErrorMsg As String = ""
        Dim strResponse As String = ""
        Dim strResultXML As String = ""
        Dim FTPURL1 As String = ""
        Dim strRemotePath As String = ""
        Dim requploadFTP As FtpWebRequest
        Try
            Dim fileInf As New FileInfo(filename)

            Dim strfilename As String = fileInf.Name

            FTPURL1 = "ftp://" + FTPURL + "/"

            Try
                EDI204log(FTPURL1)
            Catch ex As Exception

            End Try

            requploadFTP = DirectCast(FtpWebRequest.Create(New Uri(FTPURL1 & strfilename)), FtpWebRequest)

            requploadFTP.Credentials = New NetworkCredential(Userid, Password)
            requploadFTP.KeepAlive = True  ' if any exception occured like server version etc give True
            requploadFTP.Method = WebRequestMethods.Ftp.UploadFile
            requploadFTP.UsePassive = False


            Try

                If proxyurl <> "" Then
                    ' Dim pry As New System.Net.WebProxy(proxyaddress, Val(portno))

                    Dim pno As Integer = Val(proxyport)
                    Dim prye As New System.Net.WebProxy(proxyurl, pno)
                    Dim proxynetworkuserid As String = ""
                    Dim proxynetworkpassword As String = ""
                    Dim proxynetworkDomain As String = ""
                    ' Dim prxy As New System.Net.WebProxy("43.82.219.130", Convert.ToInt32(proxyport))
                    requploadFTP.Proxy = prye
                End If
            Catch ex As Exception
            End Try

            ' Notify the server about the size of the uploaded file
            requploadFTP.ContentLength = fileInf.Length

            ' The buffer size is set to 2kb
            Dim buffLength As Integer = 4096
            Dim buff As Byte() = New Byte(buffLength - 1) {}
            Dim contentLen As Integer


            Dim fs As FileStream = fileInf.OpenRead()


            Try

                ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(AddressOf CertificateValidationCallBack)

                Dim strm As Stream = requploadFTP.GetRequestStream()

                contentLen = fs.Read(buff, 0, buffLength)

                While contentLen <> 0

                    strm.Write(buff, 0, contentLen)
                    contentLen = fs.Read(buff, 0, buffLength)
                End While


                strm.Close()
                fs.Close()

                Try
                    EDI204log("WebRequest Start")
                Catch ex As Exception

                End Try
                Dim ftpuploadResponse As FtpWebResponse = CType(requploadFTP.GetResponse(), FtpWebResponse)
                ftpuploadResponse = requploadFTP.GetResponse()
                Dim status As String = ftpuploadResponse.StatusDescription

                ftpuploadResponse.Close()

                Try
                    EDI204log(status)
                Catch ex As Exception

                End Try
                If status.StartsWith("226 File receive OK") Then

                    strResultXML = ""
                    strResultXML = strResultXML & "<DohrnReply>" + Environment.NewLine
                    strResultXML = strResultXML & "<Message_Type>SUCCESS</Message_Type>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>Manifest File Uploaded Successfully</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "</DohrnReply>"

                    Return strResultXML

                End If
            Catch webExcp As System.Net.WebException
                Dim response As FtpWebResponse = webExcp.Response
                Try
                    EDI204log("WebException1" & webExcp.Message)
                Catch ex As Exception

                End Try
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        EDI204log("WebException2" & dkerror)
                    Catch ex As Exception

                    End Try
                    Return sErrorMsg
                    sErrorMsg = ""
                    sErrorMsg = sErrorMsg & "<DohrnReply>" + Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Message_Type>Error</Message_Type>" + Environment.NewLine
                    sErrorMsg = sErrorMsg & "<Error>" + Environment.NewLine
                    sErrorMsg = sErrorMsg & "<ErrorMessage>"
                    ' sErrorMsg = sErrorMsg & dkerror
                    sErrorMsg = sErrorMsg & response.StatusDescription
                    sErrorMsg = sErrorMsg & "</ErrorMessage>" + Environment.NewLine
                    sErrorMsg = sErrorMsg & "</Error>" + Environment.NewLine
                    sErrorMsg = sErrorMsg & "</DohrnReply>"

                    Try
                        EDI204log("WebException3" & sErrorMsg)
                    Catch ex As Exception

                    End Try
                    Return sErrorMsg
                End Using
            Catch ex As Exception
                ' addquery("ex"+ex.Message);

                sErrorMsg = ""
                sErrorMsg = sErrorMsg & "<DohrnReply>" + Environment.NewLine
                sErrorMsg = sErrorMsg & "<Message_Type>Error</Message_Type>" + Environment.NewLine
                sErrorMsg = sErrorMsg & "<Error>" + Environment.NewLine
                sErrorMsg = sErrorMsg & "<ErrorMessage>"
                sErrorMsg = sErrorMsg & ex.Message
                sErrorMsg = sErrorMsg & "</ErrorMessage>" + Environment.NewLine
                sErrorMsg = sErrorMsg & "</Error>" + Environment.NewLine
                sErrorMsg = sErrorMsg & "</DohrnReply>"
                Try
                    EDI204log("Exception1" & sErrorMsg)
                Catch ex1 As Exception

                End Try

                Return sErrorMsg
            End Try
        Catch ex1 As Exception
            sErrorMsg = ""
            sErrorMsg = sErrorMsg & "<DohrnReply>" + Environment.NewLine
            sErrorMsg = sErrorMsg & "<Message_Type>Error</Message_Type>" + Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" + Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>"
            sErrorMsg = sErrorMsg & ex1.Message
            sErrorMsg = sErrorMsg & "</ErrorMessage>" + Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" + Environment.NewLine
            sErrorMsg = sErrorMsg & "</DohrnReply>"
            Try
                EDI204log("Exception2" & sErrorMsg)
            Catch ex As Exception

            End Try
            Return sErrorMsg
        End Try

        Return ""
    End Function
    Function CertificateValidationCallBack( _
ByVal sender As Object, _
ByVal certificate As X509Certificate, _
ByVal chain As X509Chain, _
ByVal sslPolicyErrors As SslPolicyErrors _
) As Boolean

        Return True
    End Function
    Public Function RemoveStar(strText As [String]) As [String]
        strText = strText.Replace("*", "")
        strText = strText.Replace("|", "")
        strText = strText.Replace(":", "")
        Return strText
    End Function

    Private Sub N1(p1 As Object)
        Throw New NotImplementedException
    End Sub
    Public Function EDI204log(ByVal s As String)
        Try

            Using sw As New StreamWriter("C:\Shipping\EDI204log.txt", True)
                sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " - " & s)
            End Using
        Catch ex As Exception

        End Try
        Return ""
    End Function
End Class
