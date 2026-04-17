Imports System
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Threading
Imports System.IO
Imports System.IO.Ports
Imports System.Net
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.Drawing.Printing
Imports GenCode128

Public Class ATS
    Public URL As String
    Public ftpid As String
    Public ftppassword As String

    Public strATSAccount As String
    Public ShipFromCompanyName As String
    Public ShipFromAddressLine1 As String
    Public ShipFromCity As String
    Public ShipFromState As String
    Public ShipFromZipCode As String
    Public ShipFromPhoneNo As String
    Public ShipmentReference As String

    Public ShipToCompanyName As String
    Public ShipToAddressLine1 As String
    Public ShipToAddressLine2 As String
    Public ShipToContact As String
    Public ShipToCity As String
    Public ShipToState As String
    Public ShipToZipCode As String

    Public PackageCount As String

    Public ServiceCode As String
    Public Service As String


    Public ShipDate As String

    Public ShipmentWeight() As String
    Public ShipTrack() As String
    Public Freight() As String
    Public iFlag As Integer = 0
    Public strError As String = ""
    Public strAirportcode As String = ""
    Public strShipTrack As String = ""

    Public strPrinterID As String = ""

    Public ManifestXml As System.Xml.XmlDocument
    Public PackManifestXml As System.Xml.XmlDocument
    Public Function ATSRequest(ByVal sXML As String, ByVal tar As String)
        Try
            CreateFlatFile(sXML)
            If Me.iFlag = 1 Then
                Dim sErrorMsg As String = ""
                sErrorMsg = sErrorMsg & "<ATSReply>" & vbCrLf
                sErrorMsg = sErrorMsg & "<Error>"
                'sErrorMsg = sErrorMsg & "Please contact Purolator to arrange for Heavy Weight Service"
                sErrorMsg = sErrorMsg & strError
                sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                sErrorMsg = sErrorMsg & "</ATSReply>"
                'Dim fso, outputFile
                'fso = CreateObject("Scripting.FileSystemObject")
                'outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                'outputFile.Write(sErrorMsg)
                'outputFile.close()
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(sErrorMsg)
                End Using
                Return ""
            Else
                For i As Integer = 0 To Val(PackageCount) - 1

                    'printstr = lookupfolder & "shipping\PuroTest" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".GIF"
                    printstr = labelpath & ShipTrack(i) & ".GIF"
                    Dim strExportFile As String = printstr
                    Dim destFile As String = labelpath & ShipTrack(i) & ".GIF"
                    Dim bmpImage As New System.Drawing.Bitmap(1, 1)


                    Dim MyNormalFontBold As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MyNormalFont As New Font("Arial", 16, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MySmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim SmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MYBigFont As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim BigFont As New Font("Arial", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim BIGOFont As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim BBigFont As New Font("Arial", 55, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


                    Dim Mygraphics As Graphics = Nothing

                    Mygraphics = Graphics.FromImage(bmpImage)
                    bmpImage = New System.Drawing.Bitmap(bmpImage, 800, 1150)

                    Mygraphics = Graphics.FromImage(bmpImage)
                    Mygraphics.Clear(Color.White)
                    Mygraphics.DrawRectangle(Pens.Black, 10, 10, 780, 1130)

                    Dim img As System.Drawing.Bitmap = Nothing
                    Try
                        img = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\logoATSService.JPG") 'ATS Logo
                    Catch ex As Exception

                    End Try
                    Mygraphics.DrawImage(img, 30, 30, 300, 150)

                    'Mygraphics.DrawImage("~/images/logoATSService.JPG", 30, 30, 300, 150)


                    Mygraphics.DrawString(ShipFromCompanyName.ToUpper(), SmallFont, New SolidBrush(Color.Black), 375, 50)
                    Mygraphics.DrawString(ShipFromAddressLine1.ToUpper(), SmallFont, New SolidBrush(Color.Black), 375, 80)
                    Mygraphics.DrawString(ShipFromCity.ToUpper() & " , " & ShipFromState.ToUpper(), SmallFont, New SolidBrush(Color.Black), 375, 110)
                    Mygraphics.DrawString(ShipFromZipCode.ToUpper(), SmallFont, New SolidBrush(Color.Black), 375, 140)
                    Mygraphics.DrawString(ShipFromPhoneNo, SmallFont, New SolidBrush(Color.Black), 375, 170)


                    Mygraphics.DrawString("FROM: " & ShipFromCompanyName.ToUpper(), BigFont, New SolidBrush(Color.Black), 30, 220)
                    Mygraphics.DrawString("TO:", BigFont, New SolidBrush(Color.Black), 30, 260)
                    Mygraphics.DrawString(ShipToCompanyName.ToUpper(), MYBigFont, New SolidBrush(Color.Black), 30, 300)
                    Mygraphics.DrawString(ShipToAddressLine1.ToUpper(), BigFont, New SolidBrush(Color.Black), 30, 340)
                    Mygraphics.DrawString(ShipToAddressLine2.ToUpper(), BigFont, New SolidBrush(Color.Black), 30, 380)


                    Mygraphics.DrawString((ShipToCity.ToUpper() & " , ") + ShipToState.ToUpper(), BigFont, New SolidBrush(Color.Black), 30, 420)
                    Mygraphics.DrawString(ShipToZipCode, BigFont, New SolidBrush(Color.Black), 30, 460)
                    Mygraphics.DrawString("ATTN:", SmallFont, New SolidBrush(Color.Black), 30, 500)
                    Mygraphics.DrawString(": 65166", SmallFont, New SolidBrush(Color.Black), 30, 530)
                    Mygraphics.DrawString(": ", SmallFont, New SolidBrush(Color.Black), 30, 560)
                    Mygraphics.DrawString(": 65166", SmallFont, New SolidBrush(Color.Black), 30, 590)
                    Mygraphics.DrawString(": ", SmallFont, New SolidBrush(Color.Black), 30, 620)

                    'ATSBarcode("L3y2M7GD");
                    'ATSBarcode(obj.ShipToZipCode + getATSServiceCode(obj.Service))

                    Dim imgzip As System.Drawing.Bitmap = Nothing
                    Dim strBar As String = ShipToZipCode + Service
                    imgzip = DirectCast(Code128Rendering.MakeBarcodeImage(strBar, 2, True), System.Drawing.Bitmap)
                    Mygraphics.DrawImage(imgzip, 50, 700, 430, 150)


                    'Mygraphics.DrawImage((system.Drawing.Bitmap)System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/ATS/L3y2M7GD.GIF")), 50, 700, 430, 150);
                    'Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath(("~/ATS/" & obj.ShipToZipCode + getATSServiceCode(obj.Service) & ".GIF")), system.Drawing.Bitmap), 50, 700, 430, 150)
                    Dim str As String = Service
                    Mygraphics.FillRectangle(Brushes.Black, 30, 885, (str.Length * 40 + 10), 60)
                    Mygraphics.DrawString(str, BIGOFont, New SolidBrush(Color.White), 28, 887)
                    Mygraphics.DrawString(strAirportcode, BBigFont, New SolidBrush(Color.Black), (str.Length * 40 + 10) + 25, 870)
                    ' Mygraphics.DrawString(GetAirportcode(MyXml.GetElementsByTagName("ServiceCode")(0).InnerText.ToUpper()), BBigFont, New SolidBrush(Color.Black), (str.Length * 40 + 10) + 30, 870)
                    'Mygraphics.DrawString("date:yyyy/mm/dd", BigFont, new SolidBrush(Color.Black), 30, 1000);
                    ' Dim dtDate As DateTime = CDate(ShipDate)
                    'Dim strDate As String = dtDate.ToString("yyyy/MM/dd")

                    Mygraphics.DrawString(ShipDate, BigFont, New SolidBrush(Color.Black), 30, 1000)
                    Mygraphics.DrawString(((strShipTrack & "-") & (i + 1) & " OF ") + PackageCount, BigFont, New SolidBrush(Color.Black), 30, 1040)

                    'ATSBarcode(("123456" & "-") + (i + 1))

                    Mygraphics.TranslateTransform(150, 0)
                    Mygraphics.RotateTransform(-90)

                    Dim imgzip1 As System.Drawing.Bitmap = Nothing
                    Dim strBar1 As String = (strShipTrack & "-") & (i + 1)
                    imgzip1 = DirectCast(Code128Rendering.MakeBarcodeImage(strBar1, 2, True), System.Drawing.Bitmap)
                    Mygraphics.DrawImage(imgzip1, -1030, 470, 650, 150)
                    'Mygraphics.DrawImage((system.Drawing.Bitmap)System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/ATS/1234567-1.GIF")), -1030, 470, 650, 150);
                    'Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath(("~/ATS/" & "123456" & "-") + (i + 1) & ".GIF")), system.Drawing.Bitmap), -1030, 470, 650, 150)

                    Mygraphics.Flush()
                    Try
                        If File.Exists(strExportFile) Then
                            File.Delete(strExportFile)
                        End If
                    Catch ex As Exception

                    End Try

                    'bmpImage.Save(strDestPath, System.Drawing.Imaging.ImageFormat.Gif)
                    bmpImage.Save(strExportFile, Imaging.ImageFormat.Gif)

                    Try
                        printstr = strExportFile
                        Dim sPrinterID As String = strPrinterID
                        If Not sPrinterID Is Nothing Then


                            carrier = "ATS"
                            Try

                                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                PrintDocument2.Print()
                                'If File.Exists(printstr) Then
                                '    File.Delete(printstr)
                                'End If
                            Catch ex As Exception
                            End Try
                        End If
                    Catch ex As Exception

                    End Try
                Next

                Try
                    Dim sReplyXML As String
                    sReplyXML = "<ATSReply>" & vbCrLf
                    For j As Integer = 0 To Val(PackageCount) - 1
                        sReplyXML = sReplyXML & "<TrackingNumber>"
                        sReplyXML = sReplyXML & ShipTrack(j)
                        sReplyXML = sReplyXML & "</TrackingNumber>" & vbCrLf
                        sReplyXML = sReplyXML & "<Freight>"
                        sReplyXML = sReplyXML & Freight(j)
                        sReplyXML = sReplyXML & "</Freight>" & vbCrLf
                    Next

                    sReplyXML = sReplyXML & "</ATSReply>"
                    Try
                        If File.Exists(lookupfolder & "shipping\ecs\response\" & tar) Then
                            File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                        End If
                    Catch ex As Exception

                    End Try

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(sReplyXML)
                    End Using
                    'Dim fso, outputFile
                    'fso = CreateObject("Scripting.FileSystemObject")
                    'outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    'outputFile.Write(sReplyXML)
                    'outputFile.close()
                Catch ex As Exception

                End Try
            End If
        Catch ex As Exception

        End Try
        Return ""
    End Function
    Public Function CreateFlatFile(ByVal strfile As String)

        Try
            Dim MyXML As New System.Xml.XmlDocument
            MyXML.LoadXml(strfile)
            Me.ShipFromCompanyName = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
            Me.ShipFromAddressLine1 = MyXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText
            Me.ShipFromCity = MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText
            Me.ShipFromState = MyXML.GetElementsByTagName("ShipFromState")(0).InnerText
            Me.ShipFromZipCode = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText
            Me.ShipFromPhoneNo = MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText
            Me.ShipmentReference = MyXML.GetElementsByTagName("DelDocNo")(0).InnerText

            Me.ShipToCompanyName = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
            Me.ShipToAddressLine1 = MyXML.GetElementsByTagName("ShipToAddress1")(0).InnerText
            Me.ShipToAddressLine2 = MyXML.GetElementsByTagName("ShipToAddress2")(0).InnerText
            Me.ShipToContact = MyXML.GetElementsByTagName("ShipToContact")(0).InnerText
            Me.ShipToCity = MyXML.GetElementsByTagName("ShipToCity")(0).InnerText
            Me.ShipToState = MyXML.GetElementsByTagName("ShipToState")(0).InnerText
            Me.ShipToZipCode = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText

            Me.PackageCount = MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText

            Me.Service = MyXML.GetElementsByTagName("Service")(0).InnerText

            Me.ShipDate = MyXML.GetElementsByTagName("ShipDate")(0).InnerText

            Me.strAirportcode = MyXML.GetElementsByTagName("AirPortCode")(0).InnerText

            Me.strShipTrack = MyXML.GetElementsByTagName("ShipTrack")(0).InnerText

            Me.strPrinterID = MyXML.GetElementsByTagName("PrinterID")(0).InnerText

            Try
                URL = MyXML.GetElementsByTagName("FTPURL")(0).InnerText
                ftpid = MyXML.GetElementsByTagName("FTPID")(0).InnerText
                ftppassword = MyXML.GetElementsByTagName("FTPPassword")(0).InnerText
                strATSAccount = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
            Catch ex As Exception

            End Try

            ReDim Preserve Me.ShipmentWeight(Val(PackageCount) - 1)
            ReDim Preserve Me.ShipTrack(Val(PackageCount) - 1)
            ReDim Preserve Me.Freight(Val(PackageCount) - 1)

            For i As Integer = 0 To PackageCount - 1
                ShipmentWeight(i) = MyXML.GetElementsByTagName("Weight")(i).InnerText
                Freight(i) = GetFreight(MyXML.GetElementsByTagName("Weight")(i).InnerText)
                'ShipTrack(i) = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond
                ShipTrack(i) = Me.strShipTrack & "-" & (i + 1)
            Next

        Catch ex As Exception
            strError = ex.Message
            iFlag = 1
        End Try
        Return ""
    End Function
    Public Sub GenerateManifest(ByVal sxml As String, ByVal tar As String)
        Try
            ManifestXml = New System.Xml.XmlDocument()
            'string strResponse = "";
            Dim strTrackingNo As String = ""
            ManifestXml.LoadXml(sxml)
            Dim myXMLNodeList As XmlNodeList = ManifestXml.SelectNodes("Manifest/ShipmentData/Shipment")
            Dim printstr As String
            'printstr = lookupfolder & "shipping\PuroTest" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".GIF"
            'printstr = lookupfolder & "shipping\" & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".txt"
            'Change the File extension as EDI instead of TXT
            printstr = labelpath & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".EDI"
            Dim strExportFile As String = printstr
            'Dim destFile As String = lookupfolder & "shipping\" & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".txt"
            'Change the File extension as EDI instead of TXT
            Dim destFile As String = labelpath & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".EDI"

            'Dim spath As String = Nothing
            Dim result As String = ""
            'spath = "{0}\ATSManifest\"
            'spath = [String].Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"))
            ''string strExportFile = spath + "Ex" + ".GIF";
            'Dim flatfilename As String = ""
            'Dim DReference As String = "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            For j As Integer = 0 To myXMLNodeList.Count - 1
                'Dim daPC As New OleDbDataAdapter("select * from packing where shippingno='" & ManifestXml.GetElementsByTagName("ShippingNo")(j).InnerText & "'", oledbCon)
                'Dim dsPC As New DataSet()
                'daPC.Fill(dsPC)
                Dim cubicVolume As Double = 0.0R
                Dim cubicFactor As Double = 0.0R
                Dim ECount As Integer = 0
                Dim PalletCount As Integer = 0
                Dim OtherCount As Integer = 0
                Dim NoOFPalletPices As Integer = 0
                'Dim dblArrCubicVol As Double() = New Double(dsPC.Tables(0).Rows.Count - 1) {}
                'For iRow As Integer = 0 To dsPC.Tables(0).Rows.Count - 1
                '    Dim dimarry As String()
                '    dimarry = New String(2) {}
                '    Dim strTackArr As String() = dsPC.Tables(0).Rows(0)("TrackingNo").ToString().Split("-"c)
                '    strTrackingNo = strTackArr(0)
                '    If dsPC.Tables(0).Rows(iRow)("Dimension").ToString() <> "" Then
                '        dimarry = dsPC.Tables(0).Rows(iRow)("Dimension").ToString().Split("x"c)
                '    Else
                '        dimarry(0) = "1"
                '        dimarry(1) = "1"
                '        dimarry(2) = "1"
                '    End If
                '    If dsPC.Tables(0).Rows(iRow)("packagetype").ToString() = "Envelope" OrElse dsPC.Tables(0).Rows(iRow)("packagetype").ToString() = "Pak" Then
                '        ECount += 1
                '    ElseIf dsPC.Tables(0).Rows(iRow)("packagetype").ToString() = "Pallet" Then
                '        PalletCount += 1
                '        NoOFPalletPices += Integer.Parse(dsPC.Tables(0).Rows(iRow)("TotalQuantity").ToString())
                '    Else
                '        OtherCount += 1
                '    End If

                '    cubicVolume += (Double.Parse(dimarry(0)) * Double.Parse(dimarry(1)) * Double.Parse(dimarry(2)))
                '    dblArrCubicVol(iRow) = (Double.Parse(dimarry(0)) * Double.Parse(dimarry(1)) * Double.Parse(dimarry(2)))
                'Next

                'cubicFactor = Math.Round(cubicVolume / 1728)
                'For iRow As Integer = 0 To CInt(ManifestXml.GetElementsByTagName("NumberOfPackages")(j).InnerText)
                Dim myXMLPackNodeList As XmlNodeList = Nothing
                Dim dblArrCubicVol As Double() = Nothing
                Try


                    PackManifestXml = New System.Xml.XmlDocument()
                    PackManifestXml.LoadXml(ManifestXml.SelectNodes("Manifest/ShipmentData/Shipment")(j).OuterXml().ToString())
                    myXMLPackNodeList = PackManifestXml.SelectNodes("Shipment/Package")
                    dblArrCubicVol = New Double(myXMLPackNodeList.Count) {}
                    For iRow As Integer = 0 To myXMLPackNodeList.Count - 1

                        Dim dimarry As String()
                        dimarry = New String(2) {}
                        ' Dim strTackArr As String() = dsPC.Tables(0).Rows(0)("TrackingNo").ToString().Split("-"c)
                        ' strTrackingNo = strTackArr(0)
                        If PackManifestXml.GetElementsByTagName("Length")(iRow).InnerText.ToString() <> "" Then
                            'dimarry = dsPC.Tables(0).Rows(iRow)("Dimension").ToString().Split("x"c)
                            dimarry(0) = CDbl(PackManifestXml.GetElementsByTagName("Length")(iRow).InnerText.ToString())
                            dimarry(1) = CDbl(PackManifestXml.GetElementsByTagName("Width")(iRow).InnerText.ToString())
                            dimarry(2) = CDbl(PackManifestXml.GetElementsByTagName("Height")(iRow).InnerText.ToString())
                        Else
                            dimarry(0) = "1"
                            dimarry(1) = "1"
                            dimarry(2) = "1"
                        End If
                        If PackManifestXml.GetElementsByTagName("PackageType")(iRow).InnerText.ToString() = "Envelope" OrElse PackManifestXml.GetElementsByTagName("PackageType")(iRow).InnerText.ToString() = "Pak" Then
                            ECount += 1
                        ElseIf PackManifestXml.GetElementsByTagName("PackageType")(iRow).InnerText.ToString() = "Pallet" Then
                            PalletCount += 1
                            NoOFPalletPices += CInt(PackManifestXml.GetElementsByTagName("PackageQuantity")(iRow).InnerText.ToString())
                        Else
                            OtherCount += 1
                        End If

                        cubicVolume += (CDbl(dimarry(0)) * CDbl(dimarry(1)) * CDbl(dimarry(2)))
                        dblArrCubicVol(iRow) = (CDbl(dimarry(0)) * CDbl(dimarry(1)) * CDbl(dimarry(2)))
                    Next

                Catch ex As Exception

                End Try

                Try
                    strATSAccount = ManifestXml.GetElementsByTagName("AccountNumber")(0).InnerText
                    URL = ManifestXml.GetElementsByTagName("FTPURL")(0).InnerText
                    ftpid = ManifestXml.GetElementsByTagName("FTPID")(0).InnerText
                    ftppassword = ManifestXml.GetElementsByTagName("FTPPassword")(0).InnerText

                Catch ex As Exception

                End Try

                'result = ((result & "SH" & "|" & "1000" & "|") + ManifestXml.GetElementsByTagName("ProNumber")(j).InnerText.PadLeft(24) & "|" & ManifestXml.GetElementsByTagName("PaymentType")(j).InnerText & "|") + ManifestXml.GetElementsByTagName("deliveryno")(j).InnerText.PadRight(24) & "|"
                Dim strDocket As String = "EC"
                result = ((result & "SH" & "|" & "1000" & "|") + ManifestXml.GetElementsByTagName("ProNumber")(j).InnerText.PadLeft(24) & "|" & ManifestXml.GetElementsByTagName("PaymentType")(j).InnerText & "|") + strDocket.PadRight(24) & "|"
                result = (((((((((((result + ManifestXml.GetElementsByTagName("ShipDate")(j).InnerText.ToString() & "|") + ManifestXml.GetElementsByTagName("Service")(j).InnerText.PadLeft(2) & "|" & "SH" & "|") + ManifestXml.GetElementsByTagName("shipFromCompany")(j).InnerText.PadRight(35) & "|") + ManifestXml.GetElementsByTagName("shipFromContact")(j).InnerText.PadRight(35) & "|") + ManifestXml.GetElementsByTagName("shipFromAddressLine1")(j).InnerText.PadRight(35) & "|") + ManifestXml.GetElementsByTagName("shipFromAddressLine2")(j).InnerText.PadRight(35) & "|") + ManifestXml.GetElementsByTagName("shipFromCity")(j).InnerText.PadRight(35) & "|") + ManifestXml.GetElementsByTagName("shipFromState")(j).InnerText.PadRight(2) & "|") + ManifestXml.GetElementsByTagName("shipFromZipCode")(j).InnerText.PadRight(10) & "|") + ManifestXml.GetElementsByTagName("shipFromCountry")(j).InnerText.PadRight(2) & "|") + ManifestXml.GetElementsByTagName("shipFromPhone")(j).InnerText.PadRight(24) & "|") + ManifestXml.GetElementsByTagName("shipFromEmail")(j).InnerText.PadRight(50) & "|"
                result = ((((((((((result + ManifestXml.GetElementsByTagName("Company")(j).InnerText.PadRight(35) & "|") + ("").PadRight(24) & "|") + ManifestXml.GetElementsByTagName("Contact")(j).InnerText.PadRight(35) & "|") + ManifestXml.GetElementsByTagName("AddressLine1")(j).InnerText.PadRight(35) & "|") + ManifestXml.GetElementsByTagName("AddressLine2")(j).InnerText.PadRight(35) & "|") + ManifestXml.GetElementsByTagName("City")(j).InnerText.PadRight(35) & "|") + ManifestXml.GetElementsByTagName("State")(j).InnerText.PadRight(2) & "|") + ManifestXml.GetElementsByTagName("ZipCode")(j).InnerText.PadRight(10) & "|") + ManifestXml.GetElementsByTagName("Country")(j).InnerText.PadRight(2) & "|") + ManifestXml.GetElementsByTagName("Phone")(j).InnerText.PadRight(24) & "|") + ManifestXml.GetElementsByTagName("Email")(j).InnerText.PadRight(50) & "|"
                result = ((((((((result + ManifestXml.GetElementsByTagName("PackageCount")(j).InnerText.PadLeft(4) & "|") + ECount.ToString().PadLeft(4) & "|") + PalletCount.ToString().PadLeft(4) & "|") + OtherCount.ToString().PadLeft(4) & "|") + NoOFPalletPices.ToString().PadLeft(5) & "|") + ManifestXml.GetElementsByTagName("TotalWeight")(j).InnerText.PadLeft(10) & "|" & "L" & "|") + (cubicVolume.ToString()).PadLeft(10) & "|" & "F" & "|") + (cubicFactor.ToString()).PadLeft(10) & "|" & "F" & "|") + (strATSAccount).PadRight(24) & vbCr & vbLf

                result = (((result & "SR" & "|" & "1200" & "|") + ManifestXml.GetElementsByTagName("ProNumber")(j).InnerText.PadLeft(24) & "|") + ManifestXml.GetElementsByTagName("deliveryno")(j).InnerText.PadRight(24) & "|") + ("15").PadRight(5) & vbCr & vbLf

                'result = (((result & "SP" & "|" & "1200" & "|") + ManifestXml.GetElementsByTagName("ProNumber")(j).InnerText.PadLeft(24) & "|") + ManifestXml.GetElementsByTagName("PoNo")(j).InnerText.PadRight(24) & "|") + ("2").ToString().PadRight(5) & vbCr & vbLf
                If ManifestXml.GetElementsByTagName("PoNo")(j).InnerText.ToString() <> "" Then
                    result = (((result & "SP" & "|" & "1200" & "|") + ManifestXml.GetElementsByTagName("ProNumber")(j).InnerText.PadLeft(24) & "|") + ManifestXml.GetElementsByTagName("PoNo")(j).InnerText.PadRight(24) & "|") + ("2").ToString().PadRight(5) & vbCr & vbLf
                End If

                For k As Integer = 0 To myXMLPackNodeList.Count - 1
                    result = ((result & "SD" & "|" & "1000" & "|") + ManifestXml.GetElementsByTagName("ProNumber")(j).InnerText.PadLeft(24) & "|") + PackManifestXml.GetElementsByTagName("PackageDescription")(k).InnerText.ToString().PadRight(35) & vbCr & vbLf
                Next
                For i As Integer = 0 To myXMLPackNodeList.Count - 1
                    Dim dimarry As String()
                    dimarry = New String(2) {}
                    If PackManifestXml.GetElementsByTagName("Length")(i).InnerText.ToString() <> "" Then
                        dimarry(0) = CDbl(PackManifestXml.GetElementsByTagName("Length")(i).InnerText.ToString())
                        dimarry(1) = CDbl(PackManifestXml.GetElementsByTagName("Width")(i).InnerText.ToString())
                        dimarry(2) = CDbl(PackManifestXml.GetElementsByTagName("Height")(i).InnerText.ToString())
                    Else
                        dimarry(0) = "1"
                        dimarry(1) = "1"
                        dimarry(2) = "1"
                    End If
                    cubicFactor = 0.0R
                    cubicFactor = (dblArrCubicVol(i) / 1728)
                    result = ((((((((((result & "PC" & "|" & "1000" & "|") & ManifestXml.GetElementsByTagName("ProNumber")(j).InnerText.PadLeft(24) & "|") & (i + 1).ToString().PadLeft(4) & "|") & GetPackageType(PackManifestXml.GetElementsByTagName("PackageType")(i).InnerText.ToString()) & "|") & dimarry(0).ToString.PadLeft(8) & "|") & dimarry(1).ToString.PadLeft(8) & "|") & dimarry(2).ToString.PadLeft(8) & "|" & "I" & "|") & PackManifestXml.GetElementsByTagName("Weight")(i).InnerText.ToString().PadLeft(10) & "|" & "L" & "|") & dblArrCubicVol(i).ToString().PadLeft(10) & "|" & "F" & "|") & cubicFactor.ToString("#######.##").PadLeft(10) & "|" & "F" & "|") & dblArrCubicVol(i).ToString().PadLeft(10) & "|" & "L" & vbCr & vbLf
                Next

                'result = (((((result & "AL" & "|" & "1000" & "|") + ManifestXml.GetElementsByTagName("ProNumber")(j).InnerText.PadLeft(24) & "|") + ("").PadRight(2) & "|") + ("").PadRight(24) & "|") + ("").PadRight(24) & "|") + ("").PadRight(24) & vbCr & vbLf
            Next
            'Dim fs As New FileStream(spath + DReference & ".txt", FileMode.Create, FileAccess.Write)
            'flatfilename = fs.Name
            'Dim s As New StreamWriter(fs)
            's.WriteLine(result)
            's.Close()
            ' Upload(flatfilename);
            'Dim ftpfilename As String = File.Name.Replace("", "")
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            'outputFile = fso.CreateTextFile(destFile, True)
            'outputFile.Write(result)
            'outputFile.close()
            Using sw As New StreamWriter(destFile, True)
                sw.Write(result)
            End Using
            Upload(destFile)
        Catch ex As Exception

        End Try
        Try
            Dim resmsg As String = "<ATSManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</ATSManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        Catch ex As Exception
            Dim resmsg As String = "<ATSManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</ATSManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try

    End Sub

    Private Sub Upload(ByVal filename As String)
        Dim fileInf As New FileInfo(filename)
        'Dim uri As String = ("ftp://" & ftpServerIP & "/") + fileInf.Name
        Dim uri As String = (URL) + fileInf.Name
        Dim reqFTP As FtpWebRequest

        ' Create FtpWebRequest object from the Uri provided 
        reqFTP = DirectCast(FtpWebRequest.Create(New Uri((URL) + fileInf.Name)), FtpWebRequest)

        ' Provide the WebPermission Credintials 
        ' reqFTP.Credentials = New NetworkCredential(ftpUserID, ftpPassword)
        'reqFTP.Credentials = New NetworkCredential("test3", "test0205")

        reqFTP.Credentials = New NetworkCredential(ftpid, ftppassword)

        ' By default KeepAlive is true, where the control connection is not closed 
        ' after a command is executed. 
        reqFTP.KeepAlive = False

        ' Specify the command to be executed. 
        reqFTP.Method = WebRequestMethods.Ftp.UploadFile

        ' Specify the data transfer type. 
        reqFTP.UseBinary = True

        ' Notify the server about the size of the uploaded file 
        reqFTP.ContentLength = fileInf.Length

        ' The buffer size is set to 2kb 
        Dim buffLength As Integer = 2048
        Dim buff As Byte() = New Byte(buffLength - 1) {}
        Dim contentLen As Integer

        ' Opens a file stream (System.IO.FileStream) to read the file to be uploaded 
        Dim fs As FileStream = fileInf.OpenRead()

        Try
            ' Stream to which the file to be upload is written 
            Dim strm As Stream = reqFTP.GetRequestStream()

            ' Read from the file stream 2kb at a time 
            contentLen = fs.Read(buff, 0, buffLength)

            ' Till Stream content ends 
            While contentLen <> 0
                ' Write Content from the file stream to the FTP Upload Stream 
                strm.Write(buff, 0, contentLen)
                contentLen = fs.Read(buff, 0, buffLength)
            End While

            ' Close the file stream and the Request Stream 
            strm.Close()
            fs.Close()
        Catch ex As Exception
            MessageBox.Show(ex.Message, "Upload Error")
        End Try
    End Sub
    Public Function GetPackageType(ByVal PackageName As String) As Integer
        Dim code As Integer = 0
        If PackageName = "Box" OrElse PackageName = "Carton" OrElse PackageName = "Loose Freight" Then
            code = 1
        End If
        If PackageName = "Pallet" Then
            code = 2
        End If
        If PackageName = "Envelope" OrElse PackageName = "Pak" Then
            code = 3
        Else

            code = 0
        End If
        Return code
    End Function
    Private Function RemovesplCharacters(ByVal pstrDate As String) As String
        Dim str As String = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function
    Public Function GetFreight(ByVal pweight As String)
        'To Get the Freight from your local database based on the weight , ZONE and Service
        Return "5.00" ' Just we are return temp freight

    End Function
End Class
