Imports System.Drawing
Imports System.Drawing.Imaging
Imports System.Xml
Imports GenCode128
Imports System.IO
Imports System.Text
Imports System.Net
Imports System.Net.Security

Imports System.Xml.Serialization
Public Class GLS

    Dim MyXML As New XmlDocument
    Dim ShipMyXML As New XmlDocument
    Dim packcount As Integer
    Dim strExportFile As String
    Public URL, ftpid, ftppassword As String

    '' Pickup Requst Declaration Variables
    Public ParcelNumber As String
    Public ClientID As String
    Public ShipDate As String
    Public TotalShipments As String
    Public CurrentShipment As String
    Public ShipFromCompany As String
    Public ShipFromContact As String
    Public ShipFromAddress As String
    Public ShipFromZip As String
    Public ShipFromCity As String
    Public ShipFromCountry As String

    Public ShipToCompany As String
    Public ShipToContact As String
    Public ShipToAddress As String
    Public ShipToZip As String
    Public ShipToCity As String
    Public ShipToCountry As String

    Public ParcelConnect As String
    Public DepoCode As String
    Public CODAmount As String
    Public CODCurrency As String


    ' <summary>
    ' This function generates the GLS label process
    ' </summary>
    ' <param name="strxml"></param>
    ' <param name="tar"></param>
    ' <returns></returns>
    ' <remarks></remarks>
    Public Function ProcessGLS(ByVal strxml As String, ByVal tar As String)
        Try
            ' MyXML.Load(lookupfolder & "shipping\GLS_SHIPMENT.xml")
            MyXML.LoadXml(strxml)
            packcount = CInt(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText)

            For i As Integer = 0 To packcount - 1

                Dim MyNormalFontBold As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyNormalFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MySmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim SmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MYBigFont As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MYBigRFont As New Font("Arial", 24, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                'for Weight
                Dim MYBBigFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MYBBigRFont As New Font("Arial", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim BBigFont As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MBigFont As New Font("Arial", 35, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MBBigFont As New Font("Arial", 35, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim VerFont As New Font("Arial", 8, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim spath As String = Nothing
                'Substring of Tracking number upto 4 digits
                Dim strChKTrackingNumber As String = MyXML.GetElementsByTagName("TrackingNumber")(i).InnerText
                strChKTrackingNumber = GetCheckdigit(strChKTrackingNumber)

                strExportFile = labelpath & MyXML.GetElementsByTagName("TrackingNumber")(i).InnerText & ".GIF"

                Dim strDestPath As String = labelpath & MyXML.GetElementsByTagName("TrackingNumber")(i).InnerText & ".GIF"
                'strDestPath = lookupfolder & "shipping\Test.GIF"
                Dim bmpImage As New system.Drawing.Bitmap(1, 1)
                Dim Mygraphics As Graphics = Nothing
                Mygraphics = Graphics.FromImage(bmpImage)
                bmpImage = New system.Drawing.Bitmap(bmpImage, 800, 1150)

                Mygraphics = Graphics.FromImage(bmpImage)
                Mygraphics.Clear(Color.White)
                Mygraphics.DrawRectangle(Pens.Black, 10, 10, 780, 1130)




                Dim barcodeImg1 As system.Drawing.Bitmap = Nothing
                Dim strAirWayBillNo As String = ""

                barcodeImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strChKTrackingNumber, 2, False), System.Drawing.Bitmap)
                Mygraphics.DrawImage(barcodeImg1, 150, 30, 400, 120)


                Try

                    Mygraphics.DrawString(strChKTrackingNumber.Substring(0, 4) & "  " & strChKTrackingNumber.Substring(4, 7), MBigFont, New SolidBrush(Color.Black), 150, 150)

                    Mygraphics.DrawString(strChKTrackingNumber.Substring(11, 1), MYBigRFont, New SolidBrush(Color.Black), 530, 155)
                Catch ex As Exception

                End Try
                '' Mygraphics.DrawImage(barcodeImg1, 150, 30, 600, 120)


                'Try

                '    Mygraphics.DrawString(strChKTrackingNumber.Substring(0, 4) & "  " & strChKTrackingNumber.Substring(4, 7), MBigFont, New SolidBrush(Color.Black), 250, 150)

                '    Mygraphics.DrawString(strChKTrackingNumber.Substring(11, 1), MYBigRFont, New SolidBrush(Color.Black), 650, 155)
                'Catch ex As Exception

                'End Try
                'Consignee Address
                Mygraphics.DrawString("Consignee:", MYBigRFont, New SolidBrush(Color.Black), 295, 230)

                Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipToContact")(0).InnerText, MYBigRFont, New SolidBrush(Color.Black), 300, 280)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText, MYBigRFont, New SolidBrush(Color.Black), 300, 320)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipToAddress1")(0).InnerText, MYBigRFont, New SolidBrush(Color.Black), 300, 360)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipToAddress2")(0).InnerText, MYBigRFont, New SolidBrush(Color.Black), 300, 400)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText & "  " & MyXML.GetElementsByTagName("ShipToCity")(0).InnerText, MYBigFont, New SolidBrush(Color.Black), 300, 440)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText, MYBigFont, New SolidBrush(Color.Black), 300, 490)

                Mygraphics.DrawLine(Pens.Black, 290, 550, 790, 550)

                Mygraphics.DrawString("Sender:", MYBigRFont, New SolidBrush(Color.Black), 295, 560)

                Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText, MYBBigRFont, New SolidBrush(Color.Black), 300, 600)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText, MYBBigRFont, New SolidBrush(Color.Black), 300, 635)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText, MYBBigRFont, New SolidBrush(Color.Black), 300, 670)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText & "  " & MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText, MYBBigRFont, New SolidBrush(Color.Black), 300, 705)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText, MYBBigRFont, New SolidBrush(Color.Black), 300, 740)

                Mygraphics.DrawLine(Pens.Black, 290, 785, 790, 785)
                If MyXML.GetElementsByTagName("CODAmount")(0).InnerText <> "" Then
                    Mygraphics.DrawString("COD:", MYBigRFont, New SolidBrush(Color.Black), 300, 800)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("CODAmount")(0).InnerText & " " & MyXML.GetElementsByTagName("CODCurrency")(0).InnerText, MYBigRFont, New SolidBrush(Color.Black), 410, 800)
                    'Mygraphics.DrawString(MyXML.GetElementsByTagName("CODCurrency")(0).InnerText, MYBigRFont, New SolidBrush(Color.Black), 600, 800)
                End If

                Mygraphics.DrawLine(Pens.Black, 10, 860, 799, 860)
                'Vertical Line
                Mygraphics.DrawLine(Pens.Black, 290, 230, 290, 860)


                Mygraphics.DrawString(MyXML.GetElementsByTagName("Invoice")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 50, 880)



                'Depo Number Display

                Mygraphics.DrawString("Depo", MYBigFont, New SolidBrush(Color.Black), 20, 290)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("DepoNumber")(0).InnerText, BBigFont, New SolidBrush(Color.Black), 10, 360)

                'Dreiver
                Mygraphics.DrawLine(Pens.Black, 10, 500, 290, 500)

                Mygraphics.DrawString("Driver", MYBigRFont, New SolidBrush(Color.Black), 20, 520)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("DriverNumber")(0).InnerText, MBBigFont, New SolidBrush(Color.Black), 100, 580)

                Mygraphics.DrawLine(Pens.Black, 10, 670, 290, 670)

                Mygraphics.DrawString("Weight: " & MyXML.GetElementsByTagName("Weight")(i).InnerText & " " & MyXML.GetElementsByTagName("WeightUnits")(i).InnerText, MYBBigRFont, New SolidBrush(Color.Black), 20, 700)
                Mygraphics.DrawString("Date: " & MyXML.GetElementsByTagName("ShipDate")(0).InnerText, MYBBigRFont, New SolidBrush(Color.Black), 20, 750)
                Mygraphics.DrawString("Count:    " & (i + 1).ToString() & " / " & packcount.ToString, MYBBigRFont, New SolidBrush(Color.Black), 20, 800)
                bmpImage.Save(strExportFile, ImageFormat.Gif)
                Mygraphics.Flush()

                'Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(400, 600, Nothing, System.IntPtr.Zero) ' //orignal dimentsion

                'thimg.Save(strExportFile, ImageFormat.Jpeg)



                Try

                    Dim strPrinterID As String = MyXML.GetElementsByTagName("PrinterID")(0).InnerText

                    printstr = strExportFile
                    Dim sPrinterID As String = strPrinterID
                    If Not sPrinterID Is Nothing Then


                        carrier = "GLS"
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

            Dim sReplyXML As String

            sReplyXML = "<GLSReply>" & vbCrLf

            For i As Integer = 0 To packcount - 1
                sReplyXML = sReplyXML & "<TrackingNumber>"
                sReplyXML = sReplyXML & MyXML.GetElementsByTagName("TrackingNumber")(i).InnerText
                sReplyXML = sReplyXML & "</TrackingNumber>" & vbCrLf
            Next
            sReplyXML = sReplyXML & "</GLSReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()

        Catch ex As Exception
            Dim sReplyXML As String

            sReplyXML = "<GLSReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Error>"
            sReplyXML = sReplyXML & ex.Message.ToString
            sReplyXML = sReplyXML & "</Error>" & vbCrLf
            sReplyXML = sReplyXML & "</GLSReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()

        End Try

        Return ""
    End Function

    Public Function GenerateEOD(ByVal strxml As String, ByVal tar As String)
        Dim result As String = ""
        Dim dq As String = Chr(34)
        Dim RecordType As String = Nothing
        Dim APLDate As String = Nothing
        Dim SubCodeZIP As String = Nothing
        Dim ShipmentWeight As String = Nothing
        Dim EPLDepo As String = Nothing
        Dim EPLTour As String = Nothing
        Dim ClientReference As String = Nothing
        Dim ServiceCode As String = Nothing
        Dim APLDateTime As String = Nothing
        Dim CustomsClearance As String = Nothing
        Dim OperatorName As String = Nothing
        Dim AsciiCRLF As String = Nothing
        Dim CodReference As String = Nothing
        Dim DocumentIdentificaiton As String = Nothing
        Dim resultCSV As String = Nothing
        Dim resultSVC As String = Nothing
        Dim AFiller As String = " "
        Dim NFiller As String = "0"

        Try
            ShipMyXML.LoadXml(strxml)
            Dim ShipXML As XmlNodeList = ShipMyXML.SelectNodes("/GLSManifestRequest/ShipmentInfo/Shipment")
            For j As Integer = 0 To ShipXML.Count - 1
                MyXML.LoadXml("<Shipment>" & ShipXML.Item(j).InnerXml & "</Shipment>")
                packcount = Val(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText)


                For i As Integer = 0 To packcount - 1

                    RecordType = "1"

                    ParcelNumber = String.Format("{0:0000000000#}", MyXML.GetElementsByTagName("TrackingNumber")(i).InnerText)

                    APLDate = MyXML.GetElementsByTagName("ShipDate")(0).InnerText 'DateTime.Now.ToString("yyyyMMdd") 
                    ShipFromCountry = MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText.PadRight(3)
                    ShipFromZip = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText.PadRight(7)
                    SubCodeZIP = "00"
                    ShipmentWeight = String.Format("{0:00000}", Val(MyXML.GetElementsByTagName("Weight")(i).InnerText))
                    EPLDepo = String.Format("{0:00##}", Val(MyXML.GetElementsByTagName("DepoNumber")(0).InnerText.Substring(0, 2)))
                    EPLTour = String.Format("{0:00##}", Val(MyXML.GetElementsByTagName("DriverNumber")(0).InnerText))
                    ClientID = String.Format("{0:000000000}", MyXML.GetElementsByTagName("AccountNumber")(0).InnerText)
                    ClientReference = MyXML.GetElementsByTagName("Reference1")(0).InnerText.PadRight(20)
                    AFiller = " "

                    CODAmount = String.Format("{0:0000000000}", Val(MyXML.GetElementsByTagName("CODAmount")(0).InnerText))
                    AFiller = " "
                    ServiceCode = String.Format("{0:000000000}", Val(NodeValue("ServiceCode", 0)))

                    AFiller = " "
                    CodReference = NodeValue("CODReference", 0).PadRight(20)
                    NFiller = "0"
                    CODCurrency = MyXML.GetElementsByTagName("CODCurrency")(0).InnerText.PadRight(3)
                    APLDateTime = DateTime.Now.ToString("yyyyMMddHHMM") 'String.Format(MyXML.GetElementsByTagName("ShipDate")(0).InnerText, "YYYYMMDDHHMM")
                    Try
                        CustomsClearance = NodeValue("CustomsClearance", 0)
                        If CustomsClearance = "" Then
                            CustomsClearance = "N"
                        End If
                    Catch ex As Exception
                        CustomsClearance = "N"
                    End Try

                    OperatorName = NodeValue("OperatorName", 0).PadRight(5)
                    AFiller = " "
                    CODCurrency = MyXML.GetElementsByTagName("CODCurrency")(0).InnerText.PadRight(3)
                    AFiller = " "
                    AsciiCRLF = "  "

                    Try
                        URL = ShipMyXML.GetElementsByTagName("FtpURL")(0).InnerText
                        ftpid = ShipMyXML.GetElementsByTagName("FtpUserID")(0).InnerText
                        ftppassword = ShipMyXML.GetElementsByTagName("FtpPassword")(0).InnerText

                    Catch ex As Exception

                    End Try

                    'Generate APL File
                    'result = ""
                    result = result & RecordType & ParcelNumber & APLDate & ShipFromCountry.Substring(0, 1).PadRight(3) & ShipFromZip & SubCodeZIP & ShipmentWeight & EPLDepo & EPLTour & ClientID & ClientReference
                    result = result & AFiller.PadRight(20) & CODAmount & AFiller.PadRight(10) & ServiceCode & AFiller.PadRight(30) & CodReference & String.Format("{0:000000000000}", Val(NFiller)) & ShipFromCountry.Substring(0, 2) & NFiller & APLDateTime & CustomsClearance
                    result = result & OperatorName & AFiller & CODCurrency & AFiller & AsciiCRLF & vbCrLf

                    resultCSV = resultCSV & ParcelNumber & ";" & NodeValue("CODAmount", 0) & ";" & NodeValue("CODReference", 0) & ";" & MyXML.GetElementsByTagName("CODCurrency")(0).InnerText & ";" & ClientID & vbCrLf

                    resultSVC = resultSVC & "$$PSC" & ";" & ParcelNumber & ";" & "P&S" & ";" & DocumentIdentificaiton & ";" & ClientID & vbCrLf

                Next

            Next


            Dim destFile As String = labelpath & DateTime.Now.ToString("yyyyMMdd_HHmmss") & "_" & ClientID & ".apl"

            Dim destFileCSV As String = labelpath & DateTime.Now.ToString("yyyyMMdd_HHmmss") & "_" & ClientID & ".CSV"

            Dim destFileSVC As String = labelpath & DateTime.Now.ToString("yyyyMMdd_HHmmss") & "_" & ClientID & ".SVC"


            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(destFile, True)
            outputFile.Write(result)
            outputFile.close()
            FTPUpload(destFile, tar)


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(destFileCSV, True)
            outputFile.Write(resultCSV)
            outputFile.close()
            FTPUpload(destFileCSV, tar)

            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(destFileSVC, True)
            outputFile.Write(resultSVC)
            outputFile.close()
            FTPUpload(destFileSVC, tar)

            ProcessPickupRequest(strxml, tar)

            Dim sReplyXML As String

            sReplyXML = "<GLSReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Success>"
            sReplyXML = sReplyXML & "Successfully Uploaded Manifest Information"
            sReplyXML = sReplyXML & "</Success>" & vbCrLf
            sReplyXML = sReplyXML & "</GLSReply>"

            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()

        Catch ex As Exception
            Dim sReplyXML As String

            sReplyXML = "<GLSReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Error>"
            sReplyXML = sReplyXML & ex.Message.ToString()
            sReplyXML = sReplyXML & "</Error>" & vbCrLf
            sReplyXML = sReplyXML & "</GLSReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()

        End Try

        Return ""
    End Function

    Public Function ProcessPickupRequest(ByVal strxml As String, ByVal tar As String)

        Try
            MyXML.LoadXml(strxml)
            Dim result As String = ""
            Dim dq As String = Chr(34)

            ShipMyXML.LoadXml(strxml)
            Dim ShipXML As XmlNodeList = ShipMyXML.SelectNodes("/GLSManifestRequest/ShipmentInfo/Shipment")
            For j As Integer = 0 To ShipXML.Count - 1

                MyXML.LoadXml("<Shipment>" & ShipXML.Item(j).InnerXml & "</Shipment>")
                packcount = Val(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText)

                For i As Integer = 0 To packcount - 1

                    ParcelNumber = MyXML.GetElementsByTagName("TrackingNumber")(i).InnerText
                    ClientID = MyXML.GetElementsByTagName("AccountNumber")(0).InnerText
                    ShipDate = MyXML.GetElementsByTagName("ShipDate")(0).InnerText 'DateTime.Now.ToString("yyyyMMdd") '
                    TotalShipments = packcount
                    CurrentShipment = (i + 1).ToString
                    ShipFromCompany = MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText
                    ShipFromAddress = MyXML.GetElementsByTagName("ShipFromAddress1")(0).InnerText
                    ShipFromZip = MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText
                    ShipFromCity = MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText
                    ShipFromContact = MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText & " " & MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText
                    ShipFromCountry = MyXML.GetElementsByTagName("ShipFromCountry")(0).InnerText

                    ShipToCompany = MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText
                    ShipToAddress = MyXML.GetElementsByTagName("ShipToAddress1")(0).InnerText
                    ShipToZip = MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText
                    ShipToCity = MyXML.GetElementsByTagName("ShipToCity")(0).InnerText
                    ShipToContact = MyXML.GetElementsByTagName("ShipToContact")(0).InnerText & " " & MyXML.GetElementsByTagName("ShipToPhoneNumber")(0).InnerText
                    ShipToCountry = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText
                    ParcelConnect = "connect"
                    CODAmount = MyXML.GetElementsByTagName("CODAmount")(0).InnerText
                    CODCurrency = MyXML.GetElementsByTagName("CODCurrency")(0).InnerText

                    Try
                        URL = ShipMyXML.GetElementsByTagName("FtpURL")(0).InnerText
                        ftpid = ShipMyXML.GetElementsByTagName("FtpUserID")(0).InnerText
                        ftppassword = ShipMyXML.GetElementsByTagName("FtpPassword")(0).InnerText

                    Catch ex As Exception

                    End Try

                    result = result & dq & ParcelNumber & dq & ";" & dq & ClientID & dq & ";" & dq & ShipDate & dq & ";" & dq & TotalShipments & dq & ";" & dq & (i + 1).ToString() & dq & ";"
                    result = result & dq & ShipFromCompany & dq & ";" & dq & ShipFromAddress & dq & ";" & dq & ShipFromZip & dq & ";" & dq & ShipFromCity & dq & ";" & dq & ShipFromContact & dq & ";" & dq & ShipFromCountry & dq & ";"
                    result = result & dq & ShipToCompany & dq & ";" & dq & ShipToAddress & dq & ";" & dq & ShipToZip & dq & ";" & dq & ShipToCity & dq & ";" & dq & ShipToContact & dq & ";" & dq & ShipToCountry & dq & ";"
                    result = result & dq & ParcelConnect & dq & ";" & dq & DepoCode & dq & ";" & dq & CODAmount & dq & ";" & dq & CODCurrency & dq & vbCrLf

                Next

            Next

            Dim destFile As String = labelpath & DateTime.Now.ToString("yyyyMMdd_HHmmss") & "_" & ClientID & ".pss"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(destFile, True)
            outputFile.Write(result)
            outputFile.close()
            FTPUpload(destFile, tar)

        Catch ex As Exception
            Dim sReplyXML As String

            sReplyXML = "<GLSReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Error>"
            sReplyXML = sReplyXML & ex.Message.ToString()
            sReplyXML = sReplyXML & "</Error>" & vbCrLf
            sReplyXML = sReplyXML & "</GLSReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
            Return ""
        End Try
        Return ""
    End Function
    ' <summary>
    ' Generate the Check digit function based on the tracking number
    ' </summary>
    ' <param name="strTrackno"></param>
    ' <returns></returns>
    ' <remarks></remarks>
    '     ' 

    Public Function GetCheckdigit(ByVal strTrackno As String)
        Dim iChkDigit As Integer = 0
        Try

            Dim digits As Char() = ("0" & strTrackno).ToCharArray()
            Dim iOddSum As Integer = 0
            Dim iEvenSum As Integer = 0

            Dim iTotal As Integer = 0
            Dim iMod As Integer = 0
            If strTrackno.Length = 11 Then
                ''sum of Odd numbers
                iOddSum = Val(Val(digits(1)) + Val(digits(3)) + Val(digits(5)) + Val(digits(7)) + Val(digits(9)) + Val(digits(11))) * 3
                iEvenSum = Val(Val(digits(2)) + Val(digits(4)) + Val(digits(6)) + Val(digits(8)) + Val(digits(10)))
                iTotal = Val(iOddSum + iEvenSum) + 1
                iMod = Val(iTotal Mod 10)
                iChkDigit = Val(10 - iMod)

            End If
            Return strTrackno & iChkDigit.ToString
        Catch ex As Exception

        End Try
        Return strTrackno & iChkDigit.ToString

    End Function

    Public Sub FTPUpload(ByVal filename As String, ByVal tar As String)
        Try
            Dim fileInf As New FileInfo(filename)
            'Dim uri As String = ("ftp://" & ftpServerIP & "/") + fileInf.Name
            ' Dim uri As String = ("ftp://ftp.sameday.ca/Partship/receive/") + fileInf.Name
            Dim uri As String = (URL) + fileInf.Name
            Dim reqFTP As FtpWebRequest = Nothing

            'Partship

            ' Create FtpWebRequest object from the Uri provided 
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri((URL) + fileInf.Name)), FtpWebRequest)

            ' Provide the WebPermission Credintials 
            ' reqFTP.Credentials = New NetworkCredential(ftpUserID, ftpPassword)
            'reqFTP.Credentials = New NetworkCredential("test3", "test0205")

            '        reqFTP.Credentials = New NetworkCredential("suploads", "8pa3rob")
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
            Dim contentLen As Integer = 0

            ' Opens a file stream (System.IO.FileStream) to read the file to be uploaded 
            Dim fs As FileStream = fileInf.OpenRead()

            'Try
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
            Dim resmsg1 As String = "<GLSReply>" & vbCrLf
            resmsg1 = resmsg1 & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
            resmsg1 = resmsg1 & "</GLSReply>"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg1)
            outputFile.close()
        End Try
    End Sub
    Function NodeValue(ByVal sNode As String, ByVal rc As Integer) As String
        Try


            Return MyXML.GetElementsByTagName(sNode)(rc).InnerText
        Catch ex As Exception
            Return ""
        End Try
    End Function
  
End Class
