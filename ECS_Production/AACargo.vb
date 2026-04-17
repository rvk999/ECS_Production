Imports System.Drawing
Imports System.Xml
Imports GenCode128

Public Class AACargo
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

    Public Function AACargoRequest(ByVal sXML As String, ByVal tar As String) As String
        Try
            Dim strExportFile As String
            Dim MyXML As New XmlDocument
            MyXML.LoadXml(sXML)
            If Me.iFlag = 1 Then
                Dim sErrorMsg As String = ""
                sErrorMsg = sErrorMsg & "<AACargoReply>" & vbCrLf
                sErrorMsg = sErrorMsg & "<Error>"
                'sErrorMsg = sErrorMsg & "Please contact Purolator to arrange for Heavy Weight Service"
                sErrorMsg = sErrorMsg & strError
                sErrorMsg = sErrorMsg & "</Error>" & vbCrLf

                sErrorMsg = sErrorMsg & "</AACargoReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sErrorMsg)
                outputFile.close()
                Return ""
            Else
                PackageCount = CInt(MyXML.GetElementsByTagName("NumberOfPackages")(0).InnerText)
                For i As Integer = 0 To Val(PackageCount) - 1



                    Dim MyNormalFontBold As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MyNormalFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MySmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim SmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MYBigFont As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    'for Weight
                    Dim MYBBigFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim BBigFont As New Font("Arial", 70, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MBigFont As New Font("Arial", 35, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MBBigFont As New Font("Arial", 35, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                    Dim VerFont As New Font("Arial", 8, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                    Dim spath As String = Nothing
                    'spath = "{0}\GLS"
                    'spath = [String].Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"))
                    'strExportFile = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
                    strExportFile = labelpath & MyXML.GetElementsByTagName("HUID")(i).InnerText & ".JPEG"
                    'strExportFile = lookupfolder & "shipping\Test.GIF"
                    'Dim strDestPath As String = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
                    Dim strDestPath As String = labelpath & MyXML.GetElementsByTagName("HUID")(i).InnerText & ".JPEG"
                    'strDestPath = lookupfolder & "shipping\Test.GIF"
                    Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                    Dim Mygraphics As Graphics = Nothing
                    Mygraphics = Graphics.FromImage(bmpImage)
                    bmpImage = New System.Drawing.Bitmap(bmpImage, 800, 1150)

                    Mygraphics = Graphics.FromImage(bmpImage)
                    Mygraphics.Clear(Color.White)
                    Mygraphics.DrawRectangle(Pens.Black, 10, 10, 780, 1130)


                    Mygraphics.DrawString(MyXML.GetElementsByTagName("Service")(0).InnerText, MYBigFont, New SolidBrush(Color.Black), 90, 20)

                    Dim barcodeImg1 As System.Drawing.Bitmap = Nothing
                    Dim strAirWayBillNo As String = ""
                    strAirWayBillNo = MyXML.GetElementsByTagName("AirWayBillNumber")(0).InnerText
                    'barcodeImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strRouting, 2, True), system.Drawing.Bitmap)
                    barcodeImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strAirWayBillNo, 1, False), System.Drawing.Bitmap)
                    'Mygraphics.DrawImage(barcodeImg1, 150, 700, 500, 175)
                    Mygraphics.DrawImage(barcodeImg1, 100, 70, 600, 160)




                    Mygraphics.DrawString(MyXML.GetElementsByTagName("AANumber")(0).InnerText & MyXML.GetElementsByTagName("AirWayBillNumber")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 90, 235)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("HUID")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 400, 235)

                    Mygraphics.DrawLine(Pens.Black, 10, 280, 790, 280)


                    Mygraphics.DrawString(MyXML.GetElementsByTagName("AANumber")(0).InnerText, SmallFont, New SolidBrush(Color.Black), 20, 300)

                    Mygraphics.DrawString(MyXML.GetElementsByTagName("OriginAirportCode")(0).InnerText, SmallFont, New SolidBrush(Color.Black), 150, 300)

                    Mygraphics.DrawString(MyXML.GetElementsByTagName("AirWayBillNumber")(0).InnerText, MYBBigFont, New SolidBrush(Color.Black), 300, 290)

                    Mygraphics.DrawString(MyXML.GetElementsByTagName("OriginAirLineDate")(0).InnerText, SmallFont, New SolidBrush(Color.Black), 600, 300)


                    Mygraphics.DrawLine(Pens.Black, 10, 340, 790, 340)

                    Mygraphics.DrawLine(Pens.Black, 380, 340, 380, 675)


                    Mygraphics.DrawString("FINAL DESTITATION", SmallFont, New SolidBrush(Color.Black), 50, 350)


                    Mygraphics.DrawString(MyXML.GetElementsByTagName("DestAirportCode")(0).InnerText, MBBigFont, New SolidBrush(Color.Black), 70, 380)

                    Mygraphics.DrawString("SERVICE LEVEL", SmallFont, New SolidBrush(Color.Black), 475, 350)

                    Mygraphics.DrawString(MyXML.GetElementsByTagName("ServiceLevelCode")(0).InnerText, MBBigFont, New SolidBrush(Color.Black), 500, 380)


                    Mygraphics.DrawLine(Pens.Black, 10, 460, 790, 460)

                    Mygraphics.DrawString("TOTAL PIECES", SmallFont, New SolidBrush(Color.Black), 50, 480)

                    Mygraphics.DrawString(MyXML.GetElementsByTagName("TotalPieces")(0).InnerText, MBBigFont, New SolidBrush(Color.Black), 100, 530)

                    Mygraphics.DrawString("TOTAL WEIGHT", SmallFont, New SolidBrush(Color.Black), 400, 480)

                    Mygraphics.DrawString(MyXML.GetElementsByTagName("TotalWeight_LB")(0).InnerText, MBBigFont, New SolidBrush(Color.Black), 450, 530)

                    Mygraphics.DrawString(MyXML.GetElementsByTagName("TotalWeight_KG")(0).InnerText, MYBigFont, New SolidBrush(Color.Black), 460, 610)


                    Mygraphics.DrawLine(Pens.Black, 10, 680, 790, 680)

                    Mygraphics.DrawString("ROUTING INFORMATION", MyNormalFont, New SolidBrush(Color.Black), 250, 695)

                    Mygraphics.DrawString(MyXML.GetElementsByTagName("OriginAirportCode")(0).InnerText, MYBigFont, New SolidBrush(Color.Black), 100, 730)

                    Mygraphics.DrawString("__", MyNormalFont, New SolidBrush(Color.Black), 220, 730)

                    Mygraphics.DrawString(MyXML.GetElementsByTagName("TransitAirportCode")(0).InnerText, MYBigFont, New SolidBrush(Color.Black), 270, 730)

                    Mygraphics.DrawString("__", MyNormalFont, New SolidBrush(Color.Black), 400, 730)

                    Mygraphics.DrawString(MyXML.GetElementsByTagName("DestAirportCode")(0).InnerText, MYBigFont, New SolidBrush(Color.Black), 470, 730)



                    Mygraphics.DrawString(MyXML.GetElementsByTagName("OriginAirLineCode")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 300, 820)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("OriginAirLineNumber")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 300, 850)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("OriginAirLineDate")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 300, 880)


                    Mygraphics.DrawString(MyXML.GetElementsByTagName("DestAirLineCode")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 450, 820)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("DestAirLineNumber")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 450, 850)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("DestAirLineDate")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 450, 880)


                    Mygraphics.DrawLine(Pens.Black, 10, 915, 790, 915)

                    Mygraphics.DrawString("SHIPPER:", MyNormalFont, New SolidBrush(Color.Black), 50, 920)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipFromCompany")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 200, 920)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 200, 950)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText & " " & MyXML.GetElementsByTagName("ShipFromState")(0).InnerText & " " & MyXML.GetElementsByTagName("ShipFromZipcode")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 200, 980)


                    Mygraphics.DrawString("CONSIGNEE:", MyNormalFont, New SolidBrush(Color.Black), 50, 1010)

                    Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipToCompany")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 200, 1010)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipToContact")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 200, 1040)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipToAddress1")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 200, 1070)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("ShipToCity")(0).InnerText & " " & MyXML.GetElementsByTagName("ShipToState")(0).InnerText & " " & MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText & " " & MyXML.GetElementsByTagName("ShipToZipcode")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 200, 1100)


                    Mygraphics.Flush()

                    Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(800, 1150, Nothing, System.IntPtr.Zero) ' //orignal dimentsion

                    thimg.Save(strExportFile, Imaging.ImageFormat.Gif)

                    'bmpImage.Save(strDestPath, System.Drawing.Imaging.ImageFormat.Gif)


                    Try

                        strPrinterID = MyXML.GetElementsByTagName("PrinterID")(0).InnerText

                        printstr = strExportFile
                        Dim sPrinterID As String = strPrinterID
                        If Not sPrinterID Is Nothing Then


                            carrier = "AACARGO"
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

                    sReplyXML = "<AACargoReply>" & vbCrLf
                    sReplyXML = sReplyXML & "<AirWayBillNumber>"
                    sReplyXML = sReplyXML & MyXML.GetElementsByTagName("AirWayBillNumber")(0).InnerText
                    sReplyXML = sReplyXML & "</AirWayBillNumber>" & vbCrLf
                    sReplyXML = sReplyXML & "</AACargoReply>"
                    Dim fso, outputFile
                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(sReplyXML)
                    outputFile.close()
                Catch ex As Exception

                End Try
            End If

        Catch ex As Exception

        End Try
        Return ""
    End Function

End Class
