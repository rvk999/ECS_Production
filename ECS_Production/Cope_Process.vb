Imports System.Drawing
Imports System.IO
Imports System.Xml
Imports Microsoft.VisualBasic
Imports GenCode128
Imports System.Drawing.Imaging
Imports System.Net
Imports System.Net.Security
Imports Renci.SshNet
Imports System.Xml.Linq

Public Class Cope_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public URL As String
    Public labelurl() As String = Nothing
    Dim ErrorResponse As String = ""
    Public label_image_byte_code As String = ""
    Public Imagedata_Tags As String = ""

    Dim Myxml As New XmlDocument()
    Public ImageData As String = ""
    Public Sub New()

    End Sub
    Private Function RemovesplCharacters(ByVal pstrDate As String) As String
        Dim str As String = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function
    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String

        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)


            Try
                URL = Myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try

            If URL = "" Then
                URL = ""
            End If

            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0
            Dim strTrackingNo As String = ""

            Try
                ReDim Preserve labelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)

            Dim totalQuantity As Integer = 0
            Try
                For j As Integer = 0 To Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1
                    totalQuantity = totalQuantity + Convert.ToInt32(Myxml.GetElementsByTagName("Quantity")(j).InnerText)
                Next

            Catch ex As Exception

            End Try
            For i As Integer = 0 To Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1



                Dim URL As String = ""
                Try
                    strTrackingNo = Myxml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
                Catch ex As Exception

                End Try
                If strTrackingNo.Trim() = "" Then
                    strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
                End If

                freight(0) = "0.0"

                trackingno(i) = strTrackingNo

                PrintPalletLabel(sxml, trackingno(i), i, totalQuantity)
                'labelurl(i) = labelpath & trackingno(i) & ".gif"
            Next

            '......................Printing Documents.................................
            Try
                Dim Printfilename As String = ""
                For pakcount As Integer = 0 To packcount - 1
                    Try
                        Printfilename = labelpath & strTrackingNo & "_" + pakcount.ToString() & ".JPEG"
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
                                obj.CarrierName = "COPE"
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



            Dim ResultMs As String = ""
            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & trackingno(0)
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>" + TotalFreight.ToString("#0.00") + "</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>" + TotalFreight.ToString("#0.00") + "</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & trackingno(pc) & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>" + freight(0) + "</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>" + freight(0) + "</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                    ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next
                ResultMs = ResultMs & label_image_byte_code & vbCrLf
                ResultMs = ResultMs & Imagedata_Tags & vbCrLf
                ResultMs = ResultMs & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>COPE</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
            End Try

            Return ResultMs

        Catch ex As Exception

            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>COPE</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
        End Try

        Return ErrorResponse
    End Function
    Public Function createEANBarcode(ByVal TrackingNo As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.Linear.Linear

        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap
        barcode = DirectCast(temp, Image)
        b.BarWidth = 3
        b.BarHeight = 180
        b.Resolution = 300
        b.Data = TrackingNo

        b.Type = BarcodeLib.Barcode.Linear.BarcodeType.EAN128

        Try
            barcode = b.drawBarcode()
        Catch ex As Exception
        End Try

        Return barcode
    End Function
    Private Sub PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer)
        '  Dim sBolNo__2 As [String] = sBOLno__1
        Try
            'Dim COP As String = "COP"
            Dim spath As String = Nothing
            'spath = "{0}\\LTL\\";
            'spath = String.Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"));
            'spath = strshipDirectoryPath + "Raben\"
            Myxml.LoadXml(sxml)
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim strExportFile As String = (labelpath & sTrackNo & "_" + Palletno.ToString() & ".JPEG")
            'String destFile = (spath + (sTrackNo + ".jpg"));
            Dim img As Bitmap
            img = createEANBarcode("COP" & sTrackNo & (Palletno + 1).ToString("#000"))
            'img = COP img
            Dim bmpImage As New Bitmap(1, 1)

            Dim MySmallFont As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFont As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFontTop As New Font("Arial", 46, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFontDG As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 6)
            Dim MyGraphics As Graphics
            MyGraphics = Graphics.FromImage(bmpImage)
            ' // Create the bmpImage again with the correct size for the text and font.
            bmpImage = New Bitmap(bmpImage, New Size(1600, 2400))
            ' // Add the colors to the new bitmap. 
            Try
                MyGraphics = Graphics.FromImage(bmpImage)
            Catch ex As Exception

            End Try

            MyGraphics.Clear(Color.White)
            MyGraphics.DrawRectangle(mypen, New Rectangle(5, 5, 1595, 2397))
            MyGraphics.DrawString(Myxml.GetElementsByTagName("Carrier")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 30, 80)
            'MyGraphics.DrawString(Myxml.GetElementsByTagName("ServiceType")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 550, 80)
            Try
                Dim servicetype As String = ""
                If Myxml.GetElementsByTagName("ServiceType")(0).InnerText = "NORM1" Then
                    servicetype = "NORMAL-ROAD"
                ElseIf Myxml.GetElementsByTagName("ServiceType")(0).InnerText = "NORM2" Then
                    servicetype = "NORMAL-SDAIR"
                ElseIf Myxml.GetElementsByTagName("ServiceType")(0).InnerText = "NORM3" Then
                    servicetype = "NORMAL-SDROAD"
                ElseIf Myxml.GetElementsByTagName("ServiceType")(0).InnerText = "TAIL1" Then
                    servicetype = "TAILGATE-ROAD"
                ElseIf Myxml.GetElementsByTagName("ServiceType")(0).InnerText = "TAIL2" Then
                    servicetype = "TAILGATE-SDAIR"
                ElseIf Myxml.GetElementsByTagName("ServiceType")(0).InnerText = "TAIL3" Then
                    servicetype = "TAILGATE-SDROAD"
                ElseIf Myxml.GetElementsByTagName("ServiceType")(0).InnerText = "SITE1" Then
                    servicetype = "SITE TO SITE-ROAD"
                ElseIf Myxml.GetElementsByTagName("ServiceType")(0).InnerText = "SITE2" Then
                    servicetype = "SITE TO SITE-SDAIR"
                ElseIf Myxml.GetElementsByTagName("ServiceType")(0).InnerText = "SITE3" Then
                    servicetype = "SITE TO SITE-SDROAD"
                Else
                    servicetype = "NORMAL-ROAD"
                End If
                MyGraphics.DrawString(servicetype, MyHeaderFont, New SolidBrush(Color.Black), 350, 80)
            Catch ex As Exception

            End Try
            Dim pal2 As Integer
            pal2 = Palletno + 1

            MyGraphics.DrawString((("Total Quantity: " & (TotalPallets.ToString))), MyHeaderFont, New SolidBrush(Color.Black), 1100, 80)
            MyGraphics.DrawLine(mypen, 0, 160, 1600, 160)
            MyGraphics.DrawString("Shipper", MyHeaderFont, New SolidBrush(Color.Black), 20, 180)
            Try
                Dim shipdate As DateTime = Convert.ToDateTime(Myxml.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
                MyGraphics.DrawString(("Ship Date : " + Myxml.GetElementsByTagName("ShipDate")(0).InnerText), MySmallFont, New SolidBrush(Color.Black), 1000, 200)
            Catch ex As Exception
                MyGraphics.DrawString(("Ship Date : " + Myxml.GetElementsByTagName("ShipDate")(0).InnerText), MySmallFont, New SolidBrush(Color.Black), 1000, 200)
            End Try

            MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 270)

            MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 350)

            MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 430)
            MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 510)
            MyGraphics.DrawString((shipFrom.GetElementsByTagName("City")(0).InnerText + (" " + (Myxml.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (Myxml.GetElementsByTagName("PostalCode")(0).InnerText + (" " + Myxml.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 20, 590)
            MyGraphics.DrawLine(mypen, 0, 680, 1600, 680)
            MyGraphics.DrawString("Ship To", MyHeaderFont, New SolidBrush(Color.Black), 20, 720)
            MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 800)
            MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 880)
            MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 960)
            MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 1040)
            MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 1120)
            MyGraphics.DrawString((shipTo.GetElementsByTagName("City")(0).InnerText + (" " + (shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (" " + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText + (" " + shipTo.GetElementsByTagName("CountryCode")(0).InnerText)))))), MySmallFont, New SolidBrush(Color.Black), 20, 1200)
            MyGraphics.DrawLine(mypen, 0, 1280, 1600, 1280)
            MyGraphics.DrawString("Shipping Notes :", MySmallFont, New SolidBrush(Color.Black), 20, 1320)
            Try
                MyGraphics.DrawString("Reference 1 :" & Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 1400)
                MyGraphics.DrawString("Reference 2 :" & Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 1460)
                MyGraphics.DrawString(Myxml.GetElementsByTagName("PONo")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 300, 1400)
                MyGraphics.DrawString(Myxml.GetElementsByTagName("InvoiceNo")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 300, 1460)
            Catch ex As Exception
            End Try

            Try
                Dim sdggoodsnote As String = ""
                Dim sdggoods As String = ""
                If Myxml.GetElementsByTagName("DGgoodschk")(0).InnerText = "True" Then
                    sdggoods = "DG"
                    MyGraphics.DrawString(sdggoods, MyHeaderFont, New SolidBrush(Color.Black), 480, 1320)
                    If Myxml.GetElementsByTagName("DGgoodsNote")(0).InnerText <> "" Then
                        sdggoodsnote = Myxml.GetElementsByTagName("DGgoodsNote")(0).InnerText
                        MyGraphics.DrawString(sdggoodsnote, MyHeaderFontDG, New SolidBrush(Color.Black), 20, 1520)
                    End If


                End If
            Catch ex As Exception
            End Try

            MyGraphics.DrawLine(mypen, 0, 1590, 1600, 1590)
            ''MyGraphics.DrawString("Bill of Lading :", MyHeaderFont, new SolidBrush(Color.Black), 50, 670);
            ''MyGraphics.DrawString(sBolNo, MyHeaderFont, new SolidBrush(Color.Black), 200, 670);

            ''MyGraphics.DrawString("Pro Number:", MyHeaderFont, New SolidBrush(Color.Black), 50, 700)
            ''MyGraphics.DrawString(sTrackNo, MyHeaderFont, New SolidBrush(Color.Black), 240, 700)
            Try
                MyGraphics.DrawString("Weight : " & Myxml.GetElementsByTagName("WeightValue")(Palletno).InnerText & " " & Myxml.GetElementsByTagName("WeightUnits")(Palletno).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 20, 1620)
                MyGraphics.DrawString("C/N : " & " " & Myxml.GetElementsByTagName("XTRACKINGNO")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 500, 1750)
                ' MyGraphics.DrawString("Pallet Code : " & MyXml.GetElementsByTagName("PalletCode")(Palletno).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 600, 1620)
                'Try
                '    MyGraphics.DrawString("Quantity : " & Myxml.GetElementsByTagName("Quantity")(Palletno).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 1000, 1620)
                'Catch ex As Exception

                'End Try

                Try
                    MyGraphics.DrawString(Myxml.GetElementsByTagName("Extras")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 20, 1720)
                Catch ex As Exception

                End Try
            Catch ex As Exception

            End Try


            MyGraphics.DrawLine(mypen, 0, 1820, 1600, 1820)
            If sTrackNo.Length < 10 Then
                '  MyGraphics.DrawString(sTrackNo, MyHeaderFont, new SolidBrush(Color.Black), 240, 870);
                MyGraphics.DrawImage(img, 140, 1860, 1100, 400)
            Else
                '   MyGraphics.DrawString(sTrackNo, MyHeaderFont, new SolidBrush(Color.Black), 240, 870);
                MyGraphics.DrawImage(img, 100, 1840, 1300, 440)
            End If



            MyGraphics.Flush()
            Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(1599, 2399, Nothing, System.IntPtr.Zero)
            thimg.Save(strExportFile, ImageFormat.Jpeg)

            Try
                labelurl(Palletno) = strExportFile
            Catch ex As Exception

            End Try
            Try

                Dim bm As Image = Image.FromFile(strExportFile)
                'Dim bm As System.Web.UI.WebControls.Image = System.Web.UI.WebControls.Image.FromFile(strExportFile)
                Dim ms_Final As New MemoryStream

                bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
                Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & labelurl(Palletno) & "</LabelUrl>" & vbCrLf
                Dim finalImageBytes() As Byte = ms_Final.ToArray
                Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
                'response = response & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
                bm.Dispose()
                ms_Final.Dispose()
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try

    End Sub
    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        e.Graphics.DrawImage(im, 3, 0, 390, 600)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
    Public Function ProcessCopeEod(ByVal sxml As String, ByVal tar As String) As String

        Dim shipmentCount As Integer = 0
        Myxml.LoadXml(sxml)
        Dim strXml As String = ""
        Try
            shipmentCount = Convert.ToInt32(Myxml.GetElementsByTagName("TotalShipments")(0).InnerText)
        Catch ex As Exception

        End Try
        Dim ShipmentDetails As XmlNodeList = Myxml.SelectNodes("EODRequest/ShipmentDetails")


        strXml = strXml & "<transportData>"
        strXml = strXml & "<userId>" & Myxml.GetElementsByTagName("SenderID")(0).InnerText & "</userId>"
        For i As Integer = 0 To ShipmentDetails.Count - 1
            Dim ShipmentInfo As New XmlDocument
            ShipmentInfo.LoadXml(Myxml.GetElementsByTagName("ShipmentDetails")(i).OuterXml)
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(ShipmentInfo.GetElementsByTagName("ShipFrom")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(ShipmentInfo.GetElementsByTagName("ShipTo")(0).OuterXml)
            strXml = strXml & "<connote>"
            strXml = strXml & "<connoteNo>" & ShipmentInfo.GetElementsByTagName("TrackingNo")(0).InnerText & "</connoteNo>"
            strXml = strXml & "<connoteDate>" & Myxml.GetElementsByTagName("ShipDate")(0).InnerText & "</connoteDate>"
            strXml = strXml & "<customer>" & Myxml.GetElementsByTagName("AccountNo")(0).InnerText & "</customer>"
            strXml = strXml & "<senderName>" & shipFrom.GetElementsByTagName("ShipFromCompanyName")(0).InnerText & "</senderName>"
            strXml = strXml & "<senderAddress1>" & shipFrom.GetElementsByTagName("ShipFromAddressLine1")(0).InnerText & "</senderAddress1>"
            strXml = strXml & "<senderAddress2>" & shipFrom.GetElementsByTagName("ShipFromAddressLine2")(0).InnerText & "</senderAddress2>"
            strXml = strXml & "<senderSuburb>" & shipFrom.GetElementsByTagName("ShipFromCity")(0).InnerText & "</senderSuburb>"
            strXml = strXml & "<senderPostcode>" & shipFrom.GetElementsByTagName("ShipFromZipCode")(0).InnerText & "</senderPostcode>"
            strXml = strXml & "<senderState>" & shipFrom.GetElementsByTagName("ShipFromState")(0).InnerText & "</senderState>"
            strXml = strXml & "<senderContact>" & shipFrom.GetElementsByTagName("ShipFromContact")(0).InnerText & "</senderContact>"
            strXml = strXml & "<senderPhone>" & shipFrom.GetElementsByTagName("ShipFromPhoneNo")(0).InnerText & "</senderPhone>"
            strXml = strXml & "<pickupDate/>"
            strXml = strXml & "<pickupTime/>"
            strXml = strXml & "<receiverName>" & shipTo.GetElementsByTagName("ShipToCompanyName")(0).InnerText & "</receiverName>"
            strXml = strXml & "<receiverAddress1>" & shipTo.GetElementsByTagName("ShipToAddressLine1")(0).InnerText & "</receiverAddress1>"
            strXml = strXml & "<receiverAddress2>" & shipTo.GetElementsByTagName("ShipToAddressLine2")(0).InnerText & "</receiverAddress2>"
            strXml = strXml & "<receiverSuburb>" & shipTo.GetElementsByTagName("ShipToCity")(0).InnerText & "</receiverSuburb>"
            strXml = strXml & "<receiverPostcode>" & shipTo.GetElementsByTagName("ShipToZipCode")(0).InnerText & "</receiverPostcode>"
            strXml = strXml & "<receiverState>" & shipTo.GetElementsByTagName("ShipToState")(0).InnerText & "</receiverState>"
            strXml = strXml & "<receiverContact>" & shipTo.GetElementsByTagName("ShipToContact")(0).InnerText & "</receiverContact>"
            strXml = strXml & "<receiverPhone>" & shipTo.GetElementsByTagName("ShipToPhoneNo")(0).InnerText & "</receiverPhone>"
            strXml = strXml & "<deliveryDate/>"
            strXml = strXml & "<deliveryTime/>"
            'strXml = strXml & "<totalQuantity>5</totalQuantity>"
            'strXml = strXml & "<totalPallets>1</totalPallets>"
            strXml = strXml & "<totalWeight>" & ShipmentInfo.GetElementsByTagName("TotalWeight")(0).InnerText & "</totalWeight>"
            strXml = strXml & "<senderReference>" & ShipmentInfo.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText & "</senderReference>"
            strXml = strXml & "<description></description>"
            strXml = strXml & "<specialInstructions/>"
            strXml = strXml & "<notes/>"
            If ShipmentInfo.GetElementsByTagName("ServiceType")(0).InnerText = "NORM1" Then
                strXml = strXml & "<jobType>ROAD</jobType>"
            ElseIf ShipmentInfo.GetElementsByTagName("ServiceType")(0).InnerText = "NORM2" Then
                strXml = strXml & "<jobType>SDAIR</jobType>"
            ElseIf ShipmentInfo.GetElementsByTagName("ServiceType")(0).InnerText = "NORM3" Then
                strXml = strXml & "<jobType>SDROAD</jobType>"
            ElseIf ShipmentInfo.GetElementsByTagName("ServiceType")(0).InnerText = "TAIL1" Then
                strXml = strXml & "<jobType>ROAD</jobType>"
            ElseIf ShipmentInfo.GetElementsByTagName("ServiceType")(0).InnerText = "TAIL2" Then
                strXml = strXml & "<jobType>SDAIR</jobType>"
            ElseIf ShipmentInfo.GetElementsByTagName("ServiceType")(0).InnerText = "TAIL3" Then
                strXml = strXml & "<jobType>SDROAD</jobType>"
            ElseIf ShipmentInfo.GetElementsByTagName("ServiceType")(0).InnerText = "SITE1" Then
                strXml = strXml & "<jobType>ROAD</jobType>"
            ElseIf ShipmentInfo.GetElementsByTagName("ServiceType")(0).InnerText = "SITE2" Then
                strXml = strXml & "<jobType>SDAIR</jobType>"
            ElseIf ShipmentInfo.GetElementsByTagName("ServiceType")(0).InnerText = "SITE3" Then
                strXml = strXml & "<jobType>SDROAD</jobType>"
            End If

            strXml = strXml & "<serviceType>" & ShipmentInfo.GetElementsByTagName("ServiceType")(0).InnerText & "</serviceType>"
            strXml = strXml & "<priorityType/>"
            strXml = strXml & "<vehicleType/>"
            strXml = strXml & "<freightLines>"
            Dim packnode As XmlNodeList = ShipmentInfo.SelectNodes("ShipmentDetails/Packagedetails")
            For pack As Integer = 0 To packnode.Count - 1
                strXml = strXml & "<freightLine>"
                strXml = strXml & "<itemCode>" & packnode(pack).SelectSingleNode("ItemNo").InnerText & "</itemCode>"
                strXml = strXml & "<scanCode/>"
                strXml = strXml & "<freightCode>CTN</freightCode>"
                strXml = strXml & "<itemReference></itemReference>"
                strXml = strXml & "<description>" & packnode(pack).SelectSingleNode("Description").InnerText & "</description>"
                strXml = strXml & "<quantity>" & packnode(pack).SelectSingleNode("Quantity").InnerText & "</quantity>"
                'strXml = strXml & "<pallets>1</pallets>"
                'strXml = strXml & "<labels>1</labels>"
                strXml = strXml & "<length>" & packnode(pack).SelectSingleNode("Length").InnerText & "</length>"
                strXml = strXml & "<width>" & packnode(pack).SelectSingleNode("Width").InnerText & "</width>"
                strXml = strXml & "<height>" & packnode(pack).SelectSingleNode("Height").InnerText & "</height>"
                strXml = strXml & "<weight>" & packnode(pack).SelectSingleNode("WeightValue").InnerText & "</weight>"
                strXml = strXml & "</freightLine>"
            Next
            strXml = strXml & "</freightLines>"
            strXml = strXml & "</connote>"

        Next
        strXml = strXml & "</transportData>"        Try
            strXml = strXml.Replace("&", "&amp;")
        Catch ex As Exception

        End Try        Dim destFile As String        Dim strExportFile As String = printstr
        'destFile = "C:\shipping\" & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".204"
        destFile = labelpath & "COPE_EOD_" & System.DateTime.Now.ToString("HHmmssff") & ".xml"

        Try
            Dim XmlDocument As New XmlDocument()
            XmlDocument.LoadXml(strXml)
            XmlDocument.Save(destFile)
        Catch ex As Exception

        End Try
        Dim strResultXML As String = ""
        'Upload(destFile)
        Try

            strResultXML = KNUploadfile(destFile, Myxml.GetElementsByTagName("FTPUname")(0).InnerText, Myxml.GetElementsByTagName("FTPPassword")(0).InnerText, Myxml.GetElementsByTagName("FTPURL")(0).InnerText, "", "")
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strResultXML)
            End Using
            Return strResultXML
        Catch ex As Exception
            strResultXML = ""
            strResultXML = strResultXML & "<Response>" + Environment.NewLine
            strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
            strResultXML = strResultXML & "<StatusMessage>"
            strResultXML = strResultXML & ex.Message
            strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
            strResultXML = strResultXML & "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strResultXML)
            End Using
            Return strResultXML
        End Try

    End Function
    Public Function KNUploadfile(filename As String, Userid As String, Password As String, FTPURL As String, proxyurl As String, proxyport As String) As String
        Dim strResultXML As String = ""
        Try
            Dim uploadfileName = ""


            Try
                Dim status As Boolean = False
                'Dim Client As New SftpClient(strHostName, strPort, strUserID, strPassword)
                Dim Client As New SftpClient("esmart.cope.com.au", Userid, Password)
                If Not Client.IsConnected Then
                    Client.Connect()

                End If

                Dim fileInfo As New FileInfo(filename) '
                Dim fileStream As FileStream = fileInfo.OpenRead()

                Dim bufferLength As Integer = fileStream.Length
                Dim buffer As Byte() = New Byte(bufferLength - 1) {}
                fileStream.Read(buffer, 0, bufferLength)
                Dim fileInf As New FileInfo(filename)

                Dim strfilename As String = fileInf.Name
                Dim remotfile As String = "/home/import/xmlimport/upload/" & strfilename

                Dim fs As New MemoryStream(buffer)
                Client.UploadFile(fs, remotfile, status)


                If status = False Then
                    strResultXML = ""
                    strResultXML = strResultXML & "<Response>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "<StatusMessage>EOD Processed Successfully</StatusMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</Response>"

                    Return strResultXML
                End If
            Catch ex As Exception
                strResultXML = ""
                strResultXML = strResultXML & "<Response>" + Environment.NewLine
                strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
                strResultXML = strResultXML & "<StatusMessage>"
                strResultXML = strResultXML & ex.Message
                strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
                strResultXML = strResultXML & "</Response>"
                Return strResultXML
            End Try

        Catch ex As Exception
            strResultXML = ""
            strResultXML = strResultXML & "<Response>" + Environment.NewLine
            strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
            strResultXML = strResultXML & "<StatusMessage>"
            strResultXML = strResultXML & ex.Message
            strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
            strResultXML = strResultXML & "</Response>"
            Return strResultXML
        End Try
        Return ""
    End Function
    Public Function KNUploadfileOld(filename As String, Userid As String, Password As String, FTPURL As String, proxyurl As String, proxyport As String) As String

        Dim sErrorMsg As String = ""
        Dim strResponse As String = ""
        Dim strResultXML As String = ""
        Dim FTPURL1 As String = ""
        Dim requploadFTP As FtpWebRequest
        Try
            Dim fileInf As New FileInfo(filename)

            Dim strfilename As String = fileInf.Name



            requploadFTP = DirectCast(FtpWebRequest.Create(New Uri(FTPURL + strfilename)), FtpWebRequest)

            requploadFTP.Credentials = New NetworkCredential(Userid, Password)
            requploadFTP.KeepAlive = False  ' if any exception occured like server version etc give True
            requploadFTP.Method = WebRequestMethods.Ftp.UploadFile
            'requploadFTP.UsePassive = False
            requploadFTP.UseBinary = True

            requploadFTP.Proxy = Nothing
            ' Notify the server about the size of the uploaded file
            requploadFTP.ContentLength = fileInf.Length

            ' The buffer size is set to 2kb
            Dim buffLength As Integer = 2048
            Dim buff As Byte() = New Byte(buffLength - 1) {}
            Dim contentLen As Integer


            Dim fs As FileStream = fileInf.OpenRead()


            Try

                'ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(AddressOf CertificateValidationCallBack)
                ' ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(Function() True)
                Dim strm As Stream = requploadFTP.GetRequestStream()

                contentLen = fs.Read(buff, 0, buffLength)

                While contentLen <> 0

                    strm.Write(buff, 0, contentLen)
                    contentLen = fs.Read(buff, 0, buffLength)
                End While


                strm.Close()
                fs.Close()

                Dim ftpuploadResponse As FtpWebResponse = CType(requploadFTP.GetResponse(), FtpWebResponse)
                ftpuploadResponse = requploadFTP.GetResponse()
                Dim status As String = ftpuploadResponse.StatusDescription

                ftpuploadResponse.Close()

                If status.StartsWith("128 File receive OK") Or status.StartsWith("226 Transfer OK") Then

                    strResultXML = ""
                    strResultXML = strResultXML & "<Response>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "<StatusMessage>EOD Processed Successfully</StatusMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</Response>"

                    Return strResultXML

                End If

            Catch ex As Exception

                strResultXML = ""
                strResultXML = strResultXML & "<Response>" + Environment.NewLine
                strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
                strResultXML = strResultXML & "<StatusMessage>"
                strResultXML = strResultXML & ex.Message
                strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
                strResultXML = strResultXML & "</Response>"
                Return strResultXML
            End Try
        Catch ex1 As Exception
            strResultXML = ""
            strResultXML = strResultXML & "<Response>" + Environment.NewLine
            strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
            strResultXML = strResultXML & "<StatusMessage>"
            strResultXML = strResultXML & ex1.Message
            strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
            strResultXML = strResultXML & "</Response>"
            Return strResultXML
        End Try
        Return ""

    End Function

    'Private Sub Upload(ByVal filename As String)
    '    Dim fileInf As New FileInfo(filename)
    '    'Dim uri As String = ("ftp://" & "http://esmart.cope.com.au/home/import/xmlimport/upload" & "/") + fileInf.Name
    '    Dim uri As String = (URL) + fileInf.Name
    '    Dim reqFTP As FtpWebRequest

    '    ' Create FtpWebRequest object from the Uri provided 
    '    reqFTP = DirectCast(FtpWebRequest.Create(New Uri((URL) + fileInf.Name)), FtpWebRequest)

    '    ' Provide the WebPermission Credintials 
    '    reqFTP.Credentials = New NetworkCredential(ftpUserID, ftpPassword)
    '    'reqFTP.Credentials = New NetworkCredential("test3", "test0205")

    '    'reqFTP.Credentials = New NetworkCredential("ivoclarvivadent", "Cm59mDfx")

    '    ' By default KeepAlive is true, where the control connection is not closed 
    '    ' after a command is executed. 
    '    reqFTP.KeepAlive = False

    '    ' Specify the command to be executed. 
    '    reqFTP.Method = WebRequestMethods.Ftp.UploadFile

    '    ' Specify the data transfer type. 
    '    reqFTP.UseBinary = True

    '    ' Notify the server about the size of the uploaded file 
    '    reqFTP.ContentLength = fileInf.Length

    '    ' The buffer size is set to 2kb 
    '    Dim buffLength As Integer = 2048
    '    Dim buff As Byte() = New Byte(buffLength - 1) {}
    '    Dim contentLen As Integer

    '    ' Opens a file stream (System.IO.FileStream) to read the file to be uploaded 
    '    Dim fs As FileStream = fileInf.OpenRead()

    '    Try
    '        ' Stream to which the file to be upload is written 
    '        Dim strm As Stream = reqFTP.GetRequestStream()

    '        ' Read from the file stream 2kb at a time 
    '        contentLen = fs.Read(buff, 0, buffLength)

    '        ' Till Stream content ends 
    '        While contentLen <> 0
    '            ' Write Content from the file stream to the FTP Upload Stream 
    '            strm.Write(buff, 0, contentLen)
    '            contentLen = fs.Read(buff, 0, buffLength)
    '        End While

    '        ' Close the file stream and the Request Stream 
    '        strm.Close()
    '        fs.Close()
    '    Catch ex As Exception
    '        'MessageBox.Show(ex.Message, "Upload Error")
    '    End Try
    'End Sub
End Class
