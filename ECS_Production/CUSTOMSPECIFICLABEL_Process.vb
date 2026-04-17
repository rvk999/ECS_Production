Imports System.Drawing
Imports System.IO
Imports System.Xml
Imports Microsoft.VisualBasic
Imports GenCode128
Imports System.Drawing.Imaging
Imports System.Drawing.Printing

Public Class CUSTOMSPECIFICLABEL_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Dim MyXml As New XmlDocument
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim Result As String = "", StrReq As String = ""
    Dim ErrorResponse As String = "", errormsg As String = ""
    Dim htmlbolurl As String = Nothing
    Public labelurl() As String = Nothing
    Public labelurldata As String = ""
    Dim ResultMs As String = ""
    Public xlabelurl As String = ""
    Public Function GenerateCustomSpecificLabel(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim CustomerName As String = ""
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            'Try
            '    labelpath = System.Configuration.ConfigurationManager.AppSettings("LabelPath")
            '    htmlpath = System.Configuration.ConfigurationManager.AppSettings("HtmlPath")
            'Catch ex As Exception
            'End Try

            Try
                CustomerName = Myxml.GetElementsByTagName("Customer")(0).InnerText
            Catch ex As Exception
            End Try
            If CustomerName.Trim().ToUpper() = "SYNGENE" Then
                Try
                    ResultMs = SyngeneLabel(sxml, tar)
                    Return ResultMs
                Catch ex As Exception
                End Try
            ElseIf CustomerName.Trim().ToUpper() = "JPW" Then
                Try
                    ResultMs = JPWLabel(sxml, tar)
                    Return ResultMs
                Catch ex As Exception
                End Try
            Else
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>SYNGENE</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & "No custom label for this customer"
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
            End If
        Catch ex As Exception

        End Try
        Return ResultMs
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

    Public Function JPWLabel(ByVal sxml As String, ByVal tar As String) As String

        Dim spath As [String]
        Dim MyXml As New XmlDocument

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        Dim Payer As New XmlDocument
        Payer.LoadXml(MyXml.GetElementsByTagName("CustomerAddress")(0).OuterXml)
        spath = labelpath
        Dim sTrackNo As String = ""

        Try
            sTrackNo = MyXml.GetElementsByTagName("TrackingNo")(0).InnerText
        Catch ex As Exception
            sTrackNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
        End Try

        label_image_byte_code = "<Response>"
        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception
            sTrackNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))

        End Try
        Try
            'Dim TotalPallets As Integer = 0
            'TotalPallets = MyXml.GetElementsByTagName("PackageCount")(0).InnerText
            'For Palletno As Integer = 0 To TotalPallets - 1
            Dim LabelUrl As String = ""
            LabelUrl = htmlpath & "LABEL_" & sTrackNo & ".PNG"
            Dim strExportFile As String = (spath & sTrackNo & ".PNG")
            Dim img As Bitmap
            img = DirectCast(Code128Rendering.MakeBarcodeImage(MyXml.GetElementsByTagName("SKUNumber")(0).InnerText, 2, True), System.Drawing.Bitmap)
            Dim img1 As Bitmap
            img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXml.GetElementsByTagName("LastMileTrackingNumber")(0).InnerText, 2, True), System.Drawing.Bitmap)
            Dim img2 As Bitmap
            img2 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXml.GetElementsByTagName("LTLProNumber")(0).InnerText, 2, True), System.Drawing.Bitmap)
            Dim bmpImage As New Bitmap(1, 1)
            Dim MySmallFont As New Font("Arial", 60, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            Dim MySmallFontBold As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

            Dim MySmallFont0 As New Font("Arial", 40, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            Dim MyMediumFont As New Font("Arial", 42, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim MyHeaderFont As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim MyHeaderFontTop As New Font("Arial", 75, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim MyFont As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim MyHeaderFontDG As New Font("Arial", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 9)
            Dim MyGraphics As Graphics
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New Bitmap(bmpImage, New Size(2400, 3000))
            Try
                MyGraphics = Graphics.FromImage(bmpImage)
            Catch ex As Exception

            End Try

            MyGraphics.Clear(Color.White)
            MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 2397, 2997))
            MyGraphics.DrawString("VDF", MyHeaderFontTop, New SolidBrush(Color.Black), 50, 50)
            MyGraphics.DrawLine(mypen, 0, 160, 2400, 160)
            MyGraphics.FillRectangle(Brushes.Black, New Rectangle(250, 0, 2400, 160))
            MyGraphics.DrawString("LINEHAUL - HJBT", MyHeaderFontTop, New SolidBrush(Color.White), 1100, 50)
            'Dim pal2 As Integer
            'pal2 = Palletno + 1

            'MyGraphics.DrawString(((pal2.ToString) + (" of " + (TotalPallets.ToString))), MyHeaderFont, New SolidBrush(Color.Black), 650, 20)
            'MyGraphics.DrawLine(mypen, 0, 70, 800, 70)
            MyGraphics.DrawString("Ship From:", MySmallFontBold, New SolidBrush(Color.Black), 30, 210)
            MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 30, 310)
            MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText + "" + shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 30, 410)
            MyGraphics.DrawString((shipFrom.GetElementsByTagName("City")(0).InnerText + (", " + (shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (", " + (shipFrom.GetElementsByTagName("PostalCode")(0).InnerText + ("")))))), MySmallFont, New SolidBrush(Color.Black), 30, 510)
            'MyGraphics.DrawLine(mypen, 0, 290, 800, 290)

            MyGraphics.DrawString("Ship To:", MySmallFontBold, New SolidBrush(Color.Black), 1400, 210)
            MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 1400, 310)
            MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText + "" + shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 1400, 410)
            MyGraphics.DrawString((shipTo.GetElementsByTagName("City")(0).InnerText + (", " + (shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (", " + (shipTo.GetElementsByTagName("PostalCode")(0).InnerText + ("")))))), MySmallFont, New SolidBrush(Color.Black), 1400, 510)
            MyGraphics.DrawLine(mypen, 0, 610, 2400, 610)
            MyGraphics.FillRectangle(Brushes.Black, New Rectangle(0, 610, 2400, 160))
            MyGraphics.DrawString("Market ID: " & MyXml.GetElementsByTagName("MarketID")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.White), 30, 630)
            MyGraphics.DrawString("Last Mile - " & MyXml.GetElementsByTagName("LastMileCarrierSCAC")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.White), 1100, 630)

            MyGraphics.DrawString("Customer Name,Address,Phone:", MySmallFontBold, New SolidBrush(Color.Black), 30, 770)
            MyGraphics.DrawString(Payer.GetElementsByTagName("Contact")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 30, 870)
            MyGraphics.DrawString(Payer.GetElementsByTagName("StreetLine1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 30, 970)
            MyGraphics.DrawString((Payer.GetElementsByTagName("City")(0).InnerText + (", " + (Payer.GetElementsByTagName("StateOrProvinceCode")(0).InnerText + (", " + (Payer.GetElementsByTagName("PostalCode")(0).InnerText + ("")))))), MySmallFont, New SolidBrush(Color.Black), 30, 1070)

            MyGraphics.DrawString("Customer Tracking #: " & MyXml.GetElementsByTagName("LastMileTrackingNumber")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 30, 1170)
            MyGraphics.DrawString("Deliver By Date: ", MySmallFontBold, New SolidBrush(Color.Black), 1400, 870)
            MyGraphics.DrawString("Service Level: ", MySmallFontBold, New SolidBrush(Color.Black), 1400, 970)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("DeliveryDate")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 1900, 870)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 1900, 970)

            MyGraphics.DrawLine(mypen, 0, 1250, 2400, 1250)
            MyGraphics.FillRectangle(Brushes.Black, New Rectangle(0, 1250, 2400, 160))
            MyGraphics.DrawString("Order Details", MyHeaderFontTop, New SolidBrush(Color.White), 950, 1270)
            MyGraphics.DrawString("Customer Order #: " & MyXml.GetElementsByTagName("CustomerOrderNumber")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 30, 1430)
            MyGraphics.DrawString("PO: " & MyXml.GetElementsByTagName("PONUMBER")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 30, 1530)
            MyGraphics.DrawString("SKU: " & MyXml.GetElementsByTagName("SKUNumber")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 30, 1630)
            MyGraphics.DrawString("Vendor SKU: " & MyXml.GetElementsByTagName("VendorSKUNumber")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 30, 1730)
            MyGraphics.DrawString("Ship By Date: " & MyXml.GetElementsByTagName("ShipDate")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 1400, 1530)
            MyGraphics.DrawString("SKU Desc." & MyXml.GetElementsByTagName("SKUDescription")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 1400, 1630)
            'MyGraphics.DrawString(MyXml.GetElementsByTagName("SpecialInstruction")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 1400, 1730)
            MyGraphics.DrawImage(img, 10, 1810, 800, 150)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("VendorSKUNumber")(0).InnerText, MySmallFont0, New SolidBrush(Color.Black), 30, 1975)
            MyGraphics.DrawString("QTY: " & MyXml.GetElementsByTagName("Quantity")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 30, 2030)

            'Paymentinformation MyGraphics.DrawString("Shipping Notes :", MySmallFont, New SolidBrush(Color.Black), 20, 550)
            'Try
            '    MyGraphics.DrawString("PO #: " & MyXml.GetElementsByTagName("PONUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 600)
            'Catch ex As Exception
            '    MyGraphics.DrawString("PO #: ", MySmallFont, New SolidBrush(Color.Black), 20, 600)
            'End Try
            ' MyGraphics.DrawString("Vendor SKU: ", MySmallFont, New SolidBrush(Color.Black), 1400, 1730)

            MyGraphics.DrawLine(mypen, 0, 2100, 2400, 2100)

            MyGraphics.DrawString(MyXml.GetElementsByTagName("SpecialInstruction")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 850, 2120)

            MyGraphics.DrawLine(mypen, 0, 2340, 2400, 2340)
            MyGraphics.DrawImage(img1, 400, 2360, 1300, 150)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("LastMileTrackingNumber")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 800, 2530)

            MyGraphics.DrawString("_of_boxes", MySmallFont, New SolidBrush(Color.Black), 30, 2550)

            MyGraphics.DrawLine(mypen, 0, 2650, 2400, 2650)
            MyGraphics.DrawImage(img2, 400, 2670, 1300, 150)
            MyGraphics.DrawString("SID/LTL Pro # : " & MyXml.GetElementsByTagName("LTLProNumber")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 800, 2840)


            'MyGraphics.DrawString("Pro Number:", MyHeaderFont, New SolidBrush(Color.Black), 50, 700)
            'MyGraphics.DrawString(sTrackNo, MyHeaderFont, New SolidBrush(Color.Black), 240, 700)

            'MyGraphics.DrawLine(mypen, 0, 740, 800, 740)
            'If sTrackNo.Length < 10 Then
            '    MyGraphics.DrawImage(img, 140, 770, 550, 200)
            'Else
            '    MyGraphics.DrawImage(img, 100, 750, 650, 220)
            'End If
            MyGraphics.Flush()
            Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(2100, 2700, Nothing, System.IntPtr.Zero)
            thimg.Save(strExportFile, ImageFormat.Jpeg)
            thimg.Dispose()

            Try

                Dim bm As Image = Image.FromFile(strExportFile)
                Dim ms_Final As New MemoryStream
                bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
                Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
                Dim finalImageBytes() As Byte = ms_Final.ToArray
                Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                If finalImage_base64 <> "" Then

                    Try
                        Try
                            Using PrintDocument1 As New PrintDocument
                                AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                                PrintDocument1.DefaultPageSettings.Margins.Top = 0
                                PrintDocument1.DefaultPageSettings.Margins.Left = 0
                                PrintDocument1.DefaultPageSettings.Margins.Right = 0
                                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument1.PrinterSettings.PrinterName = globalprinter
                                Try
                                    If globalprinter = "" Then
                                        PrintDocument1.PrinterSettings.PrinterName = MyXml.GetElementsByTagName("PrinterID")(0).InnerText
                                    End If
                                Catch ex As Exception
                                End Try
                                Try
                                    'If printer_laser <> "" Then
                                    '    PrintDocument1.PrinterSettings.PrinterName = printer_laser
                                    'End If
                                Catch ex As Exception
                                End Try
                                PrintDocument1.Print()
                                'label_image_byte_code = ""
                            End Using
                        Catch ex As Exception
                        End Try
                    Catch ex As Exception

                    End Try
                End If
                label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
                bm.Dispose()
                ms_Final.Dispose()
            Catch ex As Exception

            End Try
            Try
                Try
                    bmpImage.Dispose()
                Catch ex As Exception
                End Try
                label_image_byte_code = label_image_byte_code & "</Response>"
                'Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                '    sw.Write(label_image_byte_code)
                'End Using
                'Return label_image_byte_code
            Catch ex As Exception
            End Try
            'Next
        Catch ex As Exception

        End Try

        Return ""

    End Function
    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim img As MemoryStream = New MemoryStream(Convert.FromBase64String(label_image_byte_code))
        Dim im As Image = Image.FromStream(img)
        'Dim im As Image = Image.FromFile(printstr)

        Dim strCarrier As String = ""
        Select Case strCarrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)

                e.Graphics.DrawImage(im, 0, 8, 390, 590)

            Case "FEDEX"

                e.Graphics.DrawImage(im, 0, 0, 390, labellength)

            Case "DHL"
                im.RotateFlip(RotateFlipType.Rotate270FlipNone)

                e.Graphics.DrawImage(im, -60, -10, 900, 700)


            Case "MYLABEL"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case "USPS"
                e.Graphics.DrawImage(im, 0, 0, 384, 576)

            Case "SAMEDAY"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 384, 576)
            Case "ONTRAC"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 400, 600)
            Case "ATS"
                e.Graphics.DrawImage(im, 0, 0, 384, 576)
            Case "IVAG"
                e.Graphics.DrawImage(im, 0, 0, 410, 590)
            Case "DHLEURO"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case Else
                e.Graphics.DrawImage(im, 0, 0, 390, 600)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try

    End Sub

    Public Function SyngeneLabel(ByVal sxml As String, ByVal tar As [String]) As String
        Try
            Dim sTrackNo As String = ""
            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)
            Dim Palletno As Integer = 0
            Dim TotalPallets As Integer = 1
            Dim ChildLabelCount As Integer = 1
            Dim MaterialCountPerPage As Integer = 15
            Dim MaterialCount As Integer = 0
            Dim MaterialvaluePostion As Integer = 0
            Dim LabelUrl As String = ""
            Try
                sTrackNo = MyXml.GetElementsByTagName("TrackingNumber")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                TotalPallets = Integer.Parse(MyXml.GetElementsByTagName("TotalPackageCount")(0).InnerText)
            Catch ex As Exception
                TotalPallets = 1
            End Try
            label_image_byte_code = "<Response>"
            For i As Integer = 0 To TotalPallets - 1
                Try
                    Dim PkgDetails As New XmlDocument
                    Dim MatCount As New List(Of String)
                    Try
                        MaterialvaluePostion = 0
                        PkgDetails.LoadXml(MyXml.GetElementsByTagName("PackageDetails")(i).OuterXml)

                        'MaterialCount = PkgDetails.GetElementsByTagName("MaterialNumber").Count
                        Try
                            For ichildtemp As Integer = 0 To PkgDetails.GetElementsByTagName("MaterialNumber").Count - 1
                                Dim MaterialDesc As String = PkgDetails.GetElementsByTagName("MaterialNumber")(ichildtemp).InnerText
                                If MaterialDesc.Trim().Length > 45 Then
                                    For itemp As Integer = 0 To 60
                                        Try
                                            If MaterialDesc.Length > 45 Then
                                                MatCount.Add(MaterialDesc.Substring(0, 45))
                                                MaterialDesc = MaterialDesc.Remove(0, 45)
                                            Else
                                                MatCount.Add(MaterialDesc)
                                                Exit For
                                            End If
                                        Catch ex As Exception
                                            Dim r As String = ""
                                        End Try
                                    Next
                                Else
                                    MatCount.Add(MaterialDesc)
                                End If
                            Next
                        Catch ex As Exception
                        End Try
                        MaterialCount = MatCount.Count
                        ChildLabelCount = Math.Ceiling(MaterialCount / MaterialCountPerPage)
                    Catch ex As Exception
                    End Try
                    For childcount As Integer = 0 To ChildLabelCount - 1
                        Try

                            Dim strExportFile As String = (labelpath & sTrackNo & "_" + i.ToString() & "_" + childcount.ToString() & ".PNG")
                            Try
                                If File.Exists(labelpath & sTrackNo & "_" + i.ToString() & "_" + childcount.ToString() & ".PNG") Then
                                    File.Delete(labelpath & sTrackNo & "_" + i.ToString() & "_" + childcount.ToString() & ".PNG")
                                End If
                            Catch ex As Exception

                            End Try
                            Dim MySmallFont As New Font("Tahoma", 60, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
                            Dim MyMediumFont As New Font("Tahoma", 72, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
                            Dim MyHeaderFont As New Font("Tahoma", 80, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

                            Dim bmpImage As New Bitmap(1, 1)

                            Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 18)
                            Dim MyGraphics As Graphics
                            MyGraphics = Graphics.FromImage(bmpImage)
                            bmpImage = New Bitmap(bmpImage, New Size(2400, 3000))
                            Try
                                MyGraphics = Graphics.FromImage(bmpImage)
                            Catch ex As Exception

                            End Try
                            MyGraphics.Clear(Color.White)
                            MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 2397, 2997))
                            Try
                                MyGraphics.DrawString(MyXml.GetElementsByTagName("OrderID")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 60, 50)
                            Catch ex As Exception
                            End Try
                            Try
                                MyGraphics.DrawString(MyXml.GetElementsByTagName("ORGANICCOMPOUND")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 60, 175)
                            Catch ex As Exception
                            End Try
                            Try
                                MyGraphics.DrawString(MyXml.GetElementsByTagName("SeriesDescription")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 60, 300)
                            Catch ex As Exception
                            End Try
                            Try
                                MyGraphics.DrawString(MyXml.GetElementsByTagName("NetWeight")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 60, 425)
                            Catch ex As Exception
                            End Try
                            Try
                                MyGraphics.DrawString(MyXml.GetElementsByTagName("GrossWeight")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 60, 550)
                            Catch ex As Exception
                            End Try
                            Try
                                MyGraphics.DrawString("PACK NO " & (i + 1).ToString() & "/" & TotalPallets.ToString(), MyHeaderFont, New SolidBrush(Color.Black), 60, 675)
                            Catch ex As Exception
                            End Try

                            Try
                                MyGraphics.DrawString(MyXml.GetElementsByTagName("TaxInvNo")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 60, 800)
                            Catch ex As Exception
                            End Try
                            Try
                                MyGraphics.DrawString(MyXml.GetElementsByTagName("InvNo")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 60, 925)
                            Catch ex As Exception
                            End Try
                            MyGraphics.DrawString(MyXml.GetElementsByTagName("SBNO")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 60, 1050)
                            Try
                                Dim Indexval As Integer = 1171
                                For icount As Integer = 0 To MaterialCountPerPage - 1
                                    If MaterialvaluePostion >= MaterialCount Then
                                        Exit For
                                    Else
                                        MyGraphics.DrawString(MatCount(MaterialvaluePostion).ToString(), MyHeaderFont, New SolidBrush(Color.Black), 60, Indexval)
                                        Indexval = Indexval + 121
                                        MaterialvaluePostion = MaterialvaluePostion + 1
                                    End If
                                Next
                            Catch ex As Exception
                            End Try


                            MyGraphics.Flush()
                            Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(2100, 3300, Nothing, System.IntPtr.Zero)
                            thimg.Save(strExportFile, ImageFormat.Jpeg)
                            thimg.Dispose()

                            Try

                                Dim bm As Image = Image.FromFile(strExportFile)
                                Dim ms_Final As New MemoryStream
                                bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Png)
                                Dim finalImageBytes() As Byte = ms_Final.ToArray
                                Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                                label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
                                bm.Dispose()
                                ms_Final.Dispose()
                                Try
                                    bmpImage.Dispose()
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception

                            End Try
                            Try
                                If MaterialvaluePostion >= MaterialCount Then
                                    Exit For
                                End If
                            Catch ex As Exception

                            End Try
                        Catch ex As Exception

                        End Try
                    Next
                Catch ex As Exception
                End Try
            Next
            label_image_byte_code = label_image_byte_code & "</Response>"
            Return label_image_byte_code
        Catch ex As Exception

        End Try

        Return ""

    End Function
    Public Function removeSplcharactersXML(ByVal strvalue As String) As String
        Dim sshiptophone As String = ""
        sshiptophone = strvalue
        sshiptophone = sshiptophone.Replace("&", "&amp;")
        'sshiptophone = sshiptophone.Replace("<", "&lt;")
        'sshiptophone = sshiptophone.Replace(">", "&gt;")
        sshiptophone = sshiptophone.Replace("""", "&quot;")
        sshiptophone = sshiptophone.Replace("'", "&apos;")
        Return sshiptophone
    End Function

End Class