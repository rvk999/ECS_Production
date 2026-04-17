Imports System.Xml
Imports System.Drawing
Imports System.IO
Imports GenCode128
Imports System.Drawing.Imaging

Public Class DX1man_Process

    Dim myxml As New XmlDocument

    Public Function processhipment(ByVal sxml As String, ByVal tar As String)

        Dim manifestxml As String = ""
        Dim sBOLno As [String] = ""
        Dim Tracking As [String] = ""
        myxml.LoadXml(sxml)
        Dim packCount As Integer = 0
        Try
            packCount = Convert.ToInt32(myxml.GetElementsByTagName("PackageCount")(0).InnerText)
        Catch ex As Exception

        End Try
        For i As Integer = 0 To packCount - 1
            PrintPalletLabel("", i, packCount)
        Next
        Try
            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
        Catch ex As Exception
        End Try
        Dim result As String = ""
        result = "<Status>"
        result = result & "<Message>Success</Message>"
        result = result & "</Status>"

        Try
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(result)
            End Using
        Catch ex As Exception

        End Try

        Return ""
    End Function
    Private Sub PrintPalletLabel(ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal Palletcont As Integer)
        Dim serviceCode As String = ""
        Try

            Dim spath As [String]
            Dim packnum As Integer = 0
            Try
                packnum = Convert.ToInt32(myxml.GetElementsByTagName("PackageNumber")(Palletno).InnerText)
            Catch ex As Exception

            End Try
            'spath = "{0}\\LTL\\";
            sTrackNo = myxml.GetElementsByTagName("ConsignmentNumber")(0).InnerText + packnum.ToString("#0000")
            'spath = String.Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"));
            spath = "C:\myxCarrier\ShippingLabels\" + "DX1man\"

            Dim strExportFile As String = labelpath & sTrackNo & "_" + Palletno.ToString() & ".JPG"
            'String destFile = (spath + (sTrackNo + ".jpg"));
            Dim img As Bitmap
            img = createBarcode(sTrackNo)
            ' Dim imagelogo1 As System.Drawing.Image
            Try
                'img = System.Drawing.Image.FromFile(labelpath & sTrackNo & "Bar.jpg")
                img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)
            Catch ex As Exception
            End Try
            Dim bmpImage As New Bitmap(1, 1)
            Dim DeliveryDepot As New Font("Tahoma", 450, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim HubID1 As New Font("Tahoma", 350, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim MyHeaderFont As New Font("Tahoma", 80, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            Dim MyHeaderFontB As New Font("Tahoma", 80, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim MyHeaderFontEx As New Font("Tahoma", 80, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim MyHeaderFontTop As New Font("Tahoma", 100, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim MyHeaderFontAm As New Font("Tahoma", 250, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim refNoFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 6)
            Dim MyGraphics As Graphics
            MyGraphics = Graphics.FromImage(bmpImage)
            ' // Create the bmpImage again with the correct size for the text and font.
            bmpImage = New Bitmap(bmpImage, New Size(3000, 2400))
            ' // Add the colors to the new bitmap. 
            Try
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)
            Catch ex As Exception

            End Try
            MyGraphics.DrawImage(img, 1000, 50, 2000, 150)
            MyGraphics.DrawString(sTrackNo, refNoFont, Brushes.Black, 1500, 210)
            'MyGraphics.Clear(Color.White)
            'MyGraphics.DrawImage(img, 230, 480, 360, 120)
            MyGraphics.DrawLine(mypen, 20, 10, 20, 2300)
            MyGraphics.DrawLine(mypen, 3000, 10, 3000, 2300)
            MyGraphics.DrawLine(mypen, 10, 500, 3000, 500)
            MyGraphics.DrawLine(mypen, 10, 2100, 3000, 2100)



            MyGraphics.DrawRectangle(mypen, 1350, 500, 500, 1600)
            Dim myBrush As New System.Drawing.SolidBrush(System.Drawing.Color.Black)
            MyGraphics.FillRectangle(myBrush, New Rectangle(1350, 800, 500, 800))
            MyGraphics.DrawLine(mypen, 1600, 500, 1600, 800)

            Try
                Dim PremiumCode As String = myxml.GetElementsByTagName("PremiumCode")(0).InnerText

                If myxml.GetElementsByTagName("ServiceCode")(0).InnerText = "ON" Then
                    If PremiumCode = "930" Then
                        serviceCode = "9:30"
                    ElseIf PremiumCode = "AM" Then
                        serviceCode = "AM"
                    ElseIf PremiumCode = "S93" Then
                        serviceCode = "SAT 9:30"
                    ElseIf PremiumCode = "SAT" Then
                        serviceCode = "SAT"
                    Else
                        serviceCode = "OVERNIGHT"
                    End If

                    MyGraphics.DrawString("OVERNIGHT", MyHeaderFontTop, Brushes.Black, 50, 50)
                ElseIf myxml.GetElementsByTagName("ServiceCode")(0).InnerText = "3D" Then
                    serviceCode = "THREE DAY"
                    MyGraphics.DrawString("THREE DAY", MyHeaderFontTop, Brushes.Black, 50, 50)
                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("ConsignmentNumber")(0).InnerText <> "" Then
                    MyGraphics.DrawString("CON NUM: " & myxml.GetElementsByTagName("ConsignmentNumber")(0).InnerText, MyHeaderFont, Brushes.Black, 50, 210)
                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("Date")(0).InnerText <> "" Then
                    MyGraphics.DrawString("DATE: " & myxml.GetElementsByTagName("Date")(0).InnerText, MyHeaderFont, Brushes.Black, 50, 350)
                End If
            Catch ex As Exception
            End Try
            Try

            Catch ex As Exception

            End Try
            Dim fy As Integer = 530
            Dim fx As Integer = 60
            Dim fxgap As Integer = 110

            MyHeaderFont = New Font("Tahoma", 70, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)


            Try
                If myxml.GetElementsByTagName("BranchName")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("BranchName")(0).InnerText, MyHeaderFont, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("Address1")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("Address1")(0).InnerText, MyHeaderFont, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("Address2")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("Address2")(0).InnerText, MyHeaderFont, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("Address3")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("Address3")(0).InnerText, MyHeaderFont, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("City")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("City")(0).InnerText, MyHeaderFont, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("Country")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("Country")(0).InnerText, MyHeaderFont, Brushes.Black, fx, fy)

                End If
            Catch ex As Exception
            End Try
            fy = fy + fxgap + 400
            Try

                If myxml.GetElementsByTagName("PackageNumber")(0).InnerText <> "" Then
                    MyGraphics.DrawString("ITEM: " & myxml.GetElementsByTagName("PackageNumber")(packnum - 1).InnerText & " OF " & Palletcont.ToString(), MyHeaderFontB, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("Weight")(0).InnerText <> "" Then
                    MyGraphics.DrawString("WEIGHT:" & myxml.GetElementsByTagName("Weight")(packnum - 1).InnerText, MyHeaderFontB, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("ItemRef")(0).InnerText <> "" Then
                    MyGraphics.DrawString("REF:" & myxml.GetElementsByTagName("ItemRef")(packnum - 1).InnerText, MyHeaderFontB, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("PackageType")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("PackageType")(0).InnerText, MyHeaderFontB, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                End If
            Catch ex As Exception
            End Try



            img.RotateFlip(RotateFlipType.Rotate270FlipNone)
            MyGraphics.DrawImage(img, 1860, 800, 200, 1000)

            'MyGraphics.DrawString("EX : " & myxml.GetElementsByTagName("OrigDepot")(0).InnerText, New Font("Arial", 25, FontStyle.Bold, System.Drawing.GraphicsUnit.Point), New SolidBrush(Color.Black), 640, -600)
            Try
                If myxml.GetElementsByTagName("OrigDepot")(0).InnerText <> "" Then
                    MyGraphics.DrawString("EX : " & myxml.GetElementsByTagName("OrigDepot")(0).InnerText, MyHeaderFontEx, Brushes.Black, 2200, 520)

                End If
            Catch ex As Exception
            End Try
            ' MyGraphics.DrawString(myxml.GetElementsByTagName("HubID")(0).InnerText, New Font("Arial", 80, FontStyle.Bold, System.Drawing.GraphicsUnit.Point), New SolidBrush(Color.Black), 400, -330)
            Try
                If myxml.GetElementsByTagName("HubID")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("HubID")(0).InnerText, HubID1, Brushes.Black, 1350, 1600)

                End If
            Catch ex As Exception
            End Try
            'MyGraphics.DrawString(myxml.GetElementsByTagName("DeliveryDepot")(0).InnerText, New Font("Arial", 150, FontStyle.Bold, System.Drawing.GraphicsUnit.Point), New SolidBrush(Color.Black), 590, -470)
            Try
                If myxml.GetElementsByTagName("DeliveryDepot")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("DeliveryDepot")(0).InnerText, DeliveryDepot, Brushes.Black, 2150, 900)

                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("Postcode")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("Postcode")(0).InnerText, MyHeaderFontEx, Brushes.Black, 2250, 1650)

                End If
            Catch ex As Exception
            End Try
            'MyGraphics.DrawString("REFERECE NO: " & myxml.GetElementsByTagName("OrderRef")(0).InnerText, New Font("Arial", 15, FontStyle.Bold, System.Drawing.GraphicsUnit.Point), New SolidBrush(Color.Black), 370, -160)
            Try
                If myxml.GetElementsByTagName("OrderRef")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("OrderRef")(0).InnerText, refNoFont, Brushes.Black, 1350, 2150)

                End If
            Catch ex As Exception
            End Try
            'MyGraphics.DrawString("CUSTOMER NAME: " & myxml.GetElementsByTagName("ShipFromCompany")(0).InnerText, New Font("Arial", 20, FontStyle.Bold, System.Drawing.GraphicsUnit.Point), New SolidBrush(Color.Black), 20, -90)


            MyHeaderFontEx = New Font("Tahoma", 70, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

            Try
                If myxml.GetElementsByTagName("ShipFromCompany")(0).InnerText <> "" Then
                    MyGraphics.DrawString("CUSTOMER NAME : " & myxml.GetElementsByTagName("ShipFromCompany")(0).InnerText, MyHeaderFontEx, Brushes.Black, 70, 2260)

                End If
            Catch ex As Exception
            End Try
            MyGraphics.Flush()
            Try
                Dim mypen1 As Pen = New System.Drawing.Pen(Color.Black, 9)
                'Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(strExportFile)
                Dim img1 As System.Drawing.Bitmap = Nothing
                Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
                bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(bmpImage.Width + 400, bmpImage.Height))
                Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
                grapicsNewPicture.Clear(Color.White)

                Dim format As New StringFormat()
                format.Alignment = StringAlignment.Center
                Dim txt As SizeF = grapicsNewPicture.MeasureString("", MyHeaderFontAm)
                Dim sz As SizeF = grapicsNewPicture.VisibleClipBounds.Size

                grapicsNewPicture.TranslateTransform(sz.Width, 0)

                If myxml.GetElementsByTagName("ServiceCode")(0).InnerText = "ON" Then

                    grapicsNewPicture.RotateTransform(90)
                    grapicsNewPicture.DrawString(serviceCode, MyHeaderFontAm, Brushes.Black, New RectangleF(-80, 50, sz.Height, sz.Width), format)
                    grapicsNewPicture.ResetTransform()
                    grapicsNewPicture.DrawImage(bmpImage, 5, 10)

                Else

                    grapicsNewPicture.RotateTransform(90)
                    grapicsNewPicture.DrawString(serviceCode, MyHeaderFontAm, Brushes.Black, New RectangleF(-80, 3000, sz.Height, sz.Width), format)
                    grapicsNewPicture.ResetTransform()
                    grapicsNewPicture.DrawImage(bmpImage, 380, 10)
                End If


                bmpOriginal.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Png)
                bmpImage.Dispose()
                bmpOriginal.Dispose()
                grapicsNewPicture.Dispose()
            Catch ex As Exception

            End Try

            'bmpImage.Save(strExportFile, ImageFormat.Jpeg)
            Try

            Catch ex As Exception
            End Try
            Try
                carrier = "UPS"
                Dim printerId As String = myxml.GetElementsByTagName("PRINTERID")(0).InnerText
                printstr = strExportFile
                Using PrintDocument2 As New Printing.PrintDocument
                    AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                    PrintDocument2.DefaultPageSettings.Margins.Top = 1
                    PrintDocument2.DefaultPageSettings.Margins.Left = 1
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                    Try
                        PrintDocument2.DocumentName = strExportFile
                    Catch ex As Exception
                        PrintDocument2.DocumentName = printstr
                    End Try
                    Try
                        If globalprinter <> "" Then
                            PrintDocument2.PrinterSettings.PrinterName = globalprinter
                        Else
                            PrintDocument2.PrinterSettings.PrinterName = printerId
                        End If
                        PrintDocument2.Print()
                    Catch ex As Exception

                    End Try


                End Using
            Catch ex As Exception
                'addquery("PRINTERID Exception ...........")
            End Try

        Catch ex As Exception

        End Try
    End Sub
    Public Function createBarcode(ByVal TrackingNo As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.Linear.Linear

        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap
        barcode = DirectCast(temp, Image)

        b.Data = TrackingNo
        'b.BarHeight = "5"
        b.BarWidth = "2"
        b.ShowText = True
        b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128

        Try
            'Try
            '    Dim img1 As System.Drawing.Bitmap = Nothing
            '    'img1 = b.drawBarcode()
            '    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(TrackingNo, 2, True), System.Drawing.Bitmap)
            '    img1.Save(labelpath & TrackingNo & "Bar.jpg", System.Drawing.Imaging.ImageFormat.Jpeg)
            'Catch ex As Exception
            'End Try

            barcode = b.drawBarcode()
        Catch ex As Exception
        End Try

        Return barcode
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
        Try
            im.RotateFlip(RotateFlipType.Rotate90FlipNone)
            e.Graphics.DrawImage(im, 0, 12, 400, 600)
            'im.RotateFlip(RotateFlipType.Rotate90FlipNone)
            'e.Graphics.DrawImage(im, 5, 10, 390, 590)

            Using sw As New StreamWriter(labelpath & "ecslog.txt", True)
                sw.WriteLine("Printing processed successfully.")
            End Using
        Catch ex As Exception
        End Try
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
End Class

