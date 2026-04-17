Imports GenCode128
Imports System.Text
Imports System.IO
Imports System.Xml
Imports System.Drawing
Public Class AMOZON_LABEL
    Dim PRINTSTR As String = ""
    Public Sub PrintGenLabel(ByVal strxml As String, ByVal tar As String)
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(strxml)


        Try
            Dim MyLargeFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyLargeFont1 As New Font("Tahoma", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyLargeFont2 As New Font("Tahoma", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim TOPOSTALCODE As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim MySmallFont As New Font("Arial Narrow", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial Narrow", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)


            Dim mypen As New Pen(Color.Black, 3)


            'BLOCK ONE
            MyGraphics.DrawString("FROM: ", MyLargeFont1, New SolidBrush(Color.Black), 10, 13)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("SENDERCOMPANYNAME")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 10, 60)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("SENDERSTREETNAME")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 10, 100)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("SENDERCITYSTATE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 10, 140)

            MyGraphics.DrawLine(mypen, 10, 190, 790, 190) ' v-line
            MyGraphics.DrawLine(mypen, 360, 10, 360, 190) ' H-line


            MyGraphics.DrawString("TO:", MyLargeFont1, New SolidBrush(Color.Black), 370, 13)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("TOCOMPANYNAME")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 370, 50)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("TOSTREETNAME1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 370, 80)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("TOSTREETNAME2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 370, 110)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("TOCITYSTATE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 370, 140)


            'BLOCK TWO LEFET
            '  MyGraphics.DrawString("Ship To Postal Code", TOPOSTALCODE, New SolidBrush(Color.Black), 20, 190)

            Dim img1 As System.Drawing.Bitmap = Nothing
            img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXml.GetElementsByTagName("POSTALZIPBARCODE")(0).InnerText, 2, True), System.Drawing.Bitmap)
            MyGraphics.DrawImage(img1, 40, 240, 300, 100)

            MyGraphics.DrawString(MyXml.GetElementsByTagName("POSTALZIPCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 90, 340)

            MyGraphics.DrawLine(mypen, 10, 380, 790, 380) ' v-line
            MyGraphics.DrawLine(mypen, 400, 190, 400, 380) ' H-line

            'BLOCK TWO RIGHT
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CARRIER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 410, 220)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("PRO")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 410, 260)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("BOL")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 410, 300)


            'BLOCK THREE
            MyGraphics.DrawString(MyXml.GetElementsByTagName("PO")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 40, 400)


            img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXml.GetElementsByTagName("PONUMBER")(0).InnerText, 2, True), System.Drawing.Bitmap)
            MyGraphics.DrawImage(img1, 440, 440, 300, 130)


            MyGraphics.DrawString(MyXml.GetElementsByTagName("UPC")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 40, 450)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("QTY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 40, 500)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CARTON")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 40, 550)
            '  MyGraphics.DrawString(MyXml.GetElementsByTagName("DEPT")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 40, 430)
            'MyGraphics.DrawLine(mypen, 10, 500, 790, 500) ' v-line





            'BLOCK FOUR
            'MyGraphics.DrawString(MyXml.GetElementsByTagName("FOR")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 300, 510)
            'MyGraphics.DrawString("Store #:", MyLargeFont, New SolidBrush(Color.Black), 300, 570)
            'MyGraphics.DrawString(MyXml.GetElementsByTagName("STORE")(0).InnerText, MyLargeFont2, New SolidBrush(Color.Black), 520, 560)
            ''MyGraphics.DrawString("CHERRY CREEK MALL", MyMediumFont, New SolidBrush(Color.Black), 300, 630)
            'MyGraphics.DrawString(MyXml.GetElementsByTagName("DESC")(0).InnerText, MyLargeFont2, New SolidBrush(Color.Black), 280, 650)
            ''MyGraphics.DrawString("9", MyMediumFont, New SolidBrush(Color.Black), 420, 590)
            MyGraphics.DrawLine(mypen, 10, 760, 790, 760) ' v-line
            'MyGraphics.DrawLine(mypen, 270, 500, 270, 760) ' H-line


            'FIFTH BLOCK
            MyGraphics.DrawString("Serial Shipping Container Code (SSCC)", MyMediumFont, New SolidBrush(Color.Black), 130, 770)
            img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXml.GetElementsByTagName("BARCODEVALUE")(0).InnerText, 2, False), System.Drawing.Bitmap)
            '   img1 = createThumbBarcode(MyXml.GetElementsByTagName("BARCODEVALUE")(0).InnerText, "")

            ' img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXml.GetElementsByTagName("BARCODEVALUE")(0).InnerText, 2, True), System.Drawing.Bitmap)
            MyGraphics.CompositingQuality = Drawing2D.CompositingQuality.AssumeLinear
            MyGraphics.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
            MyGraphics.DrawImage(img1, 65, 830, img1.Width + 130, (img1.Height + 30) * 2)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("BARCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 240, 1050)




            Dim strExportFile As String = labelpath & MyXml.GetElementsByTagName("FILENAME")(0).InnerText & ".gif"
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

          
            PRINTSTR = strExportFile
            Using PrintDocument2 As New Printing.PrintDocument
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                PrintDocument2.Print()
            End Using

            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.WriteLine("<Response><Status>Label Processed Seccussfully. </Status></Response>")
                End Using
            Catch ex As Exception

            End Try

          
        Catch ex As Exception
            MsgBox(ex.Message)

        End Try



    End Sub

    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        e.Graphics.DrawImage(im, 0, 0, 390, 600)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub


    'Function createThumbBarcode_PO(ByVal TrackingNo As String, ByVal sType As String) As Bitmap


    '    Try
    '        Dim d As New OnBarcode.Barcode.Linear
    '        d.Type = OnBarcode.Barcode.BarcodeType.CODE128B
    '        d.Data = TrackingNo
    '        d.ShowText = False
    '        d.UOM = OnBarcode.Barcode.UnitOfMeasure.PIXEL
    '        Dim im As Bitmap = d.drawBarcode()
    '        Return im
    '    Catch ex As Exception

    '    End Try
    '    Dim i0b As Bitmap = Nothing
    '    Return i0b
    'End Function


    'Function createThumbBarcode(ByVal TrackingNo As String, ByVal sType As String) As Bitmap

    '    Try
    '        If Not TrackingNo.StartsWith("(00)") Then
    '            TrackingNo = TrackingNo.Insert(0, "(")
    '            TrackingNo = TrackingNo.Insert(3, ")")

    '        End If
    '    Catch ex As Exception

    '    End Try
    '    Try
    '        Dim d As New OnBarcode.Barcode.Linear
    '        d.Type = OnBarcode.Barcode.BarcodeType.EAN128
    '        d.FNC1 = OnBarcode.Barcode.FNC1.FNC1_1ST_POS
    '        d.Data = TrackingNo
    '        d.ShowText = False
    '        d.X = 4.3
    '        d.Y = 285
    '        d.UOM = OnBarcode.Barcode.UnitOfMeasure.PIXEL
    '        Dim im As Bitmap = d.drawBarcode()

    '        Return im
    '    Catch ex As Exception

    '    End Try
    '    'Dim b As New BarcodeLib.Barcode
    '    'b.RawData = TrackingNo
    '    'Dim type As BarcodeLib.TYPE = BarcodeLib.TYPE.CODE128
    '    'Return b.Encode(type, TrackingNo, 750, 250)

    '    'Dim b As New BarcodeLib.Barcode
    '    'b.RawData = TrackingNo

    '    'Dim type As BarcodeLib.TYPE = BarcodeLib.TYPE.CODE128
    '    ''Return b.Encode(type, TrackingNo, 580, 320)
    '    'Return b.Encode(type, TrackingNo, 750, 250)
    '    Dim i0b As Bitmap = Nothing
    '    Return i0b
    'End Function
   
End Class
