Imports GenCode128
Imports System.Text
Imports System.IO
Imports System.Xml
Imports System.Drawing
Imports System.Windows.Forms
Public Class ChicagoFaucets_Process
    Public UCCnUMBER As String = ""
    Public PRINTSTR As String = ""


    Public Sub PrintGenLabel(ByVal strxml As String, ByVal tar As String)
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(strxml)

        Try
            Dim MyLargeFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyLargeFont1 As New Font("Tahoma", 70, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim TOPOSTALCODE As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim MySmallFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont1 As New Font("Arial Narrow", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)


            Dim mypen As New Pen(Color.Black, 3)







            ''BLOCK ONE
            'MyGraphics.DrawString("FROM: ", MyMediumFont1, New SolidBrush(Color.Black), 10, 20)
            'MyGraphics.DrawString(MyXml.GetElementsByTagName("SENDERCOMPANYNAME")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 10, 60)
            'MyGraphics.DrawString(MyXml.GetElementsByTagName("SENDERSTREETNAME")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 10, 100)
            'MyGraphics.DrawString(MyXml.GetElementsByTagName("SENDERCITYSTATEZIP")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 10, 140)

            'MyGraphics.DrawLine(mypen, 10, 180, 790, 180) ' v-line
            'MyGraphics.DrawLine(mypen, 330, 10, 330, 180) ' H-line

            'MyGraphics.DrawString("TO:", MyMediumFont1, New SolidBrush(Color.Black), 340, 20)
            'MyGraphics.DrawString(MyXml.GetElementsByTagName("TOCOMPANYNAME")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 340, 50)
            'MyGraphics.DrawString(MyXml.GetElementsByTagName("TOSTREETNAME1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 340, 80)
            'MyGraphics.DrawString(MyXml.GetElementsByTagName("TOSTREETNAME2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 340, 110)
            'MyGraphics.DrawString(MyXml.GetElementsByTagName("TOCITYSTATEZIP")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 340, 140)

            Dim bmpImageLogo As System.Drawing.Bitmap
            bmpImageLogo = New System.Drawing.Bitmap(1, 1)
            bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\CHICAGO.jpg")
            MyGraphics.DrawImage(bmpImageLogo, 20, 20, 250, 150)

            MyGraphics.DrawString("PAGE      1", MyMediumFont1, New SolidBrush(Color.Black), 630, 20)

            MyGraphics.DrawString("CONTAINER PACKING LABEL", MyMediumFont1, New SolidBrush(Color.Black), 200, 200)


            MyGraphics.DrawString("DELIVERY NO. ", MyMediumFont1, New SolidBrush(Color.Black), 50, 270)
            MyGraphics.DrawString("ORDER NO", MyMediumFont1, New SolidBrush(Color.Black), 50, 320)
            MyGraphics.DrawString("P.O. NO ", MyMediumFont1, New SolidBrush(Color.Black), 50, 370)
            ' MyGraphics.DrawString("UCC NO. ", MyMediumFont1, New SolidBrush(Color.Black), 50, 420)


            MyGraphics.DrawString(".", MyMediumFont1, New SolidBrush(Color.Black), 200, 270)
            MyGraphics.DrawString(".", MyMediumFont1, New SolidBrush(Color.Black), 200, 320)
            MyGraphics.DrawString(".", MyMediumFont1, New SolidBrush(Color.Black), 200, 370)
            ' MyGraphics.DrawString(".", MyMediumFont1, New SolidBrush(Color.Black), 200, 420)

            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPNO")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 300, 270)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("ORDERNO")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 300, 320)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("PONO")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 300, 370)


            Dim img1 As System.Drawing.Bitmap = Nothing
            Dim ucc As String = MyXml.GetElementsByTagName("UCCNO")(0).InnerText.Replace(" ", "").Replace("(", "").Replace(")", "")
            UCCnUMBER = ucc
            img1 = DirectCast(Code128Rendering.MakeBarcodeImage(ucc, 2, True), System.Drawing.Bitmap)
            '  MyGraphics.DrawImage(img1, 240, 410, 490, 80)
            ' MyGraphics.DrawString(MyXml.GetElementsByTagName("UCCNO")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 280, 510)
            '

            MyGraphics.DrawLine(mypen, 0, 545, 800, 545) ' H-line
            MyGraphics.DrawString("ORDER DATE", MyMediumFont1, New SolidBrush(Color.Black), 20, 550)
            MyGraphics.DrawString("SHIP DATE", MyMediumFont1, New SolidBrush(Color.Black), 500, 550)
            ' MyGraphics.DrawString("DELIVER DATE", MyMediumFont1, New SolidBrush(Color.Black), 550, 550)
            MyGraphics.DrawLine(mypen, 0, 585, 800, 585) ' H-line
            MyGraphics.DrawString(MyXml.GetElementsByTagName("ORDERDATE")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 20, 590)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPDATE")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 500, 590)
            ' MyGraphics.DrawString(MyXml.GetElementsByTagName("DELIVERDATE")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 550, 590)
            MyGraphics.DrawLine(mypen, 0, 625, 800, 625) ' H-line

            MyGraphics.DrawLine(mypen, 400, 545, 400, 625) ' V-line
            'MyGraphics.DrawLine(mypen, 500, 545, 500, 625) ' V-line


            MyGraphics.DrawString("QTY", MyMediumFont1, New SolidBrush(Color.Black), 20, 630)
            MyGraphics.DrawString("ITEM NUMBER", MyMediumFont1, New SolidBrush(Color.Black), 350, 630)
            '  MyGraphics.DrawString("ORIGIN/UPC #", MyMediumFont1, New SolidBrush(Color.Black), 550, 630)
            MyGraphics.DrawLine(mypen, 0, 665, 800, 665) ' H-line


            MyGraphics.DrawLine(mypen, 200, 625, 200, 1200) ' V-line
            ' MyGraphics.DrawLine(mypen, 540, 625, 540, 1200) ' V-line
            Dim y As Integer = 680

            For i As Integer = 0 To MyXml.GetElementsByTagName("ITEM").Count - 1
                MyGraphics.DrawString(MyXml.GetElementsByTagName("QTY")(i).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, y)
                MyGraphics.DrawString(MyXml.GetElementsByTagName("ITEMNUMBER")(i).InnerText, MyMediumFont, New SolidBrush(Color.Black), 210, y)
                '   MyGraphics.DrawString(MyXml.GetElementsByTagName("UPCNO")(i).InnerText, MyMediumFont, New SolidBrush(Color.Black), 550, y)
                y = y + 50
                If i >= 9 Then
                    Exit For
                End If
            Next



            Dim strExportFile As String = labelpath & UCCnUMBER & ".gif"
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
                If MyXml.GetElementsByTagName("ITEM").Count >= 9 Then
                    printSecondLabel(strxml)
                End If
            Catch ex As Exception
            End Try


            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<response>Shipmnet Processed Sucussfully! </response>")
            End Using
            
        Catch ex As Exception
        End Try



    End Sub
    Public Sub printSecondLabel(ByVal strxml As String)
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(strxml)

        Try
            Dim MyLargeFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyLargeFont1 As New Font("Tahoma", 70, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim TOPOSTALCODE As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim MySmallFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont1 As New Font("Arial Narrow", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)


            Dim mypen As New Pen(Color.Black, 3)







            'Dim bmpImageLogo As System.Drawing.Bitmap
            'bmpImageLogo = New System.Drawing.Bitmap(1, 1)
            'bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\CHICAGO.jpg")
            'MyGraphics.DrawImage(bmpImageLogo, 20, 20, 250, 150)

            MyGraphics.DrawString("PAGE      2", MyMediumFont1, New SolidBrush(Color.Black), 630, 10)



            MyGraphics.DrawLine(mypen, 0, 45, 800, 45) ' H-line
            MyGraphics.DrawString("ORDER DATE", MyMediumFont1, New SolidBrush(Color.Black), 20, 50)
            MyGraphics.DrawString("SHIP DATE", MyMediumFont1, New SolidBrush(Color.Black), 500, 50)
            ' MyGraphics.DrawString("DELIVER DATE", MyMediumFont1, New SolidBrush(Color.Black), 550, 50)
            MyGraphics.DrawLine(mypen, 0, 85, 800, 85) ' H-line
            MyGraphics.DrawString(MyXml.GetElementsByTagName("ORDERDATE")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 20, 90)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPDATE")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 500, 90)
            '  MyGraphics.DrawString(MyXml.GetElementsByTagName("DELIVERDATE")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 550, 90)
            MyGraphics.DrawLine(mypen, 0, 125, 800, 125) ' H-line

            MyGraphics.DrawLine(mypen, 400, 45, 400, 125) ' V-line
            'MyGraphics.DrawLine(mypen, 500, 45, 500, 125) ' V-line


            MyGraphics.DrawString("QTY", MyMediumFont1, New SolidBrush(Color.Black), 20, 130)
            MyGraphics.DrawString("ITEM NUMBER", MyMediumFont1, New SolidBrush(Color.Black), 350, 130)
            ' MyGraphics.DrawString("ORIGIN/UPC #", MyMediumFont1, New SolidBrush(Color.Black), 550, 130)
            MyGraphics.DrawLine(mypen, 0, 165, 800, 165) ' H-line


            MyGraphics.DrawLine(mypen, 200, 125, 200, 1200) ' V-line
            ' MyGraphics.DrawLine(mypen, 540, 125, 540, 1200) ' V-line
            Dim y As Integer = 170

            For i As Integer = 10 To MyXml.GetElementsByTagName("ITEM").Count - 1
                MyGraphics.DrawString(MyXml.GetElementsByTagName("QTY")(i).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, y)
                MyGraphics.DrawString(MyXml.GetElementsByTagName("ITEMNUMBER")(i).InnerText, MyMediumFont, New SolidBrush(Color.Black), 210, y)
                '  MyGraphics.DrawString(MyXml.GetElementsByTagName("UPCNO")(i).InnerText, MyMediumFont, New SolidBrush(Color.Black), 550, y)
                y = y + 50
            Next



            Dim strExportFile As String = labelpath & UCCnUMBER & "_1.gif"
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



        Catch ex As Exception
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

End Class
