Imports GenCode128
Imports System.IO
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Public Class JPW_CUSTOMLABELS
    Dim PRINTSTR As String = ""
    'Public labelpath As String = lookupfolder & "shipping\"


    Public Function prepareLabel(ByVal sxml As String, ByVal tar As String)


        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Dim MyLargeFont As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim bmpImage As New System.Drawing.Bitmap(1, 1)


            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)


            Dim mypen As New Pen(Color.Black, 3)

            Dim sf As New StringFormat(StringFormatFlags.NoClip)
            sf.Alignment = StringAlignment.Center





            MyGraphics.DrawString(myxml.GetElementsByTagName("HeaderText")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), New Rectangle(0, 20, 800, 20), sf)


            Try
                Dim barcodeValue As String = myxml.GetElementsByTagName("BarcodeValue")(0).InnerText


                Dim barcode As New BarcodeLib.Barcode.Linear.Linear
                barcode.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
                barcode.Data = barcodeValue
                barcode.Format = System.Drawing.Imaging.ImageFormat.Gif
                barcode.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Inch
                barcode.ShowText = False
                barcode.BarHeight = 0.7
                barcode.BarWidth = 0.031
                Dim b As System.Drawing.Bitmap = barcode.drawBarcode()
                sf.Alignment = StringAlignment.Center

                MyGraphics.DrawImage(b, 100, 50, 600, 80)
            Catch ex As Exception
            End Try

            sf.Alignment = StringAlignment.Near
            MyGraphics.DrawString("PO#: " & myxml.GetElementsByTagName("PO")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), New Rectangle(20, 150, 800, 40), sf)



            sf.Alignment = StringAlignment.Far
            MyGraphics.DrawString("SKU#: " & myxml.GetElementsByTagName("SKU")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), New Rectangle(0, 150, 790, 40), sf)



            Try
                sf.Alignment = StringAlignment.Center
                MyGraphics.DrawString("QTY: " & myxml.GetElementsByTagName("QTY")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), New Rectangle(0, 150, 800, 40), sf)
            Catch ex As Exception
            End Try


            Dim strExportFile As String = labelpath & myxml.GetElementsByTagName("FILENAME")(0).InnerText & ".gif"
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

            Dim sPrinterId As String = ""
            Try
                sPrinterId = myxml.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception
                Try
                    sPrinterId = myxml.GetElementsByTagName("PRINTERID")(0).InnerText
                Catch ex1 As Exception

                End Try
            End Try

            PRINTSTR = strExportFile
            Using PrintDocument2 As New Printing.PrintDocument
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                PrintDocument2.PrinterSettings.PrinterName = sPrinterId
                Try
                    PrintDocument2.PrinterSettings.Copies = myxml.GetElementsByTagName("copies")(0).InnerText
                Catch ex As Exception
                End Try
                Try
                    If tagprinter <> "" Then
                        PrintDocument2.PrinterSettings.PrinterName = tagprinter
                    Else
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterId
                    End If

                Catch ex As Exception

                End Try


                Try
                    PrintDocument2.Print()
                Catch ex As Exception
                End Try

            End Using

            ' Next

            Using SW As New StreamWriter(lookupfolder & "SHIPPING\ECS\RESPONSE\" & tar)
                SW.WriteLine("<response>" & vbCrLf & "<Status> Processed Sucussfully.</Status>" & vbCrLf & "</response>")
            End Using



        Catch ex As Exception

            Using SW As New StreamWriter(lookupfolder & "SHIPPING\ECS\RESPONSE\" & tar)
                SW.WriteLine("<response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</response>")
            End Using

        End Try




        Return ""
    End Function

    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        e.Graphics.DrawImage(im, 0, 0, 390, 100)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub

End Class
