Imports GenCode128
Imports System.IO
Imports System.Drawing
Imports System.Xml
Imports System.Drawing.Printing
Public Class AWBSticker


    Dim PRINTSTR As String = ""
    Public Function prepareLabel(ByVal sxml As String, ByVal tar As String)
        Try

            'Dim labelpath As String = lookupfolder & "shipping\"
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)


            Dim FromFont1 As New Font("Tahoma", 46, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel) '35 Point
            Dim FromFont As New Font("Tahoma", 39, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            Dim FromFont_B As New Font("Tahoma", 39, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)



            Dim MyLargeFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim ServiceFont As New Font("Tahoma", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim MyLargeFont2 As New Font("Tahoma", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim TOPOSTALCODE As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim SmallFromFont As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            Dim ToFont1 As New Font("Tahoma", 25, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim SHIPToFont As New Font("Tahoma", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim ToFont As New Font("Tahoma", 21, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim CargoFont As New Font("Tahoma", 140, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            Dim CargoFont1 As New Font("Tahoma", 80, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)

            '   Dim toFont1 As New Font("Tahoma", 26, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)
            Dim y As Integer = 30
            Dim gap As Integer = 70

            Dim SF As New StringFormat
            SF.Alignment = StringAlignment.Center

            MyGraphics.DrawString("AWB# " & myxml.GetElementsByTagName("AWB")(0).InnerText, FromFont1, New SolidBrush(Color.Black), New Rectangle(20, 20, 760, 100), SF)
            y = y + 50

            Try
                MyGraphics.DrawString(myxml.GetElementsByTagName("AWB")(1).InnerText, FromFont1, New SolidBrush(Color.Black), New Rectangle(20, 100, 760, 100), SF)
                y = y + 100
            Catch ex As Exception
            End Try

            MyGraphics.DrawString("Origin: " & myxml.GetElementsByTagName("Origin")(0).InnerText, FromFont, New SolidBrush(Color.Black), 40, y)
            y = y + gap
            MyGraphics.DrawString("Destination: " & myxml.GetElementsByTagName("Destination")(0).InnerText, FromFont, New SolidBrush(Color.Black), 40, y)

            y = y + gap
            MyGraphics.DrawString("No Pcs: " & myxml.GetElementsByTagName("NoPcs")(0).InnerText, FromFont, New SolidBrush(Color.Black), 40, y)

            y = y + gap
            MyGraphics.DrawString("TTL WGT: " & myxml.GetElementsByTagName("Weight")(0).InnerText, FromFont, New SolidBrush(Color.Black), 40, y)


            y = y + gap
            MyGraphics.DrawString("Product Code: " & myxml.GetElementsByTagName("ProductCode")(0).InnerText, FromFont, New SolidBrush(Color.Black), 40, y)

            y = y + gap
            MyGraphics.DrawString("FLT & Date: " & myxml.GetElementsByTagName("FLTDate")(0).InnerText, FromFont, New SolidBrush(Color.Black), 40, y)

            y = y + gap
            MyGraphics.DrawString("STN TRF: " & myxml.GetElementsByTagName("StnTrf")(0).InnerText, FromFont, New SolidBrush(Color.Black), 40, y)

            y = y + gap
            MyGraphics.DrawString("FLT & Date: " & myxml.GetElementsByTagName("FLTDate")(1).InnerText, FromFont, New SolidBrush(Color.Black), 40, y)

            y = y + gap
            MyGraphics.DrawString("STN TRF: " & myxml.GetElementsByTagName("StnTrf")(1).InnerText, FromFont, New SolidBrush(Color.Black), 40, y)




            y = y + gap
            MyGraphics.DrawString("FLT & Date: " & myxml.GetElementsByTagName("FLTDate")(2).InnerText, FromFont, New SolidBrush(Color.Black), 40, y)

            y = y + gap
            MyGraphics.DrawString("STN TRF: " & myxml.GetElementsByTagName("StnTrf")(2).InnerText, FromFont, New SolidBrush(Color.Black), 40, y)

            y = y + gap
            MyGraphics.DrawString("Total boxes: " & myxml.GetElementsByTagName("TotalBoxes")(0).InnerText, FromFont, New SolidBrush(Color.Black), 40, y)

            Try
                y = y + gap + 10
                MyGraphics.DrawString(myxml.GetElementsByTagName("Note")(0).InnerText, FromFont_B, New SolidBrush(Color.Black), 20, y)
            Catch EX As Exception
            End Try

            Dim strExportFile As String = labelpath & myxml.GetElementsByTagName("AWB")(0).InnerText & ".gif"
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

                Try
                    If sPrinterId = "" Then
                        sPrinterId = globalprinter
                    End If
                Catch ex As Exception

                End Try



                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                PrintDocument2.PrinterSettings.PrinterName = sPrinterId
                Try
                    PrintDocument2.Print()
                Catch ex As Exception
                End Try

            End Using
        Catch ex As Exception

        End Try
        Return ""
    End Function


    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(PRINTSTR)
        e.Graphics.DrawImage(im, 0, 0, 390, 600)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
End Class
