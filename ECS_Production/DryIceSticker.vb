Imports GenCode128
Imports System.IO
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Public Class DryIceSticker
    Dim PRINTSTR As String = ""
    Public Function prepareLabel(ByVal sxml As String, ByVal tar As String)
        Try

            'Dim labelpath As String = lookupfolder & "shipping\"
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Dim bmpImage As New System.Drawing.Bitmap(1, 1)

            Dim FromFont1 As New Font("Tahoma", 19, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim txtfont As New Font("Tahoma", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(1200, 800))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)


            MyGraphics.DrawString("Shipper: ", FromFont1, New SolidBrush(Color.Black), 40, 8)
            MyGraphics.DrawString(myxml.GetElementsByTagName("ShipperCompany")(0).InnerText, FromFont1, New SolidBrush(Color.Black), 40, 40)
            MyGraphics.DrawString(myxml.GetElementsByTagName("ShipperAddress1")(0).InnerText, FromFont1, New SolidBrush(Color.Black), 40, 70)
            MyGraphics.DrawString(myxml.GetElementsByTagName("ShipperCityStateZip")(0).InnerText, FromFont1, New SolidBrush(Color.Black), 40, 100)
            MyGraphics.DrawString("Phone: " & myxml.GetElementsByTagName("ShipperPhone")(0).InnerText, FromFont1, New SolidBrush(Color.Black), 40, 130)

            Dim Y As Integer = 710

            MyGraphics.DrawString("Consignee: ", FromFont1, New SolidBrush(Color.Black), Y, 8)
            MyGraphics.DrawString(myxml.GetElementsByTagName("ReceiverCompany")(0).InnerText, FromFont1, New SolidBrush(Color.Black), Y, 40)
            MyGraphics.DrawString(myxml.GetElementsByTagName("ReceiverAddress1")(0).InnerText, FromFont1, New SolidBrush(Color.Black), Y, 70)
            MyGraphics.DrawString(myxml.GetElementsByTagName("ReceiverCityStateZip")(0).InnerText, FromFont1, New SolidBrush(Color.Black), Y, 100)
            MyGraphics.DrawString("Phone: " & myxml.GetElementsByTagName("ReceiverPhone")(0).InnerText, FromFont1, New SolidBrush(Color.Black), Y, 130)


            Dim stringFormat As New StringFormat()
            stringFormat.Alignment = StringAlignment.Center
            stringFormat.LineAlignment = StringAlignment.Center
            MyGraphics.DrawString(myxml.GetElementsByTagName("UNNumber")(0).InnerText, txtfont, New SolidBrush(Color.Black), New Rectangle(0, 250, 1200, 100), stringFormat)
            MyGraphics.DrawString(myxml.GetElementsByTagName("Description")(0).InnerText, txtfont, New SolidBrush(Color.Black), New Rectangle(0, 350, 1200, 100), stringFormat)
            MyGraphics.DrawString("DRY ICE", txtfont, New SolidBrush(Color.Black), New Rectangle(0, 450, 1200, 100), stringFormat)
            MyGraphics.DrawString("Net Weight for shipment " & myxml.GetElementsByTagName("NetWeightForShipment")(0).InnerText, txtfont, New SolidBrush(Color.Black), New Rectangle(0, 550, 1200, 100), stringFormat)



            Dim strExportFile As String = ""
            If myxml.GetElementsByTagName("FileName").Count > 0 Then
                strExportFile = labelpath & myxml.GetElementsByTagName("FileName")(0).InnerText & ".gif"
            Else
                strExportFile = labelpath & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Second & ".gif"
            End If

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
                    PrintDocument2.PrinterSettings.Copies = myxml.GetElementsByTagName("NumberOfCopies")(0).InnerText
                Catch ex As Exception
                End Try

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
        im.RotateFlip(RotateFlipType.Rotate90FlipNone)
        e.Graphics.DrawImage(im, 0, 0, 390, 600)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
End Class
