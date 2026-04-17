Imports System.IO
Imports System.Drawing
Imports System.Drawing.Imaging
Imports System.Xml

Imports System.Drawing.Printing
Imports BarcodeLib
Imports System.net
Imports GenCode128
Public Class Dachser_Label



    Public Function prepareLabel(ByVal sxml As String, ByVal tar As String)
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            For i As Integer = 0 To myxml.GetElementsByTagName("TRACKINGNUMBER").Count - 1



                Dim releationFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim releationFont2 As New Font("Tahoma", 55, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


                Dim MyLargeFont1 As New Font("Tahoma", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont2 As New Font("Tahoma", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim consignerFont As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim toFont As New Font("Tahoma", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)



                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                Dim MySmallFont As New Font("Arial Narrow", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(1200, 800))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)


                Dim mypen As New Pen(Color.Black, 3)


                MyGraphics.DrawRectangle(mypen, 10, 10, 1180, 780)
                MyGraphics.DrawString("Versandeinheit ", MyLargeFont1, New SolidBrush(Color.Black), 20, 20)

                MyGraphics.DrawString("DACHSER", MyLargeFont2, New SolidBrush(Color.Black), 950, 13)

                MyGraphics.DrawString(myxml.GetElementsByTagName("SSCC")(0).InnerText, MyLargeFont2, New SolidBrush(Color.Black), 20, 180)



                MyGraphics.CompositingQuality = Drawing2D.CompositingQuality.AssumeLinear
                MyGraphics.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias

                Dim img1 As System.Drawing.Bitmap = Nothing
                img1 = DirectCast(Code128Rendering.MakeBarcodeImage(myxml.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, 2, True), System.Drawing.Bitmap)
                MyGraphics.DrawImage(img1, 300, 80, 800, img1.Height * 2)
                MyGraphics.DrawString(myxml.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyLargeFont2, New SolidBrush(Color.Black), 420, 230)
                MyGraphics.DrawLine(mypen, 10, 285, 1190, 285) ' H-line
                MyGraphics.DrawLine(mypen, 600, 285, 600, 790) ' V-line


                'FROM ADDRESS
                MyGraphics.DrawString("Consignor / Absender:", consignerFont, New SolidBrush(Color.Black), 20, 300)

                Dim x As Integer = 100
                Dim y As Integer = 330
                Dim yAddfactor As Integer = 30

                Dim sf_xml As New XmlDocument
                sf_xml.LoadXml(myxml.GetElementsByTagName("SHIPFROM")(0).OuterXml)
                For sfi As Integer = 0 To sf_xml.GetElementsByTagName("ADDRESSLINE").Count - 1
                    Try
                        If myxml.GetElementsByTagName("ADDRESSLINE")(sfi).InnerText <> "" Then
                            MyGraphics.DrawString(myxml.GetElementsByTagName("ADDRESSLINE")(sfi).InnerText, consignerFont, New SolidBrush(Color.Black), x, y)
                            y = y + yAddfactor
                        End If
                    Catch ex As Exception
                    End Try
                Next
                


               

                MyGraphics.DrawLine(mypen, 10, 510, 600, 510) ' H-line



                MyGraphics.DrawString("Consignee / Empfänger:", consignerFont, New SolidBrush(Color.Black), 20, 520)

                Dim st_xml As New XmlDocument
                st_xml.LoadXml(myxml.GetElementsByTagName("SHIPTO")(0).OuterXml)

                y = 550

                For sti As Integer = 0 To st_xml.GetElementsByTagName("ADDRESSLINE").Count - 1


                    Try
                        If myxml.GetElementsByTagName("ADDRESSLINE")(sti).InnerText <> "" Then
                            MyGraphics.DrawString(st_xml.GetElementsByTagName("ADDRESSLINE")(sti).InnerText, toFont, New SolidBrush(Color.Black), x, y)
                            y = y + yAddfactor
                        End If
                    Catch ex As Exception
                    End Try
                Next

              



                ' bottom right part

                MyGraphics.DrawString("Order-no.: / Auftrag:", consignerFont, New SolidBrush(Color.Black), 610, 310)
                MyGraphics.DrawString(myxml.GetElementsByTagName("ORDERNUMBER")(0).InnerText, consignerFont, New SolidBrush(Color.Black), 610, 340)



                MyGraphics.DrawString("Date / Datum:", consignerFont, New SolidBrush(Color.Black), 1010, 310)
                MyGraphics.DrawString(myxml.GetElementsByTagName("DATE")(0).InnerText, consignerFont, New SolidBrush(Color.Black), 1010, 340)




                MyGraphics.DrawString("Targofix " & myxml.GetElementsByTagName("ESTIMATEDELIVERYDATE")(0).InnerText, toFont, New SolidBrush(Color.Black), 610, 510)

                MyGraphics.DrawString("00" & i + 1 & " / 00" & myxml.GetElementsByTagName("TRACKINGNUMBER").Count, toFont, New SolidBrush(Color.Black), 1010, 580)
                'releationFont

                MyGraphics.DrawString(myxml.GetElementsByTagName("RECEIVERCOUNTRYCHAR")(0).InnerText, releationFont, New SolidBrush(Color.Black), 610, 660)


                MyGraphics.DrawString(myxml.GetElementsByTagName("RELEATIONCODE")(0).InnerText, releationFont2, New SolidBrush(Color.Black), 710, 640)


                Dim strExportFile As String = labelpath & myxml.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & ".gif"
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

                printstr = strExportFile
                Using PrintDocument2 As New Printing.PrintDocument
                    AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                    PrintDocument2.Print()
                End Using

            Next


            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.WriteLine("<Response><Status>Label Processed Successfully.</Status></Response>")
            End Using

        Catch ex As Exception


            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.WriteLine("<Response><Status>Error: " & ex.Message & "</Status></Response>")
            End Using

        End Try
        Return ""
    End Function
    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)

        im.RotateFlip(RotateFlipType.Rotate90FlipXY)
        e.Graphics.DrawImage(im, 0, 0, 390, 590)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
End Class
