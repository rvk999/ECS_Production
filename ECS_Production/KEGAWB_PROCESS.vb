Imports System.IO
Imports System.Drawing
Imports System.Drawing.Imaging
Imports GenCode128
Imports System.Xml

Public Class KEGAWB_PROCESS

    Dim PRINTSTR As String = ""
    Public Function prepareLabel(ByVal sxml As String, ByVal tar As String)


        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)



            'Dim MyLargeFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            'Dim MyLargeFont1 As New Font("Tahoma", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            'Dim MyLargeFont2 As New Font("Tahoma", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            'Dim TOPOSTALCODE As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            'Dim FromFont As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            Dim orgfont As New Font("Tahoma", 32, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)

            Dim AWBFONT As New Font("Tahoma", 34, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)


            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)


            Dim mypen As New Pen(Color.Black, 3)




            Dim sfor As New StringFormat
            sfor.Alignment = StringAlignment.Center
            sfor.LineAlignment = StringAlignment.Center




            Dim sfor1 As New StringFormat
            sfor1.Alignment = StringAlignment.Near
            sfor1.LineAlignment = StringAlignment.Near

            MyGraphics.DrawString("AWB#: " & myxml.GetElementsByTagName("AWB")(0).InnerText, AWBFONT, Brushes.Black, New Rectangle(20, 15, 780, 200), sfor)
            Dim x As Integer = 30
            Dim dx As Integer = 290
            Dim y As Integer = 100
            Dim gap As Integer = 55
            y = y + gap
            MyGraphics.DrawString("Origin: ", orgfont, Brushes.Black, x, y)
            MyGraphics.DrawString(myxml.GetElementsByTagName("Origin")(0).InnerText, orgfont, Brushes.Black, dx, y)
            y = y + gap
            MyGraphics.DrawString("Destination: ", orgfont, Brushes.Black, x, y)
            MyGraphics.DrawString(myxml.GetElementsByTagName("Destination")(0).InnerText, orgfont, Brushes.Black, dx, y)
            y = y + gap
            MyGraphics.DrawString("No Pcs:  ", orgfont, Brushes.Black, x, y)
            MyGraphics.DrawString("No Pcs:  " & myxml.GetElementsByTagName("NoPcs")(0).InnerText, orgfont, Brushes.Black, dx, y)
            y = y + gap
            MyGraphics.DrawString("TTL WGT:  ", orgfont, Brushes.Black, x, y)
            MyGraphics.DrawString(myxml.GetElementsByTagName("TTLWGT")(0).InnerText, orgfont, Brushes.Black, dx, y)
            y = y + gap
            MyGraphics.DrawString("Product Code: ", orgfont, Brushes.Black, x, y)
            MyGraphics.DrawString(myxml.GetElementsByTagName("ProductCode")(0).InnerText, orgfont, Brushes.Black, dx, y)
            y = y + gap
            MyGraphics.DrawString("FLT & Date:  ", orgfont, Brushes.Black, x, y)
            MyGraphics.DrawString(myxml.GetElementsByTagName("FLTDate")(0).InnerText, orgfont, Brushes.Black, dx, y)
            y = y + gap
            MyGraphics.DrawString("STN TRF:  ", orgfont, Brushes.Black, x, y)
            MyGraphics.DrawString(myxml.GetElementsByTagName("STNTRF")(0).InnerText, orgfont, Brushes.Black, dx, y)
            y = y + gap

            Try
                MyGraphics.DrawString("FLT & Date:  ", orgfont, Brushes.Black, x, y)
                MyGraphics.DrawString(myxml.GetElementsByTagName("FLTDate")(1).InnerText, orgfont, Brushes.Black, dx, y)
                y = y + gap
                MyGraphics.DrawString("STN TRF:  ", orgfont, Brushes.Black, x, y)
                MyGraphics.DrawString(myxml.GetElementsByTagName("STNTRF")(1).InnerText, orgfont, Brushes.Black, dx, y)
                y = y + gap
            Catch ex As Exception
            End Try
            Try
                MyGraphics.DrawString("FLT & Date:  ", orgfont, Brushes.Black, x, y)
                MyGraphics.DrawString(myxml.GetElementsByTagName("FLTDate")(2).InnerText, orgfont, Brushes.Black, dx, y)
                y = y + gap
                MyGraphics.DrawString("STN TRF:  ", orgfont, Brushes.Black, x, y)
                MyGraphics.DrawString(myxml.GetElementsByTagName("STNTRF")(2).InnerText, orgfont, Brushes.Black, dx, y)
                y = y + gap
            Catch ex As Exception
            End Try

            y = y + gap - 20

            MyGraphics.DrawString("Total Boxes :   " & myxml.GetElementsByTagName("NoPcs")(0).InnerText, orgfont, Brushes.Black, x, y)

            'MyGraphics.DrawString("FLT & Date: " & myxml.GetElementsByTagName("FLT1")(0).InnerText, orgfont, Brushes.Black, New Rectangle(120, 370, 780, 200), sfor1)

            'MyGraphics.DrawString("FLT & Date: " & myxml.GetElementsByTagName("FLT2")(0).InnerText, orgfont, Brushes.Black, New Rectangle(120, 420, 750, 200), sfor1)

            'MyGraphics.DrawString("QTY: " & myxml.GetElementsByTagName("QTY")(0).InnerText, orgfont, Brushes.Black, New Rectangle(20, 420, 750, 200), sfor)
            y = y + gap
            y = y + gap - 20
            Try


                Dim bmpImageLogo As System.Drawing.Bitmap
                bmpImageLogo = New System.Drawing.Bitmap(1, 1)
                bmpImageLogo = System.Drawing.Bitmap.FromFile("thekeg.png")
                MyGraphics.DrawImage(bmpImageLogo, New Rectangle(60, y, 670, 300))
            Catch ex As Exception

            End Try
            Dim strExportFile As String = ""
            If myxml.GetElementsByTagName("FileName").Count > 0 Then
                strExportFile = labelpath & myxml.GetElementsByTagName("FileName")(0).InnerText & ".gif"
            Else
                strExportFile = labelpath & myxml.GetElementsByTagName("AWB")(0).InnerText & ".gif"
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
                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                Try
                    PrintDocument2.PrinterSettings.Copies = myxml.GetElementsByTagName("NumberOfCopies")(0).InnerText
                Catch ex As Exception
                End Try
                PrintDocument2.PrinterSettings.PrinterName = sPrinterId
                Try
                    If globalprinter <> "" Then
                        PrintDocument2.PrinterSettings.PrinterName = globalprinter
                    End If
                Catch ex As Exception
                End Try

                Try
                    If sPrinterId <> "" Then
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterId
                    End If
                Catch ex As Exception
                End Try

                Try
                    PrintDocument2.Print()
                Catch ex As Exception
                End Try

            End Using

            Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                sw.WriteLine("<response>" & vbCrLf & "<Status> Processed Sucussfully.</Status>" & vbCrLf & "</response>")
            End Using



        Catch ex As Exception

            Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                sw.WriteLine("<response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</response>")
            End Using


        End Try




        Return ""
    End Function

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
