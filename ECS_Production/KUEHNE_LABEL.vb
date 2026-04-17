Imports System.IO
Imports System.Drawing
Imports System.Drawing.Imaging
Imports GenCode128
Imports System.Xml

Public Class KUEHNE_LABEL


    Dim PRINTSTR As String = ""
    Public Function prepareLabel(ByVal sxml As String, ByVal tar As String)


        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            For i As Integer = 0 To myxml.GetElementsByTagName("PACKAGE").Count - 1

                Dim MyLargeFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont1 As New Font("Tahoma", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont2 As New Font("Tahoma", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim TOPOSTALCODE As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                Dim FromFont As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim orgfont As New Font("Tahoma", 28, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim AWBFONT As New Font("Tahoma", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


                Dim titleFont_Bold_large As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim titleFont_Bold As New Font("Tahoma", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim titleFont As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim titleFont_it As New Font("Tahoma", 18, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)


                Dim mypen As New Pen(Color.Black, 3)


                MyGraphics.DrawRectangle(mypen, 10, 10, 780, 1180)

                Dim sfor As New StringFormat
                sfor.Alignment = StringAlignment.Center
                sfor.LineAlignment = StringAlignment.Center




                Dim sfor1 As New StringFormat
                sfor1.Alignment = StringAlignment.Near
                sfor1.LineAlignment = StringAlignment.Near

                MyGraphics.DrawString("Kuehne + Nagel Road", titleFont_Bold, Brushes.Black, 40, 20)
                MyGraphics.DrawString(myxml.GetElementsByTagName("DATE")(0).InnerText, titleFont, Brushes.Black, 40, 60)

                MyGraphics.DrawLine(mypen, 10, 100, 790, 100)

                MyGraphics.DrawLine(mypen, 600, 100, 600, 1180)

                MyGraphics.DrawString("Expéditeur: ", titleFont_Bold, Brushes.Black, 20, 110)

                Dim sfxml As New XmlDocument
                sfxml.LoadXml(myxml.GetElementsByTagName("SHIPFROM")(0).OuterXml)
                Try
                    MyGraphics.DrawString(sfxml.GetElementsByTagName("ADDRESSLINE")(0).InnerText, titleFont, Brushes.Black, 20, 150)
                Catch ex As Exception
                End Try
                Try
                    MyGraphics.DrawString(sfxml.GetElementsByTagName("ADDRESSLINE")(1).InnerText, titleFont, Brushes.Black, 20, 190)
                Catch ex As Exception
                End Try
                Try
                    MyGraphics.DrawString(sfxml.GetElementsByTagName("ADDRESSLINE")(2).InnerText, titleFont, Brushes.Black, 20, 230)
                Catch ex As Exception
                End Try
                Try
                    MyGraphics.DrawString(sfxml.GetElementsByTagName("ADDRESSLINE")(3).InnerText, titleFont, Brushes.Black, 20, 270)
                Catch ex As Exception
                End Try

                Try
                    MyGraphics.DrawString(sfxml.GetElementsByTagName("ADDRESSLINE")(4).InnerText, titleFont, Brushes.Black, 20, 310)
                Catch ex As Exception
                End Try
                Try
                    MyGraphics.DrawString(sfxml.GetElementsByTagName("ADDRESSLINE")(5).InnerText, titleFont, Brushes.Black, 20, 350)
                Catch ex As Exception
                End Try
                MyGraphics.DrawLine(mypen, 10, 390, 600, 390)

                Dim gap As Integer = 40
                Dim ty As Integer = 400
                Dim tx As Integer = 20
                Dim toxml As New XmlDocument
                toxml.LoadXml(myxml.GetElementsByTagName("SHIPTO")(0).OuterXml)

                MyGraphics.DrawString("Destinataire: ", titleFont_Bold, Brushes.Black, 20, ty)
                ty = ty + gap
                Try
                    If toxml.GetElementsByTagName("ADDRESSLINE")(0).InnerText <> "" Then
                        MyGraphics.DrawString(toxml.GetElementsByTagName("ADDRESSLINE")(0).InnerText, titleFont, Brushes.Black, 20, ty)
                        ty = ty + gap
                    End If
                Catch ex As Exception
                End Try

                Try
                    If toxml.GetElementsByTagName("ADDRESSLINE")(1).InnerText <> "" Then
                        MyGraphics.DrawString(toxml.GetElementsByTagName("ADDRESSLINE")(1).InnerText, titleFont, Brushes.Black, 20, ty)
                        ty = ty + gap
                    End If
                Catch ex As Exception
                End Try
                Try
                    If toxml.GetElementsByTagName("ADDRESSLINE")(2).InnerText <> "" Then
                        MyGraphics.DrawString(toxml.GetElementsByTagName("ADDRESSLINE")(2).InnerText, titleFont, Brushes.Black, 20, ty)
                        ty = ty + gap
                    End If
                Catch ex As Exception
                End Try
                Try
                    If toxml.GetElementsByTagName("ADDRESSLINE")(3).InnerText <> "" Then
                        MyGraphics.DrawString(toxml.GetElementsByTagName("ADDRESSLINE")(3).InnerText, titleFont, Brushes.Black, 20, ty)
                        ty = ty + gap
                    End If
                Catch ex As Exception
                End Try

                Try
                    If toxml.GetElementsByTagName("ADDRESSLINE")(4).InnerText <> "" Then
                        MyGraphics.DrawString(toxml.GetElementsByTagName("ADDRESSLINE")(4).InnerText, titleFont, Brushes.Black, 20, ty)
                        ty = ty + gap
                    End If
                Catch ex As Exception
                End Try
                Try
                    If toxml.GetElementsByTagName("ADDRESSLINE")(5).InnerText <> "" Then
                        MyGraphics.DrawString(toxml.GetElementsByTagName("ADDRESSLINE")(5).InnerText, titleFont, Brushes.Black, 20, ty)
                        ty = ty + gap
                    End If
                Catch ex As Exception
                End Try
                MyGraphics.DrawLine(mypen, 10, 700, 600, 700)

                ty = 730
                MyGraphics.DrawString("Référence: ", titleFont, Brushes.Black, 20, ty)
                ty = ty + gap
                MyGraphics.DrawString("Date expédition: ", titleFont, Brushes.Black, 20, ty)
                ty = ty + gap
                MyGraphics.DrawString("Poids: ", titleFont, Brushes.Black, 20, ty)


                tx = 200
                Dim pxml As New XmlDocument
                pxml.LoadXml(myxml.GetElementsByTagName("PACKAGE")(i).OuterXml)
                ty = 730
                MyGraphics.DrawString(pxml.GetElementsByTagName("REFNUMBER")(0).InnerText, titleFont, Brushes.Black, tx, ty)
                ty = ty + gap
                MyGraphics.DrawString(pxml.GetElementsByTagName("DATEEXPEDITION")(0).InnerText, titleFont, Brushes.Black, tx, ty)
                ty = ty + gap
                MyGraphics.DrawString(pxml.GetElementsByTagName("WEIGHT")(0).InnerText, titleFont, Brushes.Black, tx, ty)


                MyGraphics.DrawLine(mypen, 10, 870, 600, 870)

                MyGraphics.DrawLine(mypen, 440, 700, 440, 870)
                MyGraphics.DrawString(i + 1 & "/" & myxml.GetElementsByTagName("PACKAGE").Count, titleFont_Bold_large, Brushes.Black, 450, 760)




                Try
                    Dim barcode As New BarcodeLib.Barcode.Linear.Linear
                    barcode.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
                    barcode.Data = pxml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText
                    barcode.Format = ImageFormat.Gif
                    barcode.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Inch
                    barcode.BarHeight = 1
                    barcode.BarWidth = 0.031
                    barcode.TextFont = titleFont

                    Dim b As System.Drawing.Bitmap = barcode.drawBarcode()
                    MyGraphics.DrawImage(b, 50, 950)
                    MyGraphics.DrawString("*", titleFont, Brushes.Black, 50, 1060)
                Catch ex As Exception
                    MsgBox(ex.Message)
                End Try




                Try
                    Dim barcode As New BarcodeLib.Barcode.Linear.Linear
                    barcode.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
                    barcode.Data = pxml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText
                    barcode.Format = ImageFormat.Gif
                    barcode.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Inch
                    barcode.Rotate = 50
                    barcode.BarHeight = 1
                    barcode.BarWidth = 0.031
                    barcode.TextFont = titleFont

                    Dim b As System.Drawing.Bitmap = barcode.drawBarcode()
                    b.RotateFlip(RotateFlipType.Rotate90FlipXY)
                    MyGraphics.DrawImage(b, 630, 350)

                    MyGraphics.DrawString("*", titleFont, Brushes.Black, 740, 790)



                    'MyGraphics.DrawImage(b, 50, 810, 600, 150)
                Catch ex As Exception
                    MsgBox(ex.Message)
                End Try


                Dim strExportFile As String = labelpath & pxml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & ".gif"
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
                        PrintDocument2.Print()
                    Catch ex As Exception
                    End Try

                End Using
            Next


            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.WriteLine("<response>" & vbCrLf & "<Status> Processed Sucussfully.</Status>" & vbCrLf & "</response>")
            End Using



        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.WriteLine("<response>" & vbCrLf & "<Error> " & ex.Message & "</Error>" & vbCrLf & "</response>")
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
