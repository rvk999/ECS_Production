
Imports System.IO
Imports System.Drawing
Imports System.Drawing.Imaging
Imports GenCode128
Imports System.Xml
Public Class jpw_process
    Dim PRINTSTR As String = ""
    Public labellength As Integer = 800
    Public Function prepareLabel(ByVal sxml As String, ByVal tar As String)


        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Try
                labellength = myxml.GetElementsByTagName("LabelLength")(0).InnerText
            Catch ex As Exception

            End Try
            For i As Integer = 0 To myxml.GetElementsByTagName("PACKAGE").Count - 1

                Dim hutypefont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim scacfont As New Font("Tahoma", 70, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont2 As New Font("Tahoma", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim smallbold As New Font("Tahoma", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim mbold As New Font("Tahoma", 21, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


                Dim shipunitfont As New Font("Tahoma", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim shipunitfont6 As New Font("Tahoma", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim lbold As New Font("Tahoma", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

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
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1600))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)


                Dim mypen As New Pen(Color.Black, 3)


                MyGraphics.DrawRectangle(mypen, 10, 10, 780, 1180)

                Dim sfor As New StringFormat
                sfor.Alignment = StringAlignment.Center
                sfor.LineAlignment = StringAlignment.Center


                MyGraphics.DrawLine(mypen, 10, 240, 790, 240)

                Dim fx As Integer = 20
                Dim fy As Integer = 20
                Dim fgap As Integer = 30
                MyGraphics.DrawString("SHIP FROM:", FromFont, Brushes.Black, fx, fy)
                fy = fy + fgap
                Try
                    If myxml.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try




                Try
                    If myxml.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try


                Try
                    If myxml.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try


                Try
                    If myxml.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try


                Try
                    If myxml.GetElementsByTagName("SHIPFROMCITY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & ", " & myxml.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try


                Try
                    If myxml.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try
                Try
                    If myxml.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try



                MyGraphics.DrawLine(mypen, 400, 10, 400, 240)



                fx = 410
                fy = 20
                MyGraphics.DrawString("SHIP TO:", FromFont, Brushes.Black, fx, fy)
                fy = fy + fgap
                Try
                    If myxml.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try




                Try
                    If myxml.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try


                Try
                    If myxml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try


                Try
                    If myxml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try


                Try
                    If myxml.GetElementsByTagName("SHIPTOCITY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPTOCITY")(0).InnerText & ", " & myxml.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & ", " & myxml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try


                Try
                    If myxml.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception

                End Try
                Try
                    If myxml.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText <> "" Then
                        MyGraphics.DrawString(myxml.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, FromFont, Brushes.Black, fx, fy)
                        fy = fy + fgap
                    End If
                Catch ex As Exception
                End Try

                Try
                    Dim tozip As String = myxml.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText
                    Dim s() As String = tozip.Split("-")

                    Dim barcode As New BarcodeLib.Barcode.Linear.Linear
                    barcode.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
                    barcode.Data = s(0)
                    barcode.Format = ImageFormat.Gif
                    barcode.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Inch
                    barcode.BarHeight = 1
                    barcode.BarWidth = 0.031
                    barcode.TextFont = titleFont
                    Dim b As System.Drawing.Bitmap = barcode.drawBarcode()
                    MyGraphics.DrawImage(b, 50, 250)
                Catch ex As Exception
                End Try



                Try
                    Dim pro As String = myxml.GetElementsByTagName("PRONUMBER")(0).InnerText

                    MyGraphics.DrawString("PRO Number", FromFont, Brushes.Black, 90, 420)
                    Dim barcode As New BarcodeLib.Barcode.Linear.Linear
                    barcode.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
                    barcode.Data = pro
                    barcode.Format = ImageFormat.Gif
                    barcode.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Inch
                    barcode.BarHeight = 1
                    barcode.BarWidth = 0.031
                    barcode.TextFont = titleFont
                    Dim b As System.Drawing.Bitmap = barcode.drawBarcode()
                    MyGraphics.DrawImage(b, 50, 450)
                Catch ex As Exception
                End Try


                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("SCAC")(0).InnerText, scacfont, Brushes.Black, 430, 310)


                Catch ex As Exception

                End Try

                Try

                    MyGraphics.DrawString(myxml.GetElementsByTagName("HUTYPE")(i).InnerText, hutypefont, Brushes.Black, 430, 420)
                Catch ex As Exception

                End Try

                MyGraphics.DrawLine(mypen, 10, 600, 790, 600)

                '
                fx = 100
                fy = 610
                MyGraphics.DrawString("PO#: ", smallbold, Brushes.Black, 20, 610)
                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("PONUMBER")(0).InnerText, titleFont, Brushes.Black, fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try
                Try
                    Dim pro As String = myxml.GetElementsByTagName("PONUMBERBARCODEVALUE")(0).InnerText
                    If pro.Trim() <> "" Then
                        Dim barcode As New BarcodeLib.Barcode.Linear.Linear
                        barcode.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
                        barcode.Data = pro
                        barcode.Format = ImageFormat.Gif
                        barcode.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Inch
                        barcode.BarHeight = 1
                        barcode.BarWidth = 0.031
                        barcode.TextFont = titleFont
                        barcode.ShowText = False
                        Dim b As System.Drawing.Bitmap = barcode.drawBarcode()
                        MyGraphics.DrawImage(b, 20, 640, 350, 130)
                    End If
                Catch ex As Exception
                End Try

                Try
                    MyGraphics.DrawString("SHIP DATE: " & myxml.GetElementsByTagName("DATE")(0).InnerText, titleFont, Brushes.Black, 510, fy)
                    ' fy = fy + fgap
                Catch ex As Exception
                End Try

                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("PONUMBER")(1).InnerText, titleFont, Brushes.Black, fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try

                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("PONUMBER")(2).InnerText, titleFont, Brushes.Black, fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try





                MyGraphics.DrawString("PRODUCT#: ", smallbold, Brushes.Black, 20, 770)
                MyGraphics.DrawString(myxml.GetElementsByTagName("PRODUCTDESC")(i).InnerText, titleFont, Brushes.Black, 180, 770)



                MyGraphics.DrawString("QTY: ", smallbold, Brushes.Black, 20, 810)
                MyGraphics.DrawString(myxml.GetElementsByTagName("QTY")(i).InnerText, titleFont, Brushes.Black, 180, 810)




                Try
                    Dim bol As String = myxml.GetElementsByTagName("BOLNUMBER")(0).InnerText

                    MyGraphics.DrawString("BOL/SHIPMENT", FromFont, Brushes.Black, 560, 680)
                    Dim barcode As New BarcodeLib.Barcode.Linear.Linear
                    barcode.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
                    barcode.Data = bol
                    barcode.Format = ImageFormat.Gif
                    barcode.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Inch
                    barcode.BarHeight = 1
                    barcode.BarWidth = 0.031
                    barcode.TextFont = titleFont
                    Dim b As System.Drawing.Bitmap = barcode.drawBarcode()
                    MyGraphics.DrawImage(b, 560, 710)
                Catch ex As Exception
                End Try

                MyGraphics.DrawLine(mypen, 10, 850, 790, 850)


                'mbold
                MyGraphics.DrawString("SHIPPING UNIT: " & i + 1 & " OF " & myxml.GetElementsByTagName("PACKAGE").Count, shipunitfont, Brushes.Black, 110, 880)
                'lbold

                MyGraphics.DrawString(myxml.GetElementsByTagName("LAST6DIGITS")(i).InnerText, shipunitfont6, Brushes.Black, 300, 940)



                Try
                    Dim bol As String = myxml.GetElementsByTagName("HANDLINGUNIT")(i).InnerText

                    ' MyGraphics.DrawString("BOL/SHIPMENT", FromFont, Brushes.Black, 450, 680)
                    Dim barcode As New BarcodeLib.Barcode.Linear.Linear
                    barcode.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
                    barcode.Data = bol
                    barcode.Format = ImageFormat.Gif
                    barcode.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Inch
                    barcode.BarHeight = 1
                    barcode.BarWidth = 0.04
                    barcode.TextFont = titleFont
                    Dim b As System.Drawing.Bitmap = barcode.drawBarcode()
                    MyGraphics.DrawImage(b, 150, 1020)
                Catch ex As Exception
                End Try


                '' adding doc tab 
                '-------------------------------------------------------------------------------------------------------

                Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyMediumFontdoc As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim hufont As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim barcodetextfont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim stPnt As Integer = 20
                '  grapicsNewPicture.DrawLine(Pens.Black, 0, 1410, 800, 1410)

                Dim stringFormat As New StringFormat()
                stringFormat.Alignment = StringAlignment.Center
                stringFormat.LineAlignment = StringAlignment.Center

                Dim dxml As New XmlDocument
                dxml.LoadXml(myxml.GetElementsByTagName("BarcodeDoc")(i).OuterXml)
                Dim barcodevalue As String = dxml.GetElementsByTagName("BarCodeValue")(0).InnerText
                'grapicsNewPicture.DrawString("MFG#: " & dxml.GetElementsByTagName("MFG")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), 250, 1460)
                'grapicsNewPicture.DrawString("TO#:   " & dxml.GetElementsByTagName("TO")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), 250, 1500)

                MyGraphics.DrawString("MFG#: " & dxml.GetElementsByTagName("MFG")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), New Rectangle(0, 1220, 800, 100), stringFormat)
                MyGraphics.DrawString("TO#:   " & dxml.GetElementsByTagName("TO")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), New Rectangle(0, 1260, 800, 100), stringFormat)



                Try
                    If barcodevalue <> "" Then
                        Dim img1 As System.Drawing.Bitmap = Nothing
                        Dim bvalue As String = barcodevalue.Replace("(", "")
                        bvalue = bvalue.Replace(")", "")
                        bvalue = bvalue.Replace(" ", "")

                        img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                        MyGraphics.DrawImage(img1, 120, 1340, 550, 155)
                        MyGraphics.DrawString(dxml.GetElementsByTagName("BarCode")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), New Rectangle(0, 1480, 800, 100), stringFormat)
                        'labellength = labellength + 70
                    End If
                Catch ex As Exception
                End Try

                Dim sf As New StringFormat
                sf.Alignment = StringAlignment.Center
                MyGraphics.DrawString(dxml.GetElementsByTagName("HU")(0).InnerText, hufont, New SolidBrush(Color.Black), New Rectangle(0, 1540, 800, 100), sf)




                '-------------------------------------------------------------------------------------------------------

                Dim strExportFile As String = labelpath & myxml.GetElementsByTagName("HANDLINGUNIT")(i).InnerText & ".gif"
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

                    If globalprinter <> "" Then
                        PrintDocument2.PrinterSettings.PrinterName = globalprinter
                    Else
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterId
                    End If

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
                sw.WriteLine("<response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</response>")
            End Using




        End Try




        Return ""
    End Function

    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(PRINTSTR)
        e.Graphics.DrawImage(im, 5, 5, 390, labellength)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub

End Class
