Imports System
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Threading
Imports System.IO
Imports System.IO.Ports
Imports System.Net
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.Drawing.Printing
Imports GenCode128
Imports System.Net.Sockets
Imports System.Drawing.Imaging

Public Class WACKERLTL
    Public PrintDocument2 As New PrintDocument
    Dim MyXML As New System.Xml.XmlDocument
    Dim printlength As Integer = 610

    Public Sub CaseLabelprocess(ByVal strxml As String, ByVal tar As String)
        Try
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try
            Dim sPrinterID As String = "ECSSHIP"

            MyXML.LoadXml(strxml)
            Try
                sPrinterID = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
            Catch ex As Exception

            End Try
            Dim strExportFile As String = labelpath & "PWL" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".gif"
            Try
                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If
            Catch ex As Exception
            End Try

            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim PWFont As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim pwBrush As New SolidBrush(Color.Black)


            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)

            PWFont = New Font("ARIAL", 20, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("Product " & MyXML.GetElementsByTagName("PRODUCT")(0).InnerText, PWFont, Brushes.Black, 40, 30)
            PWFont = New Font("ARIAL", 20, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("Case # " & MyXML.GetElementsByTagName("CASE")(0).InnerText, PWFont, Brushes.Black, 400, 30)

            PWFont = New Font("ARIAL", 20, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("LCE # " & MyXML.GetElementsByTagName("ICE")(0).InnerText, PWFont, Brushes.Black, 400, 80)

            PWFont = New Font("ARIAL", 21, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("" & MyXML.GetElementsByTagName("COMPANY")(0).InnerText, PWFont, Brushes.Black, 40, 140)

            PWFont = New Font("ARIAL", 16, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("Factory # " & MyXML.GetElementsByTagName("FACTORY")(0).InnerText, PWFont, Brushes.Black, 500, 260)





            Dim pwpen As New Pen(pwBrush, 4)
            MyGraphics.DrawLine(pwpen, 20, 300, 780, 300)
            MyGraphics.DrawLine(pwpen, 20, 500, 780, 500)
            'MyGraphics.DrawLine(pwpen, 20, 300, 780, 500)
            MyGraphics.DrawLine(pwpen, 310, 300, 310, 500)
            MyGraphics.DrawLine(pwpen, 560, 300, 560, 500)

            PWFont = New Font("ARIAL", 20, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("Production Date", PWFont, Brushes.Black, 40, 320)
            MyGraphics.DrawString("Pounds", PWFont, Brushes.Black, 340, 320)
            MyGraphics.DrawString("VAT/LOT", PWFont, Brushes.Black, 600, 320)



            PWFont = New Font("ARIAL", 20, FontStyle.Bold, GraphicsUnit.Point)

            MyGraphics.DrawString("" & MyXML.GetElementsByTagName("DATE")(0).InnerText, PWFont, Brushes.Black, 40, 380)

            MyGraphics.DrawString("" & MyXML.GetElementsByTagName("WEIGHT")(0).InnerText, PWFont, Brushes.Black, 340, 380)


            MyGraphics.DrawString("" & MyXML.GetElementsByTagName("VAT")(0).InnerText, PWFont, Brushes.Black, 590, 380)



            Try
                If MyXML.GetElementsByTagName("BARCODE")(0).InnerText.Trim <> "" Then
                    Dim img1 As System.Drawing.Bitmap = Nothing
                    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("BARCODE")(0).InnerText, 2, True), System.Drawing.Bitmap)
                    MyGraphics.DrawImage(img1, 20, 524, 710, 160)
                    labellength = labellength + 70
                End If
            Catch ex As Exception
            End Try


            PWFont = New Font("ARIAL", 20, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString(MyXML.GetElementsByTagName("BARCODEDESCRIPTION")(0).InnerText, PWFont, Brushes.Black, 200, 710)






            MyGraphics.Flush()
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)


            Try
                Try
                    bmpImage.Dispose()
                Catch ex As Exception

                End Try

                printstr = strExportFile

                If Not sPrinterID Is Nothing Then

                    carrier = "WACKERLTL"
                    Try
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                        Try
                            If globalprinter <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                            Else
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            End If
                        Catch ex As Exception

                        End Try
                        PrintDocument2.Print()


                        'If File.Exists(printstr) Then
                        '    File.Delete(printstr)
                        'End If
                    Catch ex As Exception
                        PrintDocument2.Dispose()
                    End Try
                End If
            Catch ex As Exception
                PrintDocument2.Dispose()
            End Try
            PrintDocument2.Dispose()

        Catch ex As Exception
        End Try
    End Sub



    Public Sub PalletLabelprocess(ByVal strxml As String, ByVal tar As String)
        Try
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try
            Dim sPrinterID As String = "ECSSHIP"

            MyXML.LoadXml(strxml)
            Try
                sPrinterID = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
            Catch ex As Exception

            End Try
            Dim strExportFile As String = labelpath & "Pallet" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".gif"
            Try
                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If
            Catch ex As Exception
            End Try

            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim PWFont As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim pwBrush As New SolidBrush(Color.Black)


            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(1200, 800))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)

            PWFont = New Font("ARIAL", 25, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("" & MyXML.GetElementsByTagName("DES1")(0).InnerText, PWFont, Brushes.Black, 40, 30)
            PWFont = New Font("ARIAL", 20, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("" & MyXML.GetElementsByTagName("DES2")(0).InnerText, PWFont, Brushes.Black, 40, 70)

            PWFont = New Font("ARIAL", 18, FontStyle.Regular, GraphicsUnit.Point)
            MyGraphics.DrawString("SALES ORDER #: " & MyXML.GetElementsByTagName("SALESORDER")(0).InnerText, PWFont, Brushes.Black, 750, 30)


            Try
                If MyXML.GetElementsByTagName("PALLET")(0).InnerText.Trim <> "" Then
                    Dim img1 As System.Drawing.Bitmap = Nothing
                    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("PALLET")(0).InnerText, 2, True), System.Drawing.Bitmap)
                    MyGraphics.DrawImage(img1, 200, 120, 540, 90)
                End If

            Catch ex As Exception
            End Try

            PWFont = New Font("ARIAL", 18, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("PALLET# " & MyXML.GetElementsByTagName("PALLET")(0).InnerText, PWFont, Brushes.Black, 260, 220)

            PWFont = New Font("ARIAL", 21, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("" & MyXML.GetElementsByTagName("ORDER")(0).InnerText, PWFont, Brushes.Black, 140, 270)
            PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("ORDER#", PWFont, Brushes.Black, 150, 300)



            Try
                If MyXML.GetElementsByTagName("METERIAL")(0).InnerText.Trim <> "" Then
                    Dim img2 As System.Drawing.Bitmap = Nothing
                    img2 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("METERIAL")(0).InnerText, 2, True), System.Drawing.Bitmap)
                    MyGraphics.DrawImage(img2, 240, 260, 400, 90)
                End If

            Catch ex As Exception
            End Try

            PWFont = New Font("ARIAL", 18, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("METERIAL# " & MyXML.GetElementsByTagName("METERIAL")(0).InnerText, PWFont, Brushes.Black, 260, 360)

            PWFont = New Font("ARIAL", 21, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("" & Now.Month & "/" & Now.Day & "/" & Now.Year, PWFont, Brushes.Black, 20, 390)
            PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("DATE/" & Now.Hour & ":" & Now.Minute, PWFont, Brushes.Black, 54, 420)



            Try
                If MyXML.GetElementsByTagName("PACKBATCH")(0).InnerText.Trim <> "" Then
                    Dim img3 As System.Drawing.Bitmap = Nothing
                    img3 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("PACKBATCH")(0).InnerText, 2, True), System.Drawing.Bitmap)
                    MyGraphics.DrawImage(img3, 200, 400, 450, 90)
                End If

            Catch ex As Exception
            End Try

            PWFont = New Font("ARIAL", 18, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("PACK BATCH# " & MyXML.GetElementsByTagName("PACKBATCH")(0).InnerText, PWFont, Brushes.Black, 260, 500)










            Try
                If MyXML.GetElementsByTagName("BARCODE")(0).InnerText.Trim <> "" Then
                    Dim img4 As System.Drawing.Bitmap = Nothing
                    img4 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("BARCODE")(0).InnerText, 2, True), System.Drawing.Bitmap)
                    MyGraphics.DrawImage(img4, 50, 560, 1100, 90)
                End If

            Catch ex As Exception
            End Try

            PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("" & MyXML.GetElementsByTagName("BARCODEDESCRIPTION")(0).InnerText, PWFont, Brushes.Black, 400, 660)
            MyGraphics.DrawString("VAT", PWFont, Brushes.Black, 70, 530)





            PWFont = New Font("ARIAL", 18, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("NET WEIGHT", PWFont, Brushes.Black, 800, 500)


            PWFont = New Font("ARIAL", 24, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString(MyXML.GetElementsByTagName("NETWEIGHT")(0).InnerText, PWFont, Brushes.Black, 800, 460)




            Try
                If MyXML.GetElementsByTagName("NETWEIGHT")(0).InnerText.Trim <> "" Then
                    Dim img5 As System.Drawing.Bitmap = Nothing
                    img5 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("NETWEIGHT")(0).InnerText, 2, True), System.Drawing.Bitmap)
                    MyGraphics.DrawImage(img5, 800, 360, 400, 90)
                End If

            Catch ex As Exception
            End Try


            PWFont = New Font("ARIAL", 14, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("NET BOXES", PWFont, Brushes.Black, 800, 310)

            PWFont = New Font("ARIAL", 30, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString(MyXML.GetElementsByTagName("NETBOXES")(0).InnerText, PWFont, Brushes.Black, 950, 294)




            PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
            MyGraphics.DrawString("VAT BATCH# " & MyXML.GetElementsByTagName("VATBATCH")(0).InnerText, PWFont, Brushes.Black, 800, 220)

            'PWFont = New Font("ARIAL", 16, FontStyle.Bold, GraphicsUnit.Point)
            'MyGraphics.DrawString("Factory # " & MyXML.GetElementsByTagName("FACTORY")(0).InnerText, PWFont, Brushes.Black, 500, 260)









            'Try
            '    If MyXML.GetElementsByTagName("BARCODE")(0).InnerText.Trim <> "" Then
            '        Dim img1 As system.Drawing.Bitmap = Nothing
            '        img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("BARCODE")(0).InnerText, 2, True), system.Drawing.Bitmap)
            '        MyGraphics.DrawImage(img1, 100, 524, 540, 120)
            '        labellength = labellength + 70
            '    End If

            'Catch ex As Exception
            'End Try


            'PWFont = New Font("ARIAL", 20, FontStyle.Bold, GraphicsUnit.Point)
            'MyGraphics.DrawString(MyXML.GetElementsByTagName("BARCODEDESCRIPTION")(0).InnerText, PWFont, Brushes.Black, 170, 660)






            MyGraphics.Flush()
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)


            Try
                Try
                    bmpImage.Dispose()
                Catch ex As Exception

                End Try

                printstr = strExportFile

                If Not sPrinterID Is Nothing Then

                    carrier = "UPS"
                    Try
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                        Try
                            If globalprinter <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                            Else
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            End If
                        Catch ex As Exception

                        End Try
                        PrintDocument2.Print()


                        'If File.Exists(printstr) Then
                        '    File.Delete(printstr)
                        'End If
                    Catch ex As Exception
                        PrintDocument2.Dispose()
                    End Try
                End If
            Catch ex As Exception
                PrintDocument2.Dispose()
            End Try
            PrintDocument2.Dispose()

        Catch ex As Exception
        End Try
    End Sub
    Public Function prepareDGFLabel(ByVal sxml As String, ByVal tar As String)
        Try
            AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
        Catch ex As Exception

        End Try
        Try
            Dim MyXML As New XmlDocument
            MyXML.LoadXml(sxml)
            Dim ReferenceID As String
            Try

                For i As Integer = 0 To MyXML.GetElementsByTagName("Packagecount")(0).InnerText - 1


                    ReferenceID = MyXML.GetElementsByTagName("ReferenceID")(0).InnerText
                    Dim img As System.Drawing.Bitmap = Nothing
                    img = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("ReferenceID")(0).InnerText, 2, True), System.Drawing.Bitmap)
                    Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                    Dim MySmallFont As New Font("Arial Narrow", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MyMediumFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MyLargeFont As New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MyHeaderFont As New Font("Arial Narrow", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MyFont As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MyGraphics As Graphics = Nothing
                    MyGraphics = Graphics.FromImage(bmpImage)
                    bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1160))
                    MyGraphics = Graphics.FromImage(bmpImage)
                    MyGraphics.Clear(Color.White)

                    ' MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1159))
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("CompanyName")(1).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)

                    Try
                        MyGraphics.DrawString("Ship Date: " & Now.Day & " / " & Now.Month & " / " & Now.Year, MyMediumFont, New SolidBrush(Color.Black), 520, 130)
                    Catch ex As Exception
                        MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 520, 30)
                    End Try



                    Try
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("AddressLine")(2).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 50)
                    Catch ex As Exception
                    End Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("City")(1).InnerText & "   " & MyXML.GetElementsByTagName("Division")(1).InnerText & "   " & MyXML.GetElementsByTagName("PostalCode")(1).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 80)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("CountryCode")(1).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 110)
                    ' MyGraphics.DrawString(MyXML.GetElementsByTagName("Address3")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 140)
                    ' MyGraphics.DrawString(MyXML.GetElementsByTagName("PostCode")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 170)

                    MyGraphics.DrawString("SHIP TO:", MyHeaderFont, New SolidBrush(Color.Black), 30, 200)
                    'MyGraphics.DrawString("TO:", MyHeaderFont, New SolidBrush(Color.Black), 50, 240)
                    ' MyGraphics.DrawString(MyXML.GetElementsByTagName("Name")(1).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 200)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("CompanyName")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 240)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("PersonName")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 280)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("AddressLine")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 320)

                    Try
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("AddressLine")(1).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 360)
                    Catch ex As Exception

                    End Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("City")(0).InnerText & " " & MyXML.GetElementsByTagName("Division")(0).InnerText & " " & MyXML.GetElementsByTagName("PostalCode")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 400)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("CountryCode")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 440)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("PhoneNumber")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 480)
                    Dim r As New Rectangle(5, 550, 790, 13)
                    Dim b As Brush = Brushes.Black
                    MyGraphics.FillRectangle(b, r)
                    MyGraphics.FillRectangle(Brushes.Black, r)
                    'Try
                    '    MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)

                    '    If MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText.ToString().Trim() = "" Then

                    '    Else
                    '        MyGraphics.DrawString("BROKER CARRIER NAME: " & MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, 575)
                    '    End If
                    'Catch ex As Exception
                    'End Try
                    MyGraphics.DrawImage(img, 100, 630, 570, 180)
                    MyGraphics.DrawString(ReferenceID, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                    r = New Rectangle(5, 910, 790, 13)
                    MyGraphics.FillRectangle(b, r)
                    MyGraphics.FillRectangle(Brushes.Black, r)



                    MyGraphics.DrawString(i + 1 & "  of  " & MyXML.GetElementsByTagName("Packagecount")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 50, 1050)

                    Try

                        Dim bmpImageLogo As System.Drawing.Bitmap
                        bmpImageLogo = New System.Drawing.Bitmap(1, 1)
                        'MyGraphics = Graphics.FromImage(bmpImageLogo)
                        bmpImageLogo = System.Drawing.Bitmap.FromFile("./DGF.jpg")

                        MyGraphics.DrawImage(bmpImageLogo, 600, 20, 150, 85)
                    Catch ex As Exception
                    End Try
                    '' MyGraphics.DrawString("DT Booking Ref #: " & dref, MyMediumFont, New SolidBrush(Color.Black), 30, 950)


                    'Try

                    '    Dim dimg As system.Drawing.Bitmap = Nothing
                    '    dimg = DirectCast(Code128Rendering.MakeBarcodeImage(dref, 2, True), system.Drawing.Bitmap)
                    '    MyGraphics.DrawImage(dimg, 200, 980, 400, 100)
                    'Catch ex As Exception

                    'End Try

                    'Try

                    '    Dim bmpImageLogo As system.Drawing.Bitmap
                    '    bmpImageLogo = New system.Drawing.Bitmap(1, 1)
                    '    'MyGraphics = Graphics.FromImage(bmpImageLogo)
                    '    bmpImageLogo = system.Drawing.Bitmap.FromFile(Application.StartupPath & "\Davies.png")

                    '    MyGraphics.DrawImage(bmpImageLogo, 550, 520, 200, 85)
                    'Catch ex As Exception
                    'End Try



                    'Try

                    '    Dim bmpImageLogo As system.Drawing.Bitmap
                    '    bmpImageLogo = New system.Drawing.Bitmap(1, 1)
                    '    'MyGraphics = Graphics.FromImage(bmpImageLogo)
                    '    bmpImageLogo = system.Drawing.Bitmap.FromFile(lookupfolder & "Shipping\ecs\logo.gif")

                    '    MyGraphics.DrawImage(bmpImageLogo, 600, 20, 150, 85)
                    'Catch ex As Exception
                    'End Try


                    ' MyGraphics.DrawString("Shipment   #: " & MyXML.GetElementsByTagName("REFNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 995)
                    ' MyGraphics.DrawString("PO    #: " & MyXML.GetElementsByTagName("PONUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 1040)
                    ' MyGraphics.DrawString(MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 620, 950)
                    '  MyGraphics.DrawString((i + 1) & " of " & MyXML.GetElementsByTagName("TRACKINGNUMBER").Count, MyHeaderFont, New SolidBrush(Color.Bl'ack), 620, 950)

                    'MyGraphics.DrawString(MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 620, 1010)

                    'MyGraphics.DrawString("[" & MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText & "]", MyMediumFont, New SolidBrush(Color.Black), 620, 1070)

                    MyGraphics.Flush()

                    Dim strExportFile As String = labelpath & ReferenceID & "-" & i & ".gif"
                    Try

                        Dim fi As New FileInfo(strExportFile)
                        If fi.Exists Then
                            'strExportFile = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & i & ".gif"

                            fi.Delete()
                        End If
                        'File.Delete(strExportFile)
                    Catch ex As Exception

                    End Try
                    bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
                    Try
                        Try
                            bmpImage.Dispose()
                        Catch ex As Exception

                        End Try

                        printstr = strExportFile
                        Dim sPrinterID As String
                        Try
                            sPrinterID = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                        Catch ex As Exception
                            sPrinterID = "ECSSHIP"
                        End Try


                        Try


                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine("Printer ID is:" & sPrinterID)
                            '  objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & ex.Message)
                            objWriter.Close()


                        Catch ex As Exception

                        End Try
                        If Not sPrinterID Is Nothing Then

                            carrier = "WACKERLTL"
                            Try
                                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                                Try
                                    If globalprinter <> "" Then
                                        PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                    Else
                                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                    End If
                                Catch ex As Exception

                                End Try
                                PrintDocument2.Print()


                                'If File.Exists(printstr) Then
                                '    File.Delete(printstr)
                                'End If
                            Catch ex As Exception
                                PrintDocument2.Dispose()
                            End Try
                        End If
                    Catch ex As Exception
                        PrintDocument2.Dispose()
                    End Try
                    PrintDocument2.Dispose()


                Next
            Catch ex As Exception
            End Try


        Catch ex As Exception
        End Try


        Return ""

    End Function



    Public Sub GrouponPWLabel(ByVal strxml As String, ByVal tar As String)
        Dim sPrinterID As String = "ECSSHIP"
        Try
            AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
        Catch ex As Exception

        End Try

        Try



            Dim labelheight As Integer = 0
            MyXML.LoadXml(strxml)
            Try
                sPrinterID = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
            Catch ex As Exception

            End Try
            Dim strExportFile As String = labelpath & "GROUP" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".gif"
            Try
                strExportFile = labelpath & "GROUP_" & MyXML.GetElementsByTagName("Tracking")(0).InnerText & ".gif"
            Catch ex As Exception
                MsgBox("Exception @ Tracking " & ex.Message)
            End Try
            Try
                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If
            Catch ex As Exception
            End Try

            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim PWFont As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim PWFont_packing_group As New Font("Tahoma", 25, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim pwBrush As New SolidBrush(Color.Black)


            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)
            'Try

            '    Dim bmpImageLogo As system.Drawing.Bitmap
            '    bmpImageLogo = New system.Drawing.Bitmap(1, 1)
            '    bmpImageLogo = system.Drawing.Bitmap.FromFile(Application.StartupPath & "\walmartlogo.JPG")
            '    Dim px As Integer = Val(30)
            '    Dim py As Integer = Val(5)
            '    Dim px1 As Integer = Val(300)
            '    Dim py1 As Integer = Val(100)
            '    MyGraphics.DrawImage(bmpImageLogo, px, py, px1, py1)
            'Catch ex As Exception
            'End Try

            Try
                PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("ORDER NUMBER: " & MyXML.GetElementsByTagName("ORDERNO")(0).InnerText, PWFont, Brushes.Black, 400, 40)
                PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("SHIPPED VIA: " & MyXML.GetElementsByTagName("SHIPPED_VIA")(0).InnerText, PWFont, Brushes.Black, 400, 60)

                Dim pwpen As New Pen(pwBrush, 4)
                MyGraphics.DrawLine(pwpen, 20, 115, 780, 115)
                MyGraphics.DrawLine(pwpen, 20, 300, 780, 300)

                pwpen = New Pen(pwBrush, 8)
                MyGraphics.DrawLine(pwpen, 20, 115, 20, 300)
                MyGraphics.DrawLine(pwpen, 780, 115, 780, 300)

                ''Order By: 
                'PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                'MyGraphics.DrawString("Ordered By:", PWFont, Brushes.Black, 40, 130)
                'PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("NAME")(0).InnerText, PWFont, Brushes.Black, 40, 170)
                'Try
                '    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS1")(0).InnerText.ToString.TrimStart, PWFont, Brushes.Black, 40, 190)
                'Catch ex As Exception
                '    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS1")(0).InnerText, PWFont, Brushes.Black, 40, 190)
                'End Try
                'Try
                '    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS2")(0).InnerText.ToString.TrimStart, PWFont, Brushes.Black, 40, 210)
                'Catch ex As Exception
                '    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS2")(0).InnerText, PWFont, Brushes.Black, 40, 210)
                'End Try




                PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                ' Ship To
                MyGraphics.DrawString("Shipped To:", PWFont, Brushes.Black, 420, 130)
                PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("NAME")(1).InnerText.ToString.TrimStart, PWFont, Brushes.Black, 420, 170)
                Catch ex As Exception
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("NAME")(1).InnerText, PWFont, Brushes.Black, 420, 170)
                End Try

                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS1")(1).InnerText.ToString.TrimStart, PWFont, Brushes.Black, 420, 190)
                Catch ex As Exception
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS1")(1).InnerText, PWFont, Brushes.Black, 420, 190)
                End Try


                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS2")(1).InnerText.ToString.TrimStart, PWFont, Brushes.Black, 420, 210)
                Catch ex As Exception
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS2")(1).InnerText, PWFont, Brushes.Black, 420, 210)
                End Try

                'MyGraphics.DrawString(MyXML.GetElementsByTagName("CITY")(1).InnerText, PWFont, Brushes.Black, 420, 300)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("STATE_PROVINCECODE")(1).InnerText, PWFont, Brushes.Black, 420, 330)

                'PO NUMBER
                MyGraphics.DrawString("" & MyXML.GetElementsByTagName("PO_NUMBER")(0).InnerText, PWFont, Brushes.Black, 40, 270)


                PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("Items in this shipment", PWFont, Brushes.Black, 30, 450)
                MyGraphics.FillRectangle(Brushes.Black, 20, 480, 770, 30)


                PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("QTY", PWFont, Brushes.White, 30, 485)
                MyGraphics.DrawString("ITEM NUMBER ", PWFont, Brushes.White, 90, 485)
                MyGraphics.DrawString("DESCRIPTION", PWFont, Brushes.White, 300, 485)
                'MyGraphics.DrawString("UNIT PRICE ", PWFont, Brushes.White, 595, 485)
                'MyGraphics.DrawString("TOTAL ", PWFont, Brushes.White, 710, 485)


                labellength = 520

                Dim labelcount As Integer = 0

                Dim isfirst As Integer = 0
                For i As Integer = 0 To MyXML.GetElementsByTagName("ITEM").Count - 1
                    If MyXML.GetElementsByTagName("QUANTITY")(i).InnerText <> "" Then

                        PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("QUANTITY")(i).InnerText, PWFont, Brushes.Black, 35, labellength)
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("ITEM_N0")(i).InnerText, PWFont, Brushes.Black, 80, labellength)
                        Dim description As String = MyXML.GetElementsByTagName("DESCRIPTION")(i).InnerText
                        Dim icount As Integer = 0
                        Try

                            'If description.Length > 20 Then
                            '    description = description.Insert(40, " " & vbCrLf & " ")
                            '    icount = icount + 20
                            '    description = description.Insert(80, " " & vbCrLf & " ")
                            '    icount = icount + 20
                            'End If
                        Catch ex As Exception

                        End Try


                        MyGraphics.DrawString(description, PWFont, Brushes.Black, 230, labellength)
                        ' MyGraphics.DrawString(MyXML.GetElementsByTagName("UNIT_PRICE")(i).InnerText, PWFont, Brushes.Black, 600, labellength)
                        'MyGraphics.DrawString(MyXML.GetElementsByTagName("TOTAL_PRICE")(i).InnerText, PWFont, Brushes.Black, 710, labellength)
                        labellength = labellength + icount
                        labellength = labellength + 40
                        Try
                            If labellength > 1150 Then

                                'MyGraphics.Flush()

                                If labelcount = 0 Then

                                    isfirst = 1
                                    pwpen = New Pen(pwBrush, 2)
                                    MyGraphics.DrawLine(pwpen, 20, 510, 20, 1200)
                                    MyGraphics.DrawLine(pwpen, 70, 510, 70, 1200)
                                    MyGraphics.DrawLine(pwpen, 228, 510, 228, 1200)
                                    'MyGraphics.DrawLine(pwpen, 590, 510, 590, 1200)
                                    'MyGraphics.DrawLine(pwpen, 695, 510, 695, 1200)
                                    MyGraphics.DrawLine(pwpen, 780, 510, 780, 1200)
                                Else
                                    isfirst = 2

                                    PWFont = New Font("ARIAL", 25, FontStyle.Bold, GraphicsUnit.Point)
                                    'MyGraphics.DrawString("Items in this shipment", PWFont, Brushes.Black, 30, 570)
                                    MyGraphics.FillRectangle(Brushes.Black, 20, 20, 770, 30)








                                    PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
                                    MyGraphics.DrawString("QTY", PWFont, Brushes.White, 30, 26)
                                    MyGraphics.DrawString("ITEM NO ", PWFont, Brushes.White, 90, 26)
                                    MyGraphics.DrawString("DESCRIPTION", PWFont, Brushes.White, 300, 26)
                                    ' MyGraphics.DrawString("UNIT PRICE ", PWFont, Brushes.White, 595, 26)
                                    'MyGraphics.DrawString("TOTAL ", PWFont, Brushes.White, 710, 26)

                                    pwpen = New Pen(pwBrush, 2)
                                    MyGraphics.DrawLine(pwpen, 20, 20, 20, labellength)
                                    MyGraphics.DrawLine(pwpen, 70, 20, 70, labellength)
                                    MyGraphics.DrawLine(pwpen, 228, 20, 228, labellength)
                                    'MyGraphics.DrawLine(pwpen, 590, 20, 590, labellength)
                                    'MyGraphics.DrawLine(pwpen, 695, 20, 695, labellength)
                                    MyGraphics.DrawLine(pwpen, 780, 20, 780, labellength)


                                End If

                                labellength = 100
                                Dim strExportFile1oop As String = labelpath & "GROUP_" & i & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".gif"


                                Try

                                    strExportFile1oop = labelpath & "GROUP_" & MyXML.GetElementsByTagName("Tracking")(0).InnerText & "_" & 1 & ".gif"
                                Catch ex As Exception
                                    MsgBox("Str export file exception : " & ex.Message & "         " & strExportFile)
                                End Try

                                '  MsgBox(strExportFile1oop)
                                bmpImage.Save(strExportFile1oop, System.Drawing.Imaging.ImageFormat.Gif)
                                labelcount = labelcount + 1
                                Try
                                    MyGraphics.Clear(Color.White)
                                    ' bmpImage.Dispose()
                                Catch ex As Exception
                                End Try
                                printstr = strExportFile1oop
                                If Not sPrinterID Is Nothing Then

                                    carrier = "WACKERLTL"
                                    Try
                                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                                        PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                        Try
                                            If globalprinter <> "" Then
                                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                            Else
                                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                            End If
                                        Catch ex As Exception
                                        End Try
                                        PrintDocument2.Print()
                                        Try
                                            PrintDocument2.Dispose()
                                        Catch ex As Exception
                                        End Try
                                    Catch ex As Exception
                                        PrintDocument2.Dispose()
                                    End Try
                                End If
                            Else


                            End If
                        Catch ex As Exception
                        End Try

                        pwpen = New Pen(pwBrush, 1)

                        MyGraphics.DrawLine(pwpen, 20, labellength - 10, 790, labellength - 10)
                    End If
                Next




                If isfirst >= 1 Then
                    '  If labellength > 1150 Then labellength = 100

                    PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                    'MyGraphics.DrawString("Items in this shipment", PWFont, Brushes.Black, 30, 570)
                    MyGraphics.FillRectangle(Brushes.Black, 20, 20, 770, 30)






                    PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
                    MyGraphics.DrawString("QTY", PWFont, Brushes.White, 30, 26)
                    MyGraphics.DrawString("ITEM NO ", PWFont, Brushes.White, 90, 26)
                    MyGraphics.DrawString("DESCRIPTION", PWFont, Brushes.White, 300, 26)
                    'MyGraphics.DrawString("UNIT PRICE ", PWFont, Brushes.White, 595, 26)
                    ' MyGraphics.DrawString("TOTAL ", PWFont, Brushes.White, 710, 26)

                    pwpen = New Pen(pwBrush, 2)
                    MyGraphics.DrawLine(pwpen, 20, 20, 20, labellength)
                    MyGraphics.DrawLine(pwpen, 70, 20, 70, labellength)
                    MyGraphics.DrawLine(pwpen, 228, 20, 228, labellength)
                    'MyGraphics.DrawLine(pwpen, 590, 20, 590, labellength)
                    'MyGraphics.DrawLine(pwpen, 695, 20, 695, labellength)
                    MyGraphics.DrawLine(pwpen, 780, 20, 780, labellength)
                ElseIf isfirst = 0 Then ' Or isfirst = 1 Then
                    pwpen = New Pen(pwBrush, 2)
                    MyGraphics.DrawLine(pwpen, 20, 510, 20, labellength)
                    MyGraphics.DrawLine(pwpen, 70, 510, 70, labellength)
                    MyGraphics.DrawLine(pwpen, 228, 510, 228, labellength)
                    ' MyGraphics.DrawLine(pwpen, 590, 510, 590, labellength)
                    'MyGraphics.DrawLine(pwpen, 695, 510, 695, labellength)
                    MyGraphics.DrawLine(pwpen, 780, 510, 780, labellength)
                End If


                pwpen = New Pen(pwBrush, 2)
                MyGraphics.DrawLine(pwpen, 20, labellength, 790, labellength)
                labellength = labellength + 20
                'PWFont = New Font("ARIAL", 20, FontStyle.Bold, GraphicsUnit.Point)
                'PWFont = New Font("ARIAL", 16, FontStyle.Bold, GraphicsUnit.Point)
                'PWFont = New Font("ARIAL", 14, FontStyle.Regular, GraphicsUnit.Point)
                'MyGraphics.DrawString("SUB TOTAL : $ ", PWFont, Brushes.Black, 554, labellength)
                'PWFont = New Font("ARIAL", 16, FontStyle.Bold, GraphicsUnit.Point)
                'MyGraphics.DrawString(FormatNumber(MyXML.GetElementsByTagName("SUBTOTAL")(0).InnerText, 2), PWFont, Brushes.Black, 700, labellength)
                'PWFont = New Font("ARIAL", 14, FontStyle.Regular, GraphicsUnit.Point)
                'MyGraphics.DrawString("SHIPPING & HANDLING : $ ", PWFont, Brushes.Black, 442, labellength + 30)
                'PWFont = New Font("ARIAL", 16, FontStyle.Bold, GraphicsUnit.Point)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIP_HANDLING_CHARGE")(0).InnerText, PWFont, Brushes.Black, 700, labellength + 30)

                'PWFont = New Font("ARIAL", 14, FontStyle.Regular, GraphicsUnit.Point)
                'MyGraphics.DrawString("SALES TAX: $ ", PWFont, Brushes.Black, 560, labellength + 60)
                'PWFont = New Font("ARIAL", 16, FontStyle.Bold, GraphicsUnit.Point)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SALESTAX")(0).InnerText, PWFont, Brushes.Black, 700, labellength + 60)


                'PWFont = New Font("ARIAL", 14, FontStyle.Regular, GraphicsUnit.Point)
                'MyGraphics.DrawString("SHIPMENT TOTAL: $ ", PWFont, Brushes.Black, 496, labellength + 90)
                'PWFont = New Font("ARIAL", 16, FontStyle.Bold, GraphicsUnit.Point)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SIPMENT_TOTAL")(0).InnerText, PWFont, Brushes.Black, 700, labellength + 90)
                'labellength = labellength + 60

                ' If labellength > 1150 Then labellength = 100
                'labellength = labellength + 100
                ''If labellength > 1150 Then labellength = 100
                'Dim qlength As Integer = labellength

                'PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                'MyGraphics.DrawString("Questions About Your Order?", PWFont, Brushes.Black, 490, qlength)

                'PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                'qlength = qlength + 30
                'MyGraphics.DrawString("Please go online to:" & vbCrLf & "www.walmart.com/ordertrack" & vbCrLf & "or contact us at:" & vbCrLf & "www.walmart.com/contact", PWFont, Brushes.Black, 490, qlength)


                '''''''''''''''''''
                'PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                'MyGraphics.DrawString("Want to Return or Exchange An Item?", PWFont, Brushes.Black, 20, labellength)
                'labellength = labellength + 30
                ''If labellength > 1150 Then labellength = 100
                'PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                'MyGraphics.DrawString("If you're not satisfied with your order for any" & vbCrLf & "reason please go online to:" & vbCrLf & "www.walmart.com/returns", PWFont, Brushes.Black, 20, labellength)
                'labellength = labellength + 25
                ''If labellength > 1150 Then labellength = 100
                '' MyGraphics.DrawString("reason please go online to: ", PWFont, Brushes.Black, 20, labellength)
                'labellength = labellength + 25
                ''  If labellength > 1150 Then labellength = 100
                ''MyGraphics.DrawString("www.walmart.com/returns", PWFont, Brushes.Black, 20, labellength)
                'labellength = labellength + 25
                ''If labellength > 1150 Then labellength = 100


                Try

                    If labellength > 1050 Then
                        labellength = 100
                        Dim strExportFile1oop As String = labelpath & "GROUP_" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".gif"


                        Try
                            strExportFile1oop = labelpath & "GROUP_" & MyXML.GetElementsByTagName("Tracking")(0).InnerText & "_2" & ".gif"
                        Catch ex As Exception
                            MsgBox("Exception @ Tracking " & ex.Message)
                        End Try
                        bmpImage.Save(strExportFile1oop, System.Drawing.Imaging.ImageFormat.Gif)
                        labelcount = labelcount + 1
                        Try
                            MyGraphics.Clear(Color.White)
                            ' bmpImage.Dispose()
                        Catch ex As Exception
                        End Try
                        printstr = strExportFile1oop
                        If Not sPrinterID Is Nothing Then

                            carrier = "WACKERLTL"
                            Try
                                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                Try
                                    If globalprinter <> "" Then
                                        PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                    Else
                                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                    End If
                                Catch ex As Exception
                                End Try
                                PrintDocument2.Print()
                                Try
                                    PrintDocument2.Dispose()
                                Catch ex As Exception

                                End Try
                            Catch ex As Exception
                                PrintDocument2.Dispose()
                            End Try
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SCAN_ASN")(0).InnerText.Trim <> "" Then
                        PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)

                        'MyGraphics.DrawString("Walmart Associate ASN Bellow", PWFont, Brushes.Black, 100, labellength + 10)

                    End If

                Catch ex As Exception

                End Try

                labellength = labellength + 30
                ' If labellength > 1150 Then labellength = 100

                Try
                    If MyXML.GetElementsByTagName("SCAN_ASN")(0).InnerText.Trim <> "" Then
                        'Dim img1 As system.Drawing.Bitmap = Nothing
                        ' img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("SCAN_ASN")(0).InnerText, 2, True), system.Drawing.Bitmap)
                        'MyGraphics.DrawImage(img1, 20, labellength, 630, 80)
                        labellength = labellength + 90
                    End If

                Catch ex As Exception
                End Try


                Try
                    ' MyGraphics.DrawString(MyXML.GetElementsByTagName("PackingGroup")(0).InnerText, PWFont_packing_group, Brushes.Black, 650, labellength - 50) '320)
                Catch ex As Exception

                End Try

                'Try
                '    PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
                '    If MyXML.GetElementsByTagName("SCAN_ASN")(0).InnerText.Trim <> "" Then
                '        MyGraphics.DrawString(" " & MyXML.GetElementsByTagName("SCAN_ASN")(0).InnerText, PWFont, Brushes.Black, 100, labellength)
                '        'Else
                '        '    MyGraphics.DrawString("TC # " & myxml.GetElementsByTagName("TC")(0).InnerText, PWFont, Brushes.Black, 100, labellength)
                '    End If
                'Catch ex As Exception

                'End Try



                'Try
                '    MyGraphics.DrawString(MyXML.GetElementsByTagName("GlobalSeqNumber")(0).InnerText, PWFont, Brushes.Black, 30, labellength + 30) '320)
                'Catch ex As Exception

                'End Try


                labellength = labellength + 50



                Try

                    If labellength > 1050 Then
                        labellength = 100
                        Dim strExportFile1oop As String = labelpath & "GROUP_" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".gif"


                        Try
                            strExportFile1oop = labelpath & "GROUP_" & MyXML.GetElementsByTagName("Tracking")(0).InnerText & "_3" & ".gif"
                        Catch ex As Exception
                            MsgBox("Exception @ Tracking " & ex.Message)
                        End Try
                        bmpImage.Save(strExportFile1oop, System.Drawing.Imaging.ImageFormat.Gif)
                        labelcount = labelcount + 1
                        Try
                            MyGraphics.Clear(Color.White)
                            ' bmpImage.Dispose()
                        Catch ex As Exception
                        End Try
                        printstr = strExportFile1oop
                        If Not sPrinterID Is Nothing Then

                            carrier = "WACKERLTL"
                            Try
                                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                Try
                                    If globalprinter <> "" Then
                                        PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                    Else
                                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                    End If
                                Catch ex As Exception
                                End Try
                                PrintDocument2.Print()
                                Try
                                    PrintDocument2.Dispose()
                                Catch ex As Exception
                                End Try
                            Catch ex As Exception
                                PrintDocument2.Dispose()
                            End Try
                        End If
                    End If
                Catch ex As Exception
                End Try

                'If labellength > 1150 Then labellength = 100

                'Try
                '    If MyXML.GetElementsByTagName("TC")(0).InnerText.Trim <> "" Then
                '        Dim img1 As system.Drawing.Bitmap = Nothing
                '        img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TC")(0).InnerText, 2, True), system.Drawing.Bitmap)
                '        MyGraphics.DrawImage(img1, 20, labellength, 600, 60)
                '        labellength = labellength + 70
                '    End If

                'Catch ex As Exception
                'End Try
                'Try
                '    PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
                '    If MyXML.GetElementsByTagName("TC")(0).InnerText.Trim <> "" Then
                '        MyGraphics.DrawString("TC # " & MyXML.GetElementsByTagName("TC")(0).InnerText, PWFont, Brushes.Black, 100, labellength)
                '        'Else
                '        '    MyGraphics.DrawString("TC # " & myxml.GetElementsByTagName("TC")(0).InnerText, PWFont, Brushes.Black, 100, labellength)
                '    End If
                'Catch ex As Exception

                'End Try




















            Catch ex As Exception

            End Try


            MyGraphics.Flush()
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
            Try
                Try
                    bmpImage.Dispose()
                Catch ex As Exception

                End Try

                printstr = strExportFile
                '  Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                If Not sPrinterID Is Nothing Then

                    carrier = "WACKERLTL"
                    Try
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                        Try
                            If globalprinter <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                            Else
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            End If
                        Catch ex As Exception

                        End Try
                        PrintDocument2.Print()
                        Try
                            PrintDocument2.Dispose()
                        Catch ex As Exception
                        End Try

                        'If File.Exists(printstr) Then
                        '    File.Delete(printstr)
                        'End If
                    Catch ex As Exception
                        PrintDocument2.Dispose()
                    End Try
                End If
            Catch ex As Exception
                PrintDocument2.Dispose()
            End Try

        Catch ex As Exception
        End Try
    End Sub

    Public Sub WalmartPWLabel(ByVal strxml As String, ByVal tar As String)
        Dim sPrinterID As String = "ECSSHIP"
        Try
            AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
        Catch ex As Exception

        End Try
        'Try
        '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
        '    objWriter.WriteLine("WALMART REQUEST FILE IS  : " & vbCrLf)
        '    objWriter.WriteLine(strxml)
        '    objWriter.Close()
        'Catch ex As Exception

        'End Try
        Try



            Dim labelheight As Integer = 0
            MyXML.LoadXml(strxml)
            Try
                sPrinterID = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
            Catch ex As Exception

            End Try
            Dim strExportFile As String = labelpath & "WAL" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".gif"
            Try
                strExportFile = labelpath & "WAL_" & MyXML.GetElementsByTagName("Tracking")(0).InnerText & ".gif"
            Catch ex As Exception
                MsgBox("Exception @ Tracking " & ex.Message)
            End Try
            Try
                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If
            Catch ex As Exception
            End Try

            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim PWFont As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim PWFont_packing_group As New Font("Tahoma", 25, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim pwBrush As New SolidBrush(Color.Black)


            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)
            Try

                Dim bmpImageLogo As System.Drawing.Bitmap
                bmpImageLogo = New System.Drawing.Bitmap(1, 1)
                bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\walmartlogo.JPG")
                Dim px As Integer = Val(30)
                Dim py As Integer = Val(5)
                Dim px1 As Integer = Val(300)
                Dim py1 As Integer = Val(100)
                MyGraphics.DrawImage(bmpImageLogo, px, py, px1, py1)
            Catch ex As Exception
            End Try

            Try
                PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("ORDER NUMBER: " & MyXML.GetElementsByTagName("ORDERNO")(0).InnerText, PWFont, Brushes.Black, 400, 40)
                PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("SHIPPED VIA: " & MyXML.GetElementsByTagName("SHIPPED_VIA")(0).InnerText, PWFont, Brushes.Black, 400, 60)

                Dim pwpen As New Pen(pwBrush, 4)
                MyGraphics.DrawLine(pwpen, 20, 115, 780, 115)
                MyGraphics.DrawLine(pwpen, 20, 300, 780, 300)

                pwpen = New Pen(pwBrush, 8)
                MyGraphics.DrawLine(pwpen, 20, 115, 20, 300)
                MyGraphics.DrawLine(pwpen, 780, 115, 780, 300)

                'Order By: 
                PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("Ordered By:", PWFont, Brushes.Black, 40, 130)
                PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("NAME")(0).InnerText, PWFont, Brushes.Black, 40, 170)
                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS1")(0).InnerText.ToString.TrimStart, PWFont, Brushes.Black, 40, 190)
                Catch ex As Exception
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS1")(0).InnerText, PWFont, Brushes.Black, 40, 190)
                End Try
                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS2")(0).InnerText.ToString.TrimStart, PWFont, Brushes.Black, 40, 210)
                Catch ex As Exception
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS2")(0).InnerText, PWFont, Brushes.Black, 40, 210)
                End Try




                PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                ' Ship To
                MyGraphics.DrawString("Shipped To:", PWFont, Brushes.Black, 420, 130)
                PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("NAME")(1).InnerText.ToString.TrimStart, PWFont, Brushes.Black, 420, 170)
                Catch ex As Exception
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("NAME")(1).InnerText, PWFont, Brushes.Black, 420, 170)
                End Try

                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS1")(1).InnerText.ToString.TrimStart, PWFont, Brushes.Black, 420, 190)
                Catch ex As Exception
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS1")(1).InnerText, PWFont, Brushes.Black, 420, 190)
                End Try


                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS2")(1).InnerText.ToString.TrimStart, PWFont, Brushes.Black, 420, 210)
                Catch ex As Exception
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ADDRESS2")(1).InnerText, PWFont, Brushes.Black, 420, 210)
                End Try

                'MyGraphics.DrawString(MyXML.GetElementsByTagName("CITY")(1).InnerText, PWFont, Brushes.Black, 420, 300)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("STATE_PROVINCECODE")(1).InnerText, PWFont, Brushes.Black, 420, 330)

                'PO NUMBER
                MyGraphics.DrawString("" & MyXML.GetElementsByTagName("PO_NUMBER")(0).InnerText, PWFont, Brushes.Black, 40, 270)

                PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("Thank You For Your Order.", PWFont, Brushes.Black, 30, 320)



                PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("Didn't Get Your Entire Order?", PWFont, Brushes.Black, 30, 350)
                PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
                Dim str1 As String = ""
                str1 = str1 & "You may receive your order in separate shipments." & vbCrLf
                str1 = str1 & "To track your order status, please go online to: " & vbCrLf
                str1 = str1 & "www.walmart.com/ordertrack"

                MyGraphics.DrawString(str1, PWFont, Brushes.Black, 30, 375)

                '****

                PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("Items in this shipment", PWFont, Brushes.Black, 30, 450)
                MyGraphics.FillRectangle(Brushes.Black, 20, 480, 770, 30)


                PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("QTY", PWFont, Brushes.White, 30, 485)
                MyGraphics.DrawString("ITEM NUMBER ", PWFont, Brushes.White, 90, 485)
                MyGraphics.DrawString("DESCRIPTION", PWFont, Brushes.White, 300, 485)
                MyGraphics.DrawString("UNIT PRICE ", PWFont, Brushes.White, 595, 485)
                MyGraphics.DrawString("TOTAL ", PWFont, Brushes.White, 710, 485)


                labellength = 520

                Dim labelcount As Integer = 0

                Dim isfirst As Integer = 0
                For i As Integer = 0 To MyXML.GetElementsByTagName("ITEM").Count - 1
                    If MyXML.GetElementsByTagName("QUANTITY")(i).InnerText <> "" Then

                        PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("QUANTITY")(i).InnerText, PWFont, Brushes.Black, 35, labellength)
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("ITEM_N0")(i).InnerText, PWFont, Brushes.Black, 80, labellength)
                        Dim description As String = MyXML.GetElementsByTagName("DESCRIPTION")(i).InnerText
                        Dim icount As Integer = 0
                        Try

                            If description.Length > 20 Then
                                description = description.Insert(40, " " & vbCrLf & " ")
                                icount = icount + 20
                                description = description.Insert(80, " " & vbCrLf & " ")
                                icount = icount + 20
                            End If
                        Catch ex As Exception

                        End Try


                        MyGraphics.DrawString(description, PWFont, Brushes.Black, 230, labellength)
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("UNIT_PRICE")(i).InnerText, PWFont, Brushes.Black, 600, labellength)
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("TOTAL_PRICE")(i).InnerText, PWFont, Brushes.Black, 710, labellength)
                        labellength = labellength + icount
                        labellength = labellength + 40
                        Try
                            If labellength > 1150 Then

                                'MyGraphics.Flush()

                                If labelcount = 0 Then

                                    isfirst = 1
                                    pwpen = New Pen(pwBrush, 2)
                                    MyGraphics.DrawLine(pwpen, 20, 510, 20, 1200)
                                    MyGraphics.DrawLine(pwpen, 70, 510, 70, 1200)
                                    MyGraphics.DrawLine(pwpen, 228, 510, 228, 1200)
                                    MyGraphics.DrawLine(pwpen, 590, 510, 590, 1200)
                                    MyGraphics.DrawLine(pwpen, 695, 510, 695, 1200)
                                    MyGraphics.DrawLine(pwpen, 790, 510, 790, 1200)
                                Else
                                    isfirst = 2

                                    PWFont = New Font("ARIAL", 25, FontStyle.Bold, GraphicsUnit.Point)
                                    'MyGraphics.DrawString("Items in this shipment", PWFont, Brushes.Black, 30, 570)
                                    MyGraphics.FillRectangle(Brushes.Black, 20, 20, 770, 30)








                                    PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
                                    MyGraphics.DrawString("QTY", PWFont, Brushes.White, 30, 26)
                                    MyGraphics.DrawString("ITEM NO ", PWFont, Brushes.White, 90, 26)
                                    MyGraphics.DrawString("DESCRIPTION", PWFont, Brushes.White, 300, 26)
                                    MyGraphics.DrawString("UNIT PRICE ", PWFont, Brushes.White, 595, 26)
                                    MyGraphics.DrawString("TOTAL ", PWFont, Brushes.White, 710, 26)

                                    pwpen = New Pen(pwBrush, 2)
                                    MyGraphics.DrawLine(pwpen, 20, 20, 20, labellength)
                                    MyGraphics.DrawLine(pwpen, 70, 20, 70, labellength)
                                    MyGraphics.DrawLine(pwpen, 228, 20, 228, labellength)
                                    MyGraphics.DrawLine(pwpen, 590, 20, 590, labellength)
                                    MyGraphics.DrawLine(pwpen, 695, 20, 695, labellength)
                                    MyGraphics.DrawLine(pwpen, 790, 20, 790, labellength)


                                End If

                                labellength = 100
                                Dim strExportFile1oop As String = labelpath & "WAL_" & i & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".gif"


                                Try

                                    strExportFile1oop = labelpath & "WAL_" & MyXML.GetElementsByTagName("Tracking")(0).InnerText & "_" & 1 & ".gif"
                                Catch ex As Exception
                                    MsgBox("Str export file exception : " & ex.Message & "         " & strExportFile)
                                End Try

                                '  MsgBox(strExportFile1oop)
                                bmpImage.Save(strExportFile1oop, System.Drawing.Imaging.ImageFormat.Gif)
                                labelcount = labelcount + 1
                                Try
                                    MyGraphics.Clear(Color.White)
                                    ' bmpImage.Dispose()
                                Catch ex As Exception
                                End Try
                                printstr = strExportFile1oop
                                If Not sPrinterID Is Nothing Then

                                    carrier = "WACKERLTL"
                                    Try
                                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                        PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                                        PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                        Try
                                            If globalprinter <> "" Then
                                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                            Else
                                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                            End If
                                        Catch ex As Exception
                                        End Try
                                        PrintDocument2.Print()
                                    Catch ex As Exception
                                        PrintDocument2.Dispose()
                                    End Try
                                End If
                            Else


                            End If
                        Catch ex As Exception
                        End Try

                        pwpen = New Pen(pwBrush, 1)

                        MyGraphics.DrawLine(pwpen, 20, labellength - 10, 790, labellength - 10)
                    End If
                Next




                If isfirst >= 1 Then
                    '  If labellength > 1150 Then labellength = 100

                    PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                    'MyGraphics.DrawString("Items in this shipment", PWFont, Brushes.Black, 30, 570)
                    MyGraphics.FillRectangle(Brushes.Black, 20, 20, 770, 30)






                    PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
                    MyGraphics.DrawString("QTY", PWFont, Brushes.White, 30, 26)
                    MyGraphics.DrawString("ITEM NO ", PWFont, Brushes.White, 90, 26)
                    MyGraphics.DrawString("DESCRIPTION", PWFont, Brushes.White, 300, 26)
                    MyGraphics.DrawString("UNIT PRICE ", PWFont, Brushes.White, 595, 26)
                    MyGraphics.DrawString("TOTAL ", PWFont, Brushes.White, 710, 26)
                    'PWFont = New Font("ARIAL", 20, FontStyle.Bold, GraphicsUnit.Point)
                    'MyGraphics.DrawString("QTY", PWFont, Brushes.White, 30, 26)
                    'MyGraphics.DrawString("ITEM NO ", PWFont, Brushes.White, 100, 26)
                    'MyGraphics.DrawString("DESCRIPTION", PWFont, Brushes.White, 300, 26)
                    'MyGraphics.DrawString("UNIT PRICE ", PWFont, Brushes.White, 510, 26)
                    'MyGraphics.DrawString("TOTAL ", PWFont, Brushes.White, 700, 26)

                    pwpen = New Pen(pwBrush, 2)
                    MyGraphics.DrawLine(pwpen, 20, 20, 20, labellength)
                    MyGraphics.DrawLine(pwpen, 70, 20, 70, labellength)
                    MyGraphics.DrawLine(pwpen, 228, 20, 228, labellength)
                    MyGraphics.DrawLine(pwpen, 590, 20, 590, labellength)
                    MyGraphics.DrawLine(pwpen, 695, 20, 695, labellength)
                    MyGraphics.DrawLine(pwpen, 790, 20, 790, labellength)
                ElseIf isfirst = 0 Then ' Or isfirst = 1 Then
                    pwpen = New Pen(pwBrush, 2)
                    MyGraphics.DrawLine(pwpen, 20, 510, 20, labellength)
                    MyGraphics.DrawLine(pwpen, 70, 510, 70, labellength)
                    MyGraphics.DrawLine(pwpen, 228, 510, 228, labellength)
                    MyGraphics.DrawLine(pwpen, 590, 510, 590, labellength)
                    MyGraphics.DrawLine(pwpen, 695, 510, 695, labellength)
                    MyGraphics.DrawLine(pwpen, 790, 510, 790, labellength)
                End If


                pwpen = New Pen(pwBrush, 2)
                MyGraphics.DrawLine(pwpen, 20, labellength, 790, labellength)
                labellength = labellength + 20
                PWFont = New Font("ARIAL", 20, FontStyle.Bold, GraphicsUnit.Point)
                ' MyGraphics.DrawString("Walmart Associate Scan ASN Bellow", PWFont, Brushes.Black, 30, labellength)
                PWFont = New Font("ARIAL", 16, FontStyle.Bold, GraphicsUnit.Point)
                'MyGraphics.DrawString("SUB TOTAL : $ " & FormatNumber(MyXML.GetElementsByTagName("SUBTOTAL")(0).InnerText, 2), PWFont, Brushes.Black, 554, labellength)
                'MyGraphics.DrawString("SHIPPING & HANDLING : $ " & MyXML.GetElementsByTagName("SHIP_HANDLING_CHARGE")(0).InnerText, PWFont, Brushes.Black, 442, labellength + 30)
                'MyGraphics.DrawString("SALES TAX: $ " & MyXML.GetElementsByTagName("SALESTAX")(0).InnerText, PWFont, Brushes.Black, 560, labellength + 60)
                'MyGraphics.DrawString("SHIPMENT TOTAL: $ " & MyXML.GetElementsByTagName("SIPMENT_TOTAL")(0).InnerText, PWFont, Brushes.Black, 496, labellength + 90)
                PWFont = New Font("ARIAL", 14, FontStyle.Regular, GraphicsUnit.Point)
                MyGraphics.DrawString("SUB TOTAL : $ ", PWFont, Brushes.Black, 554, labellength)
                PWFont = New Font("ARIAL", 16, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString(FormatNumber(MyXML.GetElementsByTagName("SUBTOTAL")(0).InnerText, 2), PWFont, Brushes.Black, 700, labellength)
                PWFont = New Font("ARIAL", 14, FontStyle.Regular, GraphicsUnit.Point)
                MyGraphics.DrawString("SHIPPING & HANDLING : $ ", PWFont, Brushes.Black, 442, labellength + 30)
                PWFont = New Font("ARIAL", 16, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIP_HANDLING_CHARGE")(0).InnerText, PWFont, Brushes.Black, 700, labellength + 30)

                PWFont = New Font("ARIAL", 14, FontStyle.Regular, GraphicsUnit.Point)
                MyGraphics.DrawString("SALES TAX: $ ", PWFont, Brushes.Black, 560, labellength + 60)
                PWFont = New Font("ARIAL", 16, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SALESTAX")(0).InnerText, PWFont, Brushes.Black, 700, labellength + 60)


                PWFont = New Font("ARIAL", 14, FontStyle.Regular, GraphicsUnit.Point)
                MyGraphics.DrawString("SHIPMENT TOTAL: $ ", PWFont, Brushes.Black, 496, labellength + 90)
                PWFont = New Font("ARIAL", 16, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SIPMENT_TOTAL")(0).InnerText, PWFont, Brushes.Black, 700, labellength + 90)
                labellength = labellength + 60

                ' If labellength > 1150 Then labellength = 100
                labellength = labellength + 100
                'If labellength > 1150 Then labellength = 100
                Dim qlength As Integer = labellength

                PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("Questions About Your Order?", PWFont, Brushes.Black, 490, qlength)
                'qlength = qlength + 25
                PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                qlength = qlength + 30
                MyGraphics.DrawString("Please go online to:" & vbCrLf & "www.walmart.com/ordertrack" & vbCrLf & "or contact us at:" & vbCrLf & "www.walmart.com/contact", PWFont, Brushes.Black, 490, qlength)
                'qlength = qlength + 25
                ' MyGraphics.DrawString("www.walmart.com/ordertrack", PWFont, Brushes.Black, 500, qlength)
                'qlength = qlength + 25
                'MyGraphics.DrawString("or contact us at: ", PWFont, Brushes.Black, 500, qlength)
                ' qlength = qlength + 25
                'MyGraphics.DrawString("www.walmart.com/contact", PWFont, Brushes.Black, 500, qlength)
                'qlength = qlength + 25

                ''''''''''''''''''
                PWFont = New Font("ARIAL", 15, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("Want to Return or Exchange An Item?", PWFont, Brushes.Black, 20, labellength)
                labellength = labellength + 30
                'If labellength > 1150 Then labellength = 100
                PWFont = New Font("ARIAL", 13, FontStyle.Bold, GraphicsUnit.Point)
                MyGraphics.DrawString("If you're not satisfied with your order for any" & vbCrLf & "reason please go online to:" & vbCrLf & "www.walmart.com/returns", PWFont, Brushes.Black, 20, labellength)
                labellength = labellength + 25
                'If labellength > 1150 Then labellength = 100
                ' MyGraphics.DrawString("reason please go online to: ", PWFont, Brushes.Black, 20, labellength)
                labellength = labellength + 25
                '  If labellength > 1150 Then labellength = 100
                'MyGraphics.DrawString("www.walmart.com/returns", PWFont, Brushes.Black, 20, labellength)
                labellength = labellength + 25
                'If labellength > 1150 Then labellength = 100


                Try

                    If labellength > 1050 Then
                        labellength = 100
                        Dim strExportFile1oop As String = labelpath & "PWL_" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".gif"


                        Try
                            strExportFile1oop = labelpath & "WAL_" & MyXML.GetElementsByTagName("Tracking")(0).InnerText & "_2" & ".gif"
                        Catch ex As Exception
                            MsgBox("Exception @ Tracking " & ex.Message)
                        End Try
                        bmpImage.Save(strExportFile1oop, System.Drawing.Imaging.ImageFormat.Gif)
                        labelcount = labelcount + 1
                        Try
                            MyGraphics.Clear(Color.White)
                            ' bmpImage.Dispose()
                        Catch ex As Exception
                        End Try
                        printstr = strExportFile1oop
                        If Not sPrinterID Is Nothing Then

                            carrier = "WACKERLTL"
                            Try
                                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                Try
                                    If globalprinter <> "" Then
                                        PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                    Else
                                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                    End If
                                Catch ex As Exception
                                End Try
                                PrintDocument2.Print()
                            Catch ex As Exception
                                PrintDocument2.Dispose()
                            End Try
                        End If
                    End If
                Catch ex As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SCAN_ASN")(0).InnerText.Trim <> "" Then
                        PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)

                        MyGraphics.DrawString("Walmart Associate ASN Bellow", PWFont, Brushes.Black, 100, labellength + 10)

                    End If

                Catch ex As Exception

                End Try

                labellength = labellength + 30
                ' If labellength > 1150 Then labellength = 100

                Try
                    If MyXML.GetElementsByTagName("SCAN_ASN")(0).InnerText.Trim <> "" Then
                        Dim img1 As System.Drawing.Bitmap = Nothing
                        img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("SCAN_ASN")(0).InnerText, 2, True), System.Drawing.Bitmap)
                        MyGraphics.DrawImage(img1, 20, labellength, 630, 80)
                        labellength = labellength + 90
                    End If

                Catch ex As Exception
                End Try


                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("PackingGroup")(0).InnerText, PWFont_packing_group, Brushes.Black, 650, labellength - 50) '320)
                Catch ex As Exception

                End Try



                Try
                    PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
                    If MyXML.GetElementsByTagName("SCAN_ASN")(0).InnerText.Trim <> "" Then
                        MyGraphics.DrawString(" " & MyXML.GetElementsByTagName("SCAN_ASN")(0).InnerText, PWFont, Brushes.Black, 150, labellength)


                        Try
                            MyGraphics.DrawString(MyXML.GetElementsByTagName("GlobalSeqNumber")(0).InnerText, PWFont, Brushes.Black, 20, labellength) '320)
                        Catch ex As Exception

                        End Try

                        'Else
                        '    MyGraphics.DrawString("TC # " & myxml.GetElementsByTagName("TC")(0).InnerText, PWFont, Brushes.Black, 100, labellength)
                    End If
                Catch ex As Exception

                End Try






                labellength = labellength + 50



                Try

                    If labellength > 1050 Then
                        labellength = 100
                        Dim strExportFile1oop As String = labelpath & "PWL_" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".gif"


                        Try
                            strExportFile1oop = labelpath & "WAL_" & MyXML.GetElementsByTagName("Tracking")(0).InnerText & "_3" & ".gif"
                        Catch ex As Exception
                            MsgBox("Exception @ Tracking " & ex.Message)
                        End Try
                        bmpImage.Save(strExportFile1oop, System.Drawing.Imaging.ImageFormat.Gif)
                        labelcount = labelcount + 1
                        Try
                            MyGraphics.Clear(Color.White)
                            ' bmpImage.Dispose()
                        Catch ex As Exception
                        End Try
                        printstr = strExportFile1oop
                        If Not sPrinterID Is Nothing Then

                            carrier = "WACKERLTL"
                            Try
                                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                Try
                                    If globalprinter <> "" Then
                                        PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                    Else
                                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                    End If
                                Catch ex As Exception
                                End Try
                                PrintDocument2.Print()
                            Catch ex As Exception
                                PrintDocument2.Dispose()
                            End Try
                        End If
                    End If
                Catch ex As Exception
                End Try

                'If labellength > 1150 Then labellength = 100

                Try
                    If MyXML.GetElementsByTagName("TC")(0).InnerText.Trim <> "" Then
                        Dim img1 As System.Drawing.Bitmap = Nothing
                        img1 = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TC")(0).InnerText, 2, True), System.Drawing.Bitmap)
                        MyGraphics.DrawImage(img1, 20, labellength, 600, 60)
                        labellength = labellength + 70
                    End If

                Catch ex As Exception
                End Try
                Try
                    PWFont = New Font("ARIAL", 12, FontStyle.Bold, GraphicsUnit.Point)
                    If MyXML.GetElementsByTagName("TC")(0).InnerText.Trim <> "" Then
                        MyGraphics.DrawString("TC # " & MyXML.GetElementsByTagName("TC")(0).InnerText, PWFont, Brushes.Black, 100, labellength)
                        'Else
                        '    MyGraphics.DrawString("TC # " & myxml.GetElementsByTagName("TC")(0).InnerText, PWFont, Brushes.Black, 100, labellength)
                    End If
                Catch ex As Exception

                End Try




















            Catch ex As Exception

            End Try


            MyGraphics.Flush()
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
            Try
                Try
                    bmpImage.Dispose()
                Catch ex As Exception

                End Try

                printstr = strExportFile
                '  Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                If Not sPrinterID Is Nothing Then

                    carrier = "WACKERLTL"
                    Try
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                        Try
                            If globalprinter <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                            Else
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            End If
                        Catch ex As Exception

                        End Try
                        PrintDocument2.Print()


                        'If File.Exists(printstr) Then
                        '    File.Delete(printstr)
                        'End If
                    Catch ex As Exception
                        PrintDocument2.Dispose()
                    End Try
                End If
            Catch ex As Exception
                PrintDocument2.Dispose()
            End Try

        Catch ex As Exception
        End Try
    End Sub

    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)

        carrier = carrier.ToUpper
        Select Case carrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 390, 590)
                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try
            Case "FEDEX"
                Try
                    'sService = sService.ToUpper
                    'If sService.Contains("INTERNATIONAL") = True Then
                    '    im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    'End If
                Catch ex As Exception
                End Try
                If labellength <> 550 Then
                    e.Graphics.DrawImage(im, 0, 0, 390, labellength)
                Else
                    e.Graphics.DrawImage(im, 0, 0, 390, 600)
                End If

            Case "DHL"
                im.RotateFlip(RotateFlipType.Rotate270FlipNone)

                e.Graphics.DrawImage(im, -60, -10, 900, 700)

            Case "DOCDHL"
                'e.Graphics.DrawImage(im, -60, -60, 900, labellength)
                e.Graphics.DrawImage(im, -50, -20, 900, labellength)

            Case "DOC_DHL"
                e.Graphics.DrawImage(im, -50, -20, 900, labellength)
            Case "DIRECT"

                e.Graphics.DrawImage(im, 0, 0)
            Case "MYLABEL"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case "USPS"
                e.Graphics.DrawImage(im, 0, 0, 384, 576)

            Case "SAMEDAY"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 384, 576)
            Case "ONTRAC"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 400, 600)
            Case "ATS"
                e.Graphics.DrawImage(im, 0, 0, 384, 576)
            Case "IVAG"
                e.Graphics.DrawImage(im, 0, 0, 390, 600)
            Case "DHLEURO"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case Else

                e.Graphics.DrawImage(im, 0, 0, 405, printlength)
                'e.Graphics.DrawImage(im, 0, 0, 405, 610)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub


    Public Sub PWLabel(ByVal strxml As String, ByVal tar As String)
        Try

            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try
            MyXML.LoadXml(strxml)
            Dim strExportFile As String = labelpath & "PWL" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".gif"


            Try
                strExportFile = labelpath & "PWL" & MyXML.GetElementsByTagName("TRACKING")(0).InnerText & ".gif"
            Catch ex As Exception

            End Try
            Try
                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If
            Catch ex As Exception
            End Try

            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)



            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)


            Try
                For pwi As Integer = 0 To MyXML.GetElementsByTagName("PWC").Count - 1

                    Dim sxml As New XmlDocument
                    sxml.LoadXml("<PWC>" & MyXML.GetElementsByTagName("PWC")(pwi).InnerXml & "</PWC>")
                    If sxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                        If sxml.GetElementsByTagName("FONT").Count > 0 Then
                            If sxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                            End If
                        End If

                        MyGraphics.DrawString(sxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(sxml.GetElementsByTagName("X")(0).InnerText), Val(sxml.GetElementsByTagName("Y")(0).InnerText))

                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                        Dim pwBrush As New SolidBrush(Color.Black)
                        Dim pwpen As New Pen(pwBrush, Val(sxml.GetElementsByTagName("SIZE")(0).InnerText))

                        Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                        Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)

                        Dim px1 As Integer = Val(sxml.GetElementsByTagName("X1")(0).InnerText)
                        Dim py1 As Integer = Val(sxml.GetElementsByTagName("Y1")(0).InnerText)

                        MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then
                        Dim imgzip As System.Drawing.Bitmap = Nothing

                        'imgzip = DirectCast(Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True), System.Drawing.Bitmap)
                        'imgzip = Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                        imgzip = createBarcodePW(sxml.GetElementsByTagName("VALUE")(0).InnerText)
                        Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                        Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
                        Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                        Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                        MyGraphics.DrawImage(imgzip, px, py, px1, py1)

                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "IMAGE" Then
                        Try

                            Dim bmpImageLogo As System.Drawing.Bitmap
                            bmpImageLogo = New System.Drawing.Bitmap(1, 1)
                            'MyGraphics = Graphics.FromImage(bmpImageLogo)
                            bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\" & sxml.GetElementsByTagName("IMGNAME")(0).InnerText)
                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                            MyGraphics.DrawImage(bmpImageLogo, px, py, px1, py1)


                        Catch ex As Exception
                        End Try
                    End If
                Next
            Catch ex As Exception
            End Try




            MyGraphics.Flush()
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
            Try
                Try
                    bmpImage.Dispose()
                Catch ex As Exception

                End Try

                printstr = strExportFile
                Dim sPrinterID As String = ""
                Try
                    sPrinterID = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                Catch ex As Exception
                End Try
                If Not sPrinterID Is Nothing Then

                    carrier = "WACKERLTL"
                    Try
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                        Try
                            If globalprinter <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                            Else
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            End If
                        Catch ex As Exception

                        End Try
                        PrintDocument2.Print()


                        'If File.Exists(printstr) Then
                        '    File.Delete(printstr)
                        'End If
                    Catch ex As Exception
                        PrintDocument2.Dispose()
                    End Try
                End If
            Catch ex As Exception
                PrintDocument2.Dispose()
            End Try

        Catch ex As Exception
        End Try
    End Sub

    Public Function createBarcodePW(ByVal TrackingNo As String) As Bitmap
        Dim b1 As New BarcodeLib.Barcode.Linear.Linear

        b1.Data = TrackingNo
        b1.BarWidth = 2
        b1.BarHeight = 180
        b1.Resolution = 300
        Dim barcode As Bitmap
        Try
            b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
        Catch ex As Exception
            b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
        End Try
        b1.ShowText = False
        Try
            barcode = b1.drawBarcode()
        Catch ex As Exception
            b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
            barcode = b1.drawBarcode()
        End Try
        Return barcode


    End Function



    Public Sub PrintPWLLabel(ByVal strxml As String, ByVal tar As String)

        Dim response As String = "Shipment Processed Successfully"
        Try
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try
            MyXML.LoadXml(strxml)
            Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
            Try

                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try

        ' For i As Integer = 0 To MyXML.GetElementsByTagName("TRACKINGNUMBER").Count - 1
        Try
            'Dim img As System.Drawing.Bitmap = Nothing
            'img = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, 2, True), System.Drawing.Bitmap)
            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim MySmallFont As New Font("Arial Narrow", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyLargeFont As New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFont As New Font("Arial Narrow", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1160))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)

            Try


                For pwi As Integer = 0 To MyXML.GetElementsByTagName("PWC").Count - 1

                    Dim sxml As New XmlDocument
                    sxml.LoadXml("<PWC>" & MyXML.GetElementsByTagName("PWC")(pwi).InnerXml & "</PWC>")
                    If sxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                        If sxml.GetElementsByTagName("FONT").Count > 0 Then
                            If sxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                            End If
                        End If

                        MyGraphics.DrawString(sxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(sxml.GetElementsByTagName("X")(0).InnerText), Val(sxml.GetElementsByTagName("Y")(0).InnerText))

                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                        Dim pwBrush As New SolidBrush(Color.Black)
                        Dim pwpen As New Pen(pwBrush, Val(sxml.GetElementsByTagName("SIZE")(0).InnerText))

                        Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                        Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)

                        Dim px1 As Integer = Val(sxml.GetElementsByTagName("X1")(0).InnerText)
                        Dim py1 As Integer = Val(sxml.GetElementsByTagName("Y1")(0).InnerText)

                        MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then



                        Dim imgzip As System.Drawing.Bitmap = Nothing
                        imgzip = Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                        Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                        Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
                        Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                        Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                        MyGraphics.DrawImage(imgzip, px, py, px1, py1)







                    End If







                Next



            Catch ex As Exception

            End Try
            MyGraphics.Flush()

            Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & ".gif"
            Try

                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    'strExportFile = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & i & ".gif"

                    fi.Delete()
                End If
                'File.Delete(strExportFile)
            Catch ex As Exception

            End Try
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
            Try
                Try
                    bmpImage.Dispose()
                Catch ex As Exception

                End Try

                printstr = strExportFile
                Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                If Not sPrinterID Is Nothing Then

                    carrier = "WACKERLTL"
                    Try
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                        Try
                            If globalprinter <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                            Else
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            End If
                        Catch ex As Exception

                        End Try
                        PrintDocument2.Print()


                        'If File.Exists(printstr) Then
                        '    File.Delete(printstr)
                        'End If
                    Catch ex As Exception
                        PrintDocument2.Dispose()
                    End Try
                End If
            Catch ex As Exception
                PrintDocument2.Dispose()
            End Try
            PrintDocument2.Dispose()
        Catch ex As Exception
            Dim sReplyXML As String
            sReplyXML = "<WACKERLTLReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
            sReplyXML = sReplyXML & "</WACKERLTLReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()

        End Try
        ' Next
        Try
            Dim sReplyXML As String
            sReplyXML = "<WACKERLTLReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
            sReplyXML = sReplyXML & "</WACKERLTLReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
        Catch ex As Exception

        End Try

    End Sub

    Public Sub DocPrintGenLabel(ByVal strxml As String, ByVal tar As String)

        Dim response As String = "Shipment Processed Successfully"
        Try
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try
            MyXML.LoadXml(strxml)
            Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
            Try

                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Try
            printlength = MyXML.GetElementsByTagName("LABELLENGTH")(0).InnerText
        Catch ex As Exception
            printlength = 610
        End Try

        For i As Integer = 0 To MyXML.GetElementsByTagName("TRACKINGNUMBER").Count - 1
            Try
                Dim img As System.Drawing.Bitmap = Nothing
                img = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, 2, True), System.Drawing.Bitmap)
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                Dim MySmallFont As New Font("Arial Narrow", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont As New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFont As New Font("Arial Narrow", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFont As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1280))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)

                ' MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1159))
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)

                Try

                    Try
                        MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 510, 30)
                    Catch ex As Exception
                        MyGraphics.DrawString("Ship Date: " & Now.Month & " / " & Now.Day & " / " & Now.Year, MyMediumFont, New SolidBrush(Color.Black), 510, 30)
                    End Try


                Catch ex As Exception
                    MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 520, 30)
                End Try

                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)
                Catch ex As Exception

                End Try


                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 50)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 80)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 110)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 140)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 170)

                MyGraphics.DrawString("SHIP TO:  ", MyHeaderFont, New SolidBrush(Color.Black), 15, 200)
                ' MyGraphics.DrawString("TO:", MyHeaderFont, New SolidBrush(Color.Black), 50, 240)

                Dim tox As Integer = 160
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), tox, 200)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), tox, 240)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), tox, 280)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), tox, 320)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), tox, 360)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), tox, 400)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), tox, 440)
                Dim r As New Rectangle(5, 485, 790, 13)
                Dim b As Brush = Brushes.Black
                MyGraphics.FillRectangle(b, r)
                MyGraphics.FillRectangle(Brushes.Black, r)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)
                Try
                    If MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText.ToString().Trim() = "" Then

                    Else
                        MyGraphics.DrawString("BROKER CARRIER NAME: " & MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, 575)
                    End If
                Catch ex As Exception
                End Try
                MyGraphics.DrawImage(img, 100, 630, 570, 180)
                Try
                    If MyXML.GetElementsByTagName("DISPLAYBARCODE").Count > 0 Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("DISPLAYBARCODE")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                    Else
                        MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                    End If
                Catch ex As Exception
                    MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                End Try

                r = New Rectangle(5, 910, 790, 13)
                MyGraphics.FillRectangle(b, r)
                MyGraphics.FillRectangle(Brushes.Black, r)

                MyGraphics.DrawString("Order #: " & MyXML.GetElementsByTagName("ORDERNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 950)
                MyGraphics.DrawString("Shipment   #: " & MyXML.GetElementsByTagName("REFNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 980) '995)
                MyGraphics.DrawString("PO    #: " & MyXML.GetElementsByTagName("PONUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 1010) '1040)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 620, 950)
                '  MyGraphics.DrawString((i + 1) & " of " & MyXML.GetElementsByTagName("TRACKINGNUMBER").Count, MyHeaderFont, New SolidBrush(Color.Bl'ack), 620, 950)

                MyGraphics.DrawString(MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 620, 1010)

                MyGraphics.DrawString("[" & MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText & "]", MyMediumFont, New SolidBrush(Color.Black), 400, 1070)

                Try

                    MyGraphics.DrawString("TRCK: " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyMediumFont, New SolidBrush(Color.Black), 130, 1130)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ECSMaterialNumber")(i).InnerText, MyMediumFont, New SolidBrush(Color.Black), 140, 1170)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ECSSerialNumber")(i).InnerText, MyMediumFont, New SolidBrush(Color.Black), 140, 1210)
                Catch ex As Exception

                End Try
                Try


                    For pwi As Integer = 0 To MyXML.GetElementsByTagName("PWC").Count - 1

                        Dim sxml As New XmlDocument
                        sxml.LoadXml("<PWC>" & MyXML.GetElementsByTagName("PWC")(i).InnerXml & "</PWC>")
                        If sxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                            If sxml.GetElementsByTagName("FONT").Count > 0 Then
                                If sxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                                End If
                            End If

                            MyGraphics.DrawString(sxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(sxml.GetElementsByTagName("X")(0).InnerText), Val(sxml.GetElementsByTagName("Y")(0).InnerText))

                        ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                            Dim pwBrush As New SolidBrush(Color.Black)
                            Dim pwpen As New Pen(pwBrush, Val(sxml.GetElementsByTagName("SIZE")(0).InnerText))

                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)

                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("X1")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("Y1")(0).InnerText)

                            MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                        ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then



                            Dim imgzip As System.Drawing.Bitmap = Nothing
                            imgzip = Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                            MyGraphics.DrawImage(imgzip, px, py, px1, py1)







                        End If







                    Next



                Catch ex As Exception

                End Try
                MyGraphics.Flush()

                Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
                Try

                    Dim fi As New FileInfo(strExportFile)
                    If fi.Exists Then
                        'strExportFile = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & i & ".gif"

                        fi.Delete()
                    End If
                    'File.Delete(strExportFile)
                Catch ex As Exception

                End Try
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
                Try
                    Try
                        bmpImage.Dispose()
                    Catch ex As Exception

                    End Try

                    printstr = strExportFile
                    Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                    If Not sPrinterID Is Nothing Then

                        carrier = "WACKERLTL"
                        Try
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                            Try
                                If globalprinter <> "" Then
                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                Else
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                End If
                            Catch ex As Exception

                            End Try
                            PrintDocument2.Print()


                            'If File.Exists(printstr) Then
                            '    File.Delete(printstr)
                            'End If
                        Catch ex As Exception
                            PrintDocument2.Dispose()
                        End Try
                    End If
                Catch ex As Exception
                    PrintDocument2.Dispose()
                End Try
                PrintDocument2.Dispose()
            Catch ex As Exception
                Dim sReplyXML As String
                sReplyXML = "<WACKERLTLReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                sReplyXML = sReplyXML & "</WACKERLTLReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()

            End Try
        Next
        Try
            Dim sReplyXML As String
            sReplyXML = "<WACKERLTLReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
            sReplyXML = sReplyXML & "</WACKERLTLReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
        Catch ex As Exception

        End Try

    End Sub

    Public Function printGenLabel_ZPL(ByVal strxml As String, ByVal tar As String)
        Try

            Dim manifestxml As String = ""
            Dim label_image_byte_code As String = ""
            Dim response As String = "Shipment Processed Successfully"
            MyXML.LoadXml(strxml)
            Dim printflag As Integer = 0
            Dim statusmessage As String = "Shipment Process Seccussfully."
            For i As Integer = 0 To MyXML.GetElementsByTagName("TRACKINGNUMBER").Count - 1

                Dim zplcode As String = ""
                zplcode = zplcode & "^XA" & vbCrLf
                zplcode = zplcode & "^FX From Address --------------------START-----------------------------------------." & vbCrLf
                zplcode = zplcode & "^CF0,25" & vbCrLf

                Dim y As Integer = 50
                zplcode = zplcode & "^FO20," & y & "^FD" & MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText & "^FS" & vbCrLf
                y = y + 30
                If MyXML.GetElementsByTagName("SHIPFROMCONTACT").Count > 0 Then
                    If MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO20," & y & "^FD" & MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText & "^FS" & vbCrLf
                        y = y + 30
                    End If
                End If

                If MyXML.GetElementsByTagName("SHIPFROMADDRESS1").Count > 0 Then
                    If MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO20," & y & "^FD" & MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText & "^FS" & vbCrLf
                        y = y + 30
                    End If
                End If

                If MyXML.GetElementsByTagName("SHIPFROMADDRESS2").Count > 0 Then
                    If MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO20," & y & "^FD" & MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText & "^FS" & vbCrLf
                        y = y + 30
                    End If
                End If

                If MyXML.GetElementsByTagName("SHIPFROMCITY").Count > 0 Then
                    If MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO20," & y & "^FD" & MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & "  " & MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText & "^FS" & vbCrLf
                        y = y + 30
                    End If
                End If

                If MyXML.GetElementsByTagName("SHIPFROMCOUNTRY").Count > 0 Then
                    If MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO20," & y & "^FD" & MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText & "^FS" & vbCrLf
                        y = y + 30
                    End If
                End If



                zplcode = zplcode & "^FX From Address ----------------------END---------------------------------------." & vbCrLf

                zplcode = zplcode & "^FX ---------- DATE And Weight ------------------START-----------------------------------." & vbCrLf
                If MyXML.GetElementsByTagName("DATE").Count > 0 Then
                    If MyXML.GetElementsByTagName("DATE")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO520,50^FDShip Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText & "^FS" & vbCrLf
                    Else
                        zplcode = zplcode & "^FO520,50^FDShip Date: " & Now.Month & "-" & Now.Day & "-" & Now.Year & "^FS" & vbCrLf
                    End If
                Else
                    zplcode = zplcode & "^FO520,50^FDShip Date: " & Now.Month & "-" & Now.Day & "-" & Now.Year & "^FS" & vbCrLf
                End If
                'zplcode = zplcode & "^FO580,50^FDShip Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText & "^FS" & vbCrLf
                zplcode = zplcode & "^FO520,80^FDWeight: " & MyXML.GetElementsByTagName("WEIGHT")(i).InnerText & "^FS" & vbCrLf

                Try
                    zplcode = zplcode & " ^FO520,110^FD" & MyXML.GetElementsByTagName("DIMS")(i).InnerText & "^FS" & vbCrLf
                Catch ex As Exception

                End Try

                zplcode = zplcode & "^FX ---------- DATE And Weight --------------------END--------------------------------------." & vbCrLf


                y = y + 40

                zplcode = zplcode & "^FX -----TO ADDRESS--------------------START-----------------------------------------." & vbCrLf
                zplcode = zplcode & "^CF0,35" & vbCrLf
                zplcode = zplcode & "^FO20," & y & "^FDSHIP TO:^FS" & vbCrLf
                If MyXML.GetElementsByTagName("SHIPTOCOMPANY").Count > 0 Then
                    If MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO170," & y & "^FD" & MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText & "^FS" & vbCrLf
                        y = y + 40
                    End If
                End If

                If MyXML.GetElementsByTagName("SHIPTOCONTACT").Count > 0 Then
                    If MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO170," & y & "^FD" & MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText & "^FS" & vbCrLf
                        y = y + 40
                    End If
                End If

                If MyXML.GetElementsByTagName("SHIPTOADDRESS1").Count > 0 Then
                    If MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO170," & y & "^FD" & MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText & "^FS" & vbCrLf
                        y = y + 40
                    End If
                End If

                If MyXML.GetElementsByTagName("SHIPTOADDRESS2").Count > 0 Then
                    If MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO170," & y & "^FD" & MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText & "^FS" & vbCrLf
                        y = y + 40
                    End If
                End If

                If MyXML.GetElementsByTagName("SHIPTOCITY").Count > 0 Then
                    If MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO170," & y & "^FD" & MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & "  " & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & "  " & MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText & "^FS" & vbCrLf
                        y = y + 40
                    End If
                End If

                If MyXML.GetElementsByTagName("SHIPTOCOUNTRY").Count > 0 Then
                    If MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO170," & y & "^FD" & MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText & "^FS" & vbCrLf
                        y = y + 40
                    End If
                End If

                If MyXML.GetElementsByTagName("SHIPTOPHONENUMBER").Count > 0 Then
                    If MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText <> "" Then
                        zplcode = zplcode & "^FO170," & y & "^FD" & MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText & "^FS" & vbCrLf
                        y = y + 40
                    End If
                End If

                zplcode = zplcode & "^FX -----TOADDRESS----------------------END---------------------------------------." & vbCrLf





                y = y + 45

                zplcode = zplcode & "^FX -----HLINE-------------START---------------------------------------." & vbCrLf
                zplcode = zplcode & "^FO0," & y & "^GB820,3,10^FS" & vbCrLf ' 450
                zplcode = zplcode & "^FX -----HLINE-------------END---------------------------------------." & vbCrLf

                y = y + 30
                zplcode = zplcode & "^FX -----CARRIER NAME----------START---------------------------------------." & vbCrLf
                zplcode = zplcode & "^CF0,55" & vbCrLf
                zplcode = zplcode & "^FO20," & y & "^FD" & MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText & "^FS" & vbCrLf
                zplcode = zplcode & "^FX -----CARRIER NAME----------END---------------------------------------." & vbCrLf



                y = y + 272

                zplcode = zplcode & "^FX -----BARCODE----------START---------------------------------------." & vbCrLf
                zplcode = zplcode & "^FT105," & y & "^BY3^BCN,202,N,N,,A^FV" & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "^FS" & vbCrLf
                zplcode = zplcode & "^CF0,30" & vbCrLf

                y = y + 20
                zplcode = zplcode & "^FO220," & y & "^FDTrack/PRO#  " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "^FS" & vbCrLf ' 780
                zplcode = zplcode & "^FX -----BARCODE----------END---------------------------------------." & vbCrLf


                y = y + 60
                zplcode = zplcode & "^FX -----HLINE-------------START---------------------------------------." & vbCrLf
                zplcode = zplcode & "^FO0," & y & "^GB820,3,10^FS" & vbCrLf ' 850
                zplcode = zplcode & "^FX -----HLINE-------------END---------------------------------------." & vbCrLf

                y = y + 40
                zplcode = zplcode & "^FX-------------- BOTOM REFERENCES --------------------START-----------------------------------------." & vbCrLf
                zplcode = zplcode & "^CF0,25" & vbCrLf
                zplcode = zplcode & "^FO20," & y & "^FDOrder #: " & MyXML.GetElementsByTagName("ORDERNUMBER")(0).InnerText & "^FS" & vbCrLf

                zplcode = zplcode & "^CF0,40" & vbCrLf
                zplcode = zplcode & "^FO620," & y & "^FD " & MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText & "^FS" & vbCrLf

                y = y + 40
                zplcode = zplcode & "^CF0,25" & vbCrLf
                zplcode = zplcode & "^FO20," & y & "^FDShipment #: " & MyXML.GetElementsByTagName("REFNUMBER")(0).InnerText & "^FS" & vbCrLf
                y = y + 40
                zplcode = zplcode & "^FO20," & y & "^FDPO #: " & MyXML.GetElementsByTagName("PONUMBER")(0).InnerText & "^FS" & vbCrLf
                y = y + 40
                Try
                    If MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText <> "" Then
                        zplcode = zplcode & "^FO20," & y & "^FDHU #: " & MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText & "^FS" & vbCrLf
                    Else
                        zplcode = zplcode & "^FO20," & y & "^FD " & MyXML.GetElementsByTagName("PACKAGEID")(i).InnerText & "^FS" & vbCrLf
                    End If
                Catch ex As Exception

                End Try

                zplcode = zplcode & "^FX From Address ------ BOTOM REFERENCES ----------------END---------------------------------------." & vbCrLf




                'zplcode = zplcode & "^FX-------------- BOTOM RIGHT X OF Y--------------------START-----------------------------------------." & vbCrLf
                'zplcode = zplcode & "^CF0,35" & vbCrLf
                'zplcode = zplcode & "^FO620,890^FD " & i + 1 & " of " & MyXML.GetElementsByTagName("TRACKINGNUMBER").Count & "^FS" & vbCrLf
                'zplcode = zplcode & "^CF0,25" & vbCrLf
                '' zplcode = zplcode & "^FO620,930^FD2015/07/03^FS" & vbCrLf
                ''zplcode = zplcode & "^FO620,970^FD[1234567890] ^FS" & vbCrLf
                'zplcode = zplcode & "^FX From Address ------ BOTOM RIGHT X OF Y ----------------END---------------------------------------." & vbCrLf

                zplcode = zplcode & "^XZ"
                Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText & ".txt"
                'Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & i + 1 & ".txt"
                Try
                    strExportFile = labelpath & MyXML.GetElementsByTagName("FILENAME")(i).InnerText & ".txt"
                Catch ex As Exception

                End Try
                Try
                    System.IO.File.Delete(strExportFile)
                Catch ex As Exception

                End Try

                Using sw As New StreamWriter(strExportFile, True)
                    sw.WriteLine(zplcode)
                End Using

                Try
                    'Dim rp As New RawPrinterHelper()


                    Dim b As Boolean
                    If globalprinter <> "" Then
                        b = RawPrinterHelper.printgltl(globalprinter, zplcode)
                    Else
                        b = RawPrinterHelper.printgltl(MyXML.GetElementsByTagName("PRINTERID")(0).InnerText, zplcode)
                    End If

                    If b Then

                    Else
                        printflag = 1
                        'statusmessage = rp.statusmsg
                    End If
                Catch ex As Exception
                End Try

            Next

            Dim sReplyXML As String = ""
            If printflag = 1 Then

                sReplyXML = "<WACKERLTLReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Error>" & statusmessage & "</Error>" & vbCrLf
                sReplyXML = sReplyXML & "</WACKERLTLReply>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.WriteLine(sReplyXML)
                End Using

            Else
                sReplyXML = "<WACKERLTLReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Status>" & statusmessage & "</Status>" & vbCrLf
                sReplyXML = sReplyXML & "</WACKERLTLReply>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.WriteLine(sReplyXML)
                End Using

            End If

        Catch ex As Exception
            Dim sReplyXML As String
            sReplyXML = "<WACKERLTLReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
            sReplyXML = sReplyXML & "</WACKERLTLReply>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.WriteLine(sReplyXML)
            End Using
        End Try
        Return ""
    End Function

    Public Sub PrintGenLabel_PixelGraphicUnit(ByVal strxml As String, ByVal tar As String)

        Dim response As String = "Shipment Processed Successfully"
        Try
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try
            MyXML.LoadXml(strxml)
            'Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
            Dim strExportFile As String = ""
            Try
                strExportFile = labelpath & MyXML.GetElementsByTagName("FILENAME")(0).InnerText & ".gif"
            Catch ex As Exception
                strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
            End Try
            Try

                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Try
            printlength = MyXML.GetElementsByTagName("LABELLENGTH")(0).InnerText
        Catch ex As Exception
            printlength = 610
        End Try

        For i As Integer = 0 To MyXML.GetElementsByTagName("TRACKINGNUMBER").Count - 1
            Try
                Dim img As System.Drawing.Bitmap = Nothing
                img = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, 2, True), System.Drawing.Bitmap)
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                Dim MySmallFont As New Font("Arial Narrow", 21, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
                Dim MyMediumFont As New Font("Arial Narrow", 27, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
                Dim MyLargeFont As New Font("Arial Narrow", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyHeaderFont As New Font("Arial Narrow", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyFont As New Font("Arial Narrow", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyBoldFont As New Font("Tahoma", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim PWFont As New Font("Tahoma", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1160))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)

                ' MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1159))
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)

                Try

                    Try
                        MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 510, 30)
                    Catch ex As Exception
                        MyGraphics.DrawString("Ship Date: " & Now.Month & " / " & Now.Day & " / " & Now.Year, MyMediumFont, New SolidBrush(Color.Black), 510, 30)
                    End Try


                Catch ex As Exception
                    MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 520, 30)
                End Try

                Dim MyHeaderFontW As New Font("Arial Narrow", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)


                Try
                    MyGraphics.DrawString("Weight: " & MyXML.GetElementsByTagName("WEIGHT")(i).InnerText, MyHeaderFontW, New SolidBrush(Color.Black), 520, 60)
                Catch ex As Exception

                End Try



                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)
                Catch ex As Exception

                End Try


                Dim fy As Integer = 50

                Try
                    If MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try


                Try
                    If MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try


                Try
                    If MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try
                'Try
                '    If MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText <> "" Then
                '        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                '        fy = fy + 30
                '    End If
                'Catch ex As Exception
                'End Try
                Try
                    If MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try




                MyGraphics.DrawString("SHIP TO: ", MyHeaderFont, New SolidBrush(Color.Black), 15, 210)
                ' MyGraphics.DrawString("TO:", MyHeaderFont, New SolidBrush(Color.Black), 50, 240)

                Try
                    If MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 510, 200)
                    End If

                Catch ex As Exception
                End Try

                fy = 240

                Try
                    If MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try



                Try
                    If MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText = "" And MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText = "" And MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText = "" Then
                        Try
                            If MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText <> "" Then
                                MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                                fy = fy + 40
                            End If
                        Catch ex As Exception
                        End Try
                    Else
                        Try
                            If MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText <> "" Then
                                MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText & "  " & MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                                fy = fy + 40
                            End If
                        Catch esx As Exception
                        End Try
                    End If

                Catch esx As Exception
                End Try











                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 50)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 80)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 110)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 140)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 170)

                'MyGraphics.DrawString("SHIP TO:", MyHeaderFont, New SolidBrush(Color.Black), 15, 200)
                '' MyGraphics.DrawString("TO:", MyHeaderFont, New SolidBrush(Color.Black), 50, 240)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 200)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 240)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 280)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 320)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 360)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 400)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 440)
                Dim r As New Rectangle(5, 485, 790, 13)
                Dim b As Brush = Brushes.Black
                MyGraphics.FillRectangle(b, r)
                MyGraphics.FillRectangle(Brushes.Black, r)




                Try
                    If MyXML.GetElementsByTagName("CARRIERFONT").Count > 0 Then
                        Try
                            MyLargeFont = New Font("Arial Narrow", MyXML.GetElementsByTagName("CARRIERFONT")(0).InnerText, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                            MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)
                        Catch ex As Exception
                        End Try
                        MyLargeFont = New Font("Arial Narrow", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                    Else
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)
                    End If


                Catch ex As Exception
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)
                End Try

                Try
                    If MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText.ToString().Trim() = "" Then

                    Else
                        MyGraphics.DrawString("BROKER CARRIER NAME: " & MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, 575)
                    End If
                Catch ex As Exception
                End Try
                MyGraphics.DrawImage(img, 100, 630, 570, 180)
                Try
                    If MyXML.GetElementsByTagName("DISPLAYBARCODE").Count > 0 Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("DISPLAYBARCODE")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                    Else
                        MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                    End If
                Catch ex As Exception
                    MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                End Try

                r = New Rectangle(5, 910, 790, 13)
                MyGraphics.FillRectangle(b, r)
                MyGraphics.FillRectangle(Brushes.Black, r)

                MyGraphics.DrawString("Order #: " & MyXML.GetElementsByTagName("ORDERNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 930)
                MyGraphics.DrawString("Shipment   #: " & MyXML.GetElementsByTagName("REFNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 960) '995)
                MyGraphics.DrawString("PO    #: " & MyXML.GetElementsByTagName("PONUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 990) '1040)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 620, 950)
                '  MyGraphics.DrawString((i + 1) & " of " & MyXML.GetElementsByTagName("TRACKINGNUMBER").Count, MyHeaderFont, New SolidBrush(Color.Bl'ack), 620, 950)

                MyGraphics.DrawString(MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 620, 1010)
                Try

                    Try

                        Dim imgzip As System.Drawing.Bitmap = Nothing
                        imgzip = Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText, 2, True)
                        Dim bar As New BarcodeLib.Barcode.Linear.Linear
                        bar.Data = MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText
                        bar.ShowText = False
                        ' bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                        Try
                            If MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText.ToString().Length > 6 Then
                                bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128A
                            Else
                                bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                            End If
                        Catch ex As Exception
                            bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                        End Try

                        MyGraphics.DrawImage(bar.drawBarcode(), 200, 1020, 300, 100)
                        ' MyGraphics.DrawImage(imgzip, 200, 1050, 300, 70)

                        Dim hufont As New Font("Arial Narrow", 33, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)


                        MyGraphics.DrawString(MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText, hufont, New SolidBrush(Color.Black), 270, 1110)

                    Catch ex As Exception

                    End Try
                Catch ex As Exception

                End Try
                ' MyGraphics.DrawString("[" & MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText & "]", MyMediumFont, New SolidBrush(Color.Black), 400, 1070)
                Try


                    For pwi As Integer = 0 To MyXML.GetElementsByTagName("PWC").Count - 1

                        Dim sxml As New XmlDocument
                        sxml.LoadXml("<PWC>" & MyXML.GetElementsByTagName("PWC")(pwi).InnerXml & "</PWC>")
                        If sxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                            If sxml.GetElementsByTagName("FONT").Count > 0 Then
                                If sxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Pixel)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Pixel)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Pixel)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Pixel)
                                End If
                            End If

                            MyGraphics.DrawString(sxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(sxml.GetElementsByTagName("X")(0).InnerText), Val(sxml.GetElementsByTagName("Y")(0).InnerText))

                        ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                            Dim pwBrush As New SolidBrush(Color.Black)
                            Dim pwpen As New Pen(pwBrush, Val(sxml.GetElementsByTagName("SIZE")(0).InnerText))

                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)

                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("X1")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("Y1")(0).InnerText)

                            MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                        ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then



                            Dim imgzip As System.Drawing.Bitmap = Nothing
                            imgzip = Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                            MyGraphics.DrawImage(imgzip, px, py, px1, py1)







                        End If







                    Next



                Catch ex As Exception

                End Try
                MyGraphics.Flush()

                '  Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText & ".gif"
                Dim strExportFile As String = ""
                Try
                    strExportFile = labelpath & MyXML.GetElementsByTagName("FILENAME")(i).InnerText & ".gif"
                Catch ex As Exception
                    strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText & ".gif"
                End Try
                Try

                    Dim fi As New FileInfo(strExportFile)
                    If fi.Exists Then
                        'strExportFile = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & i & ".gif"

                        fi.Delete()
                    End If
                    'File.Delete(strExportFile)
                Catch ex As Exception

                End Try
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
                Try
                    Try
                        bmpImage.Dispose()
                    Catch ex As Exception

                    End Try

                    printstr = strExportFile
                    Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                    If Not sPrinterID Is Nothing Then

                        carrier = "WACKERLTL"
                        Try
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                            Try
                                If globalprinter <> "" Then
                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                Else
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                End If
                            Catch ex As Exception

                            End Try
                            PrintDocument2.Print()


                            'If File.Exists(printstr) Then
                            '    File.Delete(printstr)
                            'End If
                        Catch ex As Exception
                            PrintDocument2.Dispose()
                        End Try
                    End If
                Catch ex As Exception
                    PrintDocument2.Dispose()
                End Try
                PrintDocument2.Dispose()
            Catch ex As Exception
                Dim sReplyXML As String
                sReplyXML = "<WACKERLTLReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                sReplyXML = sReplyXML & "</WACKERLTLReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()

            End Try
        Next
        Try
            Dim sReplyXML As String
            sReplyXML = "<WACKERLTLReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
            sReplyXML = sReplyXML & "</WACKERLTLReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
        Catch ex As Exception

        End Try

    End Sub
    Public Sub PrintGenLabel(ByVal strxml As String, ByVal tar As String)

        Dim response As String = "Shipment Processed Successfully"
        Try
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try
            MyXML.LoadXml(strxml)
            'Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
            Dim strExportFile As String = ""
            Try
                strExportFile = labelpath & MyXML.GetElementsByTagName("FILENAME")(0).InnerText & ".gif"
            Catch ex As Exception
                strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
            End Try
            Try

                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Try
            printlength = MyXML.GetElementsByTagName("LABELLENGTH")(0).InnerText
        Catch ex As Exception
            printlength = 610
        End Try

        For i As Integer = 0 To MyXML.GetElementsByTagName("TRACKINGNUMBER").Count - 1
            Try
                Dim img As System.Drawing.Bitmap = Nothing
                img = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, 2, True), System.Drawing.Bitmap)
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                Dim MySmallFont As New Font("Arial Narrow", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont As New Font("Arial Narrow", 32, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFont As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFont As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1160))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)

                ' MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1159))
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)

                Try

                    Try
                        MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 510, 30)
                    Catch ex As Exception
                        MyGraphics.DrawString("Ship Date: " & Now.Month & " / " & Now.Day & " / " & Now.Year, MyMediumFont, New SolidBrush(Color.Black), 510, 30)
                    End Try


                Catch ex As Exception
                    MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 520, 30)
                End Try

                Dim MyHeaderFontW As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


                Try
                    MyGraphics.DrawString("Weight: " & MyXML.GetElementsByTagName("WEIGHT")(i).InnerText, MyHeaderFontW, New SolidBrush(Color.Black), 520, 60)
                Catch ex As Exception

                End Try



                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)
                Catch ex As Exception

                End Try


                Dim fy As Integer = 50

                Try
                    If MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try


                Try
                    If MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try


                Try
                    If MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try
                'Try
                '    If MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText <> "" Then
                '        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                '        fy = fy + 30
                '    End If
                'Catch ex As Exception
                'End Try
                Try
                    If MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try




                MyGraphics.DrawString("SHIP TO: ", MyHeaderFont, New SolidBrush(Color.Black), 15, 210)
                ' MyGraphics.DrawString("TO:", MyHeaderFont, New SolidBrush(Color.Black), 50, 240)

                Try
                    If MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 510, 200)
                    End If

                Catch ex As Exception
                End Try

                fy = 240

                Try
                    If MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try



                Try
                    If MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText = "" And MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText = "" And MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText = "" Then
                        Try
                            If MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText <> "" Then
                                MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, fy)
                                fy = fy + 40
                            End If
                        Catch ex As Exception
                        End Try
                    Else
                        Try
                            If MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText <> "" Then
                                MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText & "  " & MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, fy)
                                fy = fy + 40
                            End If
                        Catch esx As Exception
                        End Try
                    End If

                Catch esx As Exception
                End Try











                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 50)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 80)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 110)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 140)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 170)

                'MyGraphics.DrawString("SHIP TO:", MyHeaderFont, New SolidBrush(Color.Black), 15, 200)
                '' MyGraphics.DrawString("TO:", MyHeaderFont, New SolidBrush(Color.Black), 50, 240)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 200)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 240)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 280)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 320)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 360)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 400)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 440)
                Dim r As New Rectangle(5, 485, 790, 13)
                Dim b As Brush = Brushes.Black
                MyGraphics.FillRectangle(b, r)
                MyGraphics.FillRectangle(Brushes.Black, r)




                Try
                    If MyXML.GetElementsByTagName("CARRIERFONT").Count > 0 Then
                        Try
                            MyLargeFont = New Font("Arial Narrow", MyXML.GetElementsByTagName("CARRIERFONT")(0).InnerText, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                            MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)
                        Catch ex As Exception
                        End Try
                        MyLargeFont = New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Else
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)
                    End If


                Catch ex As Exception
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)
                End Try

                Try
                    If MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText.ToString().Trim() = "" Then

                    Else
                        MyGraphics.DrawString("BROKER CARRIER NAME: " & MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, 575)
                    End If
                Catch ex As Exception
                End Try
                MyGraphics.DrawImage(img, 100, 630, 570, 180)
                Try
                    If MyXML.GetElementsByTagName("DISPLAYBARCODE").Count > 0 Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("DISPLAYBARCODE")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                    Else
                        MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                    End If
                Catch ex As Exception
                    MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                End Try

                r = New Rectangle(5, 910, 790, 13)
                MyGraphics.FillRectangle(b, r)
                MyGraphics.FillRectangle(Brushes.Black, r)

                MyGraphics.DrawString("Order #: " & MyXML.GetElementsByTagName("ORDERNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 930)
                MyGraphics.DrawString("Shipment   #: " & MyXML.GetElementsByTagName("REFNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 960) '995)
                MyGraphics.DrawString("PO    #: " & MyXML.GetElementsByTagName("PONUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 990) '1040)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 620, 950)
                '  MyGraphics.DrawString((i + 1) & " of " & MyXML.GetElementsByTagName("TRACKINGNUMBER").Count, MyHeaderFont, New SolidBrush(Color.Bl'ack), 620, 950)

                MyGraphics.DrawString(MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 620, 1010)
                Try

                    Try

                        Dim imgzip As System.Drawing.Bitmap = Nothing
                        imgzip = Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText, 2, True)
                        Dim bar As New BarcodeLib.Barcode.Linear.Linear
                        bar.Data = MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText
                        bar.ShowText = False
                        ' bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                        Try
                            If MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText.ToString().Length > 6 Then
                                bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128A
                            Else
                                bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                            End If
                        Catch ex As Exception
                            bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                        End Try

                        MyGraphics.DrawImage(bar.drawBarcode(), 200, 1020, 300, 100)
                        ' MyGraphics.DrawImage(imgzip, 200, 1050, 300, 70)

                        Dim hufont As New Font("Arial Narrow", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


                        MyGraphics.DrawString(MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText, hufont, New SolidBrush(Color.Black), 270, 1110)

                    Catch ex As Exception

                    End Try
                Catch ex As Exception

                End Try
                ' MyGraphics.DrawString("[" & MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText & "]", MyMediumFont, New SolidBrush(Color.Black), 400, 1070)
                Try


                    For pwi As Integer = 0 To MyXML.GetElementsByTagName("PWC").Count - 1

                        Dim sxml As New XmlDocument
                        sxml.LoadXml("<PWC>" & MyXML.GetElementsByTagName("PWC")(pwi).InnerXml & "</PWC>")
                        If sxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                            If sxml.GetElementsByTagName("FONT").Count > 0 Then
                                If sxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                                End If
                            End If

                            MyGraphics.DrawString(sxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(sxml.GetElementsByTagName("X")(0).InnerText), Val(sxml.GetElementsByTagName("Y")(0).InnerText))

                        ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                            Dim pwBrush As New SolidBrush(Color.Black)
                            Dim pwpen As New Pen(pwBrush, Val(sxml.GetElementsByTagName("SIZE")(0).InnerText))

                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)

                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("X1")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("Y1")(0).InnerText)

                            MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                        ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then



                            Dim imgzip As System.Drawing.Bitmap = Nothing
                            imgzip = Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                            MyGraphics.DrawImage(imgzip, px, py, px1, py1)







                        End If







                    Next



                Catch ex As Exception

                End Try
                MyGraphics.Flush()

                '  Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText & ".gif"
                Dim strExportFile As String = ""
                Try
                    strExportFile = labelpath & MyXML.GetElementsByTagName("FILENAME")(i).InnerText & ".gif"
                Catch ex As Exception
                    strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText & ".gif"
                End Try
                Try

                    Dim fi As New FileInfo(strExportFile)
                    If fi.Exists Then
                        'strExportFile = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & i & ".gif"

                        fi.Delete()
                    End If
                    'File.Delete(strExportFile)
                Catch ex As Exception

                End Try
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
                Try
                    Try
                        bmpImage.Dispose()
                    Catch ex As Exception

                    End Try

                    printstr = strExportFile
                    Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                    If Not sPrinterID Is Nothing Then

                        carrier = "WACKERLTL"
                        Try
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                            Try
                                If globalprinter <> "" Then
                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                Else
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                End If
                            Catch ex As Exception

                            End Try
                            PrintDocument2.Print()


                            'If File.Exists(printstr) Then
                            '    File.Delete(printstr)
                            'End If
                        Catch ex As Exception
                            PrintDocument2.Dispose()
                        End Try
                    End If
                Catch ex As Exception
                    PrintDocument2.Dispose()
                End Try
                PrintDocument2.Dispose()
            Catch ex As Exception
                Dim sReplyXML As String
                sReplyXML = "<WACKERLTLReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                sReplyXML = sReplyXML & "</WACKERLTLReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()

            End Try
        Next
        Try
            Dim sReplyXML As String
            sReplyXML = "<WACKERLTLReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
            sReplyXML = sReplyXML & "</WACKERLTLReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
        Catch ex As Exception

        End Try

    End Sub

    'Public Sub PrintGenLabel(ByVal strxml As String, ByVal tar As String)

    '    Dim response As String = "Shipment Processed Successfully"
    '    Try
    '        Try
    '            AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
    '        Catch ex As Exception

    '        End Try
    '        MyXML.LoadXml(strxml)
    '        'Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
    '        Dim strExportFile As String = ""
    '        Try
    '            strExportFile = labelpath & MyXML.GetElementsByTagName("FILENAME")(0).InnerText & ".gif"
    '        Catch ex As Exception
    '            strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
    '        End Try
    '        Try

    '            Dim fi As New FileInfo(strExportFile)
    '            If fi.Exists Then
    '                fi.Delete()
    '            End If

    '        Catch ex As Exception

    '        End Try
    '    Catch ex As Exception

    '    End Try
    '    Try
    '        printlength = MyXML.GetElementsByTagName("LABELLENGTH")(0).InnerText
    '    Catch ex As Exception
    '        printlength = 610
    '    End Try

    '    For i As Integer = 0 To MyXML.GetElementsByTagName("TRACKINGNUMBER").Count - 1
    '        Try
    '            Dim img As System.Drawing.Bitmap = Nothing
    '            img = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, 2, True), System.Drawing.Bitmap)
    '            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
    '            Dim MySmallFont As New Font("Arial Narrow", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '            Dim MyMediumFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '            Dim MyLargeFont As New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim MyHeaderFont As New Font("Arial Narrow", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim MyFont As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

    '            Dim MyGraphics As Graphics = Nothing
    '            MyGraphics = Graphics.FromImage(bmpImage)
    '            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1160))
    '            MyGraphics = Graphics.FromImage(bmpImage)
    '            MyGraphics.Clear(Color.White)

    '            ' MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1159))
    '            MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)

    '            Try

    '                Try
    '                    MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 510, 30)
    '                Catch ex As Exception
    '                    MyGraphics.DrawString("Ship Date: " & Now.Month & " / " & Now.Day & " / " & Now.Year, MyMediumFont, New SolidBrush(Color.Black), 510, 30)
    '                End Try


    '            Catch ex As Exception
    '                MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 520, 30)
    '            End Try

    '            Dim MyHeaderFontW As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


    '            Try
    '                MyGraphics.DrawString("Weight: " & MyXML.GetElementsByTagName("WEIGHT")(i).InnerText, MyHeaderFontW, New SolidBrush(Color.Black), 520, 60)
    '            Catch ex As Exception

    '            End Try



    '            Try
    '                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)
    '            Catch ex As Exception

    '            End Try


    '            Dim fy As Integer = 50

    '            Try
    '                If MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText <> "" Then
    '                    MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
    '                    fy = fy + 30
    '                End If
    '            Catch ex As Exception
    '            End Try


    '            Try
    '                If MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText <> "" Then
    '                    MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
    '                    fy = fy + 30
    '                End If
    '            Catch ex As Exception
    '            End Try


    '            Try
    '                If MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText <> "" Then
    '                    MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
    '                    fy = fy + 30
    '                End If
    '            Catch ex As Exception
    '            End Try

    '            Try
    '                If MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText <> "" Then
    '                    MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
    '                    fy = fy + 30
    '                End If
    '            Catch ex As Exception
    '            End Try
    '            'Try
    '            '    If MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText <> "" Then
    '            '        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
    '            '        fy = fy + 30
    '            '    End If
    '            'Catch ex As Exception
    '            'End Try
    '            Try
    '                If MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText <> "" Then
    '                    MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
    '                    fy = fy + 30
    '                End If
    '            Catch ex As Exception
    '            End Try




    '            MyGraphics.DrawString("SHIP TO: ", MyHeaderFont, New SolidBrush(Color.Black), 15, 210)
    '            ' MyGraphics.DrawString("TO:", MyHeaderFont, New SolidBrush(Color.Black), 50, 240)

    '            Try
    '                If MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText <> "" Then
    '                    MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 510, 200)
    '                End If

    '            Catch ex As Exception
    '            End Try

    '            fy = 240

    '            Try
    '                If MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText <> "" Then
    '                    MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
    '                    fy = fy + 40
    '                End If
    '            Catch esx As Exception
    '            End Try

    '            Try
    '                If MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText <> "" Then
    '                    MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
    '                    fy = fy + 40
    '                End If
    '            Catch esx As Exception
    '            End Try

    '            Try
    '                If MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText <> "" Then
    '                    MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
    '                    fy = fy + 40
    '                End If
    '            Catch esx As Exception
    '            End Try

    '            Try
    '                If MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText <> "" Then
    '                    MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
    '                    fy = fy + 40
    '                End If
    '            Catch esx As Exception
    '            End Try



    '            Try
    '                If MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText = "" And MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText = "" And MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText = "" Then
    '                    Try
    '                        If MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText <> "" Then
    '                            MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
    '                            fy = fy + 40
    '                        End If
    '                    Catch ex As Exception
    '                    End Try
    '                Else
    '                    Try
    '                        If MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText <> "" Then
    '                            MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText & "  " & MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
    '                            fy = fy + 40
    '                        End If
    '                    Catch esx As Exception
    '                    End Try
    '                End If

    '            Catch esx As Exception
    '            End Try











    '            'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 50)
    '            'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 80)
    '            'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 110)
    '            'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 140)
    '            'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 170)

    '            'MyGraphics.DrawString("SHIP TO:", MyHeaderFont, New SolidBrush(Color.Black), 15, 200)
    '            '' MyGraphics.DrawString("TO:", MyHeaderFont, New SolidBrush(Color.Black), 50, 240)
    '            'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 200)
    '            'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 240)
    '            'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 280)
    '            'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 320)
    '            'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 360)
    '            'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 400)
    '            'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 440)
    '            Dim r As New Rectangle(5, 485, 790, 13)
    '            Dim b As Brush = Brushes.Black
    '            MyGraphics.FillRectangle(b, r)
    '            MyGraphics.FillRectangle(Brushes.Black, r)




    '            Try
    '                If MyXML.GetElementsByTagName("CARRIERFONT").Count > 0 Then
    '                    Try
    '                        MyLargeFont = New Font("Arial Narrow", MyXML.GetElementsByTagName("CARRIERFONT")(0).InnerText, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '                        MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)
    '                    Catch ex As Exception
    '                    End Try
    '                    MyLargeFont = New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '                Else
    '                    MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)
    '                End If


    '            Catch ex As Exception
    '                MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)
    '            End Try

    '            Try
    '                If MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText.ToString().Trim() = "" Then

    '                Else
    '                    MyGraphics.DrawString("BROKER CARRIER NAME: " & MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, 575)
    '                End If
    '            Catch ex As Exception
    '            End Try
    '            MyGraphics.DrawImage(img, 100, 630, 570, 180)
    '            Try
    '                If MyXML.GetElementsByTagName("DISPLAYBARCODE").Count > 0 Then
    '                    MyGraphics.DrawString(MyXML.GetElementsByTagName("DISPLAYBARCODE")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
    '                Else
    '                    MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
    '                End If
    '            Catch ex As Exception
    '                MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
    '            End Try

    '            r = New Rectangle(5, 910, 790, 13)
    '            MyGraphics.FillRectangle(b, r)
    '            MyGraphics.FillRectangle(Brushes.Black, r)

    '            MyGraphics.DrawString("Order #: " & MyXML.GetElementsByTagName("ORDERNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 930)
    '            MyGraphics.DrawString("Shipment   #: " & MyXML.GetElementsByTagName("REFNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 960) '995)
    '            MyGraphics.DrawString("PO    #: " & MyXML.GetElementsByTagName("PONUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 990) '1040)
    '            MyGraphics.DrawString(MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 620, 950)
    '            '  MyGraphics.DrawString((i + 1) & " of " & MyXML.GetElementsByTagName("TRACKINGNUMBER").Count, MyHeaderFont, New SolidBrush(Color.Bl'ack), 620, 950)

    '            MyGraphics.DrawString(MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 620, 1010)
    '            Try

    '                Try

    '                    Dim imgzip As System.Drawing.Bitmap = Nothing
    '                    imgzip = Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText, 2, True)
    '                    Dim bar As New BarcodeLib.Barcode.Linear.Linear
    '                    bar.Data = MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText
    '                    bar.ShowText = False
    '                    ' bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
    '                    Try
    '                        If MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText.ToString().Length > 6 Then
    '                            bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128A
    '                        Else
    '                            bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
    '                        End If
    '                    Catch ex As Exception
    '                        bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
    '                    End Try

    '                    MyGraphics.DrawImage(bar.drawBarcode(), 200, 1020, 300, 100)
    '                    ' MyGraphics.DrawImage(imgzip, 200, 1050, 300, 70)

    '                    Dim hufont As New Font("Arial Narrow", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


    '                    MyGraphics.DrawString(MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText, hufont, New SolidBrush(Color.Black), 270, 1110)

    '                Catch ex As Exception

    '                End Try
    '            Catch ex As Exception

    '            End Try
    '            ' MyGraphics.DrawString("[" & MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText & "]", MyMediumFont, New SolidBrush(Color.Black), 400, 1070)
    '            Try


    '                For pwi As Integer = 0 To MyXML.GetElementsByTagName("PWC").Count - 1

    '                    Dim sxml As New XmlDocument
    '                    sxml.LoadXml("<PWC>" & MyXML.GetElementsByTagName("PWC")(pwi).InnerXml & "</PWC>")
    '                    If sxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

    '                        If sxml.GetElementsByTagName("FONT").Count > 0 Then
    '                            If sxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
    '                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
    '                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
    '                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
    '                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
    '                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
    '                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
    '                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
    '                            End If
    '                        End If

    '                        MyGraphics.DrawString(sxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(sxml.GetElementsByTagName("X")(0).InnerText), Val(sxml.GetElementsByTagName("Y")(0).InnerText))

    '                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
    '                        Dim pwBrush As New SolidBrush(Color.Black)
    '                        Dim pwpen As New Pen(pwBrush, Val(sxml.GetElementsByTagName("SIZE")(0).InnerText))

    '                        Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
    '                        Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)

    '                        Dim px1 As Integer = Val(sxml.GetElementsByTagName("X1")(0).InnerText)
    '                        Dim py1 As Integer = Val(sxml.GetElementsByTagName("Y1")(0).InnerText)

    '                        MyGraphics.DrawLine(pwpen, px, py, px1, py1)

    '                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then



    '                        Dim imgzip As System.Drawing.Bitmap = Nothing
    '                        imgzip = Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
    '                        Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
    '                        Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
    '                        Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
    '                        Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
    '                        MyGraphics.DrawImage(imgzip, px, py, px1, py1)







    '                    End If







    '                Next



    '            Catch ex As Exception

    '            End Try
    '            MyGraphics.Flush()

    '            '  Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText & ".gif"
    '            Dim strExportFile As String = ""
    '            Try
    '                strExportFile = labelpath & MyXML.GetElementsByTagName("FILENAME")(i).InnerText & ".gif"
    '            Catch ex As Exception
    '                strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText & ".gif"
    '            End Try
    '            Try

    '                Dim fi As New FileInfo(strExportFile)
    '                If fi.Exists Then
    '                    'strExportFile = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & i & ".gif"

    '                    fi.Delete()
    '                End If
    '                'File.Delete(strExportFile)
    '            Catch ex As Exception

    '            End Try
    '            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
    '            Try
    '                Try
    '                    bmpImage.Dispose()
    '                Catch ex As Exception

    '                End Try

    '                printstr = strExportFile
    '                Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
    '                If Not sPrinterID Is Nothing Then

    '                    carrier = "WACKERLTL"
    '                    Try
    '                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
    '                        PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
    '                        PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
    '                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
    '                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID

    '                        Try
    '                            If globalprinter <> "" Then
    '                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
    '                            Else
    '                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
    '                            End If
    '                        Catch ex As Exception

    '                        End Try
    '                        PrintDocument2.Print()


    '                        'If File.Exists(printstr) Then
    '                        '    File.Delete(printstr)
    '                        'End If
    '                    Catch ex As Exception
    '                        PrintDocument2.Dispose()
    '                    End Try
    '                End If
    '            Catch ex As Exception
    '                PrintDocument2.Dispose()
    '            End Try
    '            PrintDocument2.Dispose()
    '        Catch ex As Exception
    '            Dim sReplyXML As String
    '            sReplyXML = "<WACKERLTLReply>" & vbCrLf
    '            sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
    '            sReplyXML = sReplyXML & "</WACKERLTLReply>"
    '            Dim fso, outputFile
    '            fso = CreateObject("Scripting.FileSystemObject")
    '            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
    '            outputFile.Write(sReplyXML)
    '            outputFile.close()

    '        End Try
    '    Next
    '    Try
    '        Dim sReplyXML As String
    '        sReplyXML = "<WACKERLTLReply>" & vbCrLf
    '        sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
    '        sReplyXML = sReplyXML & "</WACKERLTLReply>"
    '        Dim fso, outputFile
    '        fso = CreateObject("Scripting.FileSystemObject")
    '        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
    '        outputFile.Write(sReplyXML)
    '        outputFile.close()
    '    Catch ex As Exception

    '    End Try

    'End Sub

    Public Sub PrintGenLabel_New(ByVal strxml As String, ByVal tar As String)

        Dim response As String = "Shipment Processed Successfully"
        Try
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try
            MyXML.LoadXml(strxml)
            Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
            Try

                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Try
            printlength = MyXML.GetElementsByTagName("LABELLENGTH")(0).InnerText
        Catch ex As Exception
            printlength = 610
        End Try

        For i As Integer = 0 To MyXML.GetElementsByTagName("TRACKINGNUMBER").Count - 1
            Try
                Dim img As System.Drawing.Bitmap = Nothing
                img = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, 2, True), System.Drawing.Bitmap)
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                Dim MySmallFont As New Font("Arial Narrow", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont As New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFont As New Font("Arial Narrow", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFont As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1160))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)

                ' MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1159))
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)

                Try

                    Try
                        MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 510, 30)
                    Catch ex As Exception
                        MyGraphics.DrawString("Ship Date: " & Now.Month & " / " & Now.Day & " / " & Now.Year, MyMediumFont, New SolidBrush(Color.Black), 510, 30)
                    End Try


                Catch ex As Exception
                    MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 520, 30)
                End Try

                Dim MyHeaderFontW As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


                Try
                    MyGraphics.DrawString("Weight: " & MyXML.GetElementsByTagName("WEIGHT")(i).InnerText, MyHeaderFontW, New SolidBrush(Color.Black), 520, 60)
                Catch ex As Exception

                End Try



                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)
                Catch ex As Exception

                End Try


                Dim fy As Integer = 50

                Try
                    If MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try


                Try
                    If MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try


                Try
                    If MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, fy)
                        fy = fy + 30
                    End If
                Catch ex As Exception
                End Try




                MyGraphics.DrawString("SHIP TO: ", MyHeaderFont, New SolidBrush(Color.Black), 15, 185)
                ' MyGraphics.DrawString("TO:", MyHeaderFont, New SolidBrush(Color.Black), 50, 240)


                fy = 185

                Try
                    If MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText <> "" Then
                        MyGraphics.DrawString("  " & MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                        fy = fy + 40
                    End If
                Catch esx As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, fy)
                        fy = fy + 40
                    End If

                Catch ex As Exception
                End Try

                fy = fy + 5

                MyGraphics.DrawString("special Instructions: ", MyHeaderFont, New SolidBrush(Color.Black), 15, fy)
                fy = fy + 40

                Dim ValueService_NodeList As System.Xml.XmlNodeList = Nothing
                ValueService_NodeList = MyXML.GetElementsByTagName("ValueService")
                Dim errormessage As [String] = ""
                If ValueService_NodeList.Count > 0 Then
                    For j As Integer = 0 To ValueService_NodeList.Count - 1
                        If j = 0 Or j = 2 Or j = 4 Then
                            MyGraphics.DrawString(ValueService_NodeList(j).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 50, fy)
                            If j = 4 Then
                                fy = fy + 40
                            End If
                        Else
                            MyGraphics.DrawString(ValueService_NodeList(j).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 400, fy)
                            fy = fy + 40
                        End If

                    Next
                End If


                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 50)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 80)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 110)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 140)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 170)

                'MyGraphics.DrawString("SHIP TO:", MyHeaderFont, New SolidBrush(Color.Black), 15, 200)
                '' MyGraphics.DrawString("TO:", MyHeaderFont, New SolidBrush(Color.Black), 50, 240)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 200)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 240)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 280)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 320)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 360)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 400)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 440)
                Dim r As New Rectangle(5, fy + 10, 790, 13)
                Dim b As Brush = Brushes.Black
                MyGraphics.FillRectangle(b, r)
                MyGraphics.FillRectangle(Brushes.Black, r)




                Try
                    If MyXML.GetElementsByTagName("CARRIERFONT").Count > 0 Then
                        Try
                            MyLargeFont = New Font("Arial Narrow", MyXML.GetElementsByTagName("CARRIERFONT")(0).InnerText, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                            MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, fy + 25)
                        Catch ex As Exception
                        End Try
                        MyLargeFont = New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Else
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, fy + 25)
                    End If


                Catch ex As Exception
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, fy + 25)
                End Try

                Try
                    If MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText.ToString().Trim() = "" Then

                    Else
                        MyGraphics.DrawString("BROKER CARRIER NAME: " & MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 250, fy + 25)
                    End If
                Catch ex As Exception
                End Try
                MyGraphics.DrawImage(img, 100, fy + 85, 600, 180)
                Try
                    If MyXML.GetElementsByTagName("DISPLAYBARCODE").Count > 0 Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("DISPLAYBARCODE")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 865)
                    Else
                        MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 865)
                    End If
                Catch ex As Exception
                    MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 865)
                End Try

                r = New Rectangle(5, 910, 790, 13)
                MyGraphics.FillRectangle(b, r)
                MyGraphics.FillRectangle(Brushes.Black, r)

                MyGraphics.DrawString("Order #: " & MyXML.GetElementsByTagName("ORDERNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 930)
                MyGraphics.DrawString("Shipment   #: " & MyXML.GetElementsByTagName("REFNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 960) '995)
                MyGraphics.DrawString("PO    #: " & MyXML.GetElementsByTagName("PONUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 990) '1040)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 620, 950)
                '  MyGraphics.DrawString((i + 1) & " of " & MyXML.GetElementsByTagName("TRACKINGNUMBER").Count, MyHeaderFont, New SolidBrush(Color.Bl'ack), 620, 950)

                MyGraphics.DrawString(MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 620, 1010)
                Try

                    Try

                        Dim imgzip As System.Drawing.Bitmap = Nothing
                        imgzip = Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText, 2, True)
                        Dim bar As New BarcodeLib.Barcode.Linear.Linear
                        bar.Data = MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText
                        bar.ShowText = False
                        bar.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C

                        MyGraphics.DrawImage(bar.drawBarcode(), 200, 1020, 300, 100)
                        ' MyGraphics.DrawImage(imgzip, 200, 1050, 300, 70)

                        Dim hufont As New Font("Arial Narrow", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


                        MyGraphics.DrawString(MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText, hufont, New SolidBrush(Color.Black), 270, 1110)

                    Catch ex As Exception

                    End Try
                Catch ex As Exception

                End Try
                ' MyGraphics.DrawString("[" & MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText & "]", MyMediumFont, New SolidBrush(Color.Black), 400, 1070)
                Try


                    For pwi As Integer = 0 To MyXML.GetElementsByTagName("PWC").Count - 1

                        Dim sxml As New XmlDocument
                        sxml.LoadXml("<PWC>" & MyXML.GetElementsByTagName("PWC")(pwi).InnerXml & "</PWC>")
                        If sxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                            If sxml.GetElementsByTagName("FONT").Count > 0 Then
                                If sxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                                End If
                            End If

                            MyGraphics.DrawString(sxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(sxml.GetElementsByTagName("X")(0).InnerText), Val(sxml.GetElementsByTagName("Y")(0).InnerText))

                        ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                            Dim pwBrush As New SolidBrush(Color.Black)
                            Dim pwpen As New Pen(pwBrush, Val(sxml.GetElementsByTagName("SIZE")(0).InnerText))

                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)

                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("X1")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("Y1")(0).InnerText)

                            MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                        ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then



                            Dim imgzip As System.Drawing.Bitmap = Nothing
                            imgzip = Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                            MyGraphics.DrawImage(imgzip, px, py, px1, py1)







                        End If







                    Next



                Catch ex As Exception

                End Try
                MyGraphics.Flush()

                Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(i).InnerText & ".gif"
                Try

                    Dim fi As New FileInfo(strExportFile)
                    If fi.Exists Then
                        'strExportFile = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & i & ".gif"

                        fi.Delete()
                    End If
                    'File.Delete(strExportFile)
                Catch ex As Exception

                End Try
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
                Try
                    Try
                        bmpImage.Dispose()
                    Catch ex As Exception

                    End Try

                    printstr = strExportFile
                    Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                    If Not sPrinterID Is Nothing Then

                        carrier = "WACKERLTL"
                        Try
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                            Try
                                If globalprinter <> "" Then
                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                Else
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                End If
                            Catch ex As Exception

                            End Try
                            PrintDocument2.Print()


                            'If File.Exists(printstr) Then
                            '    File.Delete(printstr)
                            'End If
                        Catch ex As Exception
                            PrintDocument2.Dispose()
                        End Try
                    End If
                Catch ex As Exception
                    PrintDocument2.Dispose()
                End Try
                PrintDocument2.Dispose()
            Catch ex As Exception
                Dim sReplyXML As String
                sReplyXML = "<WACKERLTLReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                sReplyXML = sReplyXML & "</WACKERLTLReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()

            End Try
        Next
        Try
            Dim sReplyXML As String
            sReplyXML = "<WACKERLTLReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
            sReplyXML = sReplyXML & "</WACKERLTLReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
        Catch ex As Exception

        End Try

    End Sub

    Public Sub PrintUSPSGenLabel(ByVal strxml As String, ByVal tar As String)

        Dim response As String = "Shipment Processed Successfully"
        Try
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try
            MyXML.LoadXml(strxml)
            Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
            Try

                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try

        For i As Integer = 0 To MyXML.GetElementsByTagName("REFNUMBER").Count - 1
            Try
                'Dim img As System.Drawing.Bitmap = Nothing
                'img = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("REFNUMBER")(i).InnerText, 2, True), System.Drawing.Bitmap)
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                Dim MySmallFont As New Font("Arial Narrow", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont As New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFont As New Font("Arial Narrow", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFont As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1160))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)

                ' MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1159))
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)

                Try

                    Try
                        MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 520, 30)
                    Catch ex As Exception
                        MyGraphics.DrawString("Ship Date: " & Now.Month & " / " & Now.Day & " / " & Now.Year, MyMediumFont, New SolidBrush(Color.Black), 520, 30)
                    End Try


                Catch ex As Exception
                    MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 520, 30)
                End Try

                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)
                Catch ex As Exception

                End Try


                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 50)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 80)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 110)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 140)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 170)

                MyGraphics.DrawString("SHIP ", MyHeaderFont, New SolidBrush(Color.Black), 30, 200)
                MyGraphics.DrawString("TO:", MyHeaderFont, New SolidBrush(Color.Black), 50, 240)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 200)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 240)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 280)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 320)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 360)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 400)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 440)
                Dim r As New Rectangle(5, 485, 790, 13)
                Dim b As Brush = Brushes.Black
                MyGraphics.FillRectangle(b, r)
                MyGraphics.FillRectangle(Brushes.Black, r)


                MyGraphics.DrawString("Order #: " & MyXML.GetElementsByTagName("ORDERNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 500)
                MyGraphics.DrawString("Shipment   #: " & MyXML.GetElementsByTagName("REFNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 530)
                MyGraphics.DrawString("PO    #: " & MyXML.GetElementsByTagName("PONUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 560)


                ' MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)
                ' Try
                '     If MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText.ToString().Trim() = "" Then

                '     Else
                '         MyGraphics.DrawString("BROKER CARRIER NAME: " & MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, 575)
                '     End If
                ' Catch ex As Exception
                ' End Try
                ' MyGraphics.DrawImage(img, 100, 630, 570, 180)
                ' MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                ' r = New Rectangle(5, 910, 790, 13)
                ' MyGraphics.FillRectangle(b, r)
                ' MyGraphics.FillRectangle(Brushes.Black, r)

                'MyGraphics.DrawString(MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 620, 950)
                ' '  MyGraphics.DrawString((i + 1) & " of " & MyXML.GetElementsByTagName("TRACKINGNUMBER").Count, MyHeaderFont, New SolidBrush(Color.Bl'ack), 620, 950)

                ' MyGraphics.DrawString(MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 620, 1010)

                ' MyGraphics.DrawString("[" & MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText & "]", MyMediumFont, New SolidBrush(Color.Black), 620, 1070)
                Try


                    For pwi As Integer = 0 To MyXML.GetElementsByTagName("PWC").Count - 1

                        Dim sxml As New XmlDocument
                        sxml.LoadXml("<PWC>" & MyXML.GetElementsByTagName("PWC")(i).InnerXml & "</PWC>")
                        If sxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                            If sxml.GetElementsByTagName("FONT").Count > 0 Then
                                If sxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                                ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                    PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                                End If
                            End If

                            MyGraphics.DrawString(sxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(sxml.GetElementsByTagName("X")(0).InnerText), Val(sxml.GetElementsByTagName("Y")(0).InnerText))

                        ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                            Dim pwBrush As New SolidBrush(Color.Black)
                            Dim pwpen As New Pen(pwBrush, Val(sxml.GetElementsByTagName("SIZE")(0).InnerText))

                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)

                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("X1")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("Y1")(0).InnerText)

                            MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                        ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then



                            Dim imgzip As System.Drawing.Bitmap = Nothing
                            imgzip = Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                            MyGraphics.DrawImage(imgzip, px, py, px1, py1)







                        End If







                    Next



                Catch ex As Exception

                End Try
                MyGraphics.Flush()

                Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("REFNUMBER")(i).InnerText & ".gif"
                Try

                    Dim fi As New FileInfo(strExportFile)
                    If fi.Exists Then
                        'strExportFile = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & i & ".gif"

                        fi.Delete()
                    End If
                    'File.Delete(strExportFile)
                Catch ex As Exception

                End Try
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
                Try
                    Try
                        bmpImage.Dispose()
                    Catch ex As Exception

                    End Try

                    printstr = strExportFile
                    Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                    If Not sPrinterID Is Nothing Then

                        carrier = "WACKERLTL"
                        Try
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                            Try
                                If globalprinter <> "" Then
                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                Else
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                End If
                            Catch ex As Exception

                            End Try
                            PrintDocument2.Print()


                            'If File.Exists(printstr) Then
                            '    File.Delete(printstr)
                            'End If
                        Catch ex As Exception
                            PrintDocument2.Dispose()
                        End Try
                    End If
                Catch ex As Exception
                    PrintDocument2.Dispose()
                End Try
                PrintDocument2.Dispose()
            Catch ex As Exception
                Dim sReplyXML As String
                sReplyXML = "<WACKERLTLReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                sReplyXML = sReplyXML & "</WACKERLTLReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()

            End Try
        Next
        Try
            Dim sReplyXML As String
            sReplyXML = "<WACKERLTLReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
            sReplyXML = sReplyXML & "</WACKERLTLReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
        Catch ex As Exception

        End Try

    End Sub
    Public Sub PrintIVAGGenLabel_new(ByVal strxml As String, ByVal tar As String)

        Dim response As String = "Shipment Processed Successfully"
        Dim strExportFile As String
        Try
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try
            MyXML.LoadXml(strxml)

            Try
                strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Dim numberofcopies As Integer = 1
        Try
            numberofcopies = MyXML.GetElementsByTagName("CopiesToPrint")(0).InnerText
        Catch ex As Exception

        End Try
        Dim plant As String = ""
        Try
            plant = MyXML.GetElementsByTagName("PLANT")(0).InnerText
        Catch ex As Exception

        End Try
        For i As Integer = 0 To MyXML.GetElementsByTagName("TRACKINGNUMBER").Count - 1
            Dim packcount As Integer = 1
            Dim packnumber As String = MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText
            Try
                If plant = "3010" Or plant = "3020" Then
                    If packnumber.Contains("OF") Then
                        Dim s() As String = packnumber.Split("OF")
                        packcount = Convert.ToInt32(s(0).Trim)
                    End If
                End If

            Catch ex As Exception


            End Try
            'For j As Integer = 1 To packcount


            Try

                Dim bmpImage As System.Drawing.Bitmap
                bmpImage = New System.Drawing.Bitmap(1, 1)
                Dim MySmallFont As New Font("Uniform Pro Con Reg", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MySmallFontBold As New Font("Uniform Pro Con Bld", 19, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)

                'Create the bmpImage again with the correct size for the text and font. 
                '   bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(820, 1060))
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(820, 1160))
                ' Add the colors to the new system.Drawing.Bitmap. 
                MyGraphics = Graphics.FromImage(bmpImage)

                MyGraphics.Clear(Color.White)

                Dim myBrush As New SolidBrush(Color.Black)
                Dim myPen As New Pen(myBrush, 4)




                Dim bmpImageLogo As System.Drawing.Bitmap
                bmpImageLogo = New System.Drawing.Bitmap(1, 1)
                'MyGraphics = Graphics.FromImage(bmpImageLogo)
                'CANDULOR_Logo2014_schwarz_weiss_JPG

                Try

                    If plant = "2190" Then

                        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\Wieland.jpg")
                        MyGraphics.DrawImage(bmpImageLogo, 460, -80, 400, 350)
                    ElseIf plant = "2270" Or plant = "2271" Then
                        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\CANDULOR_Logo2014_schwarz_weiss_JPG.JPG")
                        MyGraphics.DrawImage(bmpImageLogo, 550, 20, 100, 85)

                    ElseIf plant = "2013" Then
                        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                        MyGraphics.DrawImage(bmpImageLogo, 620, 20, 160, 85)
                    ElseIf plant = "5010" Or plant = "2030" Then
                        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                        MyGraphics.DrawImage(bmpImageLogo, 620, 20, 160, 85)

                    Else
                        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                        ' MyGraphics.DrawImage(bmpImageLogo, 380, 20, 160, 85)
                        MyGraphics.DrawImage(bmpImageLogo, 580, 20, 160, 85)
                    End If
                Catch ex As Exception
                    bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif") 'IV-Logo-CMYK-pvi
                    MyGraphics.DrawImage(bmpImageLogo, 380, 20, 160, 85)









                End Try










                'MyGraphics.DrawRectangle(myPen, 10, 10, 800, 950)
                MyGraphics.DrawRectangle(myPen, 10, 10, 800, 1140)



                Try
                    If plant = "" Then
                        MyGraphics.DrawLine(Pens.Black, 560, 10, 560, 570)








                    End If

                Catch ex As Exception
                    MyGraphics.DrawLine(Pens.Black, 560, 10, 560, 570)
                End Try



                'MyGraphics.DrawLine(Pens.Black, 560, 10, 560, 570)







                'first divide line
                If plant = "" Then
                    MyGraphics.DrawLine(Pens.Black, 10, 260, 565, 260)
                Else
                    MyGraphics.DrawLine(Pens.Black, 10, 260, 810, 260)
                End If



                'Second divide line
                MyGraphics.DrawLine(Pens.Black, 10, 570, 810, 570)
                'Third divide line
                MyGraphics.DrawLine(Pens.Black, 10, 750, 810, 750)






                Dim y As Integer = 20
                Dim gap As Integer = 35
                If plant = "3010" Or plant = "3020" Then
                    MyGraphics.DrawString("Ship from:", MySmallFontBold, New SolidBrush(Color.Black), 20, y)

                Else
                    MyGraphics.DrawString("Absender / Ship from:", MySmallFontBold, New SolidBrush(Color.Black), 20, y)
                End If
                y = y + gap
                Try
                    If MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        y = y + gap
                    End If
                Catch ex As Exception






                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)


                        y = y + gap
                    End If
                Catch ex As Exception



                End Try
                Try
                    If MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText <> "" Then






                        Dim strAddress As String = (MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText)



                        MyGraphics.DrawString(strAddress, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        y = y + gap
                    End If


                Catch ex As Exception


                End Try

                Try


                    ' Dim citystatezip As String = MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText & "" & MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText



                    If MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        y = y + gap
                    End If
                Catch ex As Exception
                End Try


                Try
                    If MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)


                        y = y + gap
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText <> "" Then
                        If plant = "5010" Then
                            MyGraphics.DrawString("Phone: " & MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        Else
                            MyGraphics.DrawString("Telefon: " & MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        End If
                        y = y + gap
                    End If
                Catch ex As Exception



                End Try



                'MyGraphics.DrawString("Warenempfänger / Ship to:", MySmallFontBold, New SolidBrush(Color.Black), 20, 260)
                If plant = "5010" Then
                    MyGraphics.DrawString("Warenempfaenger / Ship to:", MySmallFontBold, New SolidBrush(Color.Black), 20, 260)
                ElseIf plant = "3010" Or plant = "3020" Then
                    MyGraphics.DrawString("Ship to:", MySmallFontBold, New SolidBrush(Color.Black), 20, 260)
                Else
                    MyGraphics.DrawString("Warenempfänger / Ship to:", MySmallFontBold, New SolidBrush(Color.Black), 20, 260)
                End If



                y = 300
                gap = 36


                Try
                    If MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)


                        y = y + gap
                    End If
                Catch ex As Exception

                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        y = y + gap
                    End If
                Catch ex As Exception
                End Try



                Try
                    If MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        y = y + gap
                    End If
                Catch ex As Exception
                End Try



                Try
                    If MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)


                        y = y + gap
                    End If
                Catch ex As Exception

                End Try



                Try
                    If MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText & "" & MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)

                        y = y + gap
                    End If
                Catch ex As Exception
                End Try

















                Try
                    If MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        y = y + gap
                    End If
                Catch ex As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)

                        y = y + gap
                    End If
                Catch ex As Exception
                End Try


                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 340)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 380)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 420)
                ''MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS3")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 505)
                ''MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS4")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 545)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText & "" & MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 460)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 500)




                'MyGraphics.DrawString("PO#:", MySmallFontBold, New SolidBrush(Color.Black), 20, 590)
                If plant = "5010" Then
                    MyGraphics.DrawString("PO:", MySmallFontBold, New SolidBrush(Color.Black), 20, 590)
                Else
                    MyGraphics.DrawString("PO#:", MySmallFontBold, New SolidBrush(Color.Black), 20, 590)
                End If
                MyGraphics.DrawString(MyXML.GetElementsByTagName("PONUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 120, 590)


                'MyGraphics.DrawString("Ref Nr.:", MySmallFontBold, New SolidBrush(Color.Black), 20, 640)
                If plant = "5010" Then
                    MyGraphics.DrawString("Ref No.:", MySmallFontBold, New SolidBrush(Color.Black), 20, 640)
                Else
                    MyGraphics.DrawString("Ref Nr.:", MySmallFontBold, New SolidBrush(Color.Black), 20, 640)
                End If
                MyGraphics.DrawString(MyXML.GetElementsByTagName("REFNUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 170, 640)












                '  MyGraphics.DrawString("COLLI:" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 510, 640)
                Try
                    If plant = "3010" Or plant = "3020" Then
                        ' MyGraphics.DrawString("PALLETS :" & j & " OF " & packcount, MySmallFontBold, New SolidBrush(Color.Black), 510, 640)
                        MyGraphics.DrawString("PALLETS :" & packcount, MySmallFontBold, New SolidBrush(Color.Black), 510, 640)
                    Else
                        MyGraphics.DrawString("COLLI:" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 510, 640)
                    End If
                Catch ex As Exception




                    MyGraphics.DrawString("COLLI:" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 510, 640)
                End Try
                'MyGraphics.DrawString("123456", MySmallFont, New SolidBrush(Color.Black), 120, 710)


                ' MyGraphics.DrawString("Reserved space:[not used in Germany]", MySmallFontBold, New SolidBrush(Color.Black), 85, 910)


                'Dim bmpImageLogo As system.Drawing.Bitmap
                'bmpImageLogo = New system.Drawing.Bitmap(1, 1)
                ''MyGraphics = Graphics.FromImage(bmpImageLogo)







                'Try

                '    If plant = "2190" Then


                '        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\Wieland.jpg")
                '        MyGraphics.DrawImage(bmpImageLogo, 460, -80, 400, 350)
                '    ElseIf plant = "2013" Then
                '        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                '        MyGraphics.DrawImage(bmpImageLogo, 620, 20, 160, 85)
                '    Else
                '        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                '        MyGraphics.DrawImage(bmpImageLogo, 380, 20, 160, 85)
                '    End If
                'Catch ex As Exception
                '    bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                '    MyGraphics.DrawImage(bmpImageLogo, 380, 20, 160, 85)
                'End Try




                '' MyGraphics.DrawImage(bmpImageLogo, 380, 20, 160, 85)

                Dim imgzip As System.Drawing.Bitmap = Nothing

                Try
                    imgzip = Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText.Substring(3, 20), 2, True)
                    'imgzip = Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, 2, True)
                Catch ex As Exception
                    imgzip = Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, 2, True)
                End Try



                If plant = "" Then

                    MyGraphics.TranslateTransform(150, 0)
                    MyGraphics.RotateTransform(270)




                    MyGraphics.DrawImage(imgzip, -560, 435, 530, 150)

                    Try
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MySmallFont, New SolidBrush(Color.Black), -505, 595)
                    Catch ex As Exception
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MySmallFont, New SolidBrush(Color.Black), -505, 595)
                    End Try



                End If






                '  Dim strExportFile As String = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("HUNO")(i).InnerText & ".gif"
                Try
                    If plant = "3010" Or plant = "3020" Then
                        ' strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & j & " OF " & packcount & ".gif"
                        strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & packcount & ".gif"
                    Else
                        strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
                    End If
                Catch ex As Exception


                    strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
                End Try
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)






                MyGraphics.Flush()

                ''Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
                Try


                    Dim fi As New FileInfo(strExportFile)
                    If fi.Exists Then
                        'strExportFile = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & i & ".gif"

                        fi.Delete()
                    End If
                    'File.Delete(strExportFile)
                Catch ex As Exception

                End Try
                'bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
                Try
                    Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(800, 1200, Nothing, System.IntPtr.Zero)
                    thimg.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
                    thimg.Dispose()
                Catch ex As Exception
                End Try
                Try
                    Try
                        bmpImage.Dispose()
                    Catch ex As Exception
                    End Try


                    printstr = strExportFile
                    Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                    If Not sPrinterID Is Nothing Then

                        carrier = "IVAG"
                        Try



                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            Try
                                PrintDocument2.PrinterSettings.Copies = numberofcopies


                            Catch ex As Exception
                            End Try
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID



                            Try
                                If globalprinter <> "" Then
                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                Else
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                End If
                            Catch ex As Exception

                            End Try
                            PrintDocument2.Print()


                            'If File.Exists(printstr) Then
                            '    File.Delete(printstr)


                            'End If
                        Catch ex As Exception
                            PrintDocument2.Dispose()


                        End Try
                    End If
                Catch ex As Exception
                    PrintDocument2.Dispose()
                End Try
                PrintDocument2.Dispose()



            Catch ex As Exception
                Dim sReplyXML As String
                sReplyXML = "<WACKERLTLReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                sReplyXML = sReplyXML & "</WACKERLTLReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()


            End Try
            ' Next
        Next
        Try
            Dim sReplyXML As String
            sReplyXML = "<WACKERLTLReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
            sReplyXML = sReplyXML & "</WACKERLTLReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
        Catch ex As Exception

        End Try

    End Sub



    Public Sub PrintIVAGGenLabel(ByVal strxml As String, ByVal tar As String)

        Dim response As String = "Shipment Processed Successfully"
        Dim strExportFile As String
        Try
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try
            MyXML.LoadXml(strxml)

            Try
                strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Dim numberofcopies As Integer = 1
        Try
            numberofcopies = MyXML.GetElementsByTagName("CopiesToPrint")(0).InnerText
        Catch ex As Exception

        End Try
        Dim plant As String = ""
        Try
            plant = MyXML.GetElementsByTagName("PLANT")(0).InnerText
        Catch ex As Exception

        End Try
        For i As Integer = 0 To MyXML.GetElementsByTagName("TRACKINGNUMBER").Count - 1
            Dim packcount As Integer = 1
            Dim packnumber As String = MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText
            Try
                If plant = "3010" Or plant = "3020" Then
                    If packnumber.Contains("OF") Then
                        Dim s() As String = packnumber.Split("OF")
                        packcount = Convert.ToInt32(s(0).Trim)
                    End If
                End If

            Catch ex As Exception


            End Try
            'For j As Integer = 1 To packcount


            Try

                Dim bmpImage As System.Drawing.Bitmap
                bmpImage = New System.Drawing.Bitmap(1, 1)
                Dim MySmallFont As New Font("Calibri", 24, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MySmallFontBold As New Font("Calibri", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)

                'Create the bmpImage again with the correct size for the text and font. 
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(820, 1060))

                ' Add the colors to the new system.Drawing.Bitmap. 
                MyGraphics = Graphics.FromImage(bmpImage)

                MyGraphics.Clear(Color.White)

                Dim myBrush As New SolidBrush(Color.Black)
                Dim myPen As New Pen(myBrush, 4)




                Dim bmpImageLogo As System.Drawing.Bitmap
                bmpImageLogo = New System.Drawing.Bitmap(1, 1)
                'MyGraphics = Graphics.FromImage(bmpImageLogo)
                'CANDULOR_Logo2014_schwarz_weiss_JPG

                Try

                    If plant = "2190" Then

                        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\Wieland.jpg")
                        MyGraphics.DrawImage(bmpImageLogo, 460, -80, 400, 350)
                    ElseIf plant = "2270" Or plant = "2271" Then
                        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\CANDULOR_Logo2014_schwarz_weiss_JPG.JPG")
                        MyGraphics.DrawImage(bmpImageLogo, 550, 20, 100, 85)

                    ElseIf plant = "2013" Then
                        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                        MyGraphics.DrawImage(bmpImageLogo, 620, 20, 160, 85)
                    ElseIf plant = "5010" Or plant = "2030" Then
                        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                        MyGraphics.DrawImage(bmpImageLogo, 620, 20, 160, 85)

                    Else
                        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                        MyGraphics.DrawImage(bmpImageLogo, 380, 20, 160, 85)
                    End If
                Catch ex As Exception
                    bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                    MyGraphics.DrawImage(bmpImageLogo, 380, 20, 160, 85)









                End Try










                MyGraphics.DrawRectangle(myPen, 10, 10, 800, 950)




                Try
                    If plant = "" Then
                        MyGraphics.DrawLine(Pens.Black, 560, 10, 560, 570)








                    End If

                Catch ex As Exception
                    MyGraphics.DrawLine(Pens.Black, 560, 10, 560, 570)
                End Try



                'MyGraphics.DrawLine(Pens.Black, 560, 10, 560, 570)







                'first divide line
                If plant = "" Then
                    MyGraphics.DrawLine(Pens.Black, 10, 260, 565, 260)
                Else
                    MyGraphics.DrawLine(Pens.Black, 10, 260, 810, 260)
                End If



                'Second divide line
                MyGraphics.DrawLine(Pens.Black, 10, 570, 810, 570)
                'Third divide line
                MyGraphics.DrawLine(Pens.Black, 10, 750, 810, 750)






                Dim y As Integer = 20
                Dim gap As Integer = 32
                If plant = "3010" Or plant = "3020" Then
                    MyGraphics.DrawString("Ship from:", MySmallFontBold, New SolidBrush(Color.Black), 20, y)

                Else
                    MyGraphics.DrawString("Absender / Ship from:", MySmallFontBold, New SolidBrush(Color.Black), 20, y)
                End If
                y = y + gap
                Try
                    If MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        y = y + gap
                    End If
                Catch ex As Exception






                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)


                        y = y + gap
                    End If
                Catch ex As Exception



                End Try
                Try
                    If MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText <> "" Then






                        Dim strAddress As String = (MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText & " " & MyXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText)



                        MyGraphics.DrawString(strAddress, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        y = y + gap
                    End If


                Catch ex As Exception


                End Try

                Try


                    ' Dim citystatezip As String = MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText & "" & MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText



                    If MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        y = y + gap
                    End If
                Catch ex As Exception
                End Try


                Try
                    If MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)


                        y = y + gap
                    End If
                Catch ex As Exception

                End Try
                Try
                    If MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText <> "" Then
                        If plant = "5010" Then
                            MyGraphics.DrawString("Phone: " & MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        Else
                            MyGraphics.DrawString("Telefon: " & MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        End If
                        y = y + gap
                    End If
                Catch ex As Exception



                End Try



                'MyGraphics.DrawString("Warenempfänger / Ship to:", MySmallFontBold, New SolidBrush(Color.Black), 20, 260)
                If plant = "5010" Then
                    MyGraphics.DrawString("Warenempfaenger / Ship to:", MySmallFontBold, New SolidBrush(Color.Black), 20, 260)
                ElseIf plant = "3010" Or plant = "3020" Then
                    MyGraphics.DrawString("Ship to:", MySmallFontBold, New SolidBrush(Color.Black), 20, 260)
                Else
                    MyGraphics.DrawString("Warenempfänger / Ship to:", MySmallFontBold, New SolidBrush(Color.Black), 20, 260)
                End If



                y = 300
                gap = 36


                Try
                    If MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)


                        y = y + gap
                    End If
                Catch ex As Exception

                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        y = y + gap
                    End If
                Catch ex As Exception
                End Try



                Try
                    If MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        y = y + gap
                    End If
                Catch ex As Exception
                End Try



                Try
                    If MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)


                        y = y + gap
                    End If
                Catch ex As Exception

                End Try



                Try
                    If MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText & "" & MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)

                        y = y + gap
                    End If
                Catch ex As Exception
                End Try

















                Try
                    If MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)
                        y = y + gap
                    End If
                Catch ex As Exception
                End Try

                Try
                    If MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText <> "" Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, y)

                        y = y + gap
                    End If
                Catch ex As Exception
                End Try


                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 340)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 380)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 420)
                ''MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS3")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 505)
                ''MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS4")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 545)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText & "" & MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 460)
                'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 500)




                'MyGraphics.DrawString("PO#:", MySmallFontBold, New SolidBrush(Color.Black), 20, 590)
                If plant = "5010" Then
                    MyGraphics.DrawString("PO:", MySmallFontBold, New SolidBrush(Color.Black), 20, 590)
                Else
                    MyGraphics.DrawString("PO#:", MySmallFontBold, New SolidBrush(Color.Black), 20, 590)
                End If
                MyGraphics.DrawString(MyXML.GetElementsByTagName("PONUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 95, 590)


                'MyGraphics.DrawString("Ref Nr.:", MySmallFontBold, New SolidBrush(Color.Black), 20, 640)
                If plant = "5010" Then
                    MyGraphics.DrawString("Ref No.:", MySmallFontBold, New SolidBrush(Color.Black), 20, 640)
                Else
                    MyGraphics.DrawString("Ref Nr.:", MySmallFontBold, New SolidBrush(Color.Black), 20, 640)
                End If
                MyGraphics.DrawString(MyXML.GetElementsByTagName("REFNUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 140, 640)












                '  MyGraphics.DrawString("COLLI:" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 510, 640)
                Try
                    If plant = "3010" Or plant = "3020" Then
                        ' MyGraphics.DrawString("PALLETS :" & j & " OF " & packcount, MySmallFontBold, New SolidBrush(Color.Black), 510, 640)
                        MyGraphics.DrawString("PALLETS :" & packcount, MySmallFontBold, New SolidBrush(Color.Black), 510, 640)
                    Else
                        MyGraphics.DrawString("COLLI:" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 510, 640)
                    End If
                Catch ex As Exception




                    MyGraphics.DrawString("COLLI:" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 510, 640)
                End Try
                'MyGraphics.DrawString("123456", MySmallFont, New SolidBrush(Color.Black), 120, 710)


                ' MyGraphics.DrawString("Reserved space:[not used in Germany]", MySmallFontBold, New SolidBrush(Color.Black), 85, 910)


                'Dim bmpImageLogo As system.Drawing.Bitmap
                'bmpImageLogo = New system.Drawing.Bitmap(1, 1)
                ''MyGraphics = Graphics.FromImage(bmpImageLogo)







                'Try

                '    If plant = "2190" Then


                '        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\Wieland.jpg")
                '        MyGraphics.DrawImage(bmpImageLogo, 460, -80, 400, 350)
                '    ElseIf plant = "2013" Then
                '        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                '        MyGraphics.DrawImage(bmpImageLogo, 620, 20, 160, 85)
                '    Else
                '        bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                '        MyGraphics.DrawImage(bmpImageLogo, 380, 20, 160, 85)
                '    End If
                'Catch ex As Exception
                '    bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")
                '    MyGraphics.DrawImage(bmpImageLogo, 380, 20, 160, 85)
                'End Try




                '' MyGraphics.DrawImage(bmpImageLogo, 380, 20, 160, 85)

                Dim imgzip As System.Drawing.Bitmap = Nothing

                Try
                    imgzip = Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText.Substring(3, 20), 2, True)
                    'imgzip = Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, 2, True)
                Catch ex As Exception
                    imgzip = Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, 2, True)
                End Try



                If plant = "" Then

                    MyGraphics.TranslateTransform(150, 0)
                    MyGraphics.RotateTransform(270)




                    MyGraphics.DrawImage(imgzip, -560, 435, 530, 150)

                    Try
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MySmallFont, New SolidBrush(Color.Black), -505, 595)
                    Catch ex As Exception
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MySmallFont, New SolidBrush(Color.Black), -505, 595)
                    End Try



                End If






                '  Dim strExportFile As String = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("HUNO")(i).InnerText & ".gif"
                Try
                    If plant = "3010" Or plant = "3020" Then
                        ' strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & j & " OF " & packcount & ".gif"
                        strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & packcount & ".gif"
                    Else
                        strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
                    End If
                Catch ex As Exception


                    strExportFile = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
                End Try
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)






                MyGraphics.Flush()

                ''Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & ".gif"
                Try


                    Dim fi As New FileInfo(strExportFile)
                    If fi.Exists Then
                        'strExportFile = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & i & ".gif"

                        fi.Delete()
                    End If
                    'File.Delete(strExportFile)
                Catch ex As Exception

                End Try
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
                Try
                    Try
                        bmpImage.Dispose()
                    Catch ex As Exception




                    End Try








                    printstr = strExportFile
                    Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                    If Not sPrinterID Is Nothing Then

                        carrier = "IVAG"
                        Try



                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            Try
                                PrintDocument2.PrinterSettings.Copies = numberofcopies


                            Catch ex As Exception
                            End Try
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID



                            Try
                                If globalprinter <> "" Then
                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                Else
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                End If
                            Catch ex As Exception

                            End Try
                            PrintDocument2.Print()


                            'If File.Exists(printstr) Then
                            '    File.Delete(printstr)


                            'End If
                        Catch ex As Exception
                            PrintDocument2.Dispose()


                        End Try
                    End If
                Catch ex As Exception
                    PrintDocument2.Dispose()
                End Try
                PrintDocument2.Dispose()



            Catch ex As Exception
                Dim sReplyXML As String
                sReplyXML = "<WACKERLTLReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                sReplyXML = sReplyXML & "</WACKERLTLReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()


            End Try
            ' Next
        Next
        Try
            Dim sReplyXML As String
            sReplyXML = "<WACKERLTLReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
            sReplyXML = sReplyXML & "</WACKERLTLReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
        Catch ex As Exception

        End Try

    End Sub



    Public Sub PrintSCHGenLabel(ByVal strxml As String, ByVal tar As String)

        Dim response As String = "Shipment Processed Successfully"
        Dim strExportFile As String
        Try
            AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
        Catch ex As Exception

        End Try

        Dim myxml As New XmlDocument
        myxml.LoadXml(strxml)

        For i As Integer = 0 To myxml.GetElementsByTagName("Package").Count - 1


            Dim bmpImage As System.Drawing.Bitmap
            bmpImage = New System.Drawing.Bitmap(1, 1)
            Dim MySmallFont As New Font("Calibri", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MySmallFontBold As New Font("Calibri", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MySmallFontBoldTitle As New Font("Calibri", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)


            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))

            MyGraphics = Graphics.FromImage(bmpImage)

            MyGraphics.Clear(Color.White)

            Dim myBrush As New SolidBrush(Color.Black)
            Dim myPen As New Pen(myBrush, 4)




            MyGraphics.DrawRectangle(myPen, 10, 10, 790, 1190)
            myPen = New Pen(myBrush, 3)

            '1st horizontal line
            MyGraphics.DrawLine(myPen, 10, 240, 1190, 240)

            '1st vertical line 
            MyGraphics.DrawLine(myPen, 400, 10, 400, 240)


            '2nd horizontal line
            MyGraphics.DrawLine(myPen, 10, 500, 1190, 500)

            '3rd horizontal line
            MyGraphics.DrawLine(myPen, 10, 700, 1190, 700)


            '2nd and 3rd vertical line 
            MyGraphics.DrawLine(myPen, 450, 240, 450, 700)




            '4th horizontal line
            MyGraphics.DrawLine(myPen, 10, 950, 1190, 950)



            MyGraphics.DrawString("FROM:", MySmallFontBold, New SolidBrush(Color.Black), 20, 20)
            MyGraphics.DrawString("TO:", MySmallFontBold, New SolidBrush(Color.Black), 410, 20)


            'FROM ADDRESS
            MyGraphics.DrawString(myxml.GetElementsByTagName("FromCompany")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 65)
            MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 95)
            MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 125)
            MyGraphics.DrawString(myxml.GetElementsByTagName("FromCity")(0).InnerText & "  " & myxml.GetElementsByTagName("FromState")(0).InnerText & " " & myxml.GetElementsByTagName("FromZip")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 155)



            'TO ADDRESS
            MyGraphics.DrawString(myxml.GetElementsByTagName("ToCompany")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 420, 65)
            MyGraphics.DrawString(myxml.GetElementsByTagName("ToAddress1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 420, 95)
            MyGraphics.DrawString(myxml.GetElementsByTagName("ToAddress2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 420, 125)
            MyGraphics.DrawString(myxml.GetElementsByTagName("ToCity")(0).InnerText & "  " & myxml.GetElementsByTagName("ToState")(0).InnerText & "  " & myxml.GetElementsByTagName("ToZip")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 420, 155)


            'CARRIER INFO
            MyGraphics.DrawString("CARRIER INFO:", MySmallFontBold, New SolidBrush(Color.Black), 20, 250)
            MyGraphics.DrawString("ZIP: " & myxml.GetElementsByTagName("BarcodeZip")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 470, 250)


            MyGraphics.DrawString("B/L: " & myxml.GetElementsByTagName("Bl")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 300)
            MyGraphics.DrawString("SCAC: " & myxml.GetElementsByTagName("Scac")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 360)
            MyGraphics.DrawString("PRO: " & myxml.GetElementsByTagName("Pro")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 420)

            'ZIP Code Barcode
            Dim imgzip As System.Drawing.Bitmap = Nothing
            Try
                imgzip = Code128Rendering.MakeBarcodeImage(myxml.GetElementsByTagName("BarcodeZip")(0).InnerText, 2, True)
            Catch ex As Exception
            End Try

            MyGraphics.DrawImage(imgzip, 470, 310, 300, 150)


            'PRO & REF
            MyGraphics.DrawString("PO#: " & myxml.GetElementsByTagName("Po")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 20, 520)
            MyGraphics.DrawString("REF: " & myxml.GetElementsByTagName("Ref")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 20, 580)


            'Store & Dept
            MyGraphics.DrawString("STORE: " & myxml.GetElementsByTagName("Store")(0).InnerText, MySmallFontBoldTitle, New SolidBrush(Color.Black), 470, 520)
            MyGraphics.DrawString("DEPT: " & myxml.GetElementsByTagName("Dept")(0).InnerText, MySmallFontBoldTitle, New SolidBrush(Color.Black), 470, 580)

            'SKU & Load 

            MyGraphics.DrawString("SKU: " & myxml.GetElementsByTagName("Sku")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 20, 720)
            MyGraphics.DrawString(myxml.GetElementsByTagName("Msg")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 20, 770)


            'ATTN 

            MyGraphics.DrawString("ATTN: " & myxml.GetElementsByTagName("Attn")(0).InnerText, MySmallFontBoldTitle, New SolidBrush(Color.Black), 20, 820)



            'PACKAGE & TYPE & NET WEIGHT & GROSS WEIGHT & QTY


            MyGraphics.DrawString("QTY: " & myxml.GetElementsByTagName("Qty")(i).InnerText, MySmallFontBoldTitle, New SolidBrush(Color.Black), 550, 720)

            MyGraphics.DrawString("Package: " & myxml.GetElementsByTagName("PackageNumber")(i).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 20, 970)
            MyGraphics.DrawString("NET WGHT: " & myxml.GetElementsByTagName("NetWeight")(i).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 20, 1050)

            MyGraphics.DrawString("TYPE: " & myxml.GetElementsByTagName("PackageType")(i).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 400, 970)
            MyGraphics.DrawString("GROSS WGHT: " & myxml.GetElementsByTagName("GrossWeight")(i).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 400, 1050)


            Try
                MyGraphics.DrawString("Charge Code: " & myxml.GetElementsByTagName("ChargeCode")(0).InnerText, MySmallFontBold, New SolidBrush(Color.Black), 20, 1100)
            Catch ex As Exception

            End Try

            strExportFile = labelpath & myxml.GetElementsByTagName("Pro")(0).InnerText & "_" & i & ".gif"
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)


            MyGraphics.Flush()

            ' bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)



            Try
                Try
                    bmpImage.Dispose()
                Catch ex As Exception

                End Try

                printstr = strExportFile
                Dim sPrinterID As String = myxml.GetElementsByTagName("PrinterID")(0).InnerText
                If Not sPrinterID Is Nothing Then

                    carrier = "IVAG"
                    Try
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                        Try
                            If globalprinter <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                            Else
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            End If
                        Catch ex As Exception

                        End Try
                        PrintDocument2.Print()


                        'If File.Exists(printstr) Then
                        '    File.Delete(printstr)
                        'End If
                    Catch ex As Exception
                        PrintDocument2.Dispose()
                    End Try
                End If
            Catch ex As Exception
                PrintDocument2.Dispose()
            End Try
            PrintDocument2.Dispose()


        Next


        Try
            Dim sReplyXML As String
            sReplyXML = "<SchindlerReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
            sReplyXML = sReplyXML & "</SchindlerReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
        Catch ex As Exception
        End Try
        ''  Dim strExportFile As String = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("HUNO")(i).InnerText & ".gif"



    End Sub
    Public Function PrintLFSLabelPixel(ByVal sxml As String, ByVal tar As String) As String
        Dim response As String = "Shipment Processed Successfully"
        Dim sTrackNo As String = ""
        Try
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try


            Dim spath As [String]
            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)
            spath = labelpath
            'Dim LabelUrl As String = ""
            'LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".GIF"
            Try


                sTrackNo = MyXml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText

                Dim strExportFile As String = (spath & MyXml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "_" + 1.ToString() & ".gif")

                Try
                    sTrackNo = sTrackNo.Replace("-", "")
                Catch ex As Exception

                End Try
                Dim img As Bitmap

                img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

                Dim bmpImage As New Bitmap(1, 1)

                Dim LBImage As New Bitmap("LFSLogo.JPG")

                Dim MyNormalFont As New Font("Tahoma", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)

                Dim MyOtherMediumFont As New Font("Tahoma", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

                Dim MySmallFont As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyMediumFont As New Font("Tahoma", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyHeaderFont As New Font("Tahoma", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyHeaderFontTop As New Font("Tahoma", 37, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyFont As New Font("Tahoma", 8, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim MyHeaderFontDG As New Font("Tahoma", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 12)
                Dim MyGraphics As Graphics
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New Bitmap(bmpImage, New Size(800, 1000))
                Try
                    MyGraphics = Graphics.FromImage(bmpImage)
                Catch ex As Exception

                End Try

                MyGraphics.Clear(Color.White)
                MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 799, 1199))


                MyGraphics.DrawString(MyXml.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 60, 100)

                Dim Logo As Image

                Logo = Image.FromFile("LFSLogo.JPG")


                MyGraphics.DrawImage(Logo, 0, 0, 799, 80)

                MyGraphics.DrawString("Service Level:", MyNormalFont, New SolidBrush(Color.Black), 500, 180)
                MyGraphics.DrawString(MyXml.GetElementsByTagName("SERVICELEVEL")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 620, 180)

                MyGraphics.DrawString("Transport Mode:", MyNormalFont, New SolidBrush(Color.Black), 20, 180)

                MyGraphics.DrawString(MyXml.GetElementsByTagName("TRANSPORTMODE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 170, 180)

                MyGraphics.DrawString("DESTINATION:", MyHeaderFont, New SolidBrush(Color.Black), 200, 210)


                MyGraphics.DrawString(MyXml.GetElementsByTagName("DESTINATIONCODE")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 340, 240)

                MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 320)

                MyGraphics.DrawString("Weight:  " & MyXml.GetElementsByTagName("WEIGHT")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 500, 320)


                'SHIPFROMADDRESS1
                MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 350)
                'DATE
                MyGraphics.DrawString("Ship Date: " & MyXml.GetElementsByTagName("DATE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 500, 350)
                'SHIPFROMADDRESS2
                MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & MyXml.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & MyXml.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText & " " & MyXml.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 380)
                'SHIPFROMPHONENUMBER
                MyGraphics.DrawString("Ph: " & MyXml.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 410)
                '
                MyGraphics.DrawString(MyXml.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 500, 380)

                Try
                    Dim fx As Integer = 450
                    Dim zx As Integer = 30
                    Try
                        'SHIPTOCOMPANY
                        MyGraphics.DrawString("SHIP TO:     " & MyXml.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 20, fx)
                        fx = fx + zx
                    Catch ex As Exception

                    End Try
                    Try
                        'SHIPTOCONTACT
                        If MyXml.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText <> "" Then
                            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, fx)
                            fx = fx + zx
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        'SHIPTOADDRESS1
                        If MyXml.GetElementsByTagName("SHIPTOADDRESS3")(0).InnerText <> "" Then
                            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS3")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, fx)
                            fx = fx + zx
                        End If
                        ' MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, 510)
                    Catch ex As Exception

                    End Try
                    Try
                        'SHIPTOADDRESS2
                        If MyXml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText <> "" Then
                            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, fx)
                            fx = fx + zx
                        End If
                        'MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, 540)
                    Catch ex As Exception

                    End Try
                    Try
                        'SHIPTOADDRESS3
                        If MyXml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText <> "" Then
                            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, fx)
                            fx = fx + zx
                        End If
                        'MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS3")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, 570)
                    Catch ex As Exception

                    End Try
                    'SHIPTOCITY SHIPTOSTATE SHIPTOCOUNTRY SHIPTOZIPCODE
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXml.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXml.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, fx)
                    fx = fx + zx
                    'MyXml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText
                    Try
                        MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, fx)
                    Catch ex As Exception

                    End Try
                Catch ex As Exception

                End Try



                MyGraphics.DrawLine(mypen, 0, 870, 800, 870)
                MyGraphics.DrawLine(mypen, 0, 680, 800, 680)


                MyGraphics.DrawString("Shipping Condition:", MyNormalFont, New SolidBrush(Color.Black), 20, 700)
                'SHIPPINGCONDITION
                Try
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPPINGCONDITION")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 200, 700)
                Catch ex As Exception
                    MyGraphics.DrawString("", MyOtherMediumFont, New SolidBrush(Color.Black), 180, 700)

                End Try
                Try
                    MyGraphics.DrawString("Shipping Commodity:  " & MyXml.GetElementsByTagName("SHIPPINGCOMMODITY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 20, 720)
                Catch ex As Exception
                    MyGraphics.DrawString("Shipping Commodity:  ", MyNormalFont, New SolidBrush(Color.Black), 20, 720)

                End Try



                MyGraphics.DrawString("ORIGIN: " & MyXml.GetElementsByTagName("ORIGINCODE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 300, 740)

                MyGraphics.DrawImage(img, 140, 770, 500, 70)

                MyGraphics.DrawString("*" & MyXml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "*", MySmallFont, New SolidBrush(Color.Black), 300, 840)




                MyGraphics.DrawString("Order#:       " & MyXml.GetElementsByTagName("ORDERNUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 20, 890)
                Try
                    MyGraphics.DrawString("Shipment #: " & MyXml.GetElementsByTagName("SHIPMENTNO")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 20, 920)
                Catch ex As Exception
                    MyGraphics.DrawString("Shipment #:  ", MyHeaderFont, New SolidBrush(Color.Black), 20, 920)

                End Try

                MyGraphics.DrawString("PO#:           " & MyXml.GetElementsByTagName("PONUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 20, 950)

                MyGraphics.Flush()
                bmpImage.Save(strExportFile, ImageFormat.Gif)
                'Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(700, 1100, Nothing, System.IntPtr.Zero)
                'bmpImage.Save(strExportFile, ImageFormat.Png)
                bmpImage.Dispose()

                Try
                    Try
                        'bmpImage.Dispose()
                    Catch ex As Exception
                    End Try
                    'Return label_image_byte_code
                Catch ex As Exception

                End Try

                printstr = strExportFile
                Dim sPrinterID As String = ""
                Try
                    sPrinterID = MyXml.GetElementsByTagName("PRINTERID")(0).InnerText
                Catch ex As Exception
                    sPrinterID = ""
                End Try

                If Not sPrinterID Is Nothing Or sPrinterID <> "" Then

                    carrier = "WACKERLTL"
                    Try
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                        Try
                            If globalprinter <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                            Else
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            End If
                        Catch ex As Exception

                        End Try
                        PrintDocument2.Print()


                        'If File.Exists(printstr) Then
                        '    File.Delete(printstr)
                        'End If
                    Catch ex As Exception
                        PrintDocument2.Dispose()
                    End Try
                End If

            Catch ex As Exception

            End Try
            Try
                Dim sReplyXML As String
                sReplyXML = "<LFSLABELReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
                sReplyXML = sReplyXML & "</LFSLABELReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()
            Catch ex As Exception

            End Try

        Catch ex1 As Exception
            Dim sReplyXML As String
            sReplyXML = "<LFSLABELReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Error>" & ex1.Message.ToString() & "</Error>" & vbCrLf
            sReplyXML = sReplyXML & "</LFSLABELReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()

        End Try

    End Function

    Public Function PrintLFSLabel(ByVal sxml As String, ByVal tar As String) As String
        Dim response As String = "Shipment Processed Successfully"
        Dim sTrackNo As String = ""
        Try
            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception

            End Try


            Dim spath As [String]
            Dim MyXml As New XmlDocument
            MyXml.LoadXml(sxml)
            spath = labelpath
            Try
                If (MyXml.GetElementsByTagName("LFSLABELFontinPixel")(0).InnerText = "TRUE") Then
                    PrintLFSLabelPixel(sxml, tar)
                    Return ""
                End If
            Catch ex As Exception

            End Try
            'Dim LabelUrl As String = ""
            'LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".GIF"
            Try


                sTrackNo = MyXml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText

                Dim strExportFile As String = (spath & MyXml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "_" + 1.ToString() & ".gif")

                Try
                    sTrackNo = sTrackNo.Replace("-", "")
                Catch ex As Exception

                End Try
                Dim img As Bitmap

                img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

                Dim bmpImage As New Bitmap(1, 1)

                Dim LBImage As New Bitmap("LFSLogo.JPG")

                Dim MyNormalFont As New Font("Tahoma", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim MyOtherMediumFont As New Font("Tahoma", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MySmallFont As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Tahoma", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFont As New Font("Tahoma", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFontTop As New Font("Tahoma", 37, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFont As New Font("Tahoma", 8, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFontDG As New Font("Tahoma", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 12)
                Dim MyGraphics As Graphics
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New Bitmap(bmpImage, New Size(800, 1000))
                Try
                    MyGraphics = Graphics.FromImage(bmpImage)
                Catch ex As Exception

                End Try

                MyGraphics.Clear(Color.White)
                MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 799, 1199))


                MyGraphics.DrawString(MyXml.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 60, 100)

                Dim Logo As Image

                Logo = Image.FromFile("LFSLogo.JPG")


                MyGraphics.DrawImage(Logo, 0, 0, 799, 80)

                MyGraphics.DrawString("Service Level:", MyNormalFont, New SolidBrush(Color.Black), 500, 180)
                MyGraphics.DrawString(MyXml.GetElementsByTagName("SERVICELEVEL")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 620, 180)

                MyGraphics.DrawString("Transport Mode:", MyNormalFont, New SolidBrush(Color.Black), 20, 180)

                MyGraphics.DrawString(MyXml.GetElementsByTagName("TRANSPORTMODE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 170, 180)

                MyGraphics.DrawString("DESTINATION:", MyHeaderFont, New SolidBrush(Color.Black), 200, 210)


                MyGraphics.DrawString(MyXml.GetElementsByTagName("DESTINATIONCODE")(0).InnerText, MyHeaderFontTop, New SolidBrush(Color.Black), 340, 240)

                MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 320)

                MyGraphics.DrawString("Weight:  " & MyXml.GetElementsByTagName("WEIGHT")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 500, 320)


                'SHIPFROMADDRESS1
                MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 350)
                'DATE
                MyGraphics.DrawString("Ship Date: " & MyXml.GetElementsByTagName("DATE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 500, 350)
                'SHIPFROMADDRESS2
                MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & MyXml.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " & MyXml.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText & " " & MyXml.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 380)
                'SHIPFROMPHONENUMBER
                MyGraphics.DrawString("Ph: " & MyXml.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 410)
                '
                MyGraphics.DrawString(MyXml.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 500, 380)

                Try
                    Dim fx As Integer = 450
                    Dim zx As Integer = 30
                    Try
                        'SHIPTOCOMPANY
                        MyGraphics.DrawString("SHIP TO:     " & MyXml.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 20, fx)
                        fx = fx + zx
                    Catch ex As Exception

                    End Try
                    Try
                        'SHIPTOCONTACT
                        If MyXml.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText <> "" Then
                            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, fx)
                            fx = fx + zx
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        'SHIPTOADDRESS1
                        If MyXml.GetElementsByTagName("SHIPTOADDRESS3")(0).InnerText <> "" Then
                            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS3")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, fx)
                            fx = fx + zx
                        End If
                        ' MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, 510)
                    Catch ex As Exception

                    End Try
                    Try
                        'SHIPTOADDRESS2
                        If MyXml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText <> "" Then
                            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, fx)
                            fx = fx + zx
                        End If
                        'MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, 540)
                    Catch ex As Exception

                    End Try
                    Try
                        'SHIPTOADDRESS3
                        If MyXml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText <> "" Then
                            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, fx)
                            fx = fx + zx
                        End If
                        'MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS3")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, 570)
                    Catch ex As Exception

                    End Try
                    'SHIPTOCITY SHIPTOSTATE SHIPTOCOUNTRY SHIPTOZIPCODE
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXml.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXml.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, fx)
                    fx = fx + zx
                    'MyXml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText
                    Try
                        MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 150, fx)
                    Catch ex As Exception

                    End Try
                Catch ex As Exception

                End Try



                MyGraphics.DrawLine(mypen, 0, 870, 800, 870)
                MyGraphics.DrawLine(mypen, 0, 680, 800, 680)


                MyGraphics.DrawString("Shipping Condition:", MyNormalFont, New SolidBrush(Color.Black), 20, 700)
                'SHIPPINGCONDITION
                Try
                    MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPPINGCONDITION")(0).InnerText, MyOtherMediumFont, New SolidBrush(Color.Black), 200, 700)
                Catch ex As Exception
                    MyGraphics.DrawString("", MyOtherMediumFont, New SolidBrush(Color.Black), 180, 700)

                End Try
                Try
                    MyGraphics.DrawString("Shipping Commodity:  " & MyXml.GetElementsByTagName("SHIPPINGCOMMODITY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 20, 720)
                Catch ex As Exception
                    MyGraphics.DrawString("Shipping Commodity:  ", MyNormalFont, New SolidBrush(Color.Black), 20, 720)

                End Try



                MyGraphics.DrawString("ORIGIN: " & MyXml.GetElementsByTagName("ORIGINCODE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 300, 740)

                MyGraphics.DrawImage(img, 140, 770, 500, 70)

                MyGraphics.DrawString("*" & MyXml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText & "*", MySmallFont, New SolidBrush(Color.Black), 300, 840)




                MyGraphics.DrawString("Order#:       " & MyXml.GetElementsByTagName("ORDERNUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 20, 890)
                Try
                    MyGraphics.DrawString("Shipment #: " & MyXml.GetElementsByTagName("SHIPMENTNO")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 20, 920)
                Catch ex As Exception
                    MyGraphics.DrawString("Shipment #:  ", MyHeaderFont, New SolidBrush(Color.Black), 20, 920)

                End Try

                MyGraphics.DrawString("PO#:           " & MyXml.GetElementsByTagName("PONUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 20, 950)

                MyGraphics.Flush()
                bmpImage.Save(strExportFile, ImageFormat.Gif)
                'Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(700, 1100, Nothing, System.IntPtr.Zero)
                'bmpImage.Save(strExportFile, ImageFormat.Png)
                bmpImage.Dispose()

                Try
                    Try
                        'bmpImage.Dispose()
                    Catch ex As Exception
                    End Try
                    'Return label_image_byte_code
                Catch ex As Exception

                End Try

                printstr = strExportFile
                Dim sPrinterID As String = ""
                Try
                    sPrinterID = MyXml.GetElementsByTagName("PRINTERID")(0).InnerText
                Catch ex As Exception
                    sPrinterID = ""
                End Try

                If Not sPrinterID Is Nothing Or sPrinterID <> "" Then

                    carrier = "WACKERLTL"
                    Try
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                        Try
                            If globalprinter <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                            Else
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            End If
                        Catch ex As Exception

                        End Try
                        PrintDocument2.Print()


                        'If File.Exists(printstr) Then
                        '    File.Delete(printstr)
                        'End If
                    Catch ex As Exception
                        PrintDocument2.Dispose()
                    End Try
                End If

            Catch ex As Exception

            End Try
            Try
                Dim sReplyXML As String
                sReplyXML = "<LFSLABELReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
                sReplyXML = sReplyXML & "</LFSLABELReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()
            Catch ex As Exception

            End Try

        Catch ex1 As Exception
            Dim sReplyXML As String
            sReplyXML = "<LFSLABELReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Error>" & ex1.Message.ToString() & "</Error>" & vbCrLf
            sReplyXML = sReplyXML & "</LFSLABELReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()

        End Try

    End Function

    Public Function Print2X2Label(ByVal sxml As String, ByVal tar As String)
        Dim response As String = "Shipment Processed Successfully"
        Dim MyXml As New XmlDocument
        Try
            MyXml.LoadXml(sxml)
            Dim sTrackNo As String = MyXml.GetElementsByTagName("TRACKINGNUMBER")(0).InnerText
            Dim MySmallFont As New Font("Arial", 16, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim strExportFile As String = (labelpath & sTrackNo & ".gif")
            'String destFile = (spath + (sTrackNo + ".jpg"));
            Dim img As Bitmap
            img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)
            'img = createEANBarcode(sTrackNo)
            Dim bmpImage As New Bitmap(1, 1)
            Dim MyGraphics As Graphics

            ' // Create the bmpImage again with the correct size for the text and font.
            bmpImage = New Bitmap(bmpImage, New Size(400, 400))
            ' // Add the colors to the new bitmap
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)

            MyGraphics.DrawString(MyXml.GetElementsByTagName("ODONUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 10, 40)
            'HU#: 149
            MyGraphics.DrawString(MyXml.GetElementsByTagName("HUNUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 10, 60)

            'MyGraphics.DrawString("US", MyMediumFont, New SolidBrush(Color.Black), 140, 120)

            MyGraphics.DrawImage(img, 10, 100, 110, 60)

            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 10, 175)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 10, 205)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 10, 235)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 10, 265)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " " & MyXml.GetElementsByTagName("SHIPTOSTATE")(0).InnerText & " " & MyXml.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 10, 295)
            MyGraphics.DrawString(MyXml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 10, 325)
            MyGraphics.Flush()
            Dim thimg As Image = bmpImage.GetThumbnailImage(200, 200, Nothing, System.IntPtr.Zero)
            thimg.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
            thimg.Dispose()
            Try
                MyGraphics.Dispose()
                bmpImage.Dispose()
            Catch ex As Exception

            End Try
            printstr = strExportFile
            Dim sPrinterID As String = ""
            Try
                sPrinterID = MyXml.GetElementsByTagName("PRINTERID")(0).InnerText
            Catch ex As Exception
                sPrinterID = ""
            End Try
            If Not sPrinterID Is Nothing Or sPrinterID <> "" Then

                carrier = "BILL"
                Try
                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                    Try
                        If globalprinter <> "" Then
                            PrintDocument2.PrinterSettings.PrinterName = globalprinter
                        Else
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                        End If
                    Catch ex As Exception

                    End Try
                    PrintDocument2.Print()
                Catch ex As Exception
                End Try
            End If
            Try
                Dim sReplyXML As String
                sReplyXML = "<LABELReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
                sReplyXML = sReplyXML & "</LABELReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()
            Catch ex As Exception

            End Try
        Catch ex As Exception
            Dim sReplyXML As String
            sReplyXML = "<LABELReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
            sReplyXML = sReplyXML & "</LABELReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
        End Try
    End Function
End Class

