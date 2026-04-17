Imports System.IO
Imports System.Xml
Imports System.Text
Imports System.Drawing
Imports System
Imports GenCode128

Module CustomLabel

    Dim MyXML As New XmlDocument
    Dim twoddata As String = ""
    Public Sub GENERICLABEL(ByVal sXML As String, ByVal tar As String)




        System.Threading.Thread.Sleep(1000)
        carrier = "MyLabel"
        MyXML.LoadXml(sXML) ' Load Request XML into XMLDocument Object

        Dim strkXML As String = ""
        Dim TrackingNo As String = ""

        Try

            TrackingNo = NodeValue("/request/SHIPMENTNUMBER") & "_" & Format(Now, "MMddyy") & Format(Now, "hhmmss") & "1" '& lblno

            Dim img As system.Drawing.Bitmap
            'img = createBarcode(TrackingNo)

            img = DirectCast(Code128Rendering.MakeBarcodeImage(TrackingNo, 2, True), System.Drawing.Bitmap)

            Dim bmpImage As New system.Drawing.Bitmap(1, 1)
            '// Create the Font object for the image text drawing.
            Dim MySmallUFont As New Font("Arial", 14, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point)
            Dim MySmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFont As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyGraphics As Graphics
            MyGraphics = Graphics.FromImage(bmpImage)
            '// Create the bmpImage again with the correct size for the text and font.
            bmpImage = New system.Drawing.Bitmap(bmpImage, New Size(800, 1160))
            '// Add the colors to the new system.Drawing.Bitmap.
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)

            '  MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1159))
            ' MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1059))
            MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1139))

            MyGraphics.DrawString("Box " & NodeValue("/request/BOXFROM") & "  of  " & NodeValue("/request/BOXTO") & "", MyHeaderFont, New SolidBrush(Color.Black), 500, 30)

            If NodeValue("/request/FROM/COUNTRY") <> "US" Then
                MyGraphics.DrawString(NodeValue("/request/WEIGHT") & "  KGS ", MyHeaderFont, New SolidBrush(Color.Black), 500, 100)
            Else
                MyGraphics.DrawString(NodeValue("/request/WEIGHT") & "  LBS ", MyHeaderFont, New SolidBrush(Color.Black), 500, 100)
            End If



            MyGraphics.DrawString("From: ", MyBoldFont, New SolidBrush(Color.Black), 30, 60)
            MyGraphics.DrawString(NodeValue("/request/FROM/COMPANY"), MyMediumFont, New SolidBrush(Color.Black), 60, 100)
            'MyGraphics.DrawString(NodeValue("/request/sender/PhoneNumber"), MyMediumFont, New SolidBrush(Color.Black), 60, 100)
            MyGraphics.DrawString(NodeValue("/request/FROM/STREET"), MyMediumFont, New SolidBrush(Color.Black), 60, 140)
            ' MyGraphics.DrawString(NodeValue("/request/FROM/STREET"), MyMediumFont, New SolidBrush(Color.Black), 60, 140)
            'MyGraphics.DrawString(NodeValue("/request/FROM/STREET"), MyMediumFont, New SolidBrush(Color.Black), 60, 140)
            MyGraphics.DrawString(NodeValue("/request/FROM/CITY") & " " & NodeValue("/request/FROM/STATE") & " " & NodeValue("/request/FROM/POSTALCODE") & "-" & NodeValue("/request/FROM/COUNTRY"), MyFont, New SolidBrush(Color.Black), 60, 180)

            MyGraphics.DrawLine(Pens.Black, 0, 250, 800, 250)

            MyGraphics.DrawString("To: ", MyBoldFont, New SolidBrush(Color.Black), 30, 270)


            Dim x As Integer = 60
            Dim y As Integer = 310
            Dim gap As Integer = 50

            If NodeValue("/request/SHIPTO/COMPANY") <> "" Then
                MyGraphics.DrawString(NodeValue("/request/SHIPTO/COMPANY"), MyHeaderFont, New SolidBrush(Color.Black), x, y)
                y = y + gap
            End If

            If NodeValue("/request/SHIPTO/CONTACT") <> "" Then
                MyGraphics.DrawString(NodeValue("/request/SHIPTO/CONTACT"), MyHeaderFont, New SolidBrush(Color.Black), x, y)
                y = y + gap
            End If

            If NodeValue("/request/SHIPTO/STREET") <> "" Then
                MyGraphics.DrawString(NodeValue("/request/SHIPTO/STREET"), MyHeaderFont, New SolidBrush(Color.Black), x, y)
                y = y + gap
            End If

            If NodeValue("/request/SHIPTO/STREET2") <> "" Then
                MyGraphics.DrawString(NodeValue("/request/SHIPTO/STREET2"), MyHeaderFont, New SolidBrush(Color.Black), x, y)
                y = y + gap
            End If

            If NodeValue("/request/SHIPTO/STREET3") <> "" Then
                MyGraphics.DrawString(NodeValue("/request/SHIPTO/STREET3"), MyHeaderFont, New SolidBrush(Color.Black), x, y)
                y = y + gap
            End If


            If NodeValue("/request/SHIPTO/CITY") <> "" Then
                MyGraphics.DrawString(NodeValue("/request/SHIPTO/CITY") & "   " & NodeValue("/request/SHIPTO/STATE") & "   " & NodeValue("/request/SHIPTO/POSTALCODE") & "   " & NodeValue("/request/SHIPTO/COUNTRY"), MyHeaderFont, New SolidBrush(Color.Black), x, y)
                y = y + gap
            End If

            'MyGraphics.DrawString(NodeValue("/request/SHIPTO/COMPANY"), MyHeaderFont, New SolidBrush(Color.Black), 60, 310)
            'MyGraphics.DrawString(NodeValue("/request/SHIPTO/CONTACT"), MyHeaderFont, New SolidBrush(Color.Black), 60, 360)
            'MyGraphics.DrawString(NodeValue("/request/SHIPTO/STREET"), MyHeaderFont, New SolidBrush(Color.Black), 60, 410)
            'MyGraphics.DrawString(NodeValue("/request/SHIPTO/STREET2"), MyHeaderFont, New SolidBrush(Color.Black), 60, 460)
            'MyGraphics.DrawString(NodeValue("/request/SHIPTO/STREET3"), MyHeaderFont, New SolidBrush(Color.Black), 60, 510)
            'MyGraphics.DrawString(NodeValue("/request/SHIPTO/CITY") & "   " & NodeValue("/request/SHIPTO/STATE") & " - " & NodeValue("/request/SHIPTO/POSTALCODE") & " - " & NodeValue("/request/SHIPTO/COUNTRY"), MyHeaderFont, New SolidBrush(Color.Black), 60, 560)



            ''MyGraphics.DrawString(NodeValue("/request/SHIPTO/POSTALCODE"), MyHeaderFont, New SolidBrush(Color.Black), 60, 620)
            'MyGraphics.DrawString(NodeValue("/request/SHIPTO/COUNTRY"), MyHeaderFont, New SolidBrush(Color.Black), 60, 670)

            MyGraphics.DrawLine(Pens.Black, 0, 700, 800, 700)

            MyGraphics.DrawString(NodeValue("/request/CARRIER"), MyFont, New SolidBrush(Color.Black), 40, 760)

            'MyGraphics.DrawString("Delivery #  :", MyMediumFont, New SolidBrush(Color.Black), 40, 930)
            'MyGraphics.DrawString(NodeValue("/request/DELIVERY"), MyFont, New SolidBrush(Color.Black), 180, 930)



            'MyGraphics.DrawString("Track # :", MyMediumFont, New SolidBrush(Color.Black), 40, 1000)
            'MyGraphics.DrawString(NodeValue("/request/TRACKINGNUMBER"), MyFont, New SolidBrush(Color.Black), 150, 1000)

            'If CheckNode("/request/ITNNUMBER") = True Then
            '    MyGraphics.DrawString("ITN # :", MyMediumFont, New SolidBrush(Color.Black), 40, 1060)
            '    MyGraphics.DrawString(NodeValue("/request/ITNNUMBER"), MyFont, New SolidBrush(Color.Black), 150, 1060)
            'End If

            'If CheckNode("/request/SHIPMENTNUMBER") = True Then
            '    MyGraphics.DrawString("Shipment # :", MyMediumFont, New SolidBrush(Color.Black), 40, 1110)
            '    MyGraphics.DrawString(NodeValue("/request/SHIPMENTNUMBER"), MyFont, New SolidBrush(Color.Black), 180, 1105)
            'End If


            MyGraphics.DrawString("Track # :", MyMediumFont, New SolidBrush(Color.Black), 40, 800)
            MyGraphics.DrawString(NodeValue("/request/TRACKINGNUMBER"), MyFont, New SolidBrush(Color.Black), 150, 800)

            If CheckNode("/request/ITNNUMBER") = True Then
                MyGraphics.DrawString("ITN # :", MyMediumFont, New SolidBrush(Color.Black), 40, 860)
                MyGraphics.DrawString(NodeValue("/request/ITNNUMBER"), MyFont, New SolidBrush(Color.Black), 150, 860)
            End If

            If CheckNode("/request/SHIPMENTNUMBER") = True Then
                MyGraphics.DrawString("Shipment # : " & NodeValue("/request/SHIPMENTNUMBER"), MyMediumFont, New SolidBrush(Color.Black), 40, 910)
                'MyGraphics.DrawString(NodeValue("/request/SHIPMENTNUMBER"), MyFont, New SolidBrush(Color.Black), 185, 910)
            End If

            MyGraphics.DrawLine(Pens.Black, 0, 970, 800, 970)


            Try
                twoddata = MyXML.GetElementsByTagName("DOCTABDATA")(0).OuterXml
            Catch ex As Exception
            End Try
            Try

                If twoddata <> "" Then

                    Try
                        Dim img2data = Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TWODDATA")(0).InnerText, 2, True)
                        'Dim img2data As Image = createThumbBarcodePDF(MyXML.GetElementsByTagName("TWODDATA")(0).InnerText)
                        'img1 = DirectCast(GenCode128.Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                        MyGraphics.CompositingQuality = Drawing2D.CompositingQuality.AssumeLinear
                        MyGraphics.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
                        'MyGraphics.DrawImage(img2data, 65, 1080, img2data.Width * 1, img2data.Height * 3)

                        MyGraphics.DrawImage(img2data, 240, 980, img2data.Width * 1, img2data.Height * 3)
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("TWODDATA")(0).InnerText, MyFont, New SolidBrush(Color.Black), 300, 1075)
                    Catch ex As Exception

                    End Try

                    'Dim barxml As New XmlDocument
                    'barxml.LoadXml(twoddata)

                    'Dim doc As New DocLabel
                    'doc.imagepath = labelpath
                    'doc.imagename = TRN & ".GIF"
                    'doc.trackingnumber = TRN
                    'doc.packagenumber = I
                    'printstr = doc.genrateUPS2DBarcodeDocLabel(barxml.GetElementsByTagName("TWODDATA")(I).InnerText)
                    'carrier = "fedex"
                End If
            Catch ex As Exception

            End Try

            MyGraphics.Flush()
            Dim sPrinterID As String = NodeValue("/request/PrinterID")
            Try
                printstr = labelpath & TrackingNo & ".jpeg"


                If NodeValue("/request/SHIPTO/COMPANY") = "" Or NodeValue("/request/SHIPTO/COMPANY") = Nothing Then
                Else
                    bmpImage.Save(printstr, Imaging.ImageFormat.Gif)



                    Try
                        If Not sPrinterID Is Nothing Then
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
                        End If
                        'If File.Exists(printstr) Then
                        '    File.Delete(printstr)
                        'End If
                    Catch ex As Exception
                    End Try
                End If

            Catch ex As Exception

            End Try


            If CheckNode("/request/ULTIMATEDESTINATION") = True Then
                TrackingNo = NodeValue("/request/SHIPMENTNUMBER") & "_" & Format(Now, "MMddyy") & Format(Now, "hhmmss") & "2"  '& lblno

                '   img = createBarcode(TrackingNo)
                img = DirectCast(Code128Rendering.MakeBarcodeImage(TrackingNo, 2, True), System.Drawing.Bitmap)
                Dim bmpImage1 As New system.Drawing.Bitmap(1, 1)

                MyGraphics = Graphics.FromImage(bmpImage1)
                '// Create the bmpImage again with the correct size for the text and font.
                bmpImage1 = New System.Drawing.Bitmap(bmpImage, New Size(800, 1260))
                '// Add the colors to the new system.Drawing.Bitmap.
                MyGraphics = Graphics.FromImage(bmpImage1)
                MyGraphics.Clear(Color.White)

                MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1059))

                MyGraphics.DrawString("Ultimate Destination", MyBoldFont, New SolidBrush(Color.Black), 260, 40)

                MyGraphics.DrawString("Box " & NodeValue("/request/ULTIMATEDESTINATION/BOXFROM") & "  of  " & NodeValue("/request/ULTIMATEDESTINATION/BOXTO") & "", MyHeaderFont, New SolidBrush(Color.Black), 500, 100)

                If NodeValue("/request/FROM/COUNTRY") <> "US" Then
                    MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/WEIGHT") & "  KGS ", MyHeaderFont, New SolidBrush(Color.Black), 500, 160)
                Else
                    MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/WEIGHT") & "  LBS ", MyHeaderFont, New SolidBrush(Color.Black), 500, 160)
                End If


                MyGraphics.DrawString("From: ", MyBoldFont, New SolidBrush(Color.Black), 30, 100)
                MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/FROM/COMPANY"), MyMediumFont, New SolidBrush(Color.Black), 60, 140)
                'MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/sender/PhoneNumber"), MyMediumFont, New SolidBrush(Color.Black), 60, 100)
                MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/FROM/STREET"), MyMediumFont, New SolidBrush(Color.Black), 60, 180)
                MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/FROM/CITY") & " " & NodeValue("/request/ULTIMATEDESTINATION/FROM/STATE") & " " & NodeValue("/request/ULTIMATEDESTINATION/FROM/POSTALCODE") & "-" & NodeValue("/request/ULTIMATEDESTINATION/FROM/COUNTRY"), MyFont, New SolidBrush(Color.Black), 60, 220)

                MyGraphics.DrawLine(Pens.Black, 0, 280, 800, 280)

                MyGraphics.DrawString("To: ", MyBoldFont, New SolidBrush(Color.Black), 50, 330)



                x = 80
                y = 360
                gap = 50


                If NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/COMPANY") <> "" Then
                    MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/COMPANY"), MyHeaderFont, New SolidBrush(Color.Black), x, y)
                    y = y + gap
                End If

                If NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/CONTACT") <> "" Then
                    MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/CONTACT"), MyHeaderFont, New SolidBrush(Color.Black), x, y)
                    y = y + gap
                End If

                If NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/STREET") <> "" Then
                    MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/STREET"), MyHeaderFont, New SolidBrush(Color.Black), x, y)
                    y = y + gap
                End If

                If NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/STREET2") <> "" Then
                    MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/STREET2"), MyHeaderFont, New SolidBrush(Color.Black), x, y)
                    y = y + gap
                End If

                If NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/STREET3") <> "" Then
                    MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/STREET3"), MyHeaderFont, New SolidBrush(Color.Black), x, y)
                    y = y + gap
                End If
                If NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/CITY") <> "" Then
                    MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/CITY") & "  " & NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/STATE") & " - " & NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/POSTALCODE") & " - " & NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/COUNTRY"), MyHeaderFont, New SolidBrush(Color.Black), x, y)
                    y = y + gap
                End If

                ' ''MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/COMPANY"), MyHeaderFont, New SolidBrush(Color.Black), 80, 360)
                ' ''MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/CONTACT"), MyHeaderFont, New SolidBrush(Color.Black), 80, 410)
                ' ''MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/STREET"), MyHeaderFont, New SolidBrush(Color.Black), 80, 460)
                ' ''MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/STREET2"), MyHeaderFont, New SolidBrush(Color.Black), 80, 510)
                ' ''MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/STREET3"), MyHeaderFont, New SolidBrush(Color.Black), 80, 560)
                ' ''MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/CITY") & "  " & NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/STATE") & " - " & NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/POSTALCODE") & " - " & NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/COUNTRY"), MyHeaderFont, New SolidBrush(Color.Black), 80, 610)
                'MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/POSTALCODE"), MyHeaderFont, New SolidBrush(Color.Black), 80, 560)
                'MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPTO/COUNTRY"), MyHeaderFont, New SolidBrush(Color.Black), 80, 620)

                MyGraphics.DrawLine(Pens.Black, 0, 800, 800, 800)

                MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/CARRIER"), MyFont, New SolidBrush(Color.Black), 40, 860)

                'MyGraphics.DrawString("Delivery #  :", MyMediumFont, New SolidBrush(Color.Black), 40, 930)
                'MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/DELIVERY"), MyFont, New SolidBrush(Color.Black), 180, 930)

                MyGraphics.DrawString("Track # :", MyMediumFont, New SolidBrush(Color.Black), 40, 900)
                MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/TRACKINGNUMBER"), MyFont, New SolidBrush(Color.Black), 150, 900)

                If CheckNode("/request/ULTIMATEDESTINATION/ITNNUMBER") = True Then
                    MyGraphics.DrawString("ITN # :", MyMediumFont, New SolidBrush(Color.Black), 40, 960)
                    MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/ITNNUMBER"), MyFont, New SolidBrush(Color.Black), 150, 960)
                End If

                If CheckNode("/request/ULTIMATEDESTINATION/SHIPMENTNUMBER") = True Then
                    MyGraphics.DrawString("Shipment # :", MyMediumFont, New SolidBrush(Color.Black), 40, 1010)
                    MyGraphics.DrawString(NodeValue("/request/ULTIMATEDESTINATION/SHIPMENTNUMBER"), MyFont, New SolidBrush(Color.Black), 180, 1010)
                End If






                Try
                    twoddata = MyXML.GetElementsByTagName("DOCTABDATA")(0).OuterXml
                Catch ex As Exception
                End Try
                Try

                    If twoddata <> "" Then

                        Try

                            'Dim img2data As Image = createThumbBarcodePDF(MyXML.GetElementsByTagName("TWODDATA")(0).OuterXml)
                            'MyGraphics.CompositingQuality = Drawing2D.CompositingQuality.AssumeLinear
                            'MyGraphics.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
                            'MyGraphics.DrawImage(img2data, 65, 1080, img2data.Width * 1, img2data.Height * 3)

                            Try
                                Dim img2data = Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TWODDATA")(0).InnerText, 2, True)
                                'Dim img2data As Image = createThumbBarcodePDF(MyXML.GetElementsByTagName("TWODDATA")(0).InnerText)
                                'img1 = DirectCast(GenCode128.Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                                MyGraphics.CompositingQuality = Drawing2D.CompositingQuality.AssumeLinear
                                MyGraphics.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
                                'MyGraphics.DrawImage(img2data, 65, 1080, img2data.Width * 1, img2data.Height * 3)

                                MyGraphics.DrawImage(img2data, 240, 1080, img2data.Width * 1, img2data.Height * 3)
                                MyGraphics.DrawString(MyXML.GetElementsByTagName("TWODDATA")(0).InnerText, MyFont, New SolidBrush(Color.Black), 300, 1175)
                            Catch ex As Exception

                            End Try
                        Catch ex As Exception

                        End Try

                        'Dim barxml As New XmlDocument
                        'barxml.LoadXml(twoddata)

                        'Dim doc As New DocLabel
                        'doc.imagepath = labelpath
                        'doc.imagename = TRN & ".GIF"
                        'doc.trackingnumber = TRN
                        'doc.packagenumber = I
                        'printstr = doc.genrateUPS2DBarcodeDocLabel(barxml.GetElementsByTagName("TWODDATA")(I).InnerText)
                        'carrier = "fedex"
                    End If
                Catch ex As Exception

                End Try



                MyGraphics.Flush()

                printstr = labelpath & TrackingNo & ".jpeg"
                bmpImage1.Save(printstr, Imaging.ImageFormat.Gif)

                Dim sPrinID As String = ""

                Try
                    sPrinterID = NodeValue("/request/ULTIMATEDESTINATION/PrinterID")
                Catch ex As Exception
                End Try


                Try
                    If Not sPrinterID Is Nothing Then
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sPrinID

                        Try
                            If globalprinter <> "" Then
                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
                            Else
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            End If
                        Catch ex As Exception

                        End Try

                        PrintDocument2.Print()
                    End If
                    'If File.Exists(printstr) Then
                    '    File.Delete(printstr)
                    'End If
                Catch ex As Exception
                End Try
            End If
        Catch ex As Exception
            'MsgBox(ex.Message)
        End Try

        Dim sReplyXML As String

        sReplyXML = "<MyReply>" & vbCrLf
        sReplyXML = sReplyXML & "<TrackingNumber>"
        sReplyXML = sReplyXML & TrackingNo
        sReplyXML = sReplyXML & "</TrackingNumber>" & vbCrLf
        sReplyXML = sReplyXML & "</MyReply>"

        Dim fso, outputFile
        fso = CreateObject("Scripting.FileSystemObject")
        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
        outputFile.Write(sReplyXML)
        outputFile.close()
    End Sub
    Function createThumbBarcodePDF(ByVal twoddata As String) As System.Drawing.Bitmap
        Dim b As New BarcodeLib.Barcode.PDF417.PDF417
        b.Data = twoddata
        b.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Pixel
        b.BarWidth = 2
        b.BarRatio = 0.3333333F
        b.LeftMargin = 0
        b.RightMargin = 0
        b.TopMargin = 0
        b.BottomMargin = 0


        b.Rows = 7
        b.Columns = 5


        b.ECL = BarcodeLib.Barcode.PDF417.ErrorCorrectionLevel.Level_2
        b.Compact = False

        b.ImageFormat = System.Drawing.Imaging.ImageFormat.Png
        Dim imn As String = lookupfolder & "shipping\" & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & Now.Millisecond & ".png"
        b.drawBarcode(imn)
        Dim im As Image = Image.FromFile(imn)
        Return im
    End Function

    Public Sub TRI_PalletLabel(ByVal sXML As String, ByVal tar As String)
        carrier = "MyLabel"
        MyXML.LoadXml(sXML) ' Load Request XML into XMLDocument Object

        Dim strkXML As String = ""
        Dim TrackingNo As String = ""

        Try

            Dim hulist As XmlNodeList = MyXML.SelectNodes("/request/PACKAGES/HANDLINGUNIT")
            Dim bmpImage() As system.Drawing.Bitmap
            ReDim Preserve bmpImage(hulist.Count)
            For ind As Integer = 0 To hulist.Count - 1

                TrackingNo = NodeValue("/request/DELIVERY") & Format(Now, "MMddyy") & Format(Now, "hhmmss") & ind

                'Dim img As system.Drawing.Bitmap
                'img = createBarcode(TrackingNo)

                bmpImage(ind) = New system.Drawing.Bitmap(1, 1)
                '// Create the Font object for the image text drawing.
                Dim MyHeaderFont As New Font("Lucida Sans", 26, System.Drawing.FontStyle.Bold Or FontStyle.Underline, System.Drawing.GraphicsUnit.Point)
                Dim MySmallFont As New Font("Arial", 11, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


                Dim MySideHeaderFont As New Font("Arial", 15, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MySideFont As New Font("Arial", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MySideIFont As New Font("Arial", 15, System.Drawing.FontStyle.Bold Or FontStyle.Italic, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyThickFont As New Font("Arial Black", 17, System.Drawing.FontStyle.Bold Or FontStyle.Italic, System.Drawing.GraphicsUnit.Point)
                Dim MyBigFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics
                MyGraphics = Graphics.FromImage(bmpImage(ind))
                '// Create the bmpImage again with the correct size for the text and font.
                bmpImage(ind) = New system.Drawing.Bitmap(bmpImage(ind), New Size(800, 1160))
                '// Add the colors to the new system.Drawing.Bitmap.
                MyGraphics = Graphics.FromImage(bmpImage(ind))
                MyGraphics.Clear(Color.White)

                MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1159))

                MyGraphics.DrawString("CENTURION", MyHeaderFont, New SolidBrush(Color.Black), 300, 22)
                MyGraphics.DrawString("M E D I C A L  P R O D U C T S", MySmallFont, New SolidBrush(Color.Black), 307, 65)

                MyGraphics.DrawRectangle(Pens.Black, New Rectangle(650, 40, 70, 50))
                MyGraphics.DrawString(NodeValue("/request/CSCNO"), MySideIFont, New SolidBrush(Color.Black), 675, 55)

                MyGraphics.DrawString("PALLET", MyMediumFont, New SolidBrush(Color.Black), 655, 154)
                MyGraphics.DrawString(ind + 1 & "  of  " & hulist.Count & "", MyMediumFont, New SolidBrush(Color.Black), 655, 180)

                MyGraphics.DrawString("FROM: ", MySideHeaderFont, New SolidBrush(Color.Black), 44, 95)
                MyGraphics.DrawString(NodeValue("/request/FROM/COMPANY"), MySideFont, New SolidBrush(Color.Black), 103, 122)
                MyGraphics.DrawString(NodeValue("/request/FROM/CONTACT"), MySideFont, New SolidBrush(Color.Black), 103, 149)
                MyGraphics.DrawString(NodeValue("/request/FROM/STREET"), MySideFont, New SolidBrush(Color.Black), 103, 176)
                MyGraphics.DrawString(NodeValue("/request/FROM/CITY") & ", " & NodeValue("/request/FROM/STATE") & " " & NodeValue("/request/FROM/POSTALCODE"), MySideFont, New SolidBrush(Color.Black), 103, 203)
                MyGraphics.DrawString("Ph: " & NodeValue("/request/FROM/PHONE"), MySideFont, New SolidBrush(Color.Black), 103, 230)

                MyGraphics.DrawString("SHIP TO: ", MySideHeaderFont, New SolidBrush(Color.Black), 44, 275)
                MyGraphics.DrawString(NodeValue("/request/SHIPTO/COMPANY"), MySideIFont, New SolidBrush(Color.Black), 103, 302)
                MyGraphics.DrawString(NodeValue("/request/SHIPTO/STREET1"), MySideIFont, New SolidBrush(Color.Black), 103, 332)
                MyGraphics.DrawString(NodeValue("/request/SHIPTO/STREET2"), MySideIFont, New SolidBrush(Color.Black), 103, 362)
                MyGraphics.DrawString(NodeValue("/request/SHIPTO/CITY") & ", " & NodeValue("/request/SHIPTO/STATE") & " " & NodeValue("/request/SHIPTO/POSTALCODE"), MySideIFont, New SolidBrush(Color.Black), 103, 392)

                MyGraphics.DrawString("Carrier: " & NodeValue("/request/CARRIER"), MyMediumFont, New SolidBrush(Color.Black), 44, 432)

                MyGraphics.DrawString("PRO#" & NodeValue("/request/TRACKINGNUMBER"), MyMediumFont, New SolidBrush(Color.Black), 310, 432)

                MyGraphics.DrawString("Shipment/Delivery: " & NodeValue("/request/DELIVERY"), MyMediumFont, New SolidBrush(Color.Black), 517, 432)

                Dim imgbc As system.Drawing.Bitmap

                MyGraphics.DrawString("P.O. ", MyMediumFont, New SolidBrush(Color.Black), 227, 464)
                imgbc = createThumbBarcode(NodeValue("/request/PURCHASEORDER"), "Part")
                MyGraphics.DrawImage(imgbc, 290, 468, 300, 100)

                MyGraphics.DrawString("HU: ", MyMediumFont, New SolidBrush(Color.Black), 227, 584)
                imgbc = createThumbBarcode(hulist(ind).InnerText, "Part")
                MyGraphics.DrawImage(imgbc, 290, 588, 300, 100)

                MyGraphics.DrawLine(Pens.Black, 44, 710, 756, 710)

                MyGraphics.DrawString("SHIPPERS AND TRUCK DRIVERS..............................................", MySideHeaderFont, New SolidBrush(Color.Black), 76, 731)

                MyGraphics.DrawString("!!!!!!!!!!!! STOP !!!!!!!!!!!!", MyThickFont, New SolidBrush(Color.Black), 254, 761)

                MyGraphics.DrawString("DO NOT:", MySideFont, New SolidBrush(Color.Black), 44, 811)
                MyGraphics.DrawString("*RE-PALLETIZE", MySideFont, New SolidBrush(Color.Black), 93, 846)
                MyGraphics.DrawString("*REMOVE STRETCH WRAP", MySideFont, New SolidBrush(Color.Black), 93, 879)
                MyGraphics.DrawString("*DOUBLE STACK", MySideFont, New SolidBrush(Color.Black), 93, 912)

                MyGraphics.DrawString("CUSTOMER HAS SPECIFIED THAT THIS ORDER", MyThickFont, New SolidBrush(Color.Black), 119, 962)
                MyGraphics.DrawString("ARRIVE AT THIS LOCATION, ON PALLETS WITH", MyThickFont, New SolidBrush(Color.Black), 114, 995)
                MyGraphics.DrawString("STRECH WRAP INTACT.", MyThickFont, New SolidBrush(Color.Black), 243, 1028)

                MyGraphics.DrawString("STERILE MEDICAL DEVICES", MyBigFont, New SolidBrush(Color.Black), 195, 1100)


                MyGraphics.Flush()

                printstr = labelpath & TrackingNo & ".jpeg"
                bmpImage(ind).Save(printstr, Imaging.ImageFormat.Gif)

                Dim sPrinterID As String = NodeValue("/request/PrinterID")

                Try
                    If Not sPrinterID Is Nothing Then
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
                    End If
                    'If File.Exists(printstr) Then
                    '    File.Delete(printstr)
                    'End If
                Catch ex As Exception
                End Try

            Next

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

    End Sub

    Private Function NodeValue(ByVal sNode As String) As String
        Try


            Dim test As String = MyXML.SelectSingleNode(sNode).InnerText
            Return MyXML.SelectSingleNode(sNode).InnerText
        Catch ex As Exception
            Return ""
        End Try
    End Function

    Private Function CheckNode(ByVal sNode As String) As Boolean
        Try
            If MyXML.SelectSingleNode(sNode).InnerText <> "" Then
                Return True
            Else
                Return False
            End If
        Catch ex As Exception
            Return False
        End Try
    End Function
End Module
