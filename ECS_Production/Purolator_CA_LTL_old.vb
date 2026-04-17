Imports System.IO
Imports System.Drawing
Imports System.Drawing.Imaging
Imports GenCode128
Imports System.Xml

Public Class Purolator_CA_LTL_old
    Dim PRINTSTR As String = ""

    Public Function prepareLabel(ByVal sxml As String, ByVal requestxml As String, ByVal tar As String)


        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)



            Dim rxml As New XmlDocument
            rxml.LoadXml(requestxml)
            For i As Integer = 0 To rxml.GetElementsByTagName("v1:LineItem").Count - 1


                Dim bmpImage As New System.Drawing.Bitmap(1, 1)

                'Arial  'Tahoma
                Dim A6 As New Font("Arial", 6, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim A7 As New Font("Arial", 7, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim A9 As New Font("Arial", 9, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim A9b As New Font("Arial", 9, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim A10 As New Font("Arial", 10, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim A10b As New Font("Arial", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim A11 As New Font("Arial", 11, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim A12 As New Font("Arial", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim A12b As New Font("Arial", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim A24b As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim A12N As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)


                Dim A36 As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MySmallFontCh As New Font("Arial", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFontCh As New Font("Arial", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)



                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
                bmpImage = New System.Drawing.Bitmap(810, 1200, Imaging.PixelFormat.Format32bppPArgb) 'New System.Drawing.Bitmap(bmpImage, New Size(800, 1200),)
                bmpImage.SetResolution(200, 200)
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)



                'purolator_header

                Dim bmpImageLogo As System.Drawing.Bitmap
                bmpImageLogo = New System.Drawing.Bitmap(1, 1)
                bmpImageLogo = System.Drawing.Bitmap.FromFile("pf.png")
                MyGraphics.DrawImage(bmpImageLogo, 10, 20, 180, 70)
                ' MyGraphics.DrawImage(bmpImageLogo, 10, 50, 140, 50)



                MyGraphics.DrawString("FREIGHT PRO: " & myxml.GetElementsByTagName("ProNumber")(0).InnerText, A10, New SolidBrush(Color.Black), 400, 30)


                'PurolatorFreightFromde

                bmpImageLogo = System.Drawing.Bitmap.FromFile("PurolatorFreightFromde.jpg")
                MyGraphics.DrawImage(bmpImageLogo, 20, 110, 20, 110)
                Dim fx As Integer = 50
                Dim fy As Integer = 110
                Dim fgap As Integer = 22

                Try
                    MyGraphics.DrawString(rxml.GetElementsByTagName("v1:Company")(0).InnerText, A7, New SolidBrush(Color.Black), fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try

                Try
                    MyGraphics.DrawString(rxml.GetElementsByTagName("v1:StreetName")(0).InnerText, A7, New SolidBrush(Color.Black), fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try


                Try
                    MyGraphics.DrawString(rxml.GetElementsByTagName("v1:StreetAddress2")(0).InnerText, A7, New SolidBrush(Color.Black), fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try


                Try
                    MyGraphics.DrawString(rxml.GetElementsByTagName("v1:City")(0).InnerText & ", " & rxml.GetElementsByTagName("v1:Province")(0).InnerText & "  " & rxml.GetElementsByTagName("v1:PostalCode")(0).InnerText, A7, New SolidBrush(Color.Black), fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try

                Try

                    Dim phone As String = "(" & rxml.GetElementsByTagName("v1:CountryCode")(0).InnerText & ")" & rxml.GetElementsByTagName("v1:AreaCode")(0).InnerText & "-" & rxml.GetElementsByTagName("v1:Phone")(0).InnerText & " ext " & rxml.GetElementsByTagName("v1:Extension")(0).InnerText
                    MyGraphics.DrawString(phone, A7, New SolidBrush(Color.Black), fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try

                'PurolatorFreightTOA
                bmpImageLogo = System.Drawing.Bitmap.FromFile("PurolatorFreightTOA.jpg")
                MyGraphics.DrawImage(bmpImageLogo, 20, 230, 20, 170)



                fy = 230
                fgap = 28
                Try
                    MyGraphics.DrawString(rxml.GetElementsByTagName("v1:Name")(1).InnerText, A10, New SolidBrush(Color.Black), fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try


                Try
                    MyGraphics.DrawString(rxml.GetElementsByTagName("v1:Company")(1).InnerText, A10, New SolidBrush(Color.Black), fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try


                Try
                    MyGraphics.DrawString(rxml.GetElementsByTagName("v1:StreetName")(1).InnerText, A10, New SolidBrush(Color.Black), fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try


                Try
                    MyGraphics.DrawString(rxml.GetElementsByTagName("v1:StreetAddress2")(1).InnerText, A10, New SolidBrush(Color.Black), fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try


                Try
                    MyGraphics.DrawString(rxml.GetElementsByTagName("v1:City")(1).InnerText & ", " & rxml.GetElementsByTagName("v1:Province")(1).InnerText & "  " & rxml.GetElementsByTagName("v1:PostalCode")(1).InnerText, A12, New SolidBrush(Color.Black), fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try

                Try

                    Dim phone As String = "(" & rxml.GetElementsByTagName("v1:CountryCode")(1).InnerText & ")" & rxml.GetElementsByTagName("v1:AreaCode")(1).InnerText & "-" & rxml.GetElementsByTagName("v1:Phone")(1).InnerText & " ext " & rxml.GetElementsByTagName("v1:Extension")(1).InnerText
                    MyGraphics.DrawString(phone, A10, New SolidBrush(Color.Black), fx, fy)
                    fy = fy + fgap
                Catch ex As Exception
                End Try


                MyGraphics.DrawString("Purolator's published terms and conditions of service apply - see www.purolatorfreight.com", A6, New SolidBrush(Color.Black), 30, 420)
                MyGraphics.DrawString("Les Modalités et conditions de service publiées de purolator s'appliquent - voir www.purolatorfreight.com", A6, New SolidBrush(Color.Black), 10, 440)

                MyGraphics.FillRectangle(New SolidBrush(Color.Black), 70, 470, 100, 25)
                MyGraphics.DrawString("DATE", A9, New SolidBrush(Color.White), 80, 469)
                MyGraphics.DrawString(getdatefomat(rxml.GetElementsByTagName("v1:ShipmentDate")(0).InnerText), A10, New SolidBrush(Color.Black), 30, 493)

                MyGraphics.FillRectangle(New SolidBrush(Color.Black), 290, 470, 150, 25)
                MyGraphics.DrawString("UNITS", A9, New SolidBrush(Color.White), 320, 469)
                MyGraphics.DrawString("1 of/de " & rxml.GetElementsByTagName("v1:LineItem").Count, A10, New SolidBrush(Color.Black), 300, 493)

                MyGraphics.FillRectangle(New SolidBrush(Color.Black), 550, 470, 200, 25)
                MyGraphics.DrawString("WEIGHT/POIDS", A9, New SolidBrush(Color.White), 555, 469)

                Dim w As String = ""
                Try
                    w = rxml.GetElementsByTagName("v1:Weight")(i).InnerText
                Catch ex As Exception
                End Try
                Dim un As String = "lb"
                If w.ToUpper.EndsWith("LB") Then
                    un = "lb"
                Else
                    un = "kg"
                End If
                w = w.Replace("lb", "")
                w = w.Replace("LB", "")
                w = w.Replace("kg", "")
                w = w.Replace("KG", "")
                MyGraphics.DrawString(FormatNumber(w, 2) & " " & un, A10, New SolidBrush(Color.Black), 550, 493)


                Dim pro As String = ""
                Try
                    pro = myxml.GetElementsByTagName("PIN")(i).InnerText
                Catch ex As Exception
                    pro = myxml.GetElementsByTagName("PIN")(0).InnerText
                End Try


                Try

                    Dim barcode As New BarcodeLib.Barcode.Linear.Linear
                    barcode.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                    barcode.Data = pro
                    barcode.Format = ImageFormat.Gif
                    barcode.ShowText = False
                    barcode.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Inch
                    barcode.BarHeight = 0.625
                    barcode.BarWidth = 0.03199
                    Dim b As System.Drawing.Bitmap = barcode.drawBarcode()
                    MyGraphics.DrawImage(b, 100, 520)
                Catch ex As Exception
                End Try
                MyGraphics.DrawString("FREIGHT PRO: " & pro, A11, New SolidBrush(Color.Black), 180, 660)



                MyGraphics.DrawString(myxml.GetElementsByTagName("DestinationUniCode")(0).InnerText, A36, New SolidBrush(Color.Black), 20, 700)
                MyGraphics.DrawString(myxml.GetElementsByTagName("DestinationTerminalCode")(0).InnerText, A36, New SolidBrush(Color.Black), 550, 700)


                MyGraphics.DrawString("Special Instructions/Instructions Speciales:", A10b, New SolidBrush(Color.Black), 20, 800)
                MyGraphics.DrawString("Services:", A9b, New SolidBrush(Color.Black), 20, 830)

                Dim specialinstruction As String = ""

                'getting special services
                Try
                    Dim spxml As New XmlDocument
                    spxml.LoadXml(rxml.GetElementsByTagName("v1:AccesorialParameters")(0).OuterXml)
                    For x As Integer = 0 To spxml.GetElementsByTagName("v1:BoolValuePair").Count - 1
                        If spxml.GetElementsByTagName("v1:Value")(x).InnerText.ToUpper.StartsWith("TRUE") Then
                            If x = 0 Then
                                specialinstruction = specialinstruction & spxml.GetElementsByTagName("v1:Keyword")(x).InnerText
                            Else
                                specialinstruction = specialinstruction & "," & spxml.GetElementsByTagName("v1:Keyword")(x).InnerText
                            End If

                        End If
                    Next
                Catch ex As Exception

                End Try

                Try
                    MyGraphics.DrawString(specialinstruction, A9, New SolidBrush(Color.Black), 150, 833)
                Catch ex As Exception

                End Try




                MyGraphics.DrawString("Instructions:", A9b, New SolidBrush(Color.Black), 20, 960)
                Dim shipmentlevernote As String = Nothing
                Try
                    shipmentlevernote = rxml.GetElementsByTagName("v1:SpecialInstructions")(0).InnerText
                Catch ex As Exception
                End Try
                Try
                    MyGraphics.DrawString(shipmentlevernote, A9, New SolidBrush(Color.Black), 175, 963)
                Catch ex As Exception

                End Try

                MyGraphics.DrawString("PRODUCT:  Purolator ExpeditedTM LTL", A9b, New SolidBrush(Color.Black), 20, 990)
                MyGraphics.DrawString(pro.Substring(pro.Length - 5), A36, New SolidBrush(Color.Black), 20, 1010)
                Dim dangerflas As String = "0"
                Try
                    If shipmentlevernote.ToUpper.Contains("DANGEROUS") Then
                        dangerflas = "1"
                    End If
                Catch ex As Exception

                End Try

                Try
                    If dangerflas = "1" Then
                        MyGraphics.DrawString("D", A24b, New SolidBrush(Color.Black), 420, 1010)
                        MyGraphics.DrawString("angerous Goods", A12N, New SolidBrush(Color.Black), 480, 1010)


                        MyGraphics.DrawString("M", A24b, New SolidBrush(Color.Black), 465, 1036)
                        MyGraphics.DrawString("archandises dang.", A12N, New SolidBrush(Color.Black), 525, 1065)
                    End If
                Catch ex As Exception
                End Try


                Dim mypen As New Pen(Color.Black, 2)
                MyGraphics.DrawLine(mypen, 23, 830, 610, 830)


                Dim strExportFile As String = labelpath & myxml.GetElementsByTagName("PIN")(i).InnerText & ".gif"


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
                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                    Try
                        PrintDocument2.Print()
                    Catch ex As Exception
                    End Try

                End Using
            Next

            Return "<response>" & vbCrLf & "<Status> Processed Sucussfully.</Status>" & vbCrLf & "</response>"


        Catch ex As Exception

            Return "<response>" & vbCrLf & "<Status> Processed Sucussfully.</Status>" & vbCrLf & "</response>"

        End Try




        Return ""
    End Function
    Public Function getdatefomat(ByVal datevalue As String)
        Try
            Dim s() As String = datevalue.Split("/")

            Dim mon As String = MonthName(s(1), True)

            Return s(2) & "  " & mon & " " & s(0)


        Catch ex As Exception

        End Try
        Return ""
    End Function
    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        e.Graphics.DrawImage(im, 5, 5, 390, 600)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
End Class
