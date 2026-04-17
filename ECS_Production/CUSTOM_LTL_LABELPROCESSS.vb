Imports GenCode128
Imports System.IO
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Public Class CUSTOM_LTL_LABELPROCESSS
    Dim PRINTSTR As String = ""
    'Public labelpath As String = lookupfolder & "shipping\"


    Public Function prepareLabel(ByVal sxml As String, ByVal tar As String)


        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            '  For i As Integer = 0 To myxml.GetElementsByTagName("Weight").Count - 1



            Dim MyLargeFont As New Font("Tahoma", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyLargeFont1 As New Font("Tahoma", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyLargeFont2 As New Font("Tahoma", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim TOPOSTALCODE As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim FromFont As New Font("Tahoma", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim ToFont As New Font("Tahoma", 21, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim toFont1 As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)


            Dim mypen As New Pen(Color.Black, 3)


            'BLOCK ONE
            MyGraphics.DrawString("QTY:" & myxml.GetElementsByTagName("QTY")(0).InnerText, FromFont, New SolidBrush(Color.Black), 600, 20)
            Dim sfy As Integer = 50
            Dim sfx As Integer = 50
            MyGraphics.DrawString("FROM:", FromFont, New SolidBrush(Color.Black), 20, 20)
            MyGraphics.DrawString(myxml.GetElementsByTagName("FromCompany")(0).InnerText, FromFont, New SolidBrush(Color.Black), sfx, sfy)
            Try
                If myxml.GetElementsByTagName("FromContact")(0).InnerText <> "" Then
                    sfy = sfy + 30
                    MyGraphics.DrawString(myxml.GetElementsByTagName("FromContact")(0).InnerText, FromFont, New SolidBrush(Color.Black), sfx, sfy)
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("FromAddress1")(0).InnerText <> "" Then
                    sfy = sfy + 30
                    MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress1")(0).InnerText, FromFont, New SolidBrush(Color.Black), sfx, sfy)
                End If
            Catch ex As Exception
            End Try

            Try
                If myxml.GetElementsByTagName("FromAddress2")(0).InnerText <> "" Then
                    sfy = sfy + 30
                    MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress2")(0).InnerText, FromFont, New SolidBrush(Color.Black), sfx, sfy)
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("FromCityStaeZip")(0).InnerText <> "" Then
                    sfy = sfy + 30
                    MyGraphics.DrawString(myxml.GetElementsByTagName("FromCityStaeZip")(0).InnerText, FromFont, New SolidBrush(Color.Black), sfx, sfy)
                End If
            Catch ex As Exception
            End Try

            Try
                If myxml.GetElementsByTagName("FromCountry")(0).InnerText <> "" Then
                    sfy = sfy + 30
                    MyGraphics.DrawString(myxml.GetElementsByTagName("FromCountry")(0).InnerText, FromFont, New SolidBrush(Color.Black), sfx, sfy)
                End If
            Catch ex As Exception
            End Try

            Try
                If myxml.GetElementsByTagName("FromPhone")(0).InnerText <> "" Then
                    sfy = sfy + 30
                    MyGraphics.DrawString(myxml.GetElementsByTagName("FromPhone")(0).InnerText, FromFont, New SolidBrush(Color.Black), sfx, sfy)
                End If
            Catch ex As Exception
            End Try



            MyGraphics.DrawLine(mypen, 0, 275, 800, 275)

            'MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress1")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 80)
            'MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress2")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 110)
            'MyGraphics.DrawString(myxml.GetElementsByTagName("FromCityStaeZip")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 140)
            'MyGraphics.DrawString("Phone: " & myxml.GetElementsByTagName("FromPhone")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 170)
            '   MyGraphics.DrawString("Date: " & myxml.GetElementsByTagName("ShipDate")(0).InnerText, FromFont, New SolidBrush(Color.Black), 560, 140)


            Dim sty As Integer = 310

            MyGraphics.DrawString("To", ToFont, New SolidBrush(Color.Black), 20, 280)

            MyGraphics.DrawString(myxml.GetElementsByTagName("ToCompany")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), sfx, sty)

            Try
                If myxml.GetElementsByTagName("ToContact")(0).InnerText <> "" Then
                    sty = sty + 28
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToContact")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), sfx, sty)
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("ToAddress1")(0).InnerText <> "" Then
                    sty = sty + 28
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToAddress1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), sfx, sty)
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("ToAddress2")(0).InnerText <> "" Then
                    sty = sty + 28
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToAddress2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), sfx, sty)
                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("ToCityStaeZip")(0).InnerText <> "" Then
                    sty = sty + 28
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToCityStaeZip")(0).InnerText, toFont1, New SolidBrush(Color.Black), sfx, sty)
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("ToCountry")(0).InnerText <> "" Then
                    sty = sty + 28
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToCountry")(0).InnerText, toFont1, New SolidBrush(Color.Black), sfx, sty)
                End If
            Catch ex As Exception
            End Try
            Try
                If myxml.GetElementsByTagName("ToPhone")(0).InnerText <> "" Then
                    sty = sty + 28
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToPhone")(0).InnerText, toFont1, New SolidBrush(Color.Black), sfx, sty)
                End If
            Catch ex As Exception
            End Try


            MyGraphics.DrawLine(mypen, 0, 520, 800, 520)

            MyGraphics.DrawString("SHIP DATE: " & myxml.GetElementsByTagName("SHIPDATE")(0).InnerText, toFont1, New SolidBrush(Color.Black), 20, 530)
            MyGraphics.DrawString("TOTAL WEIGHT: " & myxml.GetElementsByTagName("TOTALWEIGHT")(0).InnerText, toFont1, New SolidBrush(Color.Black), 20, 558)
            MyGraphics.DrawString("SHIPPER REF: " & myxml.GetElementsByTagName("SHIPPERREF")(0).InnerText, toFont1, New SolidBrush(Color.Black), 20, 586)
            MyGraphics.DrawString("CONSIGNEE REF: " & myxml.GetElementsByTagName("CONSIGNEEREF")(0).InnerText, toFont1, New SolidBrush(Color.Black), 20, 614)
            MyGraphics.DrawString("DESCRIPTION: " & myxml.GetElementsByTagName("DESCRIPTION")(0).InnerText, toFont1, New SolidBrush(Color.Black), 20, 642)

            MyGraphics.DrawLine(mypen, 0, 680, 800, 680)

            MyGraphics.DrawString(myxml.GetElementsByTagName("CARRIER")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 700)


            MyGraphics.DrawString("PRO #: " & myxml.GetElementsByTagName("PRO")(0).InnerText, toFont1, New SolidBrush(Color.Black), 100, 800)
            Dim img1 As Image = DirectCast(Code128Rendering.MakeBarcodeImage(myxml.GetElementsByTagName("PRO")(0).InnerText, 2, False), System.Drawing.Bitmap)
            MyGraphics.DrawImage(img1, 100, 850, 400, 200)




            Dim strExportFile As String = labelpath & myxml.GetElementsByTagName("PRO")(0).InnerText & ".gif"
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

            Dim sPrinterId As String = ""
            Try
                sPrinterId = myxml.GetElementsByTagName("PrinterId")(0).InnerText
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
                    If globalprinter <> "" Then
                        PrintDocument2.PrinterSettings.PrinterName = globalprinter
                    Else
                        PrintDocument2.PrinterSettings.PrinterName = myxml.GetElementsByTagName("PrinterID")(0).InnerText
                    End If

                Catch ex As Exception

                End Try



                Try
                    PrintDocument2.PrinterSettings.Copies = CInt(myxml.GetElementsByTagName("NoOfCopies")(0).InnerText)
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
        e.Graphics.DrawImage(im, 0, 0, 390, 600)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub

End Class
