Imports GenCode128
Imports System.IO
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Public Class INTERNATIONAL_LABEL

    Public printstr As String = ""
    '  Public labelpath As String = lookupfolder & "Shipping\"
    Public Function prepareInternationalLabel(ByVal sxml As String, ByVal tar As String)
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)


            Dim bmpImage As New System.Drawing.Bitmap(1, 1)

            Dim FromFont1 As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim ToFont1 As New Font("Tahoma", 28, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim txtfont As New Font("Tahoma", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim INTLFONT As New Font("Tahoma", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)



            Dim boldfont As New Font("Tahoma", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)
            Dim gap As Integer = 40
            Try

                MyGraphics.DrawString(myxml.GetElementsByTagName("FromCompany")(0).InnerText, FromFont1, Brushes.Black, 40, gap)
                gap = gap + 40
            Catch ex As Exception
            End Try

            Try
                MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress1")(0).InnerText, FromFont1, Brushes.Black, 40, gap)
                gap = gap + 40
            Catch ex As Exception
            End Try

            Try
                MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress2")(0).InnerText, FromFont1, Brushes.Black, 40, gap)
                gap = gap + 40
            Catch ex As Exception
            End Try

            Try
                MyGraphics.DrawString(myxml.GetElementsByTagName("FromCityStaeZip")(0).InnerText, FromFont1, Brushes.Black, 40, gap)
                gap = gap + 40
            Catch ex As Exception
            End Try


            gap = 240
            Dim x As Integer = 160
            Try
                MyGraphics.DrawString("SHIP" & vbCrLf & "TO:", txtfont, Brushes.Black, 40, gap)
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("ToCompany")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToCompany")(0).InnerText, ToFont1, Brushes.Black, x, gap)
                    gap = gap + 40
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("ToContact")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToContact")(0).InnerText, ToFont1, Brushes.Black, x, gap)
                    gap = gap + 40
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("FromCompany")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToAddress1")(0).InnerText, ToFont1, Brushes.Black, x, gap)
                    gap = gap + 40
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("ToAddress2")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToAddress2")(0).InnerText, ToFont1, Brushes.Black, x, gap)
                    gap = gap + 40
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("ToCityStaeZip")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToCityStaeZip")(0).InnerText, boldfont, Brushes.Black, x, gap)
                    gap = gap + 40
                End If
            Catch ex As Exception
            End Try


            Try
                If myxml.GetElementsByTagName("ToCountry")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToCountry")(0).InnerText, ToFont1, Brushes.Black, x, gap)
                    gap = gap + 40
                End If
            Catch ex As Exception
            End Try

            Try
                If myxml.GetElementsByTagName("ToPhone")(0).InnerText <> "" Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ToPhone")(0).InnerText, ToFont1, Brushes.Black, x, gap)
                    gap = gap + 40
                End If
            Catch ex As Exception
            End Try



            Dim stringFormat As New StringFormat()
            stringFormat.Alignment = StringAlignment.Center
            stringFormat.LineAlignment = StringAlignment.Center

            Try
                MyGraphics.DrawString(myxml.GetElementsByTagName("Description")(0).InnerText, INTLFONT, Brushes.Black, New Rectangle(20, 500, 800, 400), stringFormat)
            Catch ex As Exception

            End Try



            Dim mypen As New Pen(Color.Black, 14)


            MyGraphics.DrawLine(mypen, 40, 950, 770, 950)

            Try
                Dim img1 As System.Drawing.Bitmap = Nothing
                img1 = DirectCast(Code128Rendering.MakeBarcodeImage(myxml.GetElementsByTagName("BarcodeValue")(0).InnerText, 2, True), System.Drawing.Bitmap)
                MyGraphics.DrawImage(img1, 100, 970, 600, 110)
            Catch ex As Exception
            End Try
            Try
                MyGraphics.DrawString(myxml.GetElementsByTagName("BarcodeValue")(0).InnerText, txtfont, Brushes.Black, 40, 1080)
            Catch ex As Exception
            End Try

            Try
                If myxml.GetElementsByTagName("Description")(0).InnerText.ToUpper.StartsWith("INTER") Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("Description")(0).InnerText, boldfont, Brushes.Black, 460, 1080)
                ElseIf myxml.GetElementsByTagName("Description")(0).InnerText.ToUpper.StartsWith("PICK") Then
                    MyGraphics.DrawString(myxml.GetElementsByTagName("Description")(0).InnerText, boldfont, Brushes.Black, 600, 1080)
                End If
            Catch ex As Exception
            End Try

            Try
                MyGraphics.DrawString("Del.No / Ord.No: " & myxml.GetElementsByTagName("TicketNumber")(0).InnerText, ToFont1, Brushes.Black, 40, 1110)
            Catch ex As Exception

            End Try
            'labellength = labellength + 70


            Dim strExportFile As String = labelpath & myxml.GetElementsByTagName("BarcodeValue")(0).InnerText & ".gif"
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
            printstr = strExportFile

            Try
                System.IO.File.Delete(lookupfolder & "Shipping\ecs\response\" & tar)
            Catch ex As Exception
            End Try
            Try
                Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    sw.Write("<Response><Status>International Label Processed Successfully . </Status></Response>")
                End Using
            Catch ex As Exception

            End Try
            Dim sPrinterId As String = ""
            Try
                sPrinterId = myxml.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception
                Try
                    sPrinterId = myxml.GetElementsByTagName("PRINTERID")(0).InnerText
                Catch ex1 As Exception
                End Try
            End Try


            Using PrintDocument2 As New Printing.PrintDocument
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                Try
                    PrintDocument2.PrinterSettings.Copies = myxml.GetElementsByTagName("NumberOfCopies")(0).InnerText
                Catch ex As Exception
                End Try
                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                Try
                    If globalprinter <> "" Then
                        PrintDocument2.PrinterSettings.PrinterName = globalprinter
                    Else
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterId
                    End If
                Catch ex As Exception
                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                End Try

                Try
                    PrintDocument2.Print()
                Catch ex As Exception
                End Try

            End Using


        Catch ex As Exception


            Try
                System.IO.File.Delete(lookupfolder & "Shipping\ecs\response\" & tar)
            Catch ex1 As Exception
            End Try
            Try
                Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    sw.Write("<Response><Status>Error: " & ex.Message & " . </Status></Response>")
                End Using
            Catch ex2 As Exception

            End Try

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
