Imports System.Xml
Imports System.IO
Imports System.Text
Imports System.Drawing
Imports GenCode128

Public Class Dicom_Process

    'Dim labelpath As String = lookupfolder & "shipping\"
    Dim PRINTSTR As String = ""

    Public Function processShipment(ByVal sxml As String, ByVal tar As String)
        Try

            Dim myxml As New XmlDocument
            ' myxml.Load("C:/Users/venkata/Desktop/DICOM_SHIPMENT.xml")
            myxml.LoadXml(sxml)

            Dim rateresponse As String = ""

            Try

                Dim ratexml As String = myxml.GetElementsByTagName("RateRequestXml")(0).OuterXml
                Dim rxml As New XmlDocument
                rxml.LoadXml(ratexml)

                Dim querystring As String = "format=xml"
                For i As Integer = 0 To rxml.GetElementsByTagName("query").Count - 1
                    querystring = querystring & "&" & rxml.GetElementsByTagName("query")(i).InnerText
                Next

                Dim sURL As String = "https://www.dicomexpress.com/secure/dexrate/request.do"
                Dim webLabel As New System.Net.WebClient
                webLabel.Headers.Add("Content-Type", "application/x-www-form-urlencoded")
                Dim strDatalabel As Byte() = System.Text.Encoding.ASCII.GetBytes(querystring)
                webLabel.Credentials = New Net.NetworkCredential(rxml.GetElementsByTagName("userid")(0).InnerText, rxml.GetElementsByTagName("password")(0).InnerText)
                'webLabel.Credentials = New NetworkCredential("john@smbmfg.com", "smbmfgdicom")
                Dim bytResponselabel As Byte() = webLabel.UploadData(sURL, "POST", strDatalabel)
                Dim strResponselabel As String = System.Text.Encoding.ASCII.GetString(bytResponselabel)

                Dim MyXMLDocument As System.Xml.XmlDocument = Nothing
                MyXMLDocument = New System.Xml.XmlDocument()
                MyXMLDocument.LoadXml(strResponselabel)

                rateresponse = "<RateResponse>" & MyXMLDocument.GetElementsByTagName("rate")(0).OuterXml & "</RateResponse>"

                If MyXMLDocument.GetElementsByTagName("text").Count > 0 Then
                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<response><Error>" & MyXMLDocument.GetElementsByTagName("text")(0).InnerText & "</Error></response>")
                        End Using
                        Return ""
                    Catch ex1 As Exception
                    End Try
                End If


            Catch ex As Exception

                Try
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<response><Error>" & ex.Message & "</Error></response>")
                    End Using
                    Return ""
                Catch ex1 As Exception
                End Try

            End Try



            Dim bmpImage As New System.Drawing.Bitmap(1, 1)

            Dim Font1 As New Font("Tahoma", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim Font2 As New Font("Tahoma", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            'Dim Font3 As New Font("Tahoma", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim Font3 As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim Font4 As New Font("Tahoma", 20, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point)
            Dim Font5 As New Font("Tahoma", 25, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            For i As Integer = 0 To myxml.GetElementsByTagName("TrackingBarcode").Count - 1



                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)
                Dim thickmypen As New Pen(Color.Black, 14)
                Dim mypen4 As New Pen(Color.Black, 4)
                Dim mypen As New Pen(Color.Black, 3)
                Dim mypen2 As New Pen(Color.Black, 2)

                'BLOCK ONE
                Dim imgDHL As System.Drawing.Bitmap
                Try
                    imgDHL = System.Drawing.Bitmap.FromFile("diacomlogo.png") 'Purolator Logo
                    MyGraphics.DrawImage(imgDHL, 20, 20, 300, 138)
                Catch ex As Exception
                End Try
                MyGraphics.FillRectangle(Brushes.Black, 350, 20, 450, 120)
                MyGraphics.DrawString(myxml.GetElementsByTagName("ServiceCode")(0).InnerText, Font1, Brushes.White, 370, 40)
                MyGraphics.DrawLine(mypen, 2, 145, 800, 145)


                'BLOCK TWO
                MyGraphics.DrawString("FROM", Font2, Brushes.Black, 60, 150)

                MyGraphics.DrawString(myxml.GetElementsByTagName("SenderCompany")(0).InnerText, Font3, Brushes.Black, 20, 190)
                MyGraphics.DrawString(myxml.GetElementsByTagName("SenderAddress1")(0).InnerText, Font3, Brushes.Black, 20, 220)
                MyGraphics.DrawString(myxml.GetElementsByTagName("SenderCity")(0).InnerText & " " & myxml.GetElementsByTagName("SenderState")(0).InnerText, Font3, Brushes.Black, 20, 250)


                MyGraphics.DrawString(myxml.GetElementsByTagName("ServiceDescription")(0).InnerText, Font3, Brushes.Black, 540, 150)
                MyGraphics.DrawString(myxml.GetElementsByTagName("SenderPhone")(0).InnerText, Font3, Brushes.Black, 500, 190)
                MyGraphics.DrawString(myxml.GetElementsByTagName("SenderZipCode")(0).InnerText, Font3, Brushes.Black, 500, 250)
                MyGraphics.DrawLine(mypen, 2, 300, 800, 300)


                ' 'BLOCK THREE
                MyGraphics.DrawRectangle(mypen2, 2, 300, 500, 50)
                MyGraphics.DrawString("TO", Font2, Brushes.Black, 60, 303)
                MyGraphics.DrawRectangle(mypen2, 2, 300, 150, 50)

                MyGraphics.DrawRectangle(mypen, 165, 308, 35, 30)
                Try
                    If Val(myxml.GetElementsByTagName("CodAmount")(0).InnerText) > 0 Then
                        MyGraphics.DrawString("X", Font3, Brushes.Black, 167, 308)
                        MyGraphics.DrawString(myxml.GetElementsByTagName("CodAccount")(0).InnerText, Font3, Brushes.Black, 307, 308)
                    End If
                Catch ex As Exception

                End Try

                MyGraphics.DrawString("Collect", Font3, Brushes.Black, 207, 308)
                'Try

                'Catch ex As Exception
                'End Try

                MyGraphics.DrawString("dicom", Font3, Brushes.Black, 507, 308)

                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ReceiverPhone")(0).InnerText, Font3, Brushes.Black, 507, 345)
                Catch ex As Exception
                End Try

                Dim fy As Integer = 350
                Dim fx As Integer = 20
                Dim fxgap As Integer = 35
                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ReceiverCompany")(0).InnerText, Font3, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                Catch ex As Exception
                End Try


                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ReceiverContact")(0).InnerText, Font3, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                Catch ex As Exception
                End Try


                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ReceiverAddress1")(0).InnerText, Font3, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                Catch ex As Exception
                End Try

                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ReceiverAddress2")(0).InnerText, Font3, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                Catch ex As Exception
                End Try
                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ReceiverCity")(0).InnerText & ", " & myxml.GetElementsByTagName("ReceiverState")(0).InnerText, Font3, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                Catch ex As Exception
                End Try
                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("ReceiverZipCode")(0).InnerText, Font2, Brushes.Black, fx, fy)
                    fy = fy + fxgap
                Catch ex As Exception
                End Try

                MyGraphics.DrawRectangle(mypen2, 250, 520, 550, 50)
                MyGraphics.DrawLine(mypen, 2, 570, 800, 570)
                MyGraphics.DrawString("Inv#: ", Font3, Brushes.Black, 270, 525)
                MyGraphics.DrawString(myxml.GetElementsByTagName("Inv")(0).InnerText, Font3, Brushes.Black, 350, 525)


                MyGraphics.DrawString("Invoice#: ", Font3, Brushes.Black, 530, 525)
                MyGraphics.DrawString(myxml.GetElementsByTagName("Invoice")(0).InnerText, Font3, Brushes.Black, 645, 525)



                'BLOCK FOUR
                MyGraphics.DrawString("Special instructions ", Font4, Brushes.Black, 20, 570)
                MyGraphics.DrawString(myxml.GetElementsByTagName("SpecialInstructions")(0).InnerText, Font3, Brushes.Black, 20, 610)

                MyGraphics.DrawLine(mypen, 2, 680, 800, 680)
                MyGraphics.DrawLine(mypen, 620, 570, 620, 680)

                MyGraphics.DrawString("Total", Font4, Brushes.Black, 630, 570)
                MyGraphics.DrawString("Weight:", Font4, Brushes.Black, 630, 610)
                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("TotalWeight")(i).InnerText, Font3, Brushes.Black, 650, 645)
                Catch ex As Exception
                End Try


                'BLOCK FIVE
                MyGraphics.DrawRectangle(mypen, 20, 695, 35, 30)
                Try
                    If myxml.GetElementsByTagName("WeekEnd")(0).InnerText.ToUpper.StartsWith("Y") Then
                        MyGraphics.DrawString("X", Font3, Brushes.Black, 22, 693)
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString("Week-End", Font3, Brushes.Black, 70, 695)


                MyGraphics.DrawRectangle(mypen, 250, 695, 35, 30)
                Try
                    If myxml.GetElementsByTagName("Cod")(0).InnerText.ToUpper.StartsWith("Y") Then
                        MyGraphics.DrawString("X", Font3, Brushes.Black, 252, 693)
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString("C.O.D", Font3, Brushes.Black, 290, 695)


                MyGraphics.DrawRectangle(mypen, 20, 730, 35, 30)
                Try
                    If myxml.GetElementsByTagName("DangerGoods")(0).InnerText.ToUpper.StartsWith("Y") Then
                        MyGraphics.DrawString("X", Font3, Brushes.Black, 22, 728)
                    End If

                Catch ex As Exception

                End Try

                MyGraphics.DrawString("Dang. Goods", Font3, Brushes.Black, 70, 730)

                MyGraphics.DrawRectangle(mypen, 250, 730, 35, 30)
                Try
                    If myxml.GetElementsByTagName("Insurance")(0).InnerText.ToUpper.StartsWith("Y") Then
                        MyGraphics.DrawString("X", Font3, Brushes.Black, 252, 728)
                    End If

                Catch ex As Exception

                End Try

                MyGraphics.DrawString("Insur.", Font3, Brushes.Black, 290, 730)

                MyGraphics.DrawLine(mypen, 2, 770, 800, 770)
                MyGraphics.DrawLine(mypen, 600, 680, 600, 770)


                MyGraphics.DrawString(i + 1, Font2, Brushes.Black, 610, 700)
                MyGraphics.DrawLine(mypen4, 690, 700, 670, 750)
                MyGraphics.DrawString(myxml.GetElementsByTagName("TrackingBarcode").Count, Font2, Brushes.Black, 710, 700)


                'BLOCK FIVE

                MyGraphics.DrawString(myxml.GetElementsByTagName("ShipDate")(0).InnerText, Font3, Brushes.Black, 20, 780)
                MyGraphics.DrawString(myxml.GetElementsByTagName("TrackingNumber")(i).InnerText, Font3, Brushes.Black, 280, 780)
                MyGraphics.DrawString(myxml.GetElementsByTagName("Time")(0).InnerText, Font3, Brushes.Black, 660, 780)

                Dim img4 As System.Drawing.Bitmap = Nothing
                Try
                    img4 = DirectCast(Code128Rendering.MakeBarcodeImage(myxml.GetElementsByTagName("TrackingBarcode")(i).InnerText, 2, True), System.Drawing.Bitmap)
                    MyGraphics.DrawImage(img4, 150, 830, 500, 100)
                Catch ex As Exception
                End Try

                Dim strExportFile As String = labelpath & myxml.GetElementsByTagName("TrackingBarcode")(0).InnerText & "_" & i & ".gif"
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
                Dim sprinterid As String = ""
                Try
                    sprinterid = myxml.GetElementsByTagName("PrinterID")(0).InnerText
                Catch ex As Exception
                    Try
                        sprinterid = myxml.GetElementsByTagName("PRINTERID")(0).InnerText
                    Catch ex1 As Exception

                    End Try
                End Try

                Try
                    If globalprinter <> "" Then
                        sprinterid = globalprinter
                    End If
                Catch ex As Exception

                End Try

                Try
                    PRINTSTR = strExportFile
                    Using PrintDocument2 As New Printing.PrintDocument
                        AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = sprinterid
                        Try
                            PrintDocument2.Print()
                        Catch ex As Exception
                        End Try

                    End Using
                Catch ex As Exception
                End Try


            Next

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<response><Status>Shipment Processed Successfully.</Status>" & rateresponse & "</response>")
            End Using


        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<response><Error>" & ex.Message & "</Error></response>")
            End Using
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
