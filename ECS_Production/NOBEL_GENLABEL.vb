Imports System.IO
Imports System.Drawing
Imports System.Drawing.Imaging
Imports GenCode128
Imports System.Xml
Public Class NOBEL_GENLABEL
    Dim PRINTSTR As String = ""


    Public Function prepareLabel(ByVal sxml As String, ByVal tar As String)
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            For i As Integer = 0 To myxml.GetElementsByTagName("Weight").Count - 1



                Dim MyLargeFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont1 As New Font("Tahoma", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont2 As New Font("Tahoma", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim TOPOSTALCODE As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                Dim FromFont As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim ToFont As New Font("Tahoma", 21, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyMediumFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim toFont1 As New Font("Tahoma", 35, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)


                Dim mypen As New Pen(Color.Black, 3)


                'BLOCK ONE

                Dim sfy As Integer = 20
                MyGraphics.DrawString(myxml.GetElementsByTagName("FromCompany")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                Try
                    If myxml.GetElementsByTagName("FromContact")(0).InnerText <> "" Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(myxml.GetElementsByTagName("FromContact")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("FromAddress1")(0).InnerText <> "" Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress1")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("FromAddress2")(0).InnerText <> "" Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress2")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("FromCityStaeZip")(0).InnerText <> "" Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(myxml.GetElementsByTagName("FromCityStaeZip")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("FromCountry")(0).InnerText <> "" Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(myxml.GetElementsByTagName("FromCountry")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("FromPhone")(0).InnerText <> "" Then
                        sfy = sfy + 30
                        MyGraphics.DrawString(myxml.GetElementsByTagName("FromPhone")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                    End If
                Catch ex As Exception
                End Try


                'MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress1")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 80)
                'MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress2")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 110)
                'MyGraphics.DrawString(myxml.GetElementsByTagName("FromCityStaeZip")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 140)
                'MyGraphics.DrawString("Phone: " & myxml.GetElementsByTagName("FromPhone")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 170)
                MyGraphics.DrawString("Date: " & myxml.GetElementsByTagName("ShipDate")(0).InnerText, FromFont, New SolidBrush(Color.Black), 560, 140)


                Dim sty As Integer = 280

                MyGraphics.DrawString("To", ToFont, New SolidBrush(Color.Black), 20, 250)

                MyGraphics.DrawString(myxml.GetElementsByTagName("ToCompany")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 280)
                Try
                    If myxml.GetElementsByTagName("ToContact")(0).InnerText <> "" Then
                        sty = sty + 28
                        MyGraphics.DrawString(myxml.GetElementsByTagName("ToContact")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("ToAddress1")(0).InnerText <> "" Then
                        sty = sty + 28
                        MyGraphics.DrawString(myxml.GetElementsByTagName("ToAddress1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("ToAddress2")(0).InnerText <> "" Then
                        sty = sty + 28
                        MyGraphics.DrawString(myxml.GetElementsByTagName("ToAddress2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
                    End If
                Catch ex As Exception
                End Try
                Try
                    If myxml.GetElementsByTagName("ToCityStaeZip")(0).InnerText <> "" Then
                        sty = sty + 40
                        MyGraphics.DrawString(myxml.GetElementsByTagName("ToCityStaeZip")(0).InnerText, toFont1, New SolidBrush(Color.Black), 20, sty)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("ToCountry")(0).InnerText <> "" Then
                        sty = sty + 50
                        MyGraphics.DrawString(myxml.GetElementsByTagName("ToCountry")(0).InnerText, toFont1, New SolidBrush(Color.Black), 20, sty)
                    End If
                Catch ex As Exception
                End Try
                Try
                    If myxml.GetElementsByTagName("ToPhone")(0).InnerText <> "" Then
                        sty = sty + 53
                        MyGraphics.DrawString(myxml.GetElementsByTagName("ToPhone")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
                    End If
                Catch ex As Exception
                End Try

                'MyGraphics.DrawString(myxml.GetElementsByTagName("ToContact")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 270)
                'MyGraphics.DrawString(myxml.GetElementsByTagName("ToAddress1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 310)
                'MyGraphics.DrawString(myxml.GetElementsByTagName("ToAddress2")(0).InnerText, MyLargeFont1, New SolidBrush(Color.Black), 20, 340)
                'MyGraphics.DrawString(myxml.GetElementsByTagName("ToCityStaeZip")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 390)
                'MyGraphics.DrawString(myxml.GetElementsByTagName("ToCountry")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 430)



                MyGraphics.DrawString("Instructions", FromFont, New SolidBrush(Color.Black), 20, 515)
                Try
                    If myxml.GetElementsByTagName("Instruction")(0).InnerText.Trim.StartsWith("AGX") Then
                        MyGraphics.FillRectangle(Brushes.Black, 20, 545, System.Windows.Forms.TextRenderer.MeasureText(myxml.GetElementsByTagName("Instruction")(0).InnerText, MyLargeFont1).Width, System.Windows.Forms.TextRenderer.MeasureText(myxml.GetElementsByTagName("Instruction")(0).InnerText, MyLargeFont1).Height)
                        MyGraphics.DrawString(myxml.GetElementsByTagName("Instruction")(0).InnerText, MyLargeFont1, New SolidBrush(Color.White), 20, 540)
                    Else
                        MyGraphics.DrawString(myxml.GetElementsByTagName("Instruction")(0).InnerText, MyLargeFont1, New SolidBrush(Color.Black), 20, 540)
                    End If
                Catch ex As Exception
                    MyGraphics.DrawString(myxml.GetElementsByTagName("Instruction")(0).InnerText, MyLargeFont1, New SolidBrush(Color.Black), 20, 540)
                End Try



                MyGraphics.DrawString("Account#: " & myxml.GetElementsByTagName("Account")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 644)
                Try
                    MyGraphics.DrawString("Shipment-ID:" & myxml.GetElementsByTagName("ShipmentID")(i).InnerText, FromFont, New SolidBrush(Color.Black), 20, 680)
                Catch ex As Exception
                    MyGraphics.DrawString("Shipment-ID:" & myxml.GetElementsByTagName("ShipmentID")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 680)
                End Try




                'Dim mypen As New Pen(Color.Black, 2)
                MyGraphics.DrawString("Packages:" & i + 1 & "/" & myxml.GetElementsByTagName("Weight").Count, FromFont, New SolidBrush(Color.Black), 500, 644)
                MyGraphics.DrawString("Weight:" & myxml.GetElementsByTagName("Weight")(i).InnerText, FromFont, New SolidBrush(Color.Black), 500, 680)


                MyGraphics.DrawLine(mypen, 20, 720, 800, 720)
                MyGraphics.DrawString("Content:" & myxml.GetElementsByTagName("Content")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 750)
                MyGraphics.DrawLine(mypen, 20, 800, 800, 800)


                MyGraphics.DrawString("Sender Ref :" & myxml.GetElementsByTagName("SenderRef")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 840)
                MyGraphics.DrawString("Receiver Ref: " & myxml.GetElementsByTagName("ReceiverRef")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 880)

                MyGraphics.DrawLine(mypen, 20, 930, 800, 930)



                Dim img1 As Image = DirectCast(Code128Rendering.MakeBarcodeImage(myxml.GetElementsByTagName("BarCodeValue")(0).InnerText, 2, False), System.Drawing.Bitmap)

                MyGraphics.DrawImage(img1, 100, 960, 600, 100)

                MyGraphics.DrawString("" & myxml.GetElementsByTagName("SAPCustno")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 1120)


                Dim strExportFile As String = labelpath & myxml.GetElementsByTagName("ShipmentID")(0).InnerText & "_" & i & ".gif"
                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)



                PRINTSTR = strExportFile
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

            Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                sw.Write("<response>" & vbCrLf & "<Status> Processed Sucussfully.</Status>" & vbCrLf & "</response>")
            End Using

        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                sw.Write("<response>" & vbCrLf & "<Status> Processed Sucussfully.</Status>" & vbCrLf & "</response>")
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
