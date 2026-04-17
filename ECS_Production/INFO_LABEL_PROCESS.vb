Imports GenCode128
Imports System.IO
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing

Public Class INFO_LABEL_PROCESS
    Dim PRINTSTR As String = ""

    Public Function genaric_Newlabel(ByVal sxml As String, ByVal tar As String)
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Dim bmpImage As New System.Drawing.Bitmap(1, 1)


            Dim Font0 As New Font(myxml.GetElementsByTagName("FontName")(0).InnerText, CInt(myxml.GetElementsByTagName("FontSize")(0).InnerText), System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            Try
                If myxml.GetElementsByTagName("FontStyle")(0).InnerText.ToUpper.StartsWith("REGUL") Then
                    Font0 = New Font(myxml.GetElementsByTagName("FontName")(0).InnerText, CInt(myxml.GetElementsByTagName("FontSize")(0).InnerText), System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                ElseIf myxml.GetElementsByTagName("FontStyle")(0).InnerText.ToUpper.StartsWith("BOLD") Then
                    Font0 = New Font(myxml.GetElementsByTagName("FontName")(0).InnerText, CInt(myxml.GetElementsByTagName("FontSize")(0).InnerText), System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                End If
            Catch ex As Exception

            End Try

            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)


            Dim sfor As New StringFormat
            sfor.Alignment = StringAlignment.Center
            sfor.LineAlignment = StringAlignment.Center


            Try


                If myxml.GetElementsByTagName("StringAlignment")(0).InnerText.StartsWith("Near") Then
                    sfor.Alignment = StringAlignment.Near
                    sfor.LineAlignment = StringAlignment.Near
                ElseIf myxml.GetElementsByTagName("StringAlignment")(0).InnerText.StartsWith("Far") Then
                    sfor.Alignment = StringAlignment.Far
                    sfor.LineAlignment = StringAlignment.Far
                ElseIf myxml.GetElementsByTagName("StringAlignment")(0).InnerText.StartsWith("Center") Then
                    sfor.Alignment = StringAlignment.Center
                    sfor.LineAlignment = StringAlignment.Center

                End If
            Catch ex As Exception

            End Try
            MyGraphics.DrawString(myxml.GetElementsByTagName("Data")(0).InnerText, Font0, Brushes.Black, New Rectangle(20, 20, 780, 1150), sfor)









            Dim strExportFile As String = labelpath & myxml.GetElementsByTagName("FileName")(0).InnerText & ".gif"
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)


            Try
                PRINTSTR = strExportFile
                Using PrintDocument2 As New Printing.PrintDocument
                    AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0


                    Try
                        If globalprinter <> "" Then
                            PrintDocument2.PrinterSettings.PrinterName = globalprinter
                        Else
                            PrintDocument2.PrinterSettings.PrinterName = myxml.GetElementsByTagName("PrinterID")(0).InnerText
                        End If

                    Catch ex As Exception

                    End Try



                    Try
                        PrintDocument2.PrinterSettings.Copies = myxml.GetElementsByTagName("NoOfCopies")(0).InnerText
                    Catch ex As Exception
                    End Try

                    Try
                        PrintDocument2.Print()
                    Catch ex As Exception

                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar)
                            sw.Write("<response><Error>" & ex.Message & "</Error></response>")
                        End Using
                    End Try

                End Using
            Catch ex As Exception
            End Try

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar)
                sw.Write("<response><Status>Label processed successfully . </Status></response>")
            End Using


        Catch ex As Exception
        End Try
        Return ""
    End Function






    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(PRINTSTR)
        ' im.RotateFlip(RotateFlipType.Rotate90FlipNone)
        e.Graphics.DrawImage(im, 0, 5, 390, 600)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
End Class
