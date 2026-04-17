Imports GenCode128
Imports System.IO
Imports System.Drawing
Imports System.Xml
Imports System.Drawing.Printing
Public Class DATELABEL
    Dim PRINTSTR As String = ""
    Public Function prepareLabel(ByVal sxml As String, ByVal tar As String)
        Try

            '  Dim labelpath As String = lookupfolder & "shipping\"
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Dim bmpImage As New System.Drawing.Bitmap(1, 1)

            Dim FromFont1 As New Font("Tahoma", 85, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(1200, 800))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)
            Try
                Dim drawFormat As New System.Drawing.StringFormat
                drawFormat.Alignment = StringAlignment.Center
                'drawFormat.FormatFlags = StringFormatFlags.DirectionVertical
                MyGraphics.DrawString(myxml.GetElementsByTagName("Date")(0).InnerText, FromFont1, New SolidBrush(Color.Black), New Rectangle(50, 350, 1150, 550), drawFormat)
            Catch ex As Exception
                MyGraphics.DrawString(Now.Year & "." & Now.Month & "." & Now.Day, FromFont1, New SolidBrush(Color.Black), 80, 80)
            End Try
            Dim strExportFile As String = ""
            If myxml.GetElementsByTagName("FileName").Count > 0 Then
                strExportFile = labelpath & myxml.GetElementsByTagName("FileName")(0).InnerText & ".gif"
            Else

                strExportFile = labelpath & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Second & ".gif"

            End If
            strExportFile = labelpath & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Second & ".gif"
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
                Try
                    PrintDocument2.PrinterSettings.Copies = myxml.GetElementsByTagName("NumberOfCopies")(0).InnerText
                Catch ex As Exception
                End Try

                Try
                    If sPrinterId = "" Then
                        sPrinterId = globalprinter
                    End If
                Catch ex As Exception

                End Try


                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                PrintDocument2.PrinterSettings.PrinterName = sPrinterId

             
                Try
                    PrintDocument2.Print()
                Catch ex As Exception
                End Try

            End Using
        Catch ex As Exception

        End Try
            Return ""
    End Function


    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(PRINTSTR)
        im.RotateFlip(RotateFlipType.Rotate90FlipNone)
        e.Graphics.DrawImage(im, 0, 0, 390, 600)
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
End Class
