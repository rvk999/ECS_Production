Imports System.Xml
Imports System.IO
Imports System.Text
Imports System.Drawing
Imports System.Drawing.Printing
Imports BarcodeLib
Imports GenCode128
Public Class ECSPWL

    Public PrintDocument2 As New PrintDocument
    Dim MyXML As New System.Xml.XmlDocument
    Dim printlength As Integer = 610
    Dim printstr As String = ""
    Dim carrier As String = ""

    Dim labellength As Integer = 200
    Dim labelwidth As Integer = 400
    Public Sub PWLabel(ByVal strxml As String, ByVal tar As String)
        Try

            Try
                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
            Catch ex As Exception
            End Try

            MyXML.LoadXml(strxml)


            Dim layoutxml As New XmlDocument
            layoutxml.Load("C:\Shipping\PWL_Layouts\" & MyXML.GetElementsByTagName("LABELNAME")(0).InnerText & "\Label.xml")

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
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(layoutxml.GetElementsByTagName("LABELWIDTH")(0).InnerText, layoutxml.GetElementsByTagName("LABELHEIGHT")(0).InnerText))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)
            Try
                labelwidth = layoutxml.GetElementsByTagName("PRINTWIDTH")(0).InnerText
                labellength = layoutxml.GetElementsByTagName("PRINTHEIGHT")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                For pwi As Integer = 0 To layoutxml.GetElementsByTagName("PWC").Count - 1

                    Dim sxml As New XmlDocument
                    sxml.LoadXml("<PWC>" & layoutxml.GetElementsByTagName("PWC")(pwi).InnerXml & "</PWC>")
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
                        Try

                            If sxml.GetElementsByTagName("DATAFIELD")(0).InnerText <> "" Then
                                MyGraphics.DrawString(MyXML.GetElementsByTagName(sxml.GetElementsByTagName("DATAFIELD")(0).InnerText)(0).InnerText, PWFont, Brushes.Black, Val(sxml.GetElementsByTagName("X")(0).InnerText), Val(sxml.GetElementsByTagName("Y")(0).InnerText))
                            Else
                                MyGraphics.DrawString(sxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(sxml.GetElementsByTagName("X")(0).InnerText), Val(sxml.GetElementsByTagName("Y")(0).InnerText))
                            End If

                        Catch ex As Exception
                        End Try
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
                        Try
                            If sxml.GetElementsByTagName("DATAFIELD")(0).InnerText <> "" Then
                                imgzip = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName(sxml.GetElementsByTagName("DATAFIELD")(0).InnerText)(0).InnerText, 2, True), System.Drawing.Bitmap)
                            Else
                                imgzip = DirectCast(Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True), System.Drawing.Bitmap)
                            End If
                        Catch ex As Exception

                        End Try
                        ' imgzip = DirectCast(Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True), System.Drawing.Bitmap)
                        'imgzip = Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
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
                            bmpImageLogo = System.Drawing.Bitmap.FromFile(sxml.GetElementsByTagName("IMGNAME")(0).InnerText)
                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
                            Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                            Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                            MyGraphics.DrawImage(bmpImageLogo, px, py, px1, py1)


                        Catch ex As Exception
                        End Try

                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "RECT" Then
                        Try

                            Dim pwBrush As New SolidBrush(Color.Black)
                            Dim pwpen As New Pen(pwBrush, Val(sxml.GetElementsByTagName("SIZE")(0).InnerText))

                            Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)

                            Dim WIDTH As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                            Dim HEIGHT As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)

                            MyGraphics.DrawRectangle(pwpen, px, py, WIDTH, HEIGHT)


                        Catch ex As Exception
                        End Try


                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "LOGO" Then
                        Try

                            Dim bmpImageLogo As System.Drawing.Bitmap
                            bmpImageLogo = New System.Drawing.Bitmap(1, 1)
                            'MyGraphics = Graphics.FromImage(bmpImageLogo)
                            bmpImageLogo = System.Drawing.Bitmap.FromFile(sxml.GetElementsByTagName("LOGOPATH")(0).InnerText)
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


    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)
        e.Graphics.DrawImage(im, 0, 0, labelwidth, labellength)
                Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub

End Class
