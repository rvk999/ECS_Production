Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.Drawing
Imports System.IO

Public Class CLRW_FEDEX_label
    Public strExportFile As String = ""
    Public imagename As String = "788039528243-1.JPG"
    Public Function generateFedEXDOC_PackingSlip(ByVal xmldata As String, ByVal tar As String) As String
        Dim orgpath As String = ""
        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(xmldata)
            Try
                For i As Integer = 0 To mxml.GetElementsByTagName("TrackingNumber").Count - 1
                    orgpath = labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText
                    Try
                        orgpath = labelpath & imagename
                        If File.Exists(labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".jpeg") Then
                            strExportFile = labelpath & "FDA" & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".jpeg"
                            orgpath = labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".jpeg"
                        ElseIf File.Exists(labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".gif") Then
                            orgpath = labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".gif"
                            strExportFile = labelpath & "FDA" & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".gif"
                        Else
                            orgpath = labelpath & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".jpg"
                            strExportFile = labelpath & "FDA" & mxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".jpg"
                        End If
                    Catch ex As Exception
                    End Try

                    Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

                    Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
                    bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height))
                    Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
                    grapicsNewPicture.Clear(Color.White)
                    Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                    Dim MyMediumFontdoc As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                    grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

                    Dim stPnt As Integer = 20
                    'grapicsNewPicture.DrawLine(Pens.Black, 0, 800, 800, 1210)

                    Dim mypen As New Pen(Color.Black, 2)
                    'grapicsNewPicture.DrawRectangle(mypen, 20, 1220, 765, 400)


                    Dim sf As New StringFormat
                    'sf.Alignment = StringAlignment.Near

                    'MyMediumFont = New Font("Tahoma", 26, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    'grapicsNewPicture.DrawString(mxml.GetElementsByTagName("SalesOrder")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), New Rectangle(20, 1250, 760, 40), sf)  '20, 1250)
                    'sf.Alignment = StringAlignment.Far
                    'grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DeliveryNumber")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), New Rectangle(20, 1250, 760, 40), sf)  '500, 1250)

                    MyMediumFont = New Font("Tahoma", 15, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)





                    'Dim pxml As New XmlDocument
                    'pxml.LoadXml(xmldata)


                    Dim xpos As Integer = 20
                    Dim ypos As Integer = 1250
                    Dim gap As Integer = 40
                    Try
                        grapicsNewPicture.DrawString("FDA#  " & mxml.GetElementsByTagName("FDADATA")(i).InnerText, MyMediumFont, New SolidBrush(Color.Black), 95, 719)
                    Catch ex As Exception
                        grapicsNewPicture.DrawString("FDA#  ", MyMediumFont, New SolidBrush(Color.Black), 95, 719)
                    End Try

                    Try
                        System.IO.File.Delete(strExportFile)
                    Catch ex As Exception

                    End Try
                    bmpOriginal.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Png)
                    imgOriginal.Dispose()
                    bmpOriginal.Dispose()
                    grapicsNewPicture.Dispose()

                    Try

                        printstr = strExportFile
                        Dim sPrinterID As String = ""
                        Try
                            sPrinterID = mxml.GetElementsByTagName("PRINTERID")(0).InnerText
                        Catch ex As Exception

                        End Try

                        carrier = "FEDEX"
                        Try
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            'PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                            Try
                                If sPrinterID <> "" Then
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                Else
                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                End If
                            Catch ex As Exception

                            End Try
                            PrintDocument2.Print()
                        Catch ex As Exception
                            PrintDocument2.Dispose()
                        End Try
                    Catch ex As Exception
                        PrintDocument2.Dispose()
                    End Try
                Next
            Catch ex As Exception

            End Try
        Catch ex As Exception
        End Try
        Return "<Response>Print procesed successfully</Response>"
    End Function
End Class
