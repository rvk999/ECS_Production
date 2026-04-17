
Imports System.Net
Imports System.Xml
Imports System.Xml.Serialization
Imports System.IO
Imports System.IO.Ports
Imports System.Drawing.Printing
Imports System.Drawing
Imports GenCode128
Imports System.Reflection
Imports System.Runtime.InteropServices
Imports System.ComponentModel
Imports System.Collections
Imports System.Windows.Forms
Imports System.Diagnostics
Imports System.Text

Imports System.Threading

Public Class DaviesProcess


    Public Function processShipment(ByVal sxml As String, ByVal tar As String)

        Try
            Dim sReplyXML As String = Nothing
            Dim sRequestXML As String


            sRequestXML = sxml


            Dim myRequestFDX As HttpWebRequest
            myRequestFDX = CType(HttpWebRequest.Create("http://www.daviesturner.net/DTBooking/DTBookingService.svc/getBooking"), HttpWebRequest)
            myRequestFDX.AllowAutoRedirect = False
            myRequestFDX.Method = "POST"
            'myRequestFDX.ContentType = "application/x-www-form-urlencoded"
            myRequestFDX.ContentType = "application/xml; charset=utf-8"


            'Create post stream
            Dim RequestSWFDX As StreamWriter
            RequestSWFDX = New StreamWriter(myRequestFDX.GetRequestStream())
            RequestSWFDX.Write(sRequestXML)
            RequestSWFDX.Flush()
            RequestSWFDX.Close()


            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim ResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)
                Dim ResponseStream As Stream = ResponseFDX.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                Dim readStream = New StreamReader(ResponseStream, encode)
                sReplyXML = readStream.ReadToEnd()
                Try
                    sReplyXML = sReplyXML.Replace("><", ">" & vbCrLf & "<")
                Catch ex As Exception

                End Try
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    objWriter.WriteLine(sReplyXML)
                    objWriter.Close()
                Catch ex As Exception

                End Try


                Try
                    Dim rxml As New XmlDocument
                    rxml.LoadXml(sReplyXML)

                    Me.prepareLabel(sxml, rxml.GetElementsByTagName("Barcode")(0).InnerText, rxml.GetElementsByTagName("DTBookingRef")(0).InnerText, sReplyXML)
                Catch ex As Exception

                End Try


            Catch ex As Exception



            End Try


        Catch ex As Exception

        End Try

        Return ""
    End Function


    Public Function prepareLabel(ByVal sxml As String, ByVal trackno As String, ByVal dref As String, ByVal rxml As String)

        Try
            Dim MyXML As New XmlDocument
            MyXML.LoadXml(sxml)

            Dim rxmldoc As New XmlDocument
            rxmldoc.LoadXml(rxml)

            Try

                For i As Integer = 0 To MyXML.GetElementsByTagName("Packagecount")(0).InnerText - 1

                    trackno = rxmldoc.GetElementsByTagName("Barcode")(i).InnerText

                    Dim img As system.Drawing.Bitmap = Nothing
                    img = DirectCast(Code128Rendering.MakeBarcodeImage(trackno, 2, True), system.Drawing.Bitmap)
                    Dim bmpImage As New system.Drawing.Bitmap(1, 1)
                    Dim MySmallFont As New Font("Arial Narrow", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MyMediumFont As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MyLargeFont As New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MyHeaderFont As New Font("Arial Narrow", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MyFont As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MyGraphics As Graphics = Nothing
                    MyGraphics = Graphics.FromImage(bmpImage)
                    bmpImage = New system.Drawing.Bitmap(bmpImage, New Size(800, 1160))
                    MyGraphics = Graphics.FromImage(bmpImage)
                    MyGraphics.Clear(Color.White)

                    ' MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1159))
                    'MyGraphics.DrawString(MyXML.GetElementsByTagName("Name")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)

                    Try
                        MyGraphics.DrawString("Ship Date: " & Now.Day & " / " & Now.Month & " / " & Now.Year, MyMediumFont, New SolidBrush(Color.Black), 520, 130)
                    Catch ex As Exception
                        MyGraphics.DrawString("Ship Date: " & MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 520, 30)
                    End Try

                    Try
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 20)
                    Catch ex As Exception

                    End Try


                    MyGraphics.DrawString(MyXML.GetElementsByTagName("Name")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 50)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("Address1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 80)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("Address2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 110)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("PostCode")(0).InnerText & "   " & MyXML.GetElementsByTagName("Address3")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 140)
                    ' MyGraphics.DrawString(MyXML.GetElementsByTagName("PostCode")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 170)

                    MyGraphics.DrawString("SHIP TO:", MyHeaderFont, New SolidBrush(Color.Black), 30, 200)
                    'MyGraphics.DrawString("TO:", MyHeaderFont, New SolidBrush(Color.Black), 50, 240)
                    ' MyGraphics.DrawString(MyXML.GetElementsByTagName("Name")(1).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 200)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("Name")(1).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 240)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("Street")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 280)
                    'MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 320)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("TownCity")(0).InnerText & " " & MyXML.GetElementsByTagName("PostCode")(1).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 320)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("Country")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 360)
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ContactTelephone")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 150, 400)
                    Dim r As New Rectangle(5, 485, 790, 13)
                    Dim b As Brush = Brushes.Black
                    MyGraphics.FillRectangle(b, r)
                    MyGraphics.FillRectangle(Brushes.Black, r)
                    Try
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)

                        If MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText.ToString().Trim() = "" Then

                        Else
                            MyGraphics.DrawString("BROKER CARRIER NAME: " & MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, 575)
                        End If
                    Catch ex As Exception
                    End Try
                    MyGraphics.DrawImage(img, 100, 630, 570, 180)
                    MyGraphics.DrawString("Track # " & trackno, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
                    r = New Rectangle(5, 910, 790, 13)
                    MyGraphics.FillRectangle(b, r)
                    MyGraphics.FillRectangle(Brushes.Black, r)

                    '' MyGraphics.DrawString("DT Booking Ref #: " & dref, MyMediumFont, New SolidBrush(Color.Black), 30, 950)



                    MyGraphics.DrawString(i + 1 & " OF " & MyXML.GetElementsByTagName("Packagecount")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 1025)


                    'Try

                    '    Dim dimg As system.Drawing.Bitmap = Nothing
                    '    dimg = DirectCast(Code128Rendering.MakeBarcodeImage(dref, 2, True), system.Drawing.Bitmap)
                    '    MyGraphics.DrawImage(dimg, 200, 980, 400, 100)
                    'Catch ex As Exception

                    'End Try

                    Try

                        Dim bmpImageLogo As system.Drawing.Bitmap
                        bmpImageLogo = New system.Drawing.Bitmap(1, 1)
                        'MyGraphics = Graphics.FromImage(bmpImageLogo)
                        bmpImageLogo = system.Drawing.Bitmap.FromFile(Application.StartupPath & "\Davies.png")

                        MyGraphics.DrawImage(bmpImageLogo, 550, 520, 200, 85)
                    Catch ex As Exception
                    End Try



                    Try

                        Dim bmpImageLogo As system.Drawing.Bitmap
                        bmpImageLogo = New system.Drawing.Bitmap(1, 1)
                        'MyGraphics = Graphics.FromImage(bmpImageLogo)
                        bmpImageLogo = system.Drawing.Bitmap.FromFile(Application.StartupPath & "\logo.gif")

                        MyGraphics.DrawImage(bmpImageLogo, 600, 20, 150, 85)
                    Catch ex As Exception
                    End Try


                    ' MyGraphics.DrawString("Shipment   #: " & MyXML.GetElementsByTagName("REFNUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 995)
                    ' MyGraphics.DrawString("PO    #: " & MyXML.GetElementsByTagName("PONUMBER")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 30, 1040)
                    ' MyGraphics.DrawString(MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 620, 950)
                    '  MyGraphics.DrawString((i + 1) & " of " & MyXML.GetElementsByTagName("TRACKINGNUMBER").Count, MyHeaderFont, New SolidBrush(Color.Bl'ack), 620, 950)

                    ''  MyGraphics.DrawString(MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 620, 1010)

                    'MyGraphics.DrawString("[" & MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText & "]", MyMediumFont, New SolidBrush(Color.Black), 620, 1070)

                    MyGraphics.Flush()

                    Dim strExportFile As String = labelpath & trackno & "-" & i & ".gif"
                    Try

                        Dim fi As New FileInfo(strExportFile)
                        If fi.Exists Then
                            'strExportFile = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText & "-" & MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText & i & ".gif"

                            fi.Delete()
                        End If
                        'File.Delete(strExportFile)
                    Catch ex As Exception

                    End Try
                    bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
                    Try
                        Try
                            bmpImage.Dispose()
                        Catch ex As Exception

                        End Try

                        printstr = strExportFile
                        Dim sPrinterID As String = "ECSSHIP"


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
                    PrintDocument2.Dispose()

                Next
            Catch ex As Exception


            End Try


        Catch ex As Exception

        End Try


        Return ""

    End Function

End Class
