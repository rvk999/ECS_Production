Imports GenCode128
Imports System.IO
Imports System.Xml
Imports System.Drawing.Printing
Imports System.Drawing
Public Class ErrorLabelProcess
    Dim printerid As String = ""
    Public Function PrintGenLabel(ByVal strxml As String, ByVal tar As String)
        Dim MyXML As New XmlDocument

        Dim carrier As String = ""
        Dim response As String = "Shipment Processed Successfully"
        Try
            Try
                System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
            Catch ex As Exception
            End Try

            MyXML.LoadXml(strxml)
            Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("ORDERNUMBER")(0).InnerText & ".gif"
            Try

                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try



        Try
            'Dim img As System.Drawing.Bitmap = Nothing
            'img = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, 2, True), System.Drawing.Bitmap)
            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            Dim MySmallFont As New Font("Arial Narrow", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont1 As New Font("Arial Narrow", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyLargeFont As New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFont As New Font("Arial Narrow", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


            Dim MyErrorHeaderFont As New Font("Tahoma", 150, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont As New Font("Arial Narrow", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1160))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)

            Dim FromFont As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            Dim ToFont As New Font("Tahoma", 21, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont2 As New Font("Tahoma", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim toFont1 As New Font("Tahoma", 26, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)




            'BLOCK ONE

            Dim sfy As Integer = 20
            MyGraphics.DrawString(MyXML.GetElementsByTagName("FromCompany")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
            Try
                If MyXML.GetElementsByTagName("FromContact")(0).InnerText <> "" Then
                    sfy = sfy + 30
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("FromContact")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                End If
            Catch ex As Exception
            End Try


            Try
                If MyXML.GetElementsByTagName("FromAddress1")(0).InnerText <> "" Then
                    sfy = sfy + 30
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("FromAddress1")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                End If
            Catch ex As Exception
            End Try

            Try
                If MyXML.GetElementsByTagName("FromAddress2")(0).InnerText <> "" Then
                    sfy = sfy + 30
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("FromAddress2")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                End If
            Catch ex As Exception
            End Try


            Try
                If MyXML.GetElementsByTagName("FromCityStaeZip")(0).InnerText <> "" Then
                    sfy = sfy + 30
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("FromCityStaeZip")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                End If
            Catch ex As Exception
            End Try

            Try
                If MyXML.GetElementsByTagName("FromCountry")(0).InnerText <> "" Then
                    sfy = sfy + 30
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("FromCountry")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                End If
            Catch ex As Exception
            End Try

            Try
                If MyXML.GetElementsByTagName("FromPhone")(0).InnerText <> "" Then
                    sfy = sfy + 30
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("FromPhone")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                End If
            Catch ex As Exception
            End Try


            'MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress1")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 80)
            'MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress2")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 110)
            'MyGraphics.DrawString(myxml.GetElementsByTagName("FromCityStaeZip")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 140)
            'MyGraphics.DrawString("Phone: " & myxml.GetElementsByTagName("FromPhone")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 170)
            ' MyGraphics.DrawString("Date: " & MyXML.GetElementsByTagName("ShipDate")(0).InnerText, FromFont, New SolidBrush(Color.Black), 560, 140)


            Dim sty As Integer = 230

            MyGraphics.DrawString("To", ToFont, New SolidBrush(Color.Black), 20, 200)

            MyGraphics.DrawString(MyXML.GetElementsByTagName("ToCompany")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
            Try
                If MyXML.GetElementsByTagName("ToContact")(0).InnerText <> "" Then
                    sty = sty + 28
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ToContact")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
                End If
            Catch ex As Exception
            End Try


            Try
                If MyXML.GetElementsByTagName("ToAddress1")(0).InnerText <> "" Then
                    sty = sty + 28
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ToAddress1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
                End If
            Catch ex As Exception
            End Try


            Try
                If MyXML.GetElementsByTagName("ToAddress2")(0).InnerText <> "" Then
                    sty = sty + 28
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ToAddress2")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
                End If
            Catch ex As Exception
            End Try
            Try
                If MyXML.GetElementsByTagName("ToCityStaeZip")(0).InnerText <> "" Then
                    sty = sty + 40
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ToCityStaeZip")(0).InnerText, toFont1, New SolidBrush(Color.Black), 20, sty)
                End If
            Catch ex As Exception
            End Try


            Try
                If MyXML.GetElementsByTagName("ToCountry")(0).InnerText <> "" Then
                    sty = sty + 50
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ToCountry")(0).InnerText, toFont1, New SolidBrush(Color.Black), 20, sty)
                End If
            Catch ex As Exception
            End Try
            Try
                If MyXML.GetElementsByTagName("ToPhone")(0).InnerText <> "" Then
                    sty = sty + 53
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ToPhone")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
                End If
            Catch ex As Exception
            End Try





            Dim r As New Rectangle(5, 455, 790, 10)
            Dim b As Brush = Brushes.Black
            MyGraphics.FillRectangle(b, r)
            MyGraphics.FillRectangle(Brushes.Black, r)




            Try
                If MyXML.GetElementsByTagName("CARRIERFONT").Count > 0 Then
                    Try
                        MyLargeFont = New Font("Arial Narrow", MyXML.GetElementsByTagName("CARRIERFONT")(0).InnerText, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 500)
                    Catch ex As Exception
                    End Try
                    MyLargeFont = New Font("Arial Narrow", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Else
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 460)
                End If


            Catch ex As Exception
                MyGraphics.DrawString(MyXML.GetElementsByTagName("CARRIERNAME")(0).InnerText, MyLargeFont, New SolidBrush(Color.Black), 20, 460)
            End Try

            Try
                If MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText.ToString().Trim() = "" Then

                Else
                    MyGraphics.DrawString("BROKER CARRIER NAME: " & MyXML.GetElementsByTagName("BROCKERCARRIERNAME")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 30, 575)
                End If
            Catch ex As Exception
            End Try


            MyGraphics.DrawString("ERROR ", MyErrorHeaderFont, New SolidBrush(Color.Black), 10, 530)

            'MyGraphics.DrawImage(img, 100, 630, 570, 180)
            'Try
            '    If MyXML.GetElementsByTagName("DISPLAYBARCODE").Count > 0 Then
            '        MyGraphics.DrawString(MyXML.GetElementsByTagName("DISPLAYBARCODE")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
            '    Else
            '        MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
            '    End If
            'Catch ex As Exception
            '    MyGraphics.DrawString("Track/PRO # " & MyXML.GetElementsByTagName("TRACKINGNUMBER")(i).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 175, 825)
            'End Try

            r = New Rectangle(5, 780, 790, 10)
            MyGraphics.FillRectangle(b, r)
            MyGraphics.FillRectangle(Brushes.Black, r)
            Dim y As Integer = 800
            MyGraphics.DrawString("Order #: " & MyXML.GetElementsByTagName("ORDERNUMBER")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 30, y)
            MyGraphics.DrawString("Shipment   #: " & MyXML.GetElementsByTagName("REFNUMBER")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 30, y + 30) '995)
            MyGraphics.DrawString("PO    #: " & MyXML.GetElementsByTagName("PONUMBER")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 30, y + 60) '1040)
            'MyGraphics.DrawString("HU ID    #: " & MyXML.GetElementsByTagName("HUID")(0).InnerText, MyMediumFont1, New SolidBrush(Color.Black), 30, 1040) '1040)

            '  MyGraphics.DrawString(MyXML.GetElementsByTagName("PACKAGENUMBER")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 620, 950)
            '  MyGraphics.DrawString((i + 1) & " of " & MyXML.GetElementsByTagName("TRACKINGNUMBER").Count, MyHeaderFont, New SolidBrush(Color.Bl'ack), 620, 950)

            'Try
            '    Dim ermsg As String = MyXML.GetElementsByTagName("ErrorMsg")(0).InnerText

            '    If ermsg.Length > 50 Then
            '        ermsg = ermsg.Insert(50, vbCrLf)
            '    End If
            '    MyGraphics.DrawString(ermsg, MyMediumFont, New SolidBrush(Color.Black), 30, y + 85) '1040)

            'Catch ex As Exception
            'End Try
            Try
                Dim ermsg As String = MyXML.GetElementsByTagName("ErrorMsg")(0).InnerText


                Dim DestinationRectangle As Rectangle = New Rectangle(30, y + 85, 780, 120)
                Using sf As New StringFormat()
                    If ermsg.Length < 97 Then
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("ErrorMsg")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), DestinationRectangle, sf)
                    Else
                        MyGraphics.DrawString(MyXML.GetElementsByTagName("ErrorMsg")(0).InnerText, MyMediumFont2, New SolidBrush(Color.Black), DestinationRectangle, sf)
                    End If
                End Using


            Catch ex As Exception

            End Try


            Try
                'Dim b2 As New BarcodeLib.Barcode(BarcodeLib.TYPE.UPCA, "038000356216", Color.Black, Color.White, 300, 150)
                'Dim img1 As Image = createBarcode(MyXML.GetElementsByTagName("HU")(0).InnerText)
                Dim br As New BarcodeLib.Barcode.Linear.Linear
                br.Data = MyXML.GetElementsByTagName("HU")(0).InnerText
                br.ShowText = True
                br.TextFont = New Font("Tahoma", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                br.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                br.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Inch
                br.BarWidth = 0.039
                br.SData = MyXML.GetElementsByTagName("HU")(0).InnerText
                Try
                    Dim img1 As System.Drawing.Bitmap = br.drawBarcode()
                    MyGraphics.DrawImage(img1, 140, 1020)
                Catch ex As Exception
                    br.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
                    Dim img1 As System.Drawing.Bitmap = br.drawBarcode()
                    MyGraphics.DrawImage(img1, 140, 1020)
                End Try

                'MyGraphics.DrawString(MyXML.GetElementsByTagName("HU")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 250, 1134)
            Catch ex As Exception
            End Try


            MyGraphics.DrawString(MyXML.GetElementsByTagName("DATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 620, 1010)

            ' MyGraphics.DrawString("[" & MyXML.GetElementsByTagName("HANDLINGUNIT")(i).InnerText & "]", MyMediumFont, New SolidBrush(Color.Black), 400, 1070)
            MyGraphics.Flush()

            Dim strExportFile As String = labelpath & MyXML.GetElementsByTagName("ORDERNUMBER")(0).InnerText & ".gif"
            Try
                strExportFile = labelpath & MyXML.GetElementsByTagName("HU")(0).InnerText & ".gif"
            Catch ex As Exception

            End Try
            Try
                Dim fi As New FileInfo(strExportFile)
                If fi.Exists Then
                    fi.Delete()
                End If
            Catch ex As Exception
            End Try
            bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
            Try
                Try
                    bmpImage.Dispose()
                Catch ex As Exception

                End Try

                printstr = strExportFile

                Try

                    carrier = "FEDEX"
                    Try
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                        PrintDocument2.PrinterSettings.PrinterName = printerid


                        If printerid = "" Then
                            printerid = globalprinter
                        End If
                        Try
                            PrintDocument2.PrinterSettings.PrinterName = printerid
                            PrintDocument2.Print()
                        Catch ex As Exception

                        End Try

                    Catch ex As Exception

                    End Try
                Catch ex As Exception

                End Try
            Catch ex As Exception

            End Try

        Catch ex As Exception
            Dim sReplyXML As String
            sReplyXML = "<Response>" & vbCrLf
            sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
            sReplyXML = sReplyXML & "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(sReplyXML)
            End Using
            Return ""
        End Try

        Try
            Dim sReplyXML As String
            sReplyXML = "<Response>" & vbCrLf
            sReplyXML = sReplyXML & "<Status>" & response & "</Status>" & vbCrLf
            sReplyXML = sReplyXML & "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(sReplyXML)
            End Using
            Return ""
        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function createBarcode(ByVal TrackingNo As String) As Bitmap
        Dim b1 As New BarcodeLib.Barcode.Linear.Linear

        b1.Data = TrackingNo
        b1.BarWidth = 2
        'b1.BarWidth = 0.036
        b1.BarHeight = 150
        b1.Resolution = 300
        b1.SData = TrackingNo
        'Dim barcode As Bitmap
        Dim barcode As New System.Drawing.Bitmap(1, 1)
        Try
            b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
        Catch ex As Exception
            b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
        End Try
        b1.ShowText = True
        Try
            barcode = b1.drawBarcode()
        Catch ex As Exception
            b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
            barcode = b1.drawBarcode()
        End Try
        Return barcode


    End Function
End Class
