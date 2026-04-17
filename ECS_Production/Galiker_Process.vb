Imports System.IO
Imports System.Net
Imports System.Xml
Imports System.Text
Imports BarcodeLib
Imports System.Drawing
Imports System.Drawing.Printing
Public Class Galiker_Process
    Public PrintDocument1 As New PrintDocument
    Public labellength As Integer = 600
    Dim printstr As String = ""
    Dim carrier As String = "UPS"


    Public Function processGaliker(ByVal sxml As String, ByVal tar As String)
        Try
            

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            Dim uri1 As String = myxml.GetElementsByTagName("FtpUrl")(0).InnerText
            Dim ftpid As String = myxml.GetElementsByTagName("FtpUserId")(0).InnerText
            Dim ftppassword As String = myxml.GetElementsByTagName("FtpPassword")(0).InnerText

            Dim originalrequest As String = myxml.GetElementsByTagName("FtpData")(0).InnerXml



            Dim uri As String = uri1 & tar
            Dim reqFTP As FtpWebRequest

            ' Create FtpWebRequest object from the Uri provided 
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri(uri1 & tar)), FtpWebRequest)

            ' Provide the WebPermission Credintials 
            ' reqFTP.Credentials = New NetworkCredential(ftpUserID, ftpPassword)
            'reqFTP.Credentials = New NetworkCredential("test3", "test0205")

            reqFTP.Credentials = New NetworkCredential(ftpid, ftppassword)

            ' By default KeepAlive is true, where the control connection is not closed 
            ' after a command is executed. 
            reqFTP.KeepAlive = False

            ' Specify the command to be executed. 
            reqFTP.Method = WebRequestMethods.Ftp.UploadFile

            ' Specify the data transfer type. 
            reqFTP.UseBinary = True

            ' Notify the server about the size of the uploaded file 
            reqFTP.ContentLength = originalrequest.Length

            ' The buffer size is set to 2kb 
            Dim buffLength As Integer = 2048
            Dim buff As Byte() = New Byte(buffLength - 1) {}
            Dim contentLen As Integer



            Dim enc As New UTF8Encoding
            Dim arrBytData() As Byte = enc.GetBytes(originalrequest)

            Dim fs As New MemoryStream(arrBytData)


            Try
                ' Stream to which the file to be upload is written 
                Dim strm As Stream = reqFTP.GetRequestStream()

                ' Read from the file stream 2kb at a time 
                contentLen = fs.Read(buff, 0, buffLength)

                ' Till Stream content ends 
                While contentLen <> 0
                    ' Write Content from the file stream to the FTP Upload Stream 
                    strm.Write(buff, 0, contentLen)
                    contentLen = fs.Read(buff, 0, buffLength)
                End While

                ' Close the file stream and the Request Stream 
                strm.Close()
                fs.Close()

                Dim sResponse As String = "<Response>"
                'sResponse = sResponse & "</Response>"
                sResponse = sResponse & "<Status>Shipping Request Processed Sucussfully.</Status>" & vbCrLf
                sResponse = sResponse & "</Response>"

                Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim strmr As New StreamWriter(fsr)
                strmr.WriteLine(sResponse)
                strmr.Close()

                Try
                    strmr.Dispose()
                Catch ex As Exception
                End Try
                'Return sResponse
                createGalikerLabel(myxml.GetElementsByTagName("Label")(0).OuterXml, tar)

            Catch ex As Exception

                Dim errordata As String = "<Response><Error>" & ex.Message & "</Error></Response>"


                Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim strmr As New StreamWriter(fsr)
                strmr.WriteLine(errordata)
                strmr.Close()

                Try
                    strmr.Dispose()
                Catch ex1 As Exception
                End Try
                'Return sResponse
            End Try




        Catch ex As Exception
        End Try
        Return ""
    End Function


    Public Function createGalikerLabel(ByVal sxml As String, ByVal tar As String)
        Try
            AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
        Catch ex As Exception

        End Try
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)


            For i As Integer = 0 To myxml.GetElementsByTagName("Weight").Count - 1




                Dim pf As System.Drawing.Imaging.PixelFormat = Imaging.PixelFormat.Format24bppRgb
                Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
                bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(1200, 800))
                Dim gs As Graphics = Graphics.FromImage(bmpOriginal)
                Try
                    gs.SmoothingMode = Drawing2D.SmoothingMode.HighQuality
                    gs.TextRenderingHint = Drawing.Text.TextRenderingHint.ClearTypeGridFit
                    gs.CompositingQuality = Drawing2D.CompositingQuality.HighQuality
                Catch ex As Exception

                End Try
                gs.Clear(Color.White)



                'SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
                ' gs.CompositingMode = System.Drawing.Drawing2D.CompositingMode.SourceCopy
                ' gs.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.Default


                'Dim format As New StringFormat(StringFormatFlags.NoFontFallbac)

                Dim format As Object = Nothing
                Dim fontname As String = "Thahoma"
                Dim MyFont As New Font(fontname, 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font(fontname, 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFontdoc As New Font(fontname, 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim f_italic As New Font(fontname, 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim WeightFont As New Font(fontname, 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim TrackFont1 As New Font(fontname, 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim TrackFont2 As New Font(fontname, 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)









                Dim edge As Integer = 270
                Dim lineegde As Integer = 267
                Dim mypen As New Pen(Color.Black, 1)
                '------------------------------Galiker Label --------------------------------------
                Dim gfromfont As New Font(fontname, 13, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                gs.DrawLine(mypen, 167, 3, 167, 500)
                Dim vformat As New StringFormat(StringFormatFlags.DirectionVertical)
                Dim fri As Integer = 225
                Try
                    If myxml.GetElementsByTagName("SenderCompany")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("SenderCompany")(0).InnerText, gfromfont, New SolidBrush(Color.Black), fri, 5, vformat)
                        fri = fri - 15
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("SenderContact")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("SenderContact ")(0).InnerText, gfromfont, New SolidBrush(Color.Black), fri, 5, vformat)
                        fri = fri - 15
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("SenderAddress1")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("SenderAddress1")(0).InnerText, gfromfont, New SolidBrush(Color.Black), fri, 5, vformat)
                        fri = fri - 15
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("SenderAddress2")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("SenderAddress2")(0).InnerText, gfromfont, New SolidBrush(Color.Black), fri, 5, vformat)
                        fri = fri - 15
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("SenderCityStateZip")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("SenderCityStateZip")(0).InnerText, gfromfont, New SolidBrush(Color.Black), fri, 5, vformat)
                        fri = fri - 15
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("SenderCountry")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("SenderCountry")(0).InnerText, gfromfont, New SolidBrush(Color.Black), fri, 5, vformat)
                        fri = fri - 15
                    End If
                Catch ex As Exception
                End Try


                gs.DrawString("Sendungen", gfromfont, New SolidBrush(Color.Black), 230, 195, vformat)
                gs.DrawString(myxml.GetElementsByTagName("ShippingDetail")(0).InnerText, gfromfont, New SolidBrush(Color.Black), 200, 195, vformat)



                Dim sti As Integer = 125
                gs.DrawString("nempfänger", gfromfont, New SolidBrush(Color.Black), 145, 195, vformat)

                Try

                    If myxml.GetElementsByTagName("RecipientCompany")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("RecipientCompany")(0).InnerText, gfromfont, New SolidBrush(Color.Black), sti, 195, vformat)
                        sti = sti - 15
                    End If
                Catch ex As Exception
                End Try


                Try

                    If myxml.GetElementsByTagName("RecipientContact")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("RecipientContact")(0).InnerText, gfromfont, New SolidBrush(Color.Black), sti, 195, vformat)
                        sti = sti - 15
                    End If
                Catch ex As Exception
                End Try


                Try

                    If myxml.GetElementsByTagName("RecipientAddress1")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("RecipientAddress1")(0).InnerText, gfromfont, New SolidBrush(Color.Black), sti, 195, vformat)
                        sti = sti - 15
                    End If
                Catch ex As Exception
                End Try


                Try

                    If myxml.GetElementsByTagName("RecipientAddress2")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("RecipientAddress2")(0).InnerText, gfromfont, New SolidBrush(Color.Black), sti, 195, vformat)
                        sti = sti - 15
                    End If
                Catch ex As Exception
                End Try


                Try

                    If myxml.GetElementsByTagName("RecipientCityStateZip")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("RecipientCityStateZip")(0).InnerText, gfromfont, New SolidBrush(Color.Black), sti, 195, vformat)
                        sti = sti - 15
                    End If
                Catch ex As Exception
                End Try


                Try

                    If myxml.GetElementsByTagName("RecipientCountry")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("RecipientCountry")(0).InnerText, gfromfont, New SolidBrush(Color.Black), sti, 195, vformat)
                        sti = sti - 15
                    End If
                Catch ex As Exception
                End Try



                gs.DrawLine(mypen, 3, 90, 167, 90)
                gs.DrawString(myxml.GetElementsByTagName("TourPlanGroup")(0).InnerText, TrackFont2, New SolidBrush(Color.Black), 85, 5, vformat)

                gs.DrawLine(mypen, 80, 3, 80, 90)
                gs.DrawString(myxml.GetElementsByTagName("TourPlanField")(0).InnerText, TrackFont2, New SolidBrush(Color.Black), 15, 5, vformat)



                gs.DrawString("TelAvis", gfromfont, New SolidBrush(Color.Black), 145, 90, vformat)
                gs.DrawString(myxml.GetElementsByTagName("TelNotification")(0).InnerText, gfromfont, New SolidBrush(Color.Black), 125, 90, vformat)


                gs.DrawLine(mypen, 60, 90, 60, 195)
                gs.DrawString("Nachname", gfromfont, New SolidBrush(Color.Black), 100, 90, vformat)
                gs.DrawString(myxml.GetElementsByTagName("Cod")(0).InnerText, gfromfont, New SolidBrush(Color.Black), 80, 90, vformat)


                gs.DrawLine(mypen, 120, 90, 120, 195)
                gs.DrawString("Termin", gfromfont, New SolidBrush(Color.Black), 40, 90, vformat)
                gs.DrawString(myxml.GetElementsByTagName("TimeOfDelivery")(0).InnerText, gfromfont, New SolidBrush(Color.Black), 20, 90, vformat)







                '----------------------------------------------------------------------------------
                gs.DrawRectangle(mypen, New Rectangle(3, 3, 1193, 793))

                Dim lpen As New Pen(Color.Black, 4)
                lpen.DashStyle = Drawing2D.DashStyle.Dash

                gs.DrawLine(lpen, 265, 3, 265, 793)

                gs.DrawLine(mypen, 267, 3, 267, 793)

                '----------------------------------------Main label Top Left Block Start-------------------------------'
                Dim bci As Integer = 30
                'Ship from address
                gs.DrawString("Absender/Sender", f_italic, New SolidBrush(Color.Black), edge, 5, format)

                Try
                    If myxml.GetElementsByTagName("SenderCompany")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("SenderCompany")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge, bci, format)
                        bci = bci + 20
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("SenderContact")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("SenderContact")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge, bci, format)
                        bci = bci + 20
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("SenderAddress1")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("SenderAddress1")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge, bci, format)
                        bci = bci + 20
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("SenderAddress2")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("SenderAddress2")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge, bci, format)
                        bci = bci + 20
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("SenderCityStateZip")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("SenderCityStateZip")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge, bci, format)
                        bci = bci + 20
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("SenderCountry")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("SenderCountry")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge, bci, format)
                        bci = bci + 20
                    End If
                Catch ex As Exception
                End Try

                gs.DrawLine(mypen, lineegde, 150, 1194, 150) 'ist harizantal line-- After Ship from address




                'Weight block
                gs.DrawString("Gewicht", f_italic, New SolidBrush(Color.Black), edge, 150, format)
                gs.DrawString(myxml.GetElementsByTagName("Weight")(0).InnerText, WeightFont, New SolidBrush(Color.Black), edge, 165, format)
                gs.DrawLine(mypen, 5, 195, 1194, 195) '2nd harizantal line -- After Weight
                gs.DrawLine(mypen, 500, 150, 500, 195) '-- split weight bock vertical line

                'Instructions Block
                gs.DrawString("Instrunktionen", f_italic, New SolidBrush(Color.Black), edge, 200, format)
                gs.DrawString(myxml.GetElementsByTagName("Instructions")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge + 20, 220, format)

                gs.DrawString(myxml.GetElementsByTagName("OrderDate")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge + 280, 200, format) ' Expected darrival date
                gs.DrawLine(mypen, lineegde, 340, 700, 340) '3rd harizantal line-After Instructions


                'NickName block
                gs.DrawString("Nachnahme", f_italic, New SolidBrush(Color.Black), edge, 345, format)
                gs.DrawString(myxml.GetElementsByTagName("Cod")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge + 20, 365, format)

                gs.DrawLine(mypen, lineegde, 400, 1194, 400) '4th horizantal line - Half part

                '----------------------------------------Main label Top Left Block END -------------------------------'



                Dim edge2 As Integer = 710
                Dim lineedge2 As Integer = 700

                gs.DrawLine(mypen, lineedge2, 5, lineedge2, 400) ' 1st vertical line
                '----------------------------------------Main label Top RIGHT Block Start-------------------------------'

                gs.DrawString(myxml.GetElementsByTagName("TourPlanGroup")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge2, 15, format)
                gs.DrawLine(mypen, 760, 5, 760, 50) '1st VLINE - After 92
                gs.DrawString(myxml.GetElementsByTagName("DepartmentName")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge2 + 70, 15, format)
                gs.DrawLine(mypen, 1060, 5, 1060, 50) '2nd V Line - For Delivery Date
                gs.DrawString(myxml.GetElementsByTagName("DeliveryDate")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge2 + 350, 15, format)
                gs.DrawLine(mypen, lineedge2, 50, 1194, 50) '1st HLINE

                gs.DrawString("Sendungsnummer", f_italic, New SolidBrush(Color.Black), edge2, 55, format)

                gs.DrawString(myxml.GetElementsByTagName("GalikerDepartment")(0).InnerText & "." & myxml.GetElementsByTagName("ClientNumber")(0).InnerText, TrackFont1, New SolidBrush(Color.Black), edge2 + 30, 85, format)
                gs.DrawString(myxml.GetElementsByTagName("OrderNumber")(0).InnerText, TrackFont2, New SolidBrush(Color.Black), edge2 + 210, 75, format)


                gs.DrawString("Referenz", f_italic, New SolidBrush(Color.Black), edge2, 150, format)
                gs.DrawString(myxml.GetElementsByTagName("Reference")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge2 + 30, 170, format)
                gs.DrawLine(mypen, 1070, 150, 1070, 194) ' 3rd vertical line -- after reference
                gs.DrawString(i + 1 & " / " & myxml.GetElementsByTagName("Weight").Count, TrackFont1, New SolidBrush(Color.Black), edge2 + 370, 160, format)


                gs.DrawString("Sendungen", f_italic, New SolidBrush(Color.Black), edge2, 200, format)
                gs.DrawString(myxml.GetElementsByTagName("ShippingDetail")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), edge2 + 20, 225, format)
                '----------------------------------------Main label Top RIGHT Block END -------------------------------'





                '----------------------------------- Main Label bottom Left  Split line -------------------------------------------

                gs.DrawLine(mypen, 900, 400, 900, 796) '1st vertical line -- after reference



                Dim img As System.Drawing.Bitmap = Nothing
                img = createBarcode(myxml.GetElementsByTagName("ShipmentNumber")(0).InnerText, 550, 80, False) 'DirectCast(Code128Rendering.MakeBarcodeImage("928380050963300001", 2, True), System.Drawing.Bitmap)

                gs.DrawImage(img, 300, 415) ', img.Width, 80)


                gs.DrawLine(mypen, 5, 500, 900, 500)


                gs.DrawString("nempfänger", f_italic, New SolidBrush(Color.Black), edge, 505, format)
                Dim bsci As Integer = 525

                Try
                    If myxml.GetElementsByTagName("RecipientCompany")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("RecipientCompany")(0).InnerText, TrackFont1, New SolidBrush(Color.Black), edge, bsci, format)
                        bsci = bsci + 30
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("RecipientContact")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("RecipientContact")(0).InnerText, TrackFont1, New SolidBrush(Color.Black), edge, bsci, format)
                        bsci = bsci + 30
                    End If
                Catch ex As Exception
                End Try



                Try
                    If myxml.GetElementsByTagName("RecipientAddress1")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("RecipientAddress1")(0).InnerText, TrackFont1, New SolidBrush(Color.Black), edge, bsci, format)
                        bsci = bsci + 30
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("RecipientAddress2")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("RecipientAddress2")(0).InnerText, TrackFont1, New SolidBrush(Color.Black), edge, bsci, format)
                        bsci = bsci + 30
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("RecipientCityStateZip")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("RecipientCityStateZip")(0).InnerText, TrackFont1, New SolidBrush(Color.Black), edge, bsci, format)
                        bsci = bsci + 30
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("RecipientCountry")(0).InnerText <> "" Then
                        gs.DrawString(myxml.GetElementsByTagName("RecipientCountry")(0).InnerText, TrackFont1, New SolidBrush(Color.Black), edge, bsci, format)
                        bsci = bsci + 30
                    End If
                Catch ex As Exception
                End Try







                '----------------------------------- Main Label bottom RIGHT  Split line -------------------------------------------


                gs.DrawLine(mypen, 900, 600, 1197, 600)
                Dim Number_90 As New Font(fontname, 70, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                gs.DrawString(myxml.GetElementsByTagName("TourPlanGroup")(0).InnerText, Number_90, New SolidBrush(Color.Black), 920, 420, format)
                gs.DrawString(myxml.GetElementsByTagName("TourPlanField")(0).InnerText, Number_90, New SolidBrush(Color.Black), 920, 620, format)


                Dim vimg As System.Drawing.Bitmap = Nothing
                vimg = createBarcode(myxml.GetElementsByTagName("ShipmentNumber")(0).InnerText, 295, 80, True)
                vimg.RotateFlip(RotateFlipType.Rotate90FlipNone)
                gs.DrawImage(vimg, 810, 501)


                vimg = createBarcode(myxml.GetElementsByTagName("ShipmentNumber")(0).InnerText, 295, 180, True)
                vimg.RotateFlip(RotateFlipType.Rotate90FlipNone)
                gs.DrawImage(vimg, 60, 501)







                Dim fn As String = lookupfolder & "shipping\" & myxml.GetElementsByTagName("ShipmentNumber")(0).InnerText & i & ".jpg"
                bmpOriginal.Save(fn)
                printstr = fn
                Dim printerid As String = "ECSSHIP"
                Try
                    printerid = myxml.GetElementsByTagName("PrinterId")(0).InnerText
                Catch ex As Exception

                End Try

                labellength = 600

                carrier = "UPS"
                Try
                    PrintDocument1.DefaultPageSettings.Margins.Top = 0
                    PrintDocument1.DefaultPageSettings.Margins.Left = 0
                    PrintDocument1.DefaultPageSettings.Margins.Right = 0
                    PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                    PrintDocument1.PrinterSettings.PrinterName = printerid
                    PrintDocument1.Print()
                Catch ex As Exception
                End Try


            Next

        Catch ex As Exception
            MsgBox(ex.InnerException)
        End Try

        Return ""
    End Function

    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image = Nothing
        Try
            im = Image.FromFile(printstr)
        Catch ex As Exception
        End Try
        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Printer Name  : Enter into print module" & printstr)
            objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Carrier " & carrier)
            objWriter.Close()
        Catch ex As Exception
            'MsgBox(ex.Message & "             " & FileName)
        End Try

        carrier = carrier.ToUpper
        Select Case carrier
            Case "UPS"
                'im = Me.PictureBox1.Image
                im = Image.FromFile(printstr)
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 390, 590)
                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try
            Case "FEDEX"
                'Try
                '    sService = sService.ToUpper
                '    If sService.Contains("INTERNATIONAL") = True Then
                '        ' im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                '    End If
                'Catch ex As Exception
                'End Try
                If labellength <> 550 Then
                    e.Graphics.DrawImage(im, 0, 0, 390, labellength)
                Else
                    e.Graphics.DrawImage(im, 0, 0, 390, 600)
                End If

            Case "DHL"
                im.RotateFlip(RotateFlipType.Rotate270FlipNone)

                e.Graphics.DrawImage(im, -60, -10, 900, 700)

            Case "DOCDHL"
                'e.Graphics.DrawImage(im, -60, -60, 900, labellength)
                e.Graphics.DrawImage(im, -50, -20, 900, labellength)

            Case "DOC_DHL"
                e.Graphics.DrawImage(im, -50, -20, 900, labellength)
            Case "DIRECT"

                e.Graphics.DrawImage(im, 0, 0)
            Case "MYLABEL"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case "USPS"
                e.Graphics.DrawImage(im, 0, 0, 384, 576)

            Case "SAMEDAY"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 384, 576)
            Case "ONTRAC"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 400, 600)
            Case "ATS"
                e.Graphics.DrawImage(im, 0, 0, 384, 576)
            Case "IVAG"
                e.Graphics.DrawImage(im, 0, 0, 410, 590)
            Case "DHLEURO"
                e.Graphics.DrawImage(im, 0, 0, 390, 560)
            Case Else
                e.Graphics.DrawImage(im, 0, 0, 405, 610)

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub


    Public Function createBarcode(ByVal TrackingNo As String, ByVal w As Integer, ByVal h As Integer, ByVal INCLUDELABEL As Boolean) As System.Drawing.Bitmap


        Dim im As Image = Nothing
        Try


            im = DirectCast(GenCode128.Code128Rendering.MakeBarcodeImage(TrackingNo, 2, True), System.Drawing.Bitmap)
            Return im
        Catch ex As Exception

        End Try


        'Dim b As New BarcodeLib.Barcode()

        '' Dim sBarcodeNo As str
        'Dim temp As New System.Drawing.Bitmap(1, 1)
        'temp.SetPixel(0, 0, Color.White)
        'Dim barcode As System.Drawing.Bitmap
        'barcode = DirectCast(temp, Image)
        'b.IncludeLabel = INCLUDELABEL
        'b.RawData = TrackingNo
        'b.Width = w
        'b.Height = h
        'Dim type As BarcodeLib.TYPE = BarcodeLib.TYPE.UNSPECIFIED

        'type = BarcodeLib.TYPE.CODE128C

        'Try
        '    If type <> BarcodeLib.TYPE.UNSPECIFIED Then
        '        barcode = b.Encode(type, TrackingNo, Color.Black, Color.White)
        '    End If
        '    'generate the label with the data below the image
        '    'barcode = b.Generate_Labels(barcode)
        '    'b.SaveImage(spath, BarcodeLib.SaveTypes.JPG)
        'Catch ex As Exception
        'End Try

        Return im
    End Function
End Class
