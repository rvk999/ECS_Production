Imports GenCode128
Imports System.IO
Imports System.Xml
Imports System.Drawing.Printing
Imports System.Drawing
Public Class NACEX_PROCESS
    Dim PRINTSTR As String = ""
    Public Function prepareLabel(ByVal sxml As String, ByVal tar As String)

        Dim labelpath As String = lookupfolder & "shipping\"
        Try
            Dim myxml As New XmlDocument
            myxml.Load(lookupfolder & "Users\venkata\Desktop\NACHEX_REQUEST.xml")
            For i As Integer = 0 To myxml.GetElementsByTagName("Weight").Count - 1



                Dim MyLargeFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim ServiceFont As New Font("Tahoma", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont2 As New Font("Tahoma", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim TOPOSTALCODE As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                Dim FromFont As New Font("Tahoma", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim SHIPToFont As New Font("Tahoma", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim ToFont As New Font("Tahoma", 21, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyMediumFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim toFont1 As New Font("Tahoma", 26, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)


                Dim mypen As New Pen(Color.Black, 3)



                Try
                    If myxml.GetElementsByTagName("IsInWhiteColor").Count > 0 Then
                        MyGraphics.FillRectangle(Brushes.Black, 20, 30, 600, 100)
                        MyGraphics.DrawString(myxml.GetElementsByTagName("Service")(0).InnerText, ServiceFont, New SolidBrush(Color.White), 20, 40)
                    Else
                        MyGraphics.DrawString(myxml.GetElementsByTagName("Service")(0).InnerText, ServiceFont, New SolidBrush(Color.Black), 20, 40)
                    End If
                Catch ex As Exception
                    MyGraphics.DrawString(myxml.GetElementsByTagName("Service")(0).InnerText, ServiceFont, New SolidBrush(Color.Black), 20, 40)
                End Try

                MyGraphics.DrawLine(mypen, 0, 150, 800, 150)
                'BLOCK ONE

                Dim sfy As Integer = 160
                MyGraphics.DrawString(myxml.GetElementsByTagName("FromCompany")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                Try
                    If myxml.GetElementsByTagName("FromContact")(0).InnerText <> "" Then
                        sfy = sfy + 28
                        MyGraphics.DrawString(myxml.GetElementsByTagName("FromContact")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("FromAddress1")(0).InnerText <> "" Then
                        sfy = sfy + 28
                        MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress1")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("FromAddress2")(0).InnerText <> "" Then
                        sfy = sfy + 28
                        MyGraphics.DrawString(myxml.GetElementsByTagName("FromAddress2")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("FromCityStaeZip")(0).InnerText <> "" Then
                        sfy = sfy + 28
                        MyGraphics.DrawString(myxml.GetElementsByTagName("FromCityStaeZip")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("FromCountry")(0).InnerText <> "" Then
                        sfy = sfy + 28
                        MyGraphics.DrawString(myxml.GetElementsByTagName("FromCountry")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("FromPhone")(0).InnerText <> "" Then
                        sfy = sfy + 28
                        MyGraphics.DrawString(myxml.GetElementsByTagName("FromPhone")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, sfy)
                    End If
                Catch ex As Exception
                End Try
                MyGraphics.DrawString(myxml.GetElementsByTagName("Weight")(i).InnerText, FromFont, New SolidBrush(Color.Black), 550, 160)
                MyGraphics.DrawString(i + 1 & " OF " & myxml.GetElementsByTagName("Weight").Count, FromFont, New SolidBrush(Color.Black), 650, 160)
                MyGraphics.DrawString("Account: " & myxml.GetElementsByTagName("Account")(0).InnerText, FromFont, New SolidBrush(Color.Black), 550, 200)
                MyGraphics.DrawString("Date: " & myxml.GetElementsByTagName("ShipDate")(0).InnerText, FromFont, New SolidBrush(Color.Black), 550, 240)
                MyGraphics.DrawLine(mypen, 0, 310, 800, 310)





                Dim sty As Integer = 330

                MyGraphics.DrawString("SHIP TO:", SHIPToFont, New SolidBrush(Color.Black), 20, 310)
                sty = sty + 30
                MyGraphics.DrawString(myxml.GetElementsByTagName("ToCompany")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
                Try
                    If myxml.GetElementsByTagName("ToPhone")(0).InnerText <> "" Then
                        sty = sty + 30
                        MyGraphics.DrawString(myxml.GetElementsByTagName("ToPhone")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("ToContact")(0).InnerText <> "" Then
                        sty = sty + 30
                        MyGraphics.DrawString(myxml.GetElementsByTagName("ToContact")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
                    End If
                Catch ex As Exception
                End Try


                Try
                    If myxml.GetElementsByTagName("ToAddress1")(0).InnerText <> "" Then
                        sty = sty + 30
                        MyGraphics.DrawString(myxml.GetElementsByTagName("ToAddress1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, sty)
                    End If
                Catch ex As Exception
                End Try

                Try
                    If myxml.GetElementsByTagName("ToAddress2")(0).InnerText <> "" Then
                        sty = sty + 30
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
                        sty = sty + 40
                        MyGraphics.DrawString(myxml.GetElementsByTagName("ToCountry")(0).InnerText, toFont1, New SolidBrush(Color.Black), 20, sty)
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawLine(mypen, 0, 580, 800, 580)






                Dim img1 As Image = DirectCast(Code128Rendering.MakeBarcodeImage(myxml.GetElementsByTagName("BarCodeValue")(i).InnerText, 2, True), System.Drawing.Bitmap)
                MyGraphics.DrawImage(img1, 50, 600, 700, 200)
                MyGraphics.DrawString(myxml.GetElementsByTagName("BarCodeText")(i).InnerText, FromFont, New SolidBrush(Color.Black), 100, 810)

                MyGraphics.DrawLine(mypen, 0, 850, 800, 850)

                Dim refx As Integer = 860
                MyGraphics.DrawString("Parcel #", FromFont, New SolidBrush(Color.Black), 30, refx)
                refx = refx + 28
                MyGraphics.DrawString("Sender ref", FromFont, New SolidBrush(Color.Black), 30, refx)
                refx = refx + 28
                MyGraphics.DrawString("Receiver ref", FromFont, New SolidBrush(Color.Black), 30, refx)
                refx = refx + 28
                MyGraphics.DrawString("Description", FromFont, New SolidBrush(Color.Black), 30, refx)
                refx = refx + 28
                MyGraphics.DrawString("Instruction", FromFont, New SolidBrush(Color.Black), 30, refx)

                refx = 860
                MyGraphics.DrawString(":", FromFont, New SolidBrush(Color.Black), 160, refx)
                refx = refx + 28
                MyGraphics.DrawString(":", FromFont, New SolidBrush(Color.Black), 160, refx)
                refx = refx + 28
                MyGraphics.DrawString(":", FromFont, New SolidBrush(Color.Black), 160, refx)
                refx = refx + 28
                MyGraphics.DrawString(":", FromFont, New SolidBrush(Color.Black), 160, refx)
                refx = refx + 28
                MyGraphics.DrawString(":", FromFont, New SolidBrush(Color.Black), 160, refx)

                refx = 860
                MyGraphics.DrawString(myxml.GetElementsByTagName("SAPCustno")(0).InnerText, FromFont, New SolidBrush(Color.Black), 180, refx)
                refx = refx + 28
                MyGraphics.DrawString(myxml.GetElementsByTagName("SenderRef")(0).InnerText, FromFont, New SolidBrush(Color.Black), 180, refx)
                refx = refx + 28
                MyGraphics.DrawString(myxml.GetElementsByTagName("ReceiverRef")(0).InnerText, FromFont, New SolidBrush(Color.Black), 180, refx)
                refx = refx + 28
                MyGraphics.DrawString(myxml.GetElementsByTagName("Content")(0).InnerText, FromFont, New SolidBrush(Color.Black), 180, refx)
                refx = refx + 28
                MyGraphics.DrawString(myxml.GetElementsByTagName("Instruction")(0).InnerText, FromFont, New SolidBrush(Color.Black), 180, refx)


                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("Con")(0).InnerText, ServiceFont, New SolidBrush(Color.Black), 20, 1040)
                Catch ex As Exception
                End Try

                Try
                    MyGraphics.DrawString(myxml.GetElementsByTagName("NXEU")(0).InnerText, ServiceFont, New SolidBrush(Color.Black), 20, 1110)
                Catch ex As Exception
                End Try

                '  MyGraphics.DrawString("Instructions", FromFont, New SolidBrush(Color.Black), 20, 510)




                'MyGraphics.DrawString("Account#: " & myxml.GetElementsByTagName("Account")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 640)
                'Try
                '    MyGraphics.DrawString("Shipment-ID:" & myxml.GetElementsByTagName("ShipmentID")(i).InnerText, FromFont, New SolidBrush(Color.Black), 20, 680)
                'Catch ex As Exception
                '    MyGraphics.DrawString("Shipment-ID:" & myxml.GetElementsByTagName("ShipmentID")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 680)
                'End Try




                ''Dim mypen As New Pen(Color.Black, 2)
                'MyGraphics.DrawString("Packages:" & i + 1 & "/" & myxml.GetElementsByTagName("Weight").Count, FromFont, New SolidBrush(Color.Black), 500, 640)
                'MyGraphics.DrawString("Weight:" & myxml.GetElementsByTagName("Weight")(i).InnerText, FromFont, New SolidBrush(Color.Black), 500, 680)


                'MyGraphics.DrawLine(mypen, 20, 720, 800, 720)
                'MyGraphics.DrawString("Content:" & myxml.GetElementsByTagName("Content")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 750)
                'MyGraphics.DrawLine(mypen, 20, 800, 800, 800)


                'MyGraphics.DrawString("Sender Ref :" & myxml.GetElementsByTagName("SenderRef")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 840)
                'MyGraphics.DrawString("Receiver Ref: " & myxml.GetElementsByTagName("ReceiverRef")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 880)


                ' Dim MyErrorHeaderFont As New Font("Tahoma", 51, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                '   MyGraphics.DrawString("ERROR ", MyErrorHeaderFont, New SolidBrush(Color.Black), 20, 600)

                'Dim img1 As Image = DirectCast(Code128Rendering.MakeBarcodeImage(myxml.GetElementsByTagName("BarCodeValue")(0).InnerText, 2, False), System.Drawing.Bitmap)

                'MyGraphics.DrawImage(img1, 100, 960, 600, 100)

                'MyGraphics.DrawString("" & myxml.GetElementsByTagName("SAPCustno")(0).InnerText, FromFont, New SolidBrush(Color.Black), 20, 1120)


                Dim strExportFile As String = labelpath & myxml.GetElementsByTagName("BarCodeValue")(0).InnerText & "_" & i & ".gif"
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

            Next


            Return "<response>" & vbCrLf & "<Status> Processed Sucussfully.</Status>" & vbCrLf & "</response>"


        Catch ex As Exception

            Return "<response>" & vbCrLf & "<Status> Processed Sucussfully.</Status>" & vbCrLf & "</response>"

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
