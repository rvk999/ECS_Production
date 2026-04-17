Imports System.Data
Imports System.Data.OleDb
Imports System.Xml
Imports System.Drawing
Imports GenCode128
Imports System.Windows.Forms
Public Class ClsIVAG

    Public Sub processShipment(ByVal xmlfile As String, ByVal tar As String)
        Try

            IvoclarVivadentLabel(xmlfile)
        Catch ex As Exception

        End Try
    End Sub
    Public Sub IvoclarVivadentLabel(ByVal xmlfile As String)
        Try
            Dim strPrinterID As String = Nothing

            Dim strXML As New XmlDocument
            strXML.LoadXml(xmlfile)
            Try
                strPrinterID = strXML.GetElementsByTagName("PRINTERID")(0).InnerText
            Catch ex As Exception

            End Try
            Dim iCount As Integer = CInt(strXML.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText)
            For i As Integer = 0 To iCount - 1
                Dim bmpImage As system.Drawing.Bitmap
                bmpImage = New system.Drawing.Bitmap(1, 1)
                Dim MySmallFont As New Font("Calibri", 24, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MySmallFontBold As New Font("Calibri", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)

                ' Create the bmpImage again with the correct size for the text and font. 
                bmpImage = New system.Drawing.Bitmap(bmpImage, New Size(820, 1060))

                'Add the colors to the new system.Drawing.Bitmap. 
                MyGraphics = Graphics.FromImage(bmpImage)

                MyGraphics.Clear(Color.White)

                Dim myBrush As New SolidBrush(Color.Black)
                Dim myPen As New Pen(myBrush, 4)
                MyGraphics.DrawRectangle(myPen, 10, 10, 800, 1040)

                MyGraphics.DrawLine(Pens.Black, 565, 10, 565, 600)

                MyGraphics.DrawLine(Pens.Black, 10, 280, 565, 280)

                MyGraphics.DrawLine(Pens.Black, 10, 600, 765, 600)

                MyGraphics.DrawLine(Pens.Black, 10, 840, 765, 840)

                MyGraphics.DrawString("Absender / Ship from:", MySmallFontBold, New SolidBrush(Color.Black), 20, 35)
                MyGraphics.DrawString(strXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 75)
                Dim strAddress As String = (strXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText & " " & strXML.GetElementsByTagName("SHIPFROMADDRESS2")(0).InnerText)
                MyGraphics.DrawString(strAddress, MySmallFont, New SolidBrush(Color.Black), 20, 115)
                MyGraphics.DrawString(strXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText & ": " & strXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 155)
                MyGraphics.DrawString(strXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 195)
                MyGraphics.DrawString("Telefon: " & strXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 235)

                MyGraphics.DrawString("Warenempfanger / Ship to:", MySmallFontBold, New SolidBrush(Color.Black), 20, 305)
                MyGraphics.DrawString(strXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 345)
                MyGraphics.DrawString(strXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 385)
                MyGraphics.DrawString(strXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 425)
                MyGraphics.DrawString(strXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 465)
                MyGraphics.DrawString(strXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText & ":" & strXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 505)
                MyGraphics.DrawString(strXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 20, 545)

                MyGraphics.DrawString("PO#:", MySmallFontBold, New SolidBrush(Color.Black), 20, 630)
                MyGraphics.DrawString(strXML.GetElementsByTagName("PONUMBER")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 95, 630)

                MyGraphics.DrawString("Ref Nr.:", MySmallFontBold, New SolidBrush(Color.Black), 20, 710)
                MyGraphics.DrawString(strXML.GetElementsByTagName("DELDOCNO")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 130, 710)


                MyGraphics.DrawString("COLLI:" & (i + 1) & "/" & iCount, MySmallFontBold, New SolidBrush(Color.Black), 600, 700)
                'MyGraphics.DrawString("123456", MySmallFont, New SolidBrush(Color.Black), 120, 710)

                ' MyGraphics.DrawString("Reserved space:[not used in Germany]", MySmallFontBold, New SolidBrush(Color.Black), 85, 910)

                Dim bmpImageLogo As system.Drawing.Bitmap
                bmpImageLogo = New system.Drawing.Bitmap(1, 1)
                'MyGraphics = Graphics.FromImage(bmpImageLogo)
                bmpImageLogo = system.Drawing.Bitmap.FromFile(Application.StartupPath & "\IVAGLogo.gif")

                MyGraphics.DrawImage(bmpImageLogo, 380, 20, 160, 85)

                Dim imgzip As system.Drawing.Bitmap = Nothing
                imgzip = Code128Rendering.MakeBarcodeImage(strXML.GetElementsByTagName("HUNO")(i).InnerText, 2, True)

                'MyGraphics.DrawImage(imgzip, 20, 625, 760, 125)
                MyGraphics.TranslateTransform(150, 0)
                MyGraphics.RotateTransform(270)
                MyGraphics.DrawImage(imgzip, -580, 435, 560, 120)
                MyGraphics.DrawString(strXML.GetElementsByTagName("HUNO")(i).InnerText, MySmallFont, New SolidBrush(Color.Black), -525, 560)


                Dim strExportFile As String = lookupfolder & "shipping\" & strXML.GetElementsByTagName("HUNO")(i).InnerText & ".gif"

                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

                Try
                    printstr = strExportFile
                    Dim sPrinterID As String = strPrinterID
                    If Not sPrinterID Is Nothing Then


                        carrier = "Ivoclar"
                        Try

                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            PrintDocument2.Print()

                        Catch ex As Exception
                        End Try
                    End If
                Catch ex As Exception

                End Try

            Next
        Catch ex As Exception

        End Try
    End Sub
End Class
