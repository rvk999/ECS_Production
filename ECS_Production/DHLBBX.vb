Imports System.IO
Imports System.Net
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Xml
Imports System.Drawing.Imaging
Imports System.Threading
Imports GenCode128
Imports System.Drawing.Printing


Public Class DHLBBX
    Public MyXML As New XmlDocument
    Public ShipmentWeight() As String
    Public ShipTrack() As String
    Public Freight() As String
    Public iFlag As Integer = 0
    Public strError As String = ""
    Public strAirportcode As String = ""
    Public strShipTrack As String = ""
    Dim URL As String
    Dim ftpid As String
    Dim ftppassword As String
    Public strPrinterID As String = ""
    Public PrintDocument2 As New PrintDocument

    Public Function ProcessEDI(ByVal strXML As String, ByVal tar As String) As String
        Try

            MyXML.LoadXml(strXML)
            URL = MyXML.GetElementsByTagName("HOST")(0).InnerText
            ftpid = MyXML.GetElementsByTagName("USERNAME")(0).InnerText
            ftppassword = MyXML.GetElementsByTagName("PASSWORD")(0).InnerText

            'Create Manifest file
            Dim EDIFileName As String = ""
            'MAXIM_IFCSUMD01B_ + YYYYMMDD +_+HHmmss +_+ running No+ _+ Country code (TH / PH) + .EDI
            EDIFileName = "MAXIM_IFCSUMD01B_" & System.DateTime.Now.ToString("yyyyMMdd") & "_" & System.DateTime.Now.ToString("HHmmss") & "_" & MyXML.GetElementsByTagName("MANIFESTNO")(0).InnerText & "_" & MyXML.GetElementsByTagName("COUNTRY")(0).InnerText & ".EDI"
            '    EDIFileName = "MAXIM_IFCSUMD01B" & ".EDI"
            Dim EDIContent As String = MyXML.GetElementsByTagName("EDICONTENT")(0).InnerText
            Dim fsoedi, outputFileEDI
            fsoedi = CreateObject("Scripting.FileSystemObject")
            outputFileEDI = fsoedi.CreateTextFile(lookupfolder & "shipping\ecs\response\" & EDIFileName, True)
            outputFileEDI.Write(EDIContent)
            outputFileEDI.close()

            Upload(EDIFileName)


            Dim resmsg As String = "<BBXResponse>" & vbCrLf
            resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
            resmsg = resmsg & "<Message>" & MyXML.GetElementsByTagName("MANIFESTNO")(0).InnerText & " Manifest uploaded successfully" & "</Message>" & vbCrLf
            resmsg = resmsg & "</BBXResponse>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()

        Catch ex As Exception
            Dim resmsg As String = "<BBXResponse>" & vbCrLf
            resmsg = resmsg & "<Status>ERROR</Status>" & vbCrLf
            resmsg = resmsg & "<Message>" & ex.Message.ToString() & "</Message>" & vbCrLf
            resmsg = resmsg & "</BBXResponse>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try
        Return ""
    End Function
    Public Function ProcessShipment(ByVal strXML As String, ByVal tar As String) As String
        Try
            MyXML.LoadXml(strXML)
            If MyXML.GetElementsByTagName("Region")(0).InnerText = "BBX" Then
                GenerateBBXLabel(strXML, tar)
            ElseIf MyXML.GetElementsByTagName("Region")(0).InnerText = "WPX" Then
                GenerateWPXLabel(strXML, tar)

            End If

            Try
                Try
                    AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                Catch ex As Exception

                End Try

                For rc As Integer = 0 To Val(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1
                    printstr = labelpath & MyXML.GetElementsByTagName("TrackingNo")(rc).InnerText & "_" & rc + 1 & ".JPG"
                    Dim sPrinterID As String = NodeValue("PrinterID", 0)

                    carrier = "BBX"

                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0.0
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0.0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                    Try
                        If sPrinterID <> "" Then
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                        Else
                            Dim oPS As New System.Drawing.Printing.PrinterSettings
                            PrintDocument2.PrinterSettings.PrinterName = oPS.PrinterName
                        End If
                    Catch ex As Exception

                    End Try
                    PrintDocument2.Print()

                    PrintDocument2.Dispose()

                    ''Print Archive Label


                Next
                Try

                    Dim sPrinterID As String = NodeValue("PrinterID", 0)


                    carrier = "BBX"
                    printstr = labelpath & "ARC_" & MyXML.GetElementsByTagName("TrackingNo")(0).InnerText & ".JPG"

                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0.0
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0.0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID

                    Try
                        If sPrinterID <> "" Then
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                        Else
                            Dim oPS As New System.Drawing.Printing.PrinterSettings
                            PrintDocument2.PrinterSettings.PrinterName = oPS.PrinterName
                        End If
                    Catch ex As Exception

                    End Try
                    PrintDocument2.Print()
                    PrintDocument2.Dispose()

                Catch ex As Exception

                End Try

            Catch ex As Exception
                Dim resmsg1 As String = "<BBXResponse>" & vbCrLf
                resmsg1 = resmsg1 & "<Status>ERROR</Status>" & vbCrLf
                resmsg1 = resmsg1 & "<Message>" & ex.Message.ToString() & "</Message>" & vbCrLf
                resmsg1 = resmsg1 & "</BBXResponse>"
                Dim fso1, outputFile1
                fso1 = CreateObject("Scripting.FileSystemObject")
                outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile1.Write(resmsg1)
                outputFile1.close()
            End Try

            Dim resmsg As String = "<BBXResponse>" & vbCrLf
            resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
            For rc As Integer = 0 To Val(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1
                resmsg = resmsg & "<TrackingNo>" & MyXML.GetElementsByTagName("TrackingNo")(rc).InnerText & "</TrackingNo>" & vbCrLf
            Next
            resmsg = resmsg & "</BBXResponse>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()

        Catch ex As Exception
            Dim resmsg As String = "<BBXResponse>" & vbCrLf
            resmsg = resmsg & "<Status>ERROR</Status>" & vbCrLf
            resmsg = resmsg & "<Message>" & ex.Message.ToString() & "</Message>" & vbCrLf
            resmsg = resmsg & "</BBXResponse>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try
        Return ""
    End Function


    Public Function GenerateBBXLabel(ByVal strXML As String, ByVal tar As String) As String

        Dim strtrackingno As String = ""
        Dim pidno As String = ""
        Dim strThrumbPath As String = ""
        MyXML.LoadXml(strXML)
        carrier = "BBX"
        Dim PackNodelist As XmlNodeList = Nothing

        For rc As Integer = 0 To Val(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1
            strtrackingno = MyXML.GetElementsByTagName("TrackingNo")(rc).InnerText
            pidno = MyXML.GetElementsByTagName("DHLLicensePIDNo")(rc).InnerText

            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            '// Create the Font object for the image text drawing.
            Dim My8SmallFont As New Font("Arial", 8, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim My9SmallFontB As New Font("Arial", 9, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim My12SmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim My14SmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim My16SmallFont As New Font("Arial", 16, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFont As New Font("Arial", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont24 As New Font("Arial", 24, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyFont22 As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            Dim MyGraphics As Graphics
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1600)) '1160
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)

            MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1599)) '1159


            'XML PI v4.0
            MyGraphics.DrawString(NodeValue("ProductDescription", 0), MyFont24, New SolidBrush(Color.Black), 10, 20)
            MyGraphics.DrawString(NodeValue("CompanySortCode", 0), My14SmallFont, New SolidBrush(Color.Black), 40, 60)
            'MyGraphics.FillRectangle(New SolidBrush(Color.White), New Rectangle(390, 0, 390, 80))
            MyGraphics.DrawLine(Pens.Black, 390, 0, 390, 80) 'Verticle Line
            MyGraphics.DrawString(NodeValue("ProductCode", 0), MyHeaderFont, New SolidBrush(Color.Black), 400, 4)
            MyGraphics.DrawLine(Pens.Black, 560, 0, 560, 80) 'Verticle Line
            Dim imgDHL As System.Drawing.Bitmap = Nothing

            MyGraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\DHLExpress.jpg"), System.Drawing.Bitmap), 561, 1, 240, 80)
            'MyGraphics.DrawImage(imgDHL, 501, 1, 298, 80)
            MyGraphics.DrawLine(Pens.Black, 0, 80, 800, 80)


            Dim Shipper_nodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Shipper")
            MyGraphics.DrawString("From: ", MyFont22, New SolidBrush(Color.Black), 2, 90)
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromCompanyName")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 100) 'Shipper Company Name
            Try
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 130) 'Shipper contact Name
            Catch ex As Exception

            End Try

            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromAddressLine1")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 160) 'Shipper Address Line1 
            Try
                MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipFromZipCode")(0).InnerText))), New Font("Arial", 14, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 80, 220) 'Shipper City,Division code and Postal code
            Catch ex As Exception
                MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipFromZipCode")(0).InnerText))), New Font("Arial", 14, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 80, 220) 'Shipper City and Postal code
            End Try
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromCountryName")(0).InnerText, New Font("Arial", 14, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 80, 240) 'Shipper CountryName

            'MyGraphics.DrawLine(Pens.Black, 540, 80, 540, 220)
            If NodeValue("ShipFromAddressLine2", 0).Length > 0 Then
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromAddressLine2")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 190) 'Shipper Address Line2 
            End If
            MyGraphics.DrawString("Origin:", New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 680, 100)

            MyGraphics.DrawString(MyXML.GetElementsByTagName("OriginServiceCode")(0).InnerText, New Font("Arial", 24, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 680, 130) 'CGN

            MyGraphics.DrawString("Ph:", New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 520, 200)

            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText, New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 560, 200) 'CGN
            MyGraphics.DrawLine(Pens.Black, 0, 270, 800, 270)




            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToContact")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 560, 314) 'Consignee Contact Name
            If NodeValue("ShipToPhoneNumber", 0).Length > 0 Then
                MyGraphics.DrawString("Ph: " & MyXML.GetElementsByTagName("ShipToPhoneNumber")(0).InnerText, New Font("Arial", 16, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 560, 340) 'Shipper contact Name
            End If
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText, New Font("Arial", 16, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 560, 365) 'Shipper contact Name



            MyGraphics.DrawString("To: ", MyFont22, New SolidBrush(Color.Black), 2, 280) '184 210
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToCompanyName")(0).InnerText, MyFont22, New SolidBrush(Color.Black), 50, 280) 'Consignee Company Name

            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToAddressLine1")(0).InnerText, MyFont22, New SolidBrush(Color.Black), 50, 314) 'Consignee Address Line1 

            If NodeValue("ShipToAddressLine2", 0).Length > 0 Then
                MyGraphics.DrawString(NodeValue("ShipToAddressLine2", 0), MyFont22, New SolidBrush(Color.Black), 75, 340) 'Consignee Address Line2 
            End If

            Try
                MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipToCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToState")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToZipCode")(0).InnerText))))), New Font("Arial", 28, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 50, 440) 'Consignee City,Division code and Postal code
            Catch ex As Exception
                MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipToCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToState")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToZipCode")(0).InnerText))))), New Font("Arial", 28, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 50, 440) 'Consignee City and Postal code
            End Try
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToCountryName")(0).InnerText, New Font("Arial", 24, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 50, 480) 'Shipper CountryName
            MyGraphics.DrawLine(Pens.Black, 0, 520, 800, 520) '350

            MyGraphics.DrawString(NodeValue("DevisionCode", 0), New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 200, 520) 'Consignee CountryCode and Destination Service area code

            MyGraphics.DrawLine(Pens.Black, 0, 600, 800, 600)

            Dim InternalService_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/InternalServiceCode")
            Dim strInternalSerice As String = ""
            If InternalService_NodeList.Count > 0 Then
                For i As Integer = 0 To InternalService_NodeList.Count - 1
                    If i = 0 Then
                        strInternalSerice = strInternalSerice & InternalService_NodeList(i).InnerText
                    Else
                        strInternalSerice = strInternalSerice & "-" & InternalService_NodeList(i).InnerText
                    End If
                Next
                MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(0, 500, 300, 50))
                MyGraphics.DrawString(strInternalSerice, MyHeaderFont, New SolidBrush(Color.White), 0, 494)

            End If
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(2, 600, 200, 80))

            MyGraphics.DrawString("Day", My14SmallFont, New SolidBrush(Color.Black), 600, 600)
            Dim shipday As DateTime = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
            MyGraphics.DrawString(shipday.ToString("dd"), New Font("Arial", 34, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 600, 620) '31

            'MyGraphics.DrawLine(Pens.Black, 700, 420, 700, 480)
            MyGraphics.DrawString("Time", My14SmallFont, New SolidBrush(Color.Black), 710, 600)

            MyGraphics.DrawLine(Pens.Black, 0, 680, 800, 680)

            Dim weightunits As String = ""
            If MyXML.GetElementsByTagName("Weightterms")(0).InnerText <> "" Then '"K" Then
                weightunits = MyXML.GetElementsByTagName("Weightterms")(0).InnerText
            Else
                weightunits = "KGS"
            End If


            MyGraphics.DrawString("Ref: " & NodeValue("Reference1", 0), My14SmallFont, New SolidBrush(Color.Black), 12, 690)
            ' End If
            ' MyGraphics.DrawLine(Pens.Black, 330, 480, 330, 550)
            MyGraphics.DrawString("Date:", My14SmallFont, New SolidBrush(Color.Black), 340, 690)
            Dim shipdate As DateTime = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))

            MyGraphics.DrawString(shipdate.ToString("yyyy-MM-dd"), My14SmallFont, New SolidBrush(Color.Black), 340, 710)

            MyGraphics.DrawString("Piece Weight: ", My14SmallFont, New SolidBrush(Color.Black), 480, 690)
            MyGraphics.DrawString(NodeValue("Weight", rc) & " " & NodeValue("Weightterms", 0), MyFont24, New SolidBrush(Color.Black), 480, 710)
            'MyGraphics.DrawLine(Pens.Black, 720, 480, 720, 550)

            MyGraphics.DrawString("Piece:", My14SmallFont, New SolidBrush(Color.Black), 680, 690)
            Dim strPiece As String = (rc + 1).ToString & "/" & Val(NodeValue("PackageCount", 0))
            MyGraphics.DrawString(strPiece, New Font("Arial", 35, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 680, 710) '500
            ' MyGraphics.DrawLine(Pens.Black, 0, 550, 800, 550)
            MyGraphics.DrawLine(Pens.Black, 0, 760, 800, 760)
            'Half of the Part length 800 out of 1600

            MyGraphics.DrawString("Content : " & NodeValue("ItemDescription", rc), My14SmallFont, New SolidBrush(Color.Black), 20, 770)

            ' MyGraphics.DrawLine(Pens.Black, 0, 790, 800, 790)

            'WayBill Barcode
            Dim img1 As System.Drawing.Bitmap
            'img1 = DHLcreateBarcode39(strtrackingno)
            img1 = DirectCast(Code128Rendering.MakeBarcodeImage(strtrackingno, 2, True), System.Drawing.Bitmap)
            MyGraphics.DrawImage(img1, 50, 870, 500, 180)  '94
            'x,y,width,hgt
            MyGraphics.DrawString("WAYBILL " & strtrackingno, My16SmallFont, New SolidBrush(Color.Black), 200, 1050)
            '2L Routing Guide Barcode
            Dim DHLRouting As String = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText + MyXML.GetElementsByTagName("ShipToZipCode")(0).InnerText + "+" + "41" + "00" + "0" + "000" '"US98155+38312004"
            Dim img As System.Drawing.Bitmap
            'img = createBarcode(DHLRouting)
            img = DirectCast(Code128Rendering.MakeBarcodeImage(DHLRouting, 2, True), System.Drawing.Bitmap)
            MyGraphics.DrawImage(img, 120, 1100, 500, 180)

            MyGraphics.DrawString("(2L) " & DHLRouting, My16SmallFont, New SolidBrush(Color.Black), 250, 1280)

            ' J Platelet Licence Barcode
            Dim DHLLicense As String = pidno '"JD01 1111 2222 3333 4444 5555"
            Dim imgj As System.Drawing.Bitmap
            'imgj = DHLcreateBarcode("(" & "J" & ") ", DHLLicense)
            imgj = DirectCast(Code128Rendering.MakeBarcodeImage(DHLLicense, 2, True), System.Drawing.Bitmap)
            MyGraphics.DrawImage(imgj, 80, 1340, 500, 180) '980
            MyGraphics.DrawString("(J) " & DHLLicense, My16SmallFont, New SolidBrush(Color.Black), 200, 1520)
            printstr = labelpath & MyXML.GetElementsByTagName("TrackingNo")(rc).InnerText & ".JPG"

            MyGraphics.Flush()
            Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(400, 800, Nothing, System.IntPtr.Zero)
            thimg.Save(printstr, ImageFormat.Jpeg)
            Thread.Sleep(1000)

            'Dim strDHLLabel2
            generateDHLBBXLabel2(strXML, strtrackingno, pidno)
        Next
        Return strtrackingno


    End Function
    Public Function generateDHLBBXLabel2(ByVal strXML As String, ByVal strtrackingno As String, ByVal pidno As String) As String

        Dim strThrumbPath As String = ""
        Dim MyXML As XmlDocument = New XmlDocument()
        ' MyXML.LoadXml(strXML)
        MyXML.LoadXml(strXML)
        carrier = "BBX"
        For rc As Integer = 0 To Val(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1
            strtrackingno = MyXML.GetElementsByTagName("TrackingNo")(rc).InnerText
            pidno = MyXML.GetElementsByTagName("DHLLicensePIDNo")(rc).InnerText
            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            '// Create the Font object for the image text drawing.
            Dim My8SmallFont As New Font("Arial", 8, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim My9SmallFontB As New Font("Arial", 9, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim My12SmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim My14SmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim My16SmallFont As New Font("Arial", 16, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFont As New Font("Arial", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont24 As New Font("Arial", 24, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyFont22 As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)


            Dim MyGraphics As Graphics
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1600)) '1160
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)

            MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1599)) '1159


            'XML PI v4.0
            MyGraphics.DrawString(NodeValue("ARC_ProductDescription", 0), MyFont24, New SolidBrush(Color.Black), 40, 10) '*ARCHIVE DOC*
            MyGraphics.DrawString(NodeValue("ARC_CompanySortCode", 0), My14SmallFont, New SolidBrush(Color.Black), 30, 55) ' Do not attach to package!
            ' MyGraphics.FillRectangle(New SolidBrush(Color.White), New Rectangle(390, 0, 390, 80))
            MyGraphics.DrawLine(Pens.Black, 390, 0, 390, 80) 'Verticle Line
            MyGraphics.DrawString(NodeValue("ProductCode", 0), MyHeaderFont, New SolidBrush(Color.Black), 390, 4) 'BBX
            MyGraphics.DrawLine(Pens.Black, 560, 0, 560, 80) 'Verticle Line
            Dim imgDHL As System.Drawing.Bitmap = Nothing

            MyGraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\DHLExpress.jpg"), System.Drawing.Bitmap), 561, 1, 240, 80)

            MyGraphics.DrawLine(Pens.Black, 0, 80, 800, 80)



            MyGraphics.DrawString("From: ", MyFont22, New SolidBrush(Color.Black), 2, 90)
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromCompanyName")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 100) 'Shipper Company Name
            Try
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 130) 'Shipper contact Name
            Catch ex As Exception

            End Try

            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromAddressLine1")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 160) 'Shipper Address Line1 
            Try
                MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipFromZipCode")(0).InnerText))), New Font("Arial", 14, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 80, 220) 'Shipper City,Division code and Postal code
            Catch ex As Exception
                MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipFromZipCode")(0).InnerText))), New Font("Arial", 14, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 80, 220) 'Shipper City and Postal code
            End Try
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromCountryName")(0).InnerText, New Font("Arial", 14, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 80, 240) 'Shipper CountryName

            'MyGraphics.DrawLine(Pens.Black, 540, 80, 540, 220)
            If NodeValue("ShipFromAddressLine2", 0).Length > 0 Then
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromAddressLine2")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 190) 'Shipper Address Line2 
            End If
            MyGraphics.DrawString("Origin:", New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 680, 100)

            MyGraphics.DrawString(MyXML.GetElementsByTagName("OriginServiceCode")(0).InnerText, New Font("Arial", 24, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 680, 130) 'CGN

            MyGraphics.DrawString("Ph:", New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 520, 200)

            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText, New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 560, 200) 'CGN
            MyGraphics.DrawLine(Pens.Black, 0, 270, 800, 270)



            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToContact")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 560, 314) 'Consignee Contact Name
            If NodeValue("ShipToPhoneNumber", 0).Length > 0 Then
                MyGraphics.DrawString("Ph: " & MyXML.GetElementsByTagName("ShipToPhoneNumber")(0).InnerText, New Font("Arial", 16, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 560, 340) 'Shipper contact Name
            End If
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText, New Font("Arial", 16, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 560, 365) 'Shipper contact Name




            MyGraphics.DrawString("To: ", MyFont22, New SolidBrush(Color.Black), 2, 280) '184 210
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToCompanyName")(0).InnerText, MyFont22, New SolidBrush(Color.Black), 50, 280) 'Consignee Company Name

            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToAddressLine1")(0).InnerText, MyFont22, New SolidBrush(Color.Black), 50, 314) 'Consignee Address Line1 


            Dim Consignee_AddressNodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Consignee/ShipToAddressLine2")
            If NodeValue("ShipToAddressLine2", 0).Length > 0 Then
                MyGraphics.DrawString(NodeValue("ShipToAddressLine2", 0), MyFont22, New SolidBrush(Color.Black), 75, 340) 'Consignee Address Line2 
            End If
            Try
                MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipToCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToState")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToZipCode")(0).InnerText))))), New Font("Arial", 28, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 50, 440) 'Consignee City,Division code and Postal code
            Catch ex As Exception
                MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipToCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToState")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToZipCode")(0).InnerText))))), New Font("Arial", 28, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 50, 440) 'Consignee City and Postal code
            End Try
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToCountryName")(0).InnerText, New Font("Arial", 24, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 50, 480) 'Shipper CountryName
            MyGraphics.DrawLine(Pens.Black, 0, 520, 800, 520) '350

            MyGraphics.DrawString(NodeValue("DevisionCode", 0), New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 200, 520) 'Consignee CountryCode and Destination Service area code
            MyGraphics.DrawLine(Pens.Black, 0, 600, 800, 600)

            Dim InternalService_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/InternalServiceCode")
            Dim strInternalSerice As String = ""
            If InternalService_NodeList.Count > 0 Then
                For i As Integer = 0 To InternalService_NodeList.Count - 1
                    If i = 0 Then
                        strInternalSerice = strInternalSerice & InternalService_NodeList(i).InnerText
                    Else
                        strInternalSerice = strInternalSerice & "-" & InternalService_NodeList(i).InnerText
                    End If
                Next
                MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(0, 500, 300, 50))
                MyGraphics.DrawString(strInternalSerice, MyHeaderFont, New SolidBrush(Color.White), 0, 494)

            End If
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(2, 600, 200, 80))

            MyGraphics.DrawString("Day", My14SmallFont, New SolidBrush(Color.Black), 600, 600)
            Dim shipday As DateTime = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
            MyGraphics.DrawString(shipday.ToString("dd"), New Font("Arial", 34, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 600, 620) '31


            MyGraphics.DrawString("Time", My14SmallFont, New SolidBrush(Color.Black), 710, 600)
            MyGraphics.DrawLine(Pens.Black, 0, 680, 800, 680)

            Dim weightunits As String = ""
            If MyXML.GetElementsByTagName("Weightterms")(0).InnerText <> "" Then '"K" Then
                weightunits = MyXML.GetElementsByTagName("Weightterms")(0).InnerText
            Else
                weightunits = "LBS"
            End If

            MyGraphics.DrawString("Account No : " & NodeValue("AccountNo", 0), My14SmallFont, New SolidBrush(Color.Black), 5, 690)
            '   MyGraphics.DrawString(NodeValue("AccountNo", 0), My14SmallFont, New SolidBrush(Color.Black), 100, 690) 'FOCBBXMNL for Mother from PH,560999999
            MyGraphics.DrawString("Ref: " & NodeValue("Reference1", 0), My14SmallFont, New SolidBrush(Color.Black), 6, 720)

            MyGraphics.DrawString("Shipment Weight: ", My14SmallFont, New SolidBrush(Color.Black), 400, 690)
            MyGraphics.DrawString(NodeValue("Weight", 0) & " " & weightunits, My14SmallFont, New SolidBrush(Color.Black), 560, 690)
            'MyGraphics.DrawLine(Pens.Black, 720, 480, 720, 550)

            MyGraphics.DrawString("Date:", My14SmallFont, New SolidBrush(Color.Black), 400, 720)
            Dim shipdate As DateTime = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
            'Dim messagetime() As String = "12:30"
            'MyGraphics.DrawString("Ship Date: " & messagetime(0).ToString(), MyMediumFont, New SolidBrush(Color.Black), 400, 595)
            MyGraphics.DrawString(shipdate.ToString("yyyy-MM-dd"), My14SmallFont, New SolidBrush(Color.Black), 460, 720)

            MyGraphics.DrawString("Piece:", My14SmallFont, New SolidBrush(Color.Black), 680, 690)
            Dim strPiece As String = "1"
            MyGraphics.DrawString(strPiece, New Font("Arial", 35, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 680, 710) '500
            ' MyGraphics.DrawLine(Pens.Black, 0, 550, 800, 550)
            MyGraphics.DrawLine(Pens.Black, 0, 760, 800, 760)
            'Half of the Part length 800 out of 1600

            MyGraphics.DrawString("DHL Standard Terms and Conditions apply.Warsaw convention may also apply.", New Font("Arial", 14, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 4, 770)
            MyGraphics.DrawString("Shipment may be carried via intermediate stopping places DHL deems appropriate", New Font("Arial", 14, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 4, 800)

            MyGraphics.DrawString("Content: " & NodeValue("ItemDescription", 0), My14SmallFont, New SolidBrush(Color.Black), 4, 830)

            ' MyGraphics.DrawLine(Pens.Black, 0, 790, 800, 790)

            'WayBill Barcode
            Dim img1 As System.Drawing.Bitmap
            'img1 = DHLcreateBarcode39(strtrackingno)
            img1 = DirectCast(Code128Rendering.MakeBarcodeImage(strtrackingno, 2, True), System.Drawing.Bitmap)
            MyGraphics.DrawImage(img1, 150, 870, 500, 170)  '94
            'x,y,width,hgt
            MyGraphics.DrawString("WAYBILL " & strtrackingno, My16SmallFont, New SolidBrush(Color.Black), 260, 1040)

            MyGraphics.DrawLine(Pens.Black, 0, 1100, 800, 1100)

            MyGraphics.DrawString("Product", My14SmallFont, New SolidBrush(Color.Black), 5, 1110)
            MyGraphics.DrawString(": B " & NodeValue("ProductDescription", 0), My14SmallFont, New SolidBrush(Color.Black), 250, 1110)

            MyGraphics.DrawString("Service", My16SmallFont, New SolidBrush(Color.Black), 5, 1140) 'FOCBBXMNL for Mother from PH,560999999
            MyGraphics.DrawString(": ", My16SmallFont, New SolidBrush(Color.Black), 250, 1140) 'FOCBBXMNL for Mother from PH,560999999

            MyGraphics.DrawString("Billing Account No", My16SmallFont, New SolidBrush(Color.Black), 5, 1170)
            MyGraphics.DrawString(": ", My16SmallFont, New SolidBrush(Color.Black), 250, 1170)

            MyGraphics.DrawString("DTP Account No", My16SmallFont, New SolidBrush(Color.Black), 5, 1200)
            MyGraphics.DrawString(": " & NodeValue("DTPAccountNo", 0), My16SmallFont, New SolidBrush(Color.Black), 250, 1200)

            MyGraphics.DrawString("Insurance Value", My16SmallFont, New SolidBrush(Color.Black), 5, 1230) 'FOCBBXMNL for Mother from PH,560999999
            MyGraphics.DrawString(": ", My16SmallFont, New SolidBrush(Color.Black), 250, 1230) 'FOCBBXMNL for Mother from PH,560999999

            MyGraphics.DrawString("Declared Value", My16SmallFont, New SolidBrush(Color.Black), 5, 1260)
            MyGraphics.DrawString(": ", My16SmallFont, New SolidBrush(Color.Black), 250, 1260)

            MyGraphics.DrawString("Terms of Trade", My16SmallFont, New SolidBrush(Color.Black), 5, 1290)
            MyGraphics.DrawString(": ", My16SmallFont, New SolidBrush(Color.Black), 250, 1290)

            MyGraphics.DrawLine(Pens.Black, 0, 1320, 800, 1320)

            MyGraphics.DrawString("Licence plates of Pieces in Shipment :", My16SmallFont, New SolidBrush(Color.Black), 5, 1340)
            MyGraphics.DrawString(NodeValue("DHLLicensePIDNo", rc), My16SmallFont, New SolidBrush(Color.Black), 5, 1370) 'FOCBBXMNL for Mother from PH,560999999

            MyGraphics.DrawString("DHL Origin Copy - Do not put in the package", My16SmallFont, New SolidBrush(Color.Black), 40, 1560)
            MyGraphics.DrawString("(Active Page 1)", My16SmallFont, New SolidBrush(Color.Black), 600, 1560)

            Dim strDestPath As String = labelpath & "ARC_" & strtrackingno & ".JPG"

            MyGraphics.Flush()
            Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(400, 800, Nothing, System.IntPtr.Zero)
            thimg.Save(strDestPath, ImageFormat.Jpeg)
            Thread.Sleep(1000)
        Next

        Return ""
    End Function

    Public Function DHLcreateBarcode(ByVal strPrefix As String, ByVal TrackingNo As String) As System.Drawing.Bitmap
        Dim im As Image = Nothing
        Try

            im = DirectCast(Code128Rendering.MakeBarcodeImage("(" & "2L" & ") " + TrackingNo, 2, True), System.Drawing.Bitmap)
            Return im
        Catch ex As Exception

        End Try
        'Dim b As New BarcodeLib.Barcode()
        'Dim temp As New System.Drawing.Bitmap(1, 1)
        'temp.SetPixel(0, 0, Color.White)
        'Dim barcode As System.Drawing.Bitmap
        'barcode = DirectCast(temp, Image)

        'b.RawData = "(" & "2L" & ") " + TrackingNo

        'Dim type As BarcodeLib.TYPE = BarcodeLib.TYPE.UNSPECIFIED

        'type = BarcodeLib.TYPE.CODE128

        'Try
        '    If type <> BarcodeLib.TYPE.UNSPECIFIED Then
        '        barcode = b.Encode(type, TrackingNo, Color.Black, Color.White)
        '    End If
        'Catch ex As Exception
        'End Try

        Return im
    End Function

    Public Function DHLcreateBarcode39(ByVal TrackingNo As String) As System.Drawing.Bitmap
        Dim im As Image = Nothing
        Try

            im = DirectCast(Code128Rendering.MakeBarcodeImage("WAYBILL " + TrackingNo, 2, True), System.Drawing.Bitmap)
            Return im
        Catch ex As Exception

        End Try

        'Dim b As New BarcodeLib.Barcode()
        'Dim temp As New System.Drawing.Bitmap(1, 1)
        'temp.SetPixel(0, 0, Color.White)
        'Dim barcode As System.Drawing.Bitmap
        'barcode = DirectCast(temp, Image)

        'b.RawData = "WAYBILL " + TrackingNo

        'Dim type As BarcodeLib.TYPE = BarcodeLib.TYPE.UNSPECIFIED

        'type = BarcodeLib.TYPE.CODE39

        'Try
        '    If type <> BarcodeLib.TYPE.UNSPECIFIED Then
        '        barcode = b.Encode(type, TrackingNo, Color.Black, Color.White)
        '    End If
        'Catch ex As Exception
        'End Try

        'Return barcode
        Return im
    End Function

    Private Sub Upload(ByVal filename As String)
        Dim fileInf As New FileInfo(lookupfolder & "shipping\ecs\response\" & filename)
        ' Dim fileInf As New FileInfo(lookupfolder & "Shipping\ecs\response\MAXIM_IFCSUMD01B.EDI")
        ' filename = "MAXIM_IFCSUMD01B.EDI"
        'Dim uri As String = ("ftp://" & ftpServerIP & "/") + fileInf.Name
        Dim uri As String = (URL) + fileInf.Name
        Dim reqFTP As FtpWebRequest

        ' Create FtpWebRequest object from the Uri provided 
        reqFTP = DirectCast(FtpWebRequest.Create(New Uri((URL) + fileInf.Name)), FtpWebRequest)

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
        reqFTP.ContentLength = fileInf.Length

        ' The buffer size is set to 2kb 
        Dim buffLength As Integer = 2048
        Dim buff As Byte() = New Byte(buffLength - 1) {}
        Dim contentLen As Integer

        ' Opens a file stream (System.IO.FileStream) to read the file to be uploaded 
        Dim fs As FileStream = fileInf.OpenRead()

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
        Catch ex As Exception
            MessageBox.Show(ex.Message, "Upload Error")
        End Try
    End Sub

    Public Function GenerateWPXLabel(ByVal strXML As String, ByVal tar As String) As String
        Try

            Dim strThrumbPath As String = ""
            Dim strtrackingno As String = ""
            Dim pidno As String = ""
            Dim MyXML As XmlDocument = New XmlDocument()
            ' MyXML.LoadXml(strXML)
            MyXML.LoadXml(strXML)
            For rc As Integer = 0 To Val(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1
                strtrackingno = MyXML.GetElementsByTagName("TrackingNo")(rc).InnerText
                pidno = MyXML.GetElementsByTagName("DHLLicensePIDNo")(rc).InnerText

                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                '// Create the Font object for the image text drawing.
                Dim My8SmallFont As New Font("Arial", 8, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim My9SmallFontB As New Font("Arial", 9, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim My12SmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim My14SmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim My16SmallFont As New Font("Arial", 16, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFont As New Font("Arial", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFont24 As New Font("Arial", 24, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyFont22 As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                '1210  Length
                '756:    width 800

                Dim MyGraphics As Graphics
                MyGraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1600)) '1160
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)

                MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1599)) '1159


                'XML PI v4.0
                MyGraphics.DrawString(NodeValue("ProductDescription", 0), MyFont24, New SolidBrush(Color.Black), 10, 10) '"EXPRESS WORLDWIDE"
                MyGraphics.DrawString(NodeValue("CompanySortCode", 0), My14SmallFont, New SolidBrush(Color.Black), 25, 60) '"Maxim BBX EDI"
                MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(390, 0, 390, 80))
                MyGraphics.DrawString(NodeValue("ProductCode", 0), MyHeaderFont, New SolidBrush(Color.White), 400, 4) '"WPX"
                Dim imgDHL As System.Drawing.Bitmap = Nothing
                'imgDHL = Bitmap.FromFile(lookupfolder & "Indira_PD\Label_DHLBBX\WindowsApplication1\Images") 'Purolator Logo  C:\Label_DHLBBX\WindowsApplication1\Images\DHL Express.jpg
                MyGraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\DHLExpress.jpg"), System.Drawing.Bitmap), 561, 1, 240, 80)
                ' MyGraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(System.IO.Path.GetFullPath("~/Images/DHLExpress.jpg")), Bitmap), 561, 1, 240, 80)
                'MyGraphics.DrawImage(imgDHL, 501, 1, 298, 80)
                MyGraphics.DrawLine(Pens.Black, 0, 80, 800, 80)


                Dim Shipper_nodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Shipper")
                MyGraphics.DrawString("From: ", MyFont22, New SolidBrush(Color.Black), 2, 90)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromCompanyName")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 100) 'Shipper Company Name
                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 130) 'Shipper contact Name
                Catch ex As Exception

                End Try
                Dim Shipper_AddressNodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Shipper/AddressLine")
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromAddressLine1")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 160) 'Shipper Address Line1 
                Try
                    MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipFromZipCode")(0).InnerText))), New Font("Arial", 14, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 80, 220) 'Shipper City,Division code and Postal code
                Catch ex As Exception
                    MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipFromZipCode")(0).InnerText))), New Font("Arial", 14, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 80, 220) 'Shipper City and Postal code
                End Try
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromCountryName")(0).InnerText, New Font("Arial", 14, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 80, 240) 'Shipper CountryName

                'MyGraphics.DrawLine(Pens.Black, 540, 80, 540, 220)
                If NodeValue("ShipFromAddressLine2", 0).Length > 0 Then
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromAddressLine2")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 112) 'Shipper Address Line2 
                End If
                MyGraphics.DrawString("Origin:", New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 680, 100)

                MyGraphics.DrawString(MyXML.GetElementsByTagName("OriginServiceCode")(0).InnerText, New Font("Arial", 24, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 680, 130) 'CGN

                MyGraphics.DrawString("Ph:", New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 520, 200)

                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText, New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 560, 200) 'CGN
                MyGraphics.DrawLine(Pens.Black, 0, 270, 800, 270)


                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToContact")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 560, 314) 'Consignee Contact Name
                If NodeValue("ShipToPhoneNumber", 0).Length > 0 Then
                    MyGraphics.DrawString("Ph: " & MyXML.GetElementsByTagName("ShipToPhoneNumber")(0).InnerText, New Font("Arial", 16, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 560, 340) 'Shipper contact Name
                End If
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText, New Font("Arial", 16, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 560, 365) 'Shipper contact Name



                Dim Consignee_nodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Consignee")
                MyGraphics.DrawString("To: ", MyFont22, New SolidBrush(Color.Black), 2, 280) '184 210
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToCompanyName")(0).InnerText, MyFont22, New SolidBrush(Color.Black), 50, 280) 'Consignee Company Name
                '  MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToContact")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 50, 214) 'Consignee Contact Name
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToAddressLine1")(0).InnerText, MyFont22, New SolidBrush(Color.Black), 50, 314) 'Consignee Address Line1 
                Dim Consignee_AddressNodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Consignee/ShipToAddressLine2")
                If NodeValue("ShipToAddressLine2", 0).Length > 0 Then
                    MyGraphics.DrawString(NodeValue("ShipToAddressLine2", 0), MyFont22, New SolidBrush(Color.Black), 75, 340) 'Consignee Address Line2 
                End If
                Try
                    MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipToCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToState")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToZipCode")(0).InnerText))))), New Font("Arial", 28, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 50, 440) 'Consignee City,Division code and Postal code
                Catch ex As Exception
                    MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipToCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToState")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToZipCode")(0).InnerText))))), New Font("Arial", 28, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 50, 440) 'Consignee City and Postal code
                End Try
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToCountryName")(0).InnerText, New Font("Arial", 24, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 50, 480) 'Shipper CountryName
                MyGraphics.DrawLine(Pens.Black, 0, 520, 800, 520) '350


                'MyGraphics.DrawString("Ph: " & "0206 920 8765", MyMediumFont, New SolidBrush(Color.Black), 600, 222) 'Consignee Phone Number

                'MyGraphics.DrawString("A101", New Font("Arial", 34, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 5, 530) 'Consignee CountryCode and Destination Service area code
                ' MyGraphics.DrawLine(Pens.Black, 180, 340, 180, 420)
                MyGraphics.DrawString(NodeValue("DevisionCode", 0), New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 200, 520) 'Consignee CountryCode and Destination Service area code
                ' MyGraphics.DrawLine(Pens.Black, 660, 340, 660, 420)
                '  MyGraphics.DrawString("X3", New Font("Arial", 34, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 700, 530) 'Consignee CountryCode and Destination Service area code
                ' MyGraphics.DrawLine(Pens.Black, 0, 420, 800, 420)
                MyGraphics.DrawLine(Pens.Black, 0, 600, 800, 600)

                Dim InternalService_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/InternalServiceCode")
                Dim strInternalSerice As String = ""
                If InternalService_NodeList.Count > 0 Then
                    For i As Integer = 0 To InternalService_NodeList.Count - 1
                        If i = 0 Then
                            strInternalSerice = strInternalSerice & InternalService_NodeList(i).InnerText
                        Else
                            strInternalSerice = strInternalSerice & "-" & InternalService_NodeList(i).InnerText
                        End If
                    Next
                    MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(0, 500, 300, 50))
                    MyGraphics.DrawString(strInternalSerice, MyHeaderFont, New SolidBrush(Color.White), 0, 494)

                End If
                MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(2, 600, 200, 80))
                MyGraphics.DrawString(NodeValue("DTP", 0), MyHeaderFont, New SolidBrush(Color.White), 20, 600) '"DTP
                ' MyGraphics.DrawLine(Pens.Black, 590, 600, 590, 660)
                MyGraphics.DrawString("Day", My14SmallFont, New SolidBrush(Color.Black), 600, 600)
                Dim shipday As DateTime = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
                MyGraphics.DrawString(shipday.ToString("dd"), New Font("Arial", 34, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 600, 620) '31

                'MyGraphics.DrawLine(Pens.Black, 700, 420, 700, 480)
                MyGraphics.DrawString("Time", My14SmallFont, New SolidBrush(Color.Black), 710, 600)
                ' MyGraphics.DrawString("X12", New Font("Arial", 34, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 710, 620)
                'MyGraphics.DrawLine(Pens.Black, 0, 480, 800, 480)
                MyGraphics.DrawLine(Pens.Black, 0, 680, 800, 680)

                Dim weightunits As String = ""
                If MyXML.GetElementsByTagName("Weightterms")(0).InnerText <> "" Then '"K" Then
                    weightunits = MyXML.GetElementsByTagName("Weightterms")(0).InnerText
                Else
                    'weightunits = "LBS"
                    weightunits = "KGS"
                End If

                'MyGraphics.DrawString("Account No", My14SmallFont, New SolidBrush(Color.Black), 12, 490)
                'MyGraphics.DrawString("   FOCBBXMNL", My14SmallFont, New SolidBrush(Color.Black), 100, 490) 'FOCBBXMNL for Mother from PH,560999999
                MyGraphics.DrawString("Ref: " & NodeValue("Reference1", 0), My14SmallFont, New SolidBrush(Color.Black), 6, 690) ''Shipment Reference  Inv#12345667888
                ' End If
                MyGraphics.DrawString("Piece Weight: ", My14SmallFont, New SolidBrush(Color.Black), 400, 690)
                MyGraphics.DrawString(NodeValue("Weight", rc) & " " & weightunits, My14SmallFont, New SolidBrush(Color.Black), 520, 690)
                'MyGraphics.DrawLine(Pens.Black, 720, 480, 720, 550)

                MyGraphics.DrawString("Date:", My14SmallFont, New SolidBrush(Color.Black), 400, 720)
                Dim shipdate As DateTime = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
                'Dim messagetime() As String = "12:30"
                'MyGraphics.DrawString("Ship Date: " & messagetime(0).ToString(), MyMediumFont, New SolidBrush(Color.Black), 400, 595)
                MyGraphics.DrawString(shipdate.ToString("yyyy-MM-dd"), My14SmallFont, New SolidBrush(Color.Black), 460, 720)

                MyGraphics.DrawString("Piece:", My14SmallFont, New SolidBrush(Color.Black), 680, 690)
                Dim strPiece As String = rc + 1 & "/" & NodeValue("PackageCount", 0)
                MyGraphics.DrawString(strPiece, New Font("Arial", 35, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 680, 710) '500
                ' MyGraphics.DrawLine(Pens.Black, 0, 550, 800, 550)
                MyGraphics.DrawLine(Pens.Black, 0, 760, 800, 760)
                'Half of the Part length 800 out of 1600

                ' MyGraphics.DrawString("Content/Commerce Control Statement/RC", New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 20, 770)
                'MyGraphics.DrawString("Lorem ipsum dolor sit amet,consectetuer adipiscing elit. Integer sit amet libero.Maecenas", New Font("Arial", 14, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 20, 810)
                'MyGraphics.DrawString("non purus.Vestibulum iaculis,eros faucbus laoreet convallis", New Font("Arial", 14, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 20, 840)
                ' MyGraphics.DrawLine(Pens.Black, 0, 790, 800, 790)
                MyGraphics.DrawString("Content : " & NodeValue("ItemDescription", rc), My14SmallFont, New SolidBrush(Color.Black), 20, 770)
                ''

                Dim img1 As System.Drawing.Bitmap

                img1 = DirectCast(Code128Rendering.MakeBarcodeImage(strtrackingno, 2, True), System.Drawing.Bitmap)
                MyGraphics.DrawImage(img1, 50, 850, 500, 180)  '94

                'x,y,width,hgt
                MyGraphics.DrawString("WAYBILL " & strtrackingno, My16SmallFont, New SolidBrush(Color.Black), 200, 1030)

                Dim DHLRouting As String = MyXML.GetElementsByTagName("ShipToCountry")(0).InnerText + MyXML.GetElementsByTagName("ShipToZipCode")(0).InnerText + "+" + "48" + "00" + "0" + "000" '"US98155+38312004"
                Dim img As System.Drawing.Bitmap
                img = DirectCast(Code128Rendering.MakeBarcodeImage(DHLRouting, 2, True), System.Drawing.Bitmap)
                MyGraphics.DrawImage(img, 120, 1080, 500, 180)

                MyGraphics.DrawString("(2L) " & DHLRouting, My16SmallFont, New SolidBrush(Color.Black), 250, 1260)

                Dim DHLLicense As String = pidno '"JD01 1111 2222 3333 4444 5555"
                Dim imgj As System.Drawing.Bitmap
                imgj = DirectCast(Code128Rendering.MakeBarcodeImage(DHLLicense, 2, True), System.Drawing.Bitmap)
                MyGraphics.DrawImage(imgj, 80, 1310, 500, 180) '980
                MyGraphics.DrawString("(J) " & DHLLicense, My16SmallFont, New SolidBrush(Color.Black), 200, 1490)

                printstr = labelpath & MyXML.GetElementsByTagName("TrackingNo")(rc).InnerText & "_" & rc + 1 & ".JPG"
                'printstr1 = labelpaththmnail & strtrackingno & "_" & "BabyBBX" & ".JPG"

                MyGraphics.Flush()
                Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(800, 1600, Nothing, System.IntPtr.Zero)
                thimg.Save(printstr, ImageFormat.Jpeg)
                Thread.Sleep(1000)

            Next
            generateDHLWPXLabel2(strXML, tar)

        Catch ex As Exception
            Dim resmsg1 As String = "<BBXResponse>" & vbCrLf
            resmsg1 = resmsg1 & "<Status>ERROR</Status>" & vbCrLf
            resmsg1 = resmsg1 & "<Message>" & ex.Message.ToString() & "</Message>" & vbCrLf
            resmsg1 = resmsg1 & "</BBXResponse>"
            Dim fso1, outputFile1
            fso1 = CreateObject("Scripting.FileSystemObject")
            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile1.Write(resmsg1)
            outputFile1.close()
        End Try
        Return ""
    End Function

    Public Function generateDHLWPXLabel2(ByVal strXML As String, ByVal tar As String) As String
        Try



            Dim strThrumbPath As String = ""
            Dim strtrackingno As String = ""
            Dim pidno As String = ""
            Dim MyXML As XmlDocument = New XmlDocument()
            ' MyXML.LoadXml(strXML)
            MyXML.LoadXml(strXML)
            carrier = "DHL"


            strtrackingno = MyXML.GetElementsByTagName("TrackingNo")(0).InnerText
            pidno = MyXML.GetElementsByTagName("DHLLicensePIDNo")(0).InnerText

            Dim bmpImage As New System.Drawing.Bitmap(1, 1)
            '// Create the Font object for the image text drawing.
            Dim My8SmallFont As New Font("Arial", 8, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim My9SmallFontB As New Font("Arial", 9, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim My12SmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim My14SmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim My16SmallFont As New Font("Arial", 16, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyHeaderFont As New Font("Arial", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont24 As New Font("Arial", 24, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyFont22 As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            '1210  Length
            '756:    width 800

            Dim MyGraphics As Graphics
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1600)) '1160
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)

            MyGraphics.DrawRectangle(Pens.Black, New Rectangle(0, 0, 799, 1599)) '1159


            'XML PI v4.0
            MyGraphics.DrawString(NodeValue("ARC_ProductDescription", 0), MyFont24, New SolidBrush(Color.Black), 40, 10) '"*ARCHIVE DOC*"
            MyGraphics.DrawString(NodeValue("ARC_CompanySortCode", 0), My14SmallFont, New SolidBrush(Color.Black), 30, 60) '"Do not attach to package!"
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(390, 0, 390, 80))
            MyGraphics.DrawString(NodeValue("ProductCode", 0), MyHeaderFont, New SolidBrush(Color.White), 400, 4) 'WPX
            Dim imgDHL As System.Drawing.Bitmap = Nothing
            'imgDHL = system.Drawing.Bitmap.FromFile(lookupfolder & "Indira_PD\Label_DHLBBX\WindowsApplication1\Images") 'Purolator Logo  C:\Label_DHLBBX\WindowsApplication1\Images\DHL Express.jpg
            MyGraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\DHLExpress.jpg"), System.Drawing.Bitmap), 561, 1, 240, 80)
            'MyGraphics.DrawImage(imgDHL, 501, 1, 298, 80)
            MyGraphics.DrawLine(Pens.Black, 0, 80, 800, 80)


            Dim Shipper_nodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Shipper")
            MyGraphics.DrawString("From: ", MyFont22, New SolidBrush(Color.Black), 2, 90)
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromCompanyName")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 100) 'Shipper Company Name
            Try
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromContact")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 130) 'Shipper contact Name
            Catch ex As Exception

            End Try
            Dim Shipper_AddressNodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Shipper/AddressLine")
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromAddressLine1")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 160) 'Shipper Address Line1 
            Try
                MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipFromZipCode")(0).InnerText))), New Font("Arial", 14, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 80, 220) 'Shipper City,Division code and Postal code
            Catch ex As Exception
                MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipFromCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipFromZipCode")(0).InnerText))), New Font("Arial", 14, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 80, 220) 'Shipper City and Postal code
            End Try
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromCountryName")(0).InnerText, New Font("Arial", 14, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 90, 240) 'Shipper CountryName

            'MyGraphics.DrawLine(Pens.Black, 540, 80, 540, 220)
            If NodeValue("ShipFromAddressLine2", 0).Length > 0 Then
                MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromAddressLine2")(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 80, 112) 'Shipper Address Line2 
            End If
            MyGraphics.DrawString("Origin:", New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 680, 100)

            MyGraphics.DrawString(MyXML.GetElementsByTagName("OriginServiceCode")(0).InnerText, New Font("Arial", 24, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 680, 130) 'CGN

            MyGraphics.DrawString("Ph:", New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 520, 200)

            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipFromPhoneNumber")(0).InnerText, New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 570, 200) 'CGN
            MyGraphics.DrawLine(Pens.Black, 0, 270, 800, 270)


            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToContact")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 560, 314) 'Consignee Contact Name
            If NodeValue("ShipToPhoneNumber", 0).Length > 0 Then
                MyGraphics.DrawString("Ph: " & MyXML.GetElementsByTagName("ShipToPhoneNumber")(0).InnerText, New Font("Arial", 16, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 560, 340) 'Shipper contact Name
            End If
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToEmail")(0).InnerText, New Font("Arial", 16, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 560, 365) 'Shipper contact Name




            Dim Consignee_nodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Consignee")
            MyGraphics.DrawString("To: ", MyFont22, New SolidBrush(Color.Black), 2, 280) '184 210
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToCompanyName")(0).InnerText, MyFont22, New SolidBrush(Color.Black), 50, 280) 'Consignee Company Name
            '  MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToContact")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 50, 214) 'Consignee Contact Name
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToAddressLine1")(0).InnerText, MyFont22, New SolidBrush(Color.Black), 50, 314) 'Consignee Address Line1 
            Dim Consignee_AddressNodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Consignee/ShipToAddressLine2")
            If NodeValue("ShipToAddressLine2", 0).Length > 0 Then
                MyGraphics.DrawString(NodeValue("ShipToAddressLine2", 0), MyFont22, New SolidBrush(Color.Black), 75, 340) 'Consignee Address Line2 
            End If
            Try
                MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipToCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToState")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToZipCode")(0).InnerText))))), New Font("Arial", 28, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 50, 440) 'Consignee City,Division code and Postal code
            Catch ex As Exception
                MyGraphics.DrawString((MyXML.GetElementsByTagName("ShipToCity")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToState")(0).InnerText + (" " & (MyXML.GetElementsByTagName("ShipToZipCode")(0).InnerText))))), New Font("Arial", 28, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 50, 440) 'Consignee City and Postal code
            End Try
            MyGraphics.DrawString(MyXML.GetElementsByTagName("ShipToCountryName")(0).InnerText, New Font("Arial", 24, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 50, 480) 'Shipper CountryName
            MyGraphics.DrawLine(Pens.Black, 0, 520, 800, 520) '350

            MyGraphics.DrawString(NodeValue("DevisionCode", 0), New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 200, 520) 'Consignee CountryCode and Destination Service area code
            ' MyGraphics.DrawLine(Pens.Black, 660, 340, 660, 420)
            ' MyGraphics.DrawString("X3", New Font("Arial", 34, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 700, 530) 'Consignee CountryCode and Destination Service area code
            ' MyGraphics.DrawLine(Pens.Black, 0, 420, 800, 420)
            MyGraphics.DrawLine(Pens.Black, 0, 600, 800, 600)

            Dim InternalService_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/InternalServiceCode")
            Dim strInternalSerice As String = ""
            If InternalService_NodeList.Count > 0 Then
                For i As Integer = 0 To InternalService_NodeList.Count - 1
                    If i = 0 Then
                        strInternalSerice = strInternalSerice & InternalService_NodeList(i).InnerText
                    Else
                        strInternalSerice = strInternalSerice & "-" & InternalService_NodeList(i).InnerText
                    End If
                Next
                MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(0, 500, 300, 50))
                MyGraphics.DrawString(strInternalSerice, MyHeaderFont, New SolidBrush(Color.White), 0, 494)

            End If
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(2, 600, 200, 80))
            MyGraphics.DrawString(NodeValue("DTP", 0), MyHeaderFont, New SolidBrush(Color.White), 20, 600)
            ' MyGraphics.DrawLine(Pens.Black, 590, 600, 590, 660)
            MyGraphics.DrawString("Day", My14SmallFont, New SolidBrush(Color.Black), 600, 600)
            Dim shipday As DateTime = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
            MyGraphics.DrawString(shipday.ToString("dd"), New Font("Arial", 34, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 600, 620) '31

            'MyGraphics.DrawLine(Pens.Black, 700, 420, 700, 480)
            MyGraphics.DrawString("Time", My14SmallFont, New SolidBrush(Color.Black), 710, 600)
            ' MyGraphics.DrawString("X12", New Font("Arial", 34, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 710, 620)
            'MyGraphics.DrawLine(Pens.Black, 0, 480, 800, 480)
            MyGraphics.DrawLine(Pens.Black, 0, 680, 800, 680)

            Dim weightunits As String = ""
            If MyXML.GetElementsByTagName("Weightterms")(0).InnerText <> "" Then '"K" Then
                weightunits = MyXML.GetElementsByTagName("Weightterms")(0).InnerText
            Else
                'weightunits = "LBS"
                weightunits = "KGS"
            End If


            MyGraphics.DrawString("Account No : " & NodeValue("AccountNo", 0), My14SmallFont, New SolidBrush(Color.Black), 5, 690) 'FOCBBXBKK
            'MyGraphics.DrawString("   " & NodeValue("AccountNo", 0), My14SmallFont, New SolidBrush(Color.Black), 130, 690) 'FOCBBXMNL for Mother from PH,560999999,FOCBBXBKK for Thailand
            MyGraphics.DrawString("Ref: " & NodeValue("Reference1", 0), My14SmallFont, New SolidBrush(Color.Black), 6, 720)

            MyGraphics.DrawString("Shipment Weight: ", My14SmallFont, New SolidBrush(Color.Black), 400, 690)
            MyGraphics.DrawString(NodeValue("TotalWeight", 0) & " " & weightunits, My14SmallFont, New SolidBrush(Color.Black), 560, 690)
            'MyGraphics.DrawLine(Pens.Black, 720, 480, 720, 550)

            MyGraphics.DrawString("Date:", My14SmallFont, New SolidBrush(Color.Black), 400, 720)
            Dim shipdate As DateTime = Convert.ToDateTime(MyXML.GetElementsByTagName("ShipDate")(0).InnerText, System.Globalization.CultureInfo.CreateSpecificCulture("en-US"))
            'Dim messagetime() As String = "12:30"
            'MyGraphics.DrawString("Ship Date: " & messagetime(0).ToString(), MyMediumFont, New SolidBrush(Color.Black), 400, 595)
            MyGraphics.DrawString(shipdate.ToString("yyyy-MM-dd"), My14SmallFont, New SolidBrush(Color.Black), 460, 720)

            'MyGraphics.DrawLine(Pens.Black, 720, 480, 720, 550)

            MyGraphics.DrawString("Piece:", My14SmallFont, New SolidBrush(Color.Black), 680, 690)
            Dim strPiece As String = NodeValue("PackageCount", 0)
            MyGraphics.DrawString(strPiece, New Font("Arial", 35, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 680, 710) '500
            ' MyGraphics.DrawLine(Pens.Black, 0, 550, 800, 550)
            MyGraphics.DrawLine(Pens.Black, 0, 760, 800, 760)
            'Half of the Part length 800 out of 1600

            MyGraphics.DrawString("DHL Standard Terms and Conditions apply.Warsaw convention may also apply.", New Font("Arial", 14, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 4, 770)
            MyGraphics.DrawString("Shipment may be carried via intermediate stopping places DHL deems appropriate", New Font("Arial", 14, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 4, 800)

            MyGraphics.DrawString("Content: " & NodeValue("ItemDescription", 0), My14SmallFont, New SolidBrush(Color.Black), 4, 830)


            Dim img1 As System.Drawing.Bitmap
            img1 = DirectCast(Code128Rendering.MakeBarcodeImage(strtrackingno, 2, True), System.Drawing.Bitmap)
            MyGraphics.DrawImage(img1, 150, 870, 500, 170)  '94
            'x,y,width,hgt
            MyGraphics.DrawString("WAYBILL " & strtrackingno, My16SmallFont, New SolidBrush(Color.Black), 260, 1040)

            'x,y,width,hgt
            MyGraphics.DrawLine(Pens.Black, 0, 1100, 800, 1100)

            MyGraphics.DrawString("Product", My14SmallFont, New SolidBrush(Color.Black), 5, 1110)
            MyGraphics.DrawString(": " & "P " & NodeValue("ProductDescription", 0), My14SmallFont, New SolidBrush(Color.Black), 250, 1110)

            MyGraphics.DrawString("Service", My16SmallFont, New SolidBrush(Color.Black), 5, 1140) 'FOCBBXMNL for Mother from PH,560999999
            MyGraphics.DrawString(": " & NodeValue("DTP", 0), My16SmallFont, New SolidBrush(Color.Black), 250, 1140) 'FOCBBXMNL for Mother from PH,560999999

            MyGraphics.DrawString("Billing Account No", My16SmallFont, New SolidBrush(Color.Black), 5, 1170)
            MyGraphics.DrawString(": " & NodeValue("BillingAccountNo", 0), My16SmallFont, New SolidBrush(Color.Black), 250, 1170)

            MyGraphics.DrawString("DTP Account No", My16SmallFont, New SolidBrush(Color.Black), 5, 1200)
            MyGraphics.DrawString(": " & NodeValue("DTPAccountNo", 0), My16SmallFont, New SolidBrush(Color.Black), 250, 1200)

            MyGraphics.DrawString("Insurance Value", My16SmallFont, New SolidBrush(Color.Black), 5, 1230) 'FOCBBXMNL for Mother from PH,560999999
            MyGraphics.DrawString(": " & NodeValue("InsuranceValue", 0), My16SmallFont, New SolidBrush(Color.Black), 250, 1230) 'FOCBBXMNL for Mother from PH,560999999

            MyGraphics.DrawString("Declared Value", My16SmallFont, New SolidBrush(Color.Black), 5, 1260)
            MyGraphics.DrawString(": " & NodeValue("DeclaredValue", 0), My16SmallFont, New SolidBrush(Color.Black), 250, 1260)

            MyGraphics.DrawString("Terms of Trade", My16SmallFont, New SolidBrush(Color.Black), 5, 1290)
            MyGraphics.DrawString(": " & NodeValue("TermsOfTrade", 0), My16SmallFont, New SolidBrush(Color.Black), 250, 1290)

            MyGraphics.DrawLine(Pens.Black, 0, 1320, 800, 1320)

            MyGraphics.DrawString("Licence plates of Pieces in Shipment :", My16SmallFont, New SolidBrush(Color.Black), 5, 1340)

            Dim drawPIDNoString As String = ""
            For jrc As Integer = 0 To Val(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1

                drawPIDNoString = drawPIDNoString & NodeValue("DHLLicensePIDNo", jrc) & "  " & NodeValue("DHLLicensePIDNo", jrc + 8) & "  " & NodeValue("DHLLicensePIDNo", jrc + 16) & vbCrLf

                'MyGraphics.DrawString(NodeValue("DHLLicensePIDNo", 0), My16SmallFont, New SolidBrush(Color.Black), 5, 1370) 'FOCBBXMNL for Mother from PH,560999999
            Next

            ' Create font and brush.
            Dim drawFont As New Font("Arial", 16)
            Dim drawBrush As New SolidBrush(Color.Black)

            ' Create rectangle for drawing.
            Dim x As Single = 10
            Dim y As Single = 1370
            Dim width As Single = 780
            Dim height As Single = 200
            Dim drawRect As New RectangleF(x, y, width, height)

            ' Draw rectangle to screen.
            Dim blackPen As New Pen(Color.White)
            MyGraphics.DrawRectangle(blackPen, x, y, width, height)

            ' Set format of string.
            Dim drawFormat As New StringFormat
            drawFormat.Alignment = StringAlignment.Near

            ' Draw string to screen.
            MyGraphics.DrawString(drawPIDNoString, My16SmallFont, drawBrush, drawRect, drawFormat)






            MyGraphics.DrawString("DHL Origin Copy - Do not put in the package", My16SmallFont, New SolidBrush(Color.Black), 40, 1560)
            MyGraphics.DrawString("(Active Page 1)", My16SmallFont, New SolidBrush(Color.Black), 600, 1560)

            printstr = labelpath & "ARC_" & MyXML.GetElementsByTagName("TrackingNo")(0).InnerText & ".JPG"
            'printstr1 = labelpaththmnail & strtrackingno & "_" & "BabyBBX" & ".JPG"
            If File.Exists(printstr) Then
                File.Delete(printstr)
            End If


            MyGraphics.Flush()
            Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(800, 1600, Nothing, System.IntPtr.Zero)
            thimg.Save(printstr, ImageFormat.Jpeg)
            Thread.Sleep(1000)

            Dim resmsg As String = "<BBXResponse>" & vbCrLf
            resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
            For rc As Integer = 0 To Val(MyXML.GetElementsByTagName("PackageCount")(0).InnerText) - 1
                resmsg = resmsg & "<TrackingNo>" & MyXML.GetElementsByTagName("TrackingNo")(rc).InnerText & "</TrackingNo>" & vbCrLf
            Next
            resmsg = resmsg & "</BBXResponse>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()

        Catch ex As Exception
            Dim resmsg1 As String = "<BBXResponse>" & vbCrLf
            resmsg1 = resmsg1 & "<Status>ERROR</Status>" & vbCrLf
            resmsg1 = resmsg1 & "<Message>" & ex.Message.ToString() & "</Message>" & vbCrLf
            resmsg1 = resmsg1 & "</BBXResponse>"
            Dim fso1, outputFile1
            fso1 = CreateObject("Scripting.FileSystemObject")
            outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile1.Write(resmsg1)
            outputFile1.close()
        End Try


        Return ""
    End Function
    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)

        carrier = carrier.ToUpper
        Select Case carrier
            Case "BBX"
                'im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                e.Graphics.DrawImage(im, 0, 0, 390, 790)
                Try
                    'Dim fi As New FileInfo(printstr)
                    'fi.Delete()
                Catch ex As Exception
                End Try
            Case "FEDEX"
                Try
                    'sService = sService.ToUpper
                    'If sService.Contains("INTERNATIONAL") = True Then
                    '    im.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    'End If
                Catch ex As Exception
                End Try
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
    Function NodeValue(ByVal sNode As String, ByVal rc As Integer) As String
        Try
            Return MyXML.GetElementsByTagName(sNode)(rc).InnerText
        Catch ex As Exception
            Return ""
        End Try
    End Function
End Class
