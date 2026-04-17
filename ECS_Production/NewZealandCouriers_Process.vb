Imports Microsoft.VisualBasic
Imports System.Drawing
Imports System.IO
Imports System.Xml
Imports GenCode128
Imports BarcodeLib
Imports System.Drawing.Imaging
Imports BarcodeLib.Barcode
Imports OnBarcode.Barcode
Imports System.Net
Imports System.Threading
Imports System.Drawing.Printing

Public Class NewZealandCouriers_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Dim ErrorResponse As String = ""
    Dim Myxml As New XmlDocument()
    Dim Rexml As New XmlDocument()
    Dim strTrackingNo As String = ""
    Dim ConnoteNumber As String = ""
    Dim xlabelurl() As String = Nothing
    Dim ResultMs As String = ""
    Dim Messgae As String = ""
    Public CarrierName As String = ""
    Public ImageData As String = ""

    Public Function ProcessShipment(ByVal strxml As String, ByVal tar As String) As String
        Try

            Myxml.LoadXml(strxml)

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)

            ' Dim packnodelist As XmlNodeList = Myxml.SelectNodes("Request/Packagedetails")

            Dim ServiceType As String = Myxml.GetElementsByTagName("ServiceType")(0).InnerText
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalWeight As String = Myxml.GetElementsByTagName("TotalWeight")(0).InnerText

            Try
                ReDim Preserve xlabelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Try
                strTrackingNo = Myxml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            Catch ex As Exception

            End Try
            If strTrackingNo.Trim() = "" Then
                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            End If
            Try
                ConnoteNumber = Myxml.GetElementsByTagName("connotenumber")(0).InnerText
            Catch ex As Exception

            End Try

            For Pweight As Integer = 0 To packcount - 1
                Dim Rweight As String = Myxml.GetElementsByTagName("WeightValue")(Pweight).InnerText
                If Rweight > 30 Then
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>NewZland</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & "the maximum weight for " & Pweight + 1 & " consignment 30KG's"
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ErrorResponse
                End If
            Next
            Dim ServiceCode As String = Myxml.GetElementsByTagName("ServiceCode")(0).InnerText
            Dim Length As String = ""
            Dim Width As String = ""
            Dim Height As String = ""
            Dim CVolume As Decimal = 0.0
            If ServiceCode.ToUpper = "E20" Or ServiceCode.ToUpper = "E10" Or ServiceCode.ToUpper = "E11" Or ServiceCode.ToUpper = "E25B" Or ServiceCode.ToUpper = "E10" Or ServiceCode.ToUpper = "E50" Or ServiceCode.ToUpper = "E60" Or ServiceCode.ToUpper = "PP" Or ServiceCode.ToUpper = "DP" Then
                For PCubic As Integer = 0 To packcount - 1
                    Length = Myxml.GetElementsByTagName("Length")(PCubic).InnerText ' packnodelist(i).SelectSingleNode("Length").InnerText '
                    Width = Myxml.GetElementsByTagName("Width")(PCubic).InnerText
                    Height = Myxml.GetElementsByTagName("Height")(PCubic).InnerText
                    Length = Length / 100
                    Width = Width / 100
                    Height = Height / 100
                    CVolume = Length * Width * Height

                    Dim valuem() As String = CVolume.ToString.Split(".")
                    Dim valuem1 As String = valuem(0)
                    Dim valuem2 As String = ""
                    Dim valuem3 As String = ""
                    Try
                        valuem2 = valuem(1)
                    Catch ex As Exception
                    End Try

                    If valuem1.Length = 1 Then
                        valuem1 = "0" & valuem1
                    ElseIf valuem1.Length = 2 Then
                        valuem1 = valuem1
                    ElseIf valuem1.Length = 0 Then
                        valuem1 = "00"
                    End If
                    If valuem2.Length = 1 Then
                        valuem3 = valuem2 & "000"
                    ElseIf valuem2.Length = 2 Then
                        valuem3 = valuem2 & "00"
                    ElseIf valuem2.Length = 3 Then
                        valuem3 = valuem2 & "0"
                    ElseIf valuem2.Length = 4 Then
                        valuem3 = valuem2
                    ElseIf valuem2.Length = 0 Then
                        valuem3 = valuem2 & "0000"
                    ElseIf valuem2.Length > 4 Then
                        For i As Integer = 0 To 3
                            valuem3 = valuem3 & valuem2(i)
                        Next
                    End If
                    Dim VWeight As String = valuem1 & valuem3
                    If Convert.ToInt32(VWeight) > 10 Then
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>NewZland</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & PCubic + 1 & " Pack Cubic volume of the satchel exceeded 0.0010 m3"
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ErrorResponse
                    End If
                Next
            Else
                For PCubic As Integer = 0 To packcount - 1
                    Length = Myxml.GetElementsByTagName("Length")(PCubic).InnerText ' packnodelist(i).SelectSingleNode("Length").InnerText '
                    Width = Myxml.GetElementsByTagName("Width")(PCubic).InnerText
                    Height = Myxml.GetElementsByTagName("Height")(PCubic).InnerText
                    Length = Length / 100
                    Width = Width / 100
                    Height = Height / 100
                    CVolume = Length * Width * Height

                    Dim valuem() As String = CVolume.ToString.Split(".")
                    Dim valuem1 As String = valuem(0)
                    Dim valuem2 As String = ""
                    Dim valuem3 As String = ""
                    Try
                        valuem2 = valuem(1)
                    Catch ex As Exception
                    End Try

                    If valuem1.Length = 1 Then
                        valuem1 = "0" & valuem1
                    ElseIf valuem1.Length = 2 Then
                        valuem1 = valuem1
                    ElseIf valuem1.Length = 0 Then
                        valuem1 = "00"
                    End If
                    If valuem2.Length = 1 Then
                        valuem3 = valuem2 & "000"
                    ElseIf valuem2.Length = 2 Then
                        valuem3 = valuem2 & "00"
                    ElseIf valuem2.Length = 3 Then
                        valuem3 = valuem2 & "0"
                    ElseIf valuem2.Length = 4 Then
                        valuem3 = valuem2
                    ElseIf valuem2.Length = 0 Then
                        valuem3 = valuem2 & "0000"
                    ElseIf valuem2.Length > 4 Then
                        For i As Integer = 0 To 3
                            valuem3 = valuem3 & valuem2(i)
                        Next
                    End If
                    Dim VWeight As String = valuem1 & "." & valuem3
                    If Convert.ToDouble(VWeight) > 0.15 Then
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>NewZland</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & PCubic + 1 & " Pack Cubic volume of the satchel exceeded 0.0010 m3"
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ErrorResponse
                    End If
                Next
            End If
            Try
                For pakcount As Integer = 0 To packcount - 1
                    PrintPalletLabel(strxml, strTrackingNo, pakcount, packcount, ConnoteNumber)
                Next
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>NewZland</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ErrorResponse
            End Try

            '......................Printing Documents.................................
            Try
                Dim Printfilename As String = ""
                For pakcount As Integer = 0 To packcount - 1
                    Try
                        Printfilename = labelpath & strTrackingNo & "_" + pakcount.ToString() & ".GIF"
                        Dim bm As Image = Image.FromFile(Printfilename)
                        Dim ms_Final As New MemoryStream

                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                        bm.Dispose()
                        ms_Final.Dispose()
                        If finalImage_base64 <> "" Then

                            Try
                                CarrierName = "NewzelandCouriers"
                                ImageData = finalImage_base64
                                PrintLabel("", "")
                            Catch ex As Exception

                            End Try
                        End If
                    Catch ex As Exception

                    End Try
                Next
            Catch ex As Exception

            End Try
            '...................Printing Docs....................................


            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & strTrackingNo
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>0.00</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>0.00</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & strTrackingNo & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>0.00</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                    ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next

                ResultMs = ResultMs & "</Response>"

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using

            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>NewZland</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ErrorResponse
            End Try
        Catch ex As Exception
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>NewZland</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ErrorResponse
        End Try
        Return ResultMs
    End Function
    Public Sub PrintLabel(ByVal ImageByte As String, Optional ByVal printer_laser As String = "")
        Try
            Using PrintDocument1 As New PrintDocument
                AddHandler PrintDocument1.PrintPage, AddressOf PrintDocument1_PrintPage
                PrintDocument1.DefaultPageSettings.Margins.Top = 0
                PrintDocument1.DefaultPageSettings.Margins.Left = 0
                PrintDocument1.DefaultPageSettings.Margins.Right = 0
                PrintDocument1.DefaultPageSettings.Margins.Bottom = 0
                PrintDocument1.PrinterSettings.PrinterName = globalprinter
                Try
                    If Myxml.GetElementsByTagName("Printer")(0).InnerText.Trim <> "" Then
                        PrintDocument1.PrinterSettings.PrinterName = Myxml.GetElementsByTagName("Printer")(0).InnerText
                    End If

                Catch ex As Exception
                End Try
                Try
                    If printer_laser <> "" Then
                        PrintDocument1.PrinterSettings.PrinterName = printer_laser
                    End If
                Catch ex As Exception
                End Try
                PrintDocument1.Print()
                ImageData = ""
            End Using
        Catch ex As Exception
        End Try
        ImageData = ""
    End Sub
    Private Sub PrintDocument1_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim img As MemoryStream = New MemoryStream(Convert.FromBase64String(ImageData))
        Dim im As Image = Image.FromStream(img)
        'Dim im As Image = Image.FromFile(printstr)
        im.RotateFlip(RotateFlipType.Rotate90FlipNone)
        Dim strCarrier As String = CarrierName.ToUpper
        Dim labelwidth As Integer = 0
        Dim labelheight As Integer = 0
        Try
            'If System.IO.File.Exists("C:\Shipping\Printers\LabelPrintsettings.txt") Then
            If System.IO.File.Exists(lookupfolder & "Shipping\Printers\LabelPrintsettings.txt") Then
                Dim objReader As New System.IO.StreamReader(lookupfolder & "Shipping\Printers\LabelPrintsettings.txt", True)
                labelwidth = Integer.Parse(objReader.ReadLine)
                labelheight = Integer.Parse(objReader.ReadLine)
                objReader.Close()
                objReader.Dispose()
            End If
        Catch ex As Exception

        End Try

        If labelwidth > 0 Then
            e.Graphics.DrawImage(im, 0, 0, 390, 470) '390,470
        Else
            e.Graphics.DrawImage(im, 0, 0, 390, 470)
        End If



        Try
            im.Dispose()
        Catch ex As Exception
        End Try

    End Sub
    Public Function PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer, ByVal ConsignNumber As String) As String
        Dim Imagedata_Tags As String = ""
        Dim label_image_byte_code As String = ""

        Dim spath As [String]
        Dim MyXml As New XmlDocument
        Dim NZCLabelNametext As String = ""

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        Try
            NZCLabelNametext = MyXml.GetElementsByTagName("NZCLabelNametext")(0).InnerText
        Catch ex As Exception
        End Try
        'Dim PackData As New XmlDocument
        'PackData.LoadXml(MyXml.GetElementsByTagName("Packagedetails")(0).OuterXml)

        spath = labelpath
        Dim LabelUrl As String = ""

        Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
        Dim ItemNumber As String = ""
        If Palletno < 10 Then
            ItemNumber = ConsignNumber & "00" & Palletno + 1
        ElseIf 100 > Palletno > 9 Then
            ItemNumber = ConsignNumber & "0" & Palletno + 1
        ElseIf 1000 > Palletno > 99 Then
            ItemNumber = ConsignNumber & Palletno + 1
        End If
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".GIF"
        Dim strExportFile As String = (spath & sTrackNo & "_" + Palletno.ToString() & ".GIF")
        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception

        End Try

        Dim ServiceType As String = MyXml.GetElementsByTagName("ServiceType")(0).InnerText

        Dim img As Bitmap

        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

        Dim bmpImage As New Bitmap(1, 1)

        Dim MySmallFont As New Font("Arial", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Arial", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontTop As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont As New Font("Arial", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontDG As New Font("Arial", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyCompanyname As New Font("Arial", 46, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyLine As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyLineBold As New Font("Arial", 26, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyDate As New Font("Arial", 39, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyAddress As New Font("Arial", 58, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyPackdetails As New Font("Arial", 42, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyRef As New Font("Arial", 39, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyPallets As New Font("Arial", 46, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyDest As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyDestNZCLabel As New Font("Arial", 90, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim Mysig As New Font("Arial", 54, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim mypen1 As Pen = New System.Drawing.Pen(Color.Black, 1)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(2000, 1800))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)
        'MyGraphics.DrawRectangle(mypen1, New Rectangle(0, 0, 1100, 700))
        Dim ypos As Integer = 30 ' 20
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper, MyCompanyname, New SolidBrush(Color.Black), 700, 10)
        ypos = ypos + 70 '50
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText.ToUpper, MyDate, New SolidBrush(Color.Black), 1000, 80)
        ypos = ypos + 50 '70
        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 10, 180, 2000, 10)
        ypos = ypos + 35 '90
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, 255)
        MyGraphics.DrawString("Date: " & System.DateTime.Now.ToString("dd/MM/yyyy"), MyDate, New SolidBrush(Color.Black), 1300, 255)
        ypos = ypos + 60 '110
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, 355)
        MyGraphics.DrawString("YOUR ORDER NO: " & MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText.ToUpper, MyPackdetails, New SolidBrush(Color.Black), 1300, 350)
        ypos = ypos + 60 '130
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, 455)
        ypos = ypos + 40 '140
        MyGraphics.DrawString("order ref: " & MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText.ToUpper, MyRef, New SolidBrush(Color.Black), 1300, 420)
        ypos = ypos + 40 '150
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, 555)
        ypos = ypos + 40 '160
        MyGraphics.DrawString(Palletno + 1 & " of " & TotalPallets, MyPallets, New SolidBrush(Color.Black), 1300, 500)
        ypos = ypos + 40 '170
        'MyGraphics.DrawString(shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, 520)
        ypos = ypos + 60 '190
        MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, 655)

        Dim Destination As String = ""
        Try
            Destination = shipTo.GetElementsByTagName("DestinationCode")(0).InnerText.ToUpper()
        Catch ex As Exception
        End Try
        If NZCLabelNametext.Trim() <> "" Then
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1300, 600, 270, 110)
            MyGraphics.DrawString(Destination, MyDestNZCLabel, New SolidBrush(Color.White), 1300, 600)
        Else
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1300, 600, 200, 80)
            MyGraphics.DrawString(Destination, MyDest, New SolidBrush(Color.White), 1300, 600)
        End If
        'MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1300, 600, 200, 80)
        'MyGraphics.DrawString(Destination, MyDest, New SolidBrush(Color.White), 1300, 600)
        ypos = ypos + 80 '225
        If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText.ToUpper = "TD" Then
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1300, 450, 160, 25)
            MyGraphics.DrawString("* * 2 DAY * *", MyCompanyname, New SolidBrush(Color.White), 650, 225)
        End If
        ypos = ypos + 30 '230
        ' MyGraphics.DrawString("delivery instructions: " & MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText.ToUpper, MyRef, New SolidBrush(Color.Black), 120, 670)




        'sercode-->serviceCode
        Dim sercode As String = MyXml.GetElementsByTagName("ServiceCode")(0).InnerText
        Dim Length As Integer = MyXml.GetElementsByTagName("Length")(Palletno).InnerText
        Dim Width As Integer = MyXml.GetElementsByTagName("Width")(Palletno).InnerText
        Dim Height As Integer = MyXml.GetElementsByTagName("Height")(Palletno).InnerText
        'Dim Dimensions As String = MyXml.GetElementsByTagName("DimensionUnit")(Palletno).InnerText


        Dim CubicM3 As String = MeterCubic(Length, Width, Height) ', Dimensions
        Try
            Dim CubicVolume As String = MyXml.GetElementsByTagName("CubicVolume")(Palletno).InnerText.Trim()
            Try
                CubicVolume = CubicVolume.ToUpper().Replace("M3", "")
            Catch ex As Exception

            End Try
            If Double.Parse(CubicVolume) > 0 Then
                CubicM3 = CubicVolume.Trim()
            End If
        Catch ex As Exception

        End Try
        Dim WeightValue As String = WeightValue1(MyXml.GetElementsByTagName("WeightValue")(Palletno).InnerText)
        '******************************************************************************************************************************
        'CcCode -->Carrier code

        'CubicM3 = CubicM3.Replace(" m3", "")
        'CubicM3 = CubicM3.Replace(".", "")
        Dim valuem() As String = CubicM3.Split(".")
        Dim valuem1 As String = valuem(0)
        Dim valuem2 As String = ""
        Dim valuem3 As String = ""
        Try
            valuem2 = valuem(1)
        Catch ex As Exception
        End Try

        If valuem1.Length = 1 Then
            valuem1 = "0" & valuem1
        ElseIf valuem1.Length = 2 Then
            valuem1 = valuem1
        ElseIf valuem1.Length = 0 Then
            valuem1 = "00"
        End If
        If valuem2.Length = 1 Then
            valuem3 = valuem2 & "000"
        ElseIf valuem2.Length = 2 Then
            valuem3 = valuem2 & "00"
        ElseIf valuem2.Length = 3 Then
            valuem3 = valuem2 & "0"
        ElseIf valuem2.Length = 4 Then
            valuem3 = valuem2
        ElseIf valuem2.Length = 0 Then
            valuem3 = valuem2 & "0000"
        ElseIf valuem2.Length > 4 Then
            For i As Integer = 0 To 3
                valuem3 = valuem3 & valuem2(i)
            Next
        End If
        Dim VWeight As String = valuem1 & valuem3
        '***************************************************************
        Dim CcCode As String = CarrierCode(MyXml.GetElementsByTagName("Carrier")(0).InnerText)
        Dim connote As String = MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
        Dim ConsignmentIDReference As String = Consignment(connote)
        Dim ConsignmentIDPalletNumber As String = ConsignmentIDMultiPartNumber(Palletno + 1)
        Dim Signature As String = MyXml.GetElementsByTagName("SignatureRequired")(0).InnerText
        Try
            If NZCLabelNametext.Trim() <> "" Then
                If Signature.Trim().Length > 1 Then
                    Signature = "0"
                Else
                    Signature = "1"
                End If
            Else
                If Signature.Trim().Length > 1 Then
                    Signature = "0"
                End If
            End If
        Catch ex As Exception

        End Try
        ypos = ypos + 80 '280
        MyGraphics.DrawString("Consignment Ref: " & connote, MyPackdetails, New SolidBrush(Color.Black), 120, 740)
        MyGraphics.DrawString("ZONE = " & sercode, MyPackdetails, New SolidBrush(Color.Black), 800, 740)
        If Convert.ToInt32(VWeight) = 0 Then
            Dim weight As String = ""
            Dim weight1 As String = ""
            If WeightValue.Length = 8 Then
                weight = WeightValue.Substring(0, 5)
                weight = Convert.ToInt32(weight)
                weight1 = WeightValue.Substring(5)
                weight = weight & "." & weight1
            End If
            MyGraphics.DrawString("Weight =" & weight & "Kg's", MyPackdetails, New SolidBrush(Color.Black), 1200, 740) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper ' & "m3"
        Else
            MyGraphics.DrawString("Cubic =" & Convert.ToInt32(valuem1) & "." & valuem3 & "m3", MyPackdetails, New SolidBrush(Color.Black), 1200, 740) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper ' & "m3"
        End If

        Dim Ratecode As String = ""
        If sercode.Length = 0 Then
            Ratecode = sercode & "    "
        ElseIf sercode.Length = 1 Then
            Ratecode = sercode & "   "
        ElseIf sercode.Length = 2 Then
            Ratecode = sercode & "  "
        ElseIf sercode.Length = 3 Then
            Ratecode = sercode & " "
        ElseIf sercode.Length = 4 Then
            Ratecode = sercode
        End If
        Dim SaturdayDelivery As String = MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText 'MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText
        If SaturdayDelivery.ToUpper = "TRUE" Then
            SaturdayDelivery = "S"
        ElseIf SaturdayDelivery.ToUpper = "FALSE" Or SaturdayDelivery = "" Then
            SaturdayDelivery = " "
        End If

        valuem1 = valuem1 & valuem3 'valuem combined here

        Dim DestinationCode As String = DestinationCode1(Destination)
        Dim CustumerNumber As String = CustumerNumber1(MyXml.GetElementsByTagName("AccountNumber")(0).InnerText)
        Dim ConsignmentSequenceID As String = ""
        If sercode.ToUpper = "E10" Or sercode.ToUpper = "E11" Or sercode.ToUpper = "E20" Or sercode.ToUpper = "E25B" Then
            ConsignmentSequenceID = "98"
        ElseIf sercode.ToUpper = "E40" Or sercode.ToUpper = "E50" Or sercode.ToUpper = "E60" Or sercode.ToUpper = "PP" Or sercode.ToUpper = "DP" Then
            ConsignmentSequenceID = "99"
        Else
            ConsignmentSequenceID = "01"
        End If
        '**************************************** LABEL BODY BAR CODE **********************************************************
        Dim BarCode As String = "3.CR." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"3.CR.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.U"
        Dim checkcode As String = "3.CR." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"3.CR.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.U"
        checkcode = checkcode.Replace(".", "")
        Dim checkdigit As String = CheckDigit1(checkcode)
        BarCode = BarCode & "." & checkdigit
        If NZCLabelNametext.Trim() <> "" Then
            MyGraphics.DrawString(BarCode, MyLineBold, New SolidBrush(Color.Black), 380, 1000) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
        Else
            MyGraphics.DrawString(BarCode, MyLine, New SolidBrush(Color.Black), 380, 1000) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
        End If

        BarCode = BarCode.Replace(".", "")
        Dim imgbar As Bitmap
        Dim imgbar3 As Bitmap
        'Dim imgbar1 As Bitmap
        imgbar = createBarcodePDF417(BarCode, connote, Palletno)
        imgbar3 = createBarcodeDataMat(BarCode, connote, Palletno)
        Dim imglogo As New Bitmap(1, 1)
        Try
            imglogo = DirectCast(System.Drawing.Image.FromFile(labelpath & connote & Palletno & "Newzland.jpg"), Bitmap)
        Catch ex As Exception
        End Try
        MyGraphics.DrawImage(imglogo, 600, 840, 840, 140)

        Dim imglogo3 As New Bitmap(1, 1)
        Try
            imglogo3 = DirectCast(System.Drawing.Image.FromFile(labelpath & connote & Palletno & "Datamat.jpg"), Bitmap)
        Catch ex As Exception
        End Try
        MyGraphics.DrawImage(imglogo3, 300, 840, 150, 150)

        '**************************************** PICKUP PORTION BAR CODE **********************************************************
        Dim BarCode1 As String = "3.CM." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CM.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.J"
        Dim checkcode1 As String = "3.CM." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CM.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.J"
        checkcode1 = checkcode1.Replace(".", "")
        Dim checkdigi1 As String = CheckDigit1(checkcode1)
        BarCode1 = BarCode1 & "." & checkdigi1
        If NZCLabelNametext.Trim() <> "" Then
            MyGraphics.DrawString(BarCode1, MyLineBold, New SolidBrush(Color.Black), 380, 1230) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
        Else
            MyGraphics.DrawString(BarCode1, MyLine, New SolidBrush(Color.Black), 380, 1230) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
        End If

        BarCode1 = BarCode1.Replace(".", "")
        Dim imgbar1 As Bitmap
        Dim imgbar4 As Bitmap
        imgbar1 = createBarcodePDF4171(BarCode1, connote, Palletno)
        imgbar4 = createBarcodeDataMat1(BarCode1, connote, Palletno)
        Dim imglogo1 As New Bitmap(1, 1)
        Try
            imglogo1 = DirectCast(System.Drawing.Image.FromFile(labelpath & connote & Palletno & "Newzland1.jpg"), Bitmap)
        Catch ex As Exception
        End Try
        MyGraphics.DrawImage(imglogo1, 600, 1080, 840, 140)

        Dim imglogo4 As New Bitmap(1, 1)
        Try
            imglogo4 = DirectCast(System.Drawing.Image.FromFile(labelpath & connote & Palletno & "Datamat1.jpg"), Bitmap)
        Catch ex As Exception
        End Try
        MyGraphics.DrawImage(imglogo4, 300, 1080, 150, 150)

        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1500, 1120, 110, 60)
        If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "TD" Then
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), 200, 1280, 640, 32)
            MyGraphics.DrawString("2 DAY                  - 2 DAY                -  2 DAY", MyDest, New SolidBrush(Color.White), 200, 1280)

        End If
        MyGraphics.DrawString("P/U", MyCompanyname, New SolidBrush(Color.White), 1500, 1120)


        ''**************************************** DELIVERY PORTION BAR CODE **********************************************************
        Dim BarCode2 As String = "3.CN." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CN.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.E"
        Dim checkCode2 As String = "3.CN." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CN.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.E"
        checkCode2 = checkCode2.Replace(".", "")
        Dim checkdigit2 As String = CheckDigit1(checkCode2)
        BarCode2 = BarCode2 & "." & checkdigit2
        If NZCLabelNametext.Trim() <> "" Then
            MyGraphics.DrawString(BarCode2, MyLineBold, New SolidBrush(Color.Black), 380, 1450) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
        Else
            MyGraphics.DrawString(BarCode2, MyLine, New SolidBrush(Color.Black), 380, 1450) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
        End If

        BarCode2 = BarCode2.Replace(".", "")
        Dim imgbar2 As Bitmap
        Dim imgbar5 As Bitmap
        imgbar2 = createBarcodePDF4172(BarCode2, connote, Palletno)
        imgbar5 = createBarcodeDataMat2(BarCode2, connote, Palletno)
        Dim imglogo2 As New Bitmap(1, 1)
        Try
            imglogo2 = DirectCast(System.Drawing.Image.FromFile(labelpath & connote & Palletno & "Newzland2.jpg"), Bitmap)
        Catch ex As Exception
        End Try
        MyGraphics.DrawImage(imglogo2, 600, 1300, 840, 140)

        Dim imglogo5 As New Bitmap(1, 1)
        Try
            imglogo5 = DirectCast(System.Drawing.Image.FromFile(labelpath & connote & Palletno & "Datamat2.jpg"), Bitmap)
        Catch ex As Exception
        End Try
        MyGraphics.DrawImage(imglogo5, 300, 1300, 150, 150)
        '*****************************************************************************************************************
        If NZCLabelNametext.Trim() <> "" Then
            MyGraphics.DrawString("NAME: " & NZCLabelNametext, MyPackdetails, New SolidBrush(Color.Black), 300, 1480) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
        Else
            MyGraphics.DrawString("NAME: " & shipTo.GetElementsByTagName("Contact")(0).InnerText.ToUpper + " , " + shipTo.GetElementsByTagName("Phone")(0).InnerText.ToUpper, MyPackdetails, New SolidBrush(Color.Black), 300, 1480) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
        End If
        '  MyGraphics.DrawString("NAME: " & shipTo.GetElementsByTagName("Contact")(0).InnerText.ToUpper + " , " + shipTo.GetElementsByTagName("Phone")(0).InnerText.ToUpper, MyPackdetails, New SolidBrush(Color.Black), 300, 1480) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
        Try
            If Signature = "0" Then
                MyGraphics.DrawString("SIGNATURE NOT REQUIRED", Mysig, New SolidBrush(Color.Black), 500, 1540) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
            End If
        Catch ex As Exception
        End Try
        'MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StreetLine3")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("City")(0).InnerText.ToUpper, New Font("Arial", 32, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 1620) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("City")(0).InnerText.ToUpper, New Font("Arial", 32, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 1620) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
        Dim LabelSize As Integer = 0
        If NZCLabelNametext.Trim() <> "" Then
            LabelSize = 50
        Else
            LabelSize = 60
        End If
        Dim VerticalFont As New Font("Arial", LabelSize, FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
        Dim myText As String = "New Zealand Couriers"
        Dim PointF1 = New PointF(-1580, 1750)
        'Dim PointF = New PointF(1000, 300)
        'Dim StringFormat = New StringFormat()
        Dim SolidBrush = New SolidBrush(Color.Black)
        'StringFormat.FormatFlags = StringFormatFlags.DirectionVertical
        'MyGraphics.DrawString(myText, VerticalFont, SolidBrush, PointF, StringFormat)
        MyGraphics.TranslateTransform(CSng(100), CSng(100))
        MyGraphics.RotateTransform("270")
        MyGraphics.DrawString(myText, VerticalFont, SolidBrush, PointF1)
        MyGraphics.ResetTransform()
        MyGraphics.Flush()

        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(2000, 1800, Nothing, System.IntPtr.Zero)

        thimg.Save(strExportFile, ImageFormat.Jpeg)
        thimg.Dispose()
        Try
            xlabelurl(Palletno) = strExportFile.Replace(labelpath, htmlpath)
        Catch ex As Exception

        End Try
        Try

            Dim bm As Image = Image.FromFile(strExportFile)
            Dim ms_Final As New MemoryStream
            bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
            Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
            Dim finalImageBytes() As Byte = ms_Final.ToArray
            Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
            label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
            bm.Dispose()
            ms_Final.Dispose()
        Catch ex As Exception

        End Try
        Try
            Try
                bmpImage.Dispose()
            Catch ex As Exception
            End Try
            Return label_image_byte_code
        Catch ex As Exception
            PrintDocument2.Dispose()
        End Try
        PrintDocument2.Dispose()

        Return ""
    End Function
    'Public Function PrintPalletLabelOLD(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer, ByVal ConsignNumber As String) As String
    '    Dim Imagedata_Tags As String = ""
    '    Dim label_image_byte_code As String = ""

    '    Dim spath As [String]
    '    Dim MyXml As New XmlDocument

    '    MyXml.LoadXml(sxml)
    '    Dim shipFrom As New XmlDocument
    '    shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
    '    Dim shipTo As New XmlDocument
    '    shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)

    '    'Dim PackData As New XmlDocument
    '    'PackData.LoadXml(MyXml.GetElementsByTagName("Packagedetails")(0).OuterXml)

    '    spath = labelpath
    '    Dim LabelUrl As String = ""

    '    Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
    '    Dim ItemNumber As String = ""
    '    If Palletno < 10 Then
    '        ItemNumber = ConsignNumber & "00" & Palletno + 1
    '    ElseIf 100 > Palletno > 9 Then
    '        ItemNumber = ConsignNumber & "0" & Palletno + 1
    '    ElseIf 1000 > Palletno > 99 Then
    '        ItemNumber = ConsignNumber & Palletno + 1
    '    End If
    '    LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".GIF"
    '    Dim strExportFile As String = (spath & sTrackNo & "_" + Palletno.ToString() & ".GIF")
    '    Try
    '        sTrackNo = sTrackNo.Replace("-", "")
    '    Catch ex As Exception

    '    End Try

    '    Dim ServiceType As String = MyXml.GetElementsByTagName("ServiceType")(0).InnerText

    '    Dim img As Bitmap

    '    img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

    '    Dim bmpImage As New Bitmap(1, 1)

    '    Dim MySmallFont As New Font("Arial", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyMediumFont As New Font("Arial", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyHeaderFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyHeaderFontTop As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyFont As New Font("Arial", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyHeaderFontDG As New Font("Arial", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyCompanyname As New Font("Arial", 46, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyLine As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyDate As New Font("Arial", 39, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyAddress As New Font("Arial", 42, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyRef As New Font("Arial", 39, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyPallets As New Font("Arial", 46, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyDest As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim Mysig As New Font("Arial", 54, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

    '    Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
    '    Dim mypen1 As Pen = New System.Drawing.Pen(Color.Black, 1)
    '    Dim MyGraphics As Graphics
    '    MyGraphics = Graphics.FromImage(bmpImage)
    '    bmpImage = New Bitmap(bmpImage, New Size(2000, 1800))
    '    Try
    '        MyGraphics = Graphics.FromImage(bmpImage)
    '    Catch ex As Exception

    '    End Try

    '    MyGraphics.Clear(Color.White)
    '    'MyGraphics.DrawRectangle(mypen1, New Rectangle(0, 0, 1100, 700))
    '    Dim ypos As Integer = 30 ' 20
    '    MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper, MyCompanyname, New SolidBrush(Color.Black), 700, 10)
    '    ypos = ypos + 70 '50
    '    MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText.ToUpper, MyDate, New SolidBrush(Color.Black), 1000, 80)
    '    ypos = ypos + 50 '70
    '    MyGraphics.FillRectangle(New SolidBrush(Color.Black), 10, 180, 2000, 10)
    '    ypos = ypos + 35 '90
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, 265)
    '    MyGraphics.DrawString("Date: " & System.DateTime.Now.ToString("dd/MM/yyyy"), MyDate, New SolidBrush(Color.Black), 1300, 265)
    '    ypos = ypos + 60 '110
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, 330)
    '    MyGraphics.DrawString("YOUR ORDER NO: " & MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 1300, 330)
    '    ypos = ypos + 60 '130
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, 390)
    '    ypos = ypos + 40 '140
    '    MyGraphics.DrawString("order ref: " & MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText.ToUpper, MyRef, New SolidBrush(Color.Black), 1300, 400)
    '    ypos = ypos + 40 '150
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, 450)
    '    ypos = ypos + 40 '160
    '    MyGraphics.DrawString(Palletno + 1 & " of " & TotalPallets, MyPallets, New SolidBrush(Color.Black), 1300, 500)
    '    ypos = ypos + 40 '170
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, 520)
    '    ypos = ypos + 60 '190
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, 610)
    '    MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1300, 600, 200, 80)
    '    Dim Destination As String = ""
    '    Try
    '        Destination = shipTo.GetElementsByTagName("DestinationCode")(0).InnerText.ToUpper()
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawString(Destination, MyDest, New SolidBrush(Color.White), 1300, 600)
    '    ypos = ypos + 80 '225
    '    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText.ToUpper = "TD" Then
    '        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1300, 450, 160, 25)
    '        MyGraphics.DrawString("* * 2 DAY * *", MyCompanyname, New SolidBrush(Color.White), 650, 225)
    '    End If
    '    ypos = ypos + 30 '230
    '    MyGraphics.DrawString("delivery instructions: " & MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText.ToUpper, MyRef, New SolidBrush(Color.Black), 120, 670)




    '    'sercode-->serviceCode
    '    Dim sercode As String = MyXml.GetElementsByTagName("ServiceCode")(0).InnerText
    '    Dim Length As Integer = MyXml.GetElementsByTagName("Length")(Palletno).InnerText
    '    Dim Width As Integer = MyXml.GetElementsByTagName("Width")(Palletno).InnerText
    '    Dim Height As Integer = MyXml.GetElementsByTagName("Height")(Palletno).InnerText
    '    'Dim Dimensions As String = MyXml.GetElementsByTagName("DimensionUnit")(Palletno).InnerText


    '    Dim CubicM3 As String = MeterCubic(Length, Width, Height) ', Dimensions
    '    Dim WeightValue As String = WeightValue1(MyXml.GetElementsByTagName("WeightValue")(Palletno).InnerText)
    '    '******************************************************************************************************************************
    '    'CcCode -->Carrier code

    '    'CubicM3 = CubicM3.Replace(" m3", "")
    '    'CubicM3 = CubicM3.Replace(".", "")
    '    Dim valuem() As String = CubicM3.Split(".")
    '    Dim valuem1 As String = valuem(0)
    '    Dim valuem2 As String = ""
    '    Dim valuem3 As String = ""
    '    Try
    '        valuem2 = valuem(1)
    '    Catch ex As Exception
    '    End Try

    '    If valuem1.Length = 1 Then
    '        valuem1 = "0" & valuem1
    '    ElseIf valuem1.Length = 2 Then
    '        valuem1 = valuem1
    '    ElseIf valuem1.Length = 0 Then
    '        valuem1 = "00"
    '    End If
    '    If valuem2.Length = 1 Then
    '        valuem3 = valuem2 & "000"
    '    ElseIf valuem2.Length = 2 Then
    '        valuem3 = valuem2 & "00"
    '    ElseIf valuem2.Length = 3 Then
    '        valuem3 = valuem2 & "0"
    '    ElseIf valuem2.Length = 4 Then
    '        valuem3 = valuem2
    '    ElseIf valuem2.Length = 0 Then
    '        valuem3 = valuem2 & "0000"
    '    ElseIf valuem2.Length > 4 Then
    '        For i As Integer = 0 To 3
    '            valuem3 = valuem3 & valuem2(i)
    '        Next
    '    End If
    '    Dim VWeight As String = valuem1 & valuem3
    '    '***************************************************************
    '    Dim CcCode As String = CarrierCode(MyXml.GetElementsByTagName("Carrier")(0).InnerText)
    '    Dim connote As String = MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    Dim ConsignmentIDReference As String = Consignment(connote)
    '    Dim ConsignmentIDPalletNumber As String = ConsignmentIDMultiPartNumber(Palletno + 1)
    '    Dim Signature As String = MyXml.GetElementsByTagName("SignatureRequired")(0).InnerText
    '    ypos = ypos + 80 '280
    '    MyGraphics.DrawString("Consignment Ref: " & connote, MyAddress, New SolidBrush(Color.Black), 120, 740)
    '    MyGraphics.DrawString("ZONE = " & sercode, MyAddress, New SolidBrush(Color.Black), 800, 740)
    '    If Convert.ToInt32(VWeight) = 0 Then
    '        Dim weight As String = ""
    '        Dim weight1 As String = ""
    '        If WeightValue.Length = 8 Then
    '            weight = WeightValue.Substring(0, 5)
    '            weight = Convert.ToInt32(weight)
    '            weight1 = WeightValue.Substring(5)
    '            weight = weight & "." & weight1
    '        End If
    '        MyGraphics.DrawString("Weight =" & weight & "Kg's", MyAddress, New SolidBrush(Color.Black), 1200, 740) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper ' & "m3"
    '    Else
    '        MyGraphics.DrawString("Cubic =" & Convert.ToInt32(valuem1) & "." & valuem3 & "m3", MyAddress, New SolidBrush(Color.Black), 1200, 740) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper ' & "m3"
    '    End If

    '    Dim Ratecode As String = ""
    '    If sercode.Length = 0 Then
    '        Ratecode = sercode & "    "
    '    ElseIf sercode.Length = 1 Then
    '        Ratecode = sercode & "   "
    '    ElseIf sercode.Length = 2 Then
    '        Ratecode = sercode & "  "
    '    ElseIf sercode.Length = 3 Then
    '        Ratecode = sercode & " "
    '    ElseIf sercode.Length = 4 Then
    '        Ratecode = sercode
    '    End If
    '    Dim SaturdayDelivery As String = MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText 'MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText
    '    If SaturdayDelivery.ToUpper = "TRUE" Then
    '        SaturdayDelivery = "S"
    '    ElseIf SaturdayDelivery.ToUpper = "FALSE" Or SaturdayDelivery = "" Then
    '        SaturdayDelivery = " "
    '    End If

    '    valuem1 = valuem1 & valuem3 'valuem combined here

    '    Dim DestinationCode As String = DestinationCode1(Destination)
    '    Dim CustumerNumber As String = CustumerNumber1(MyXml.GetElementsByTagName("AccountNumber")(0).InnerText)
    '    Dim ConsignmentSequenceID As String = ""
    '    If sercode.ToUpper = "E10" Or sercode.ToUpper = "E11" Or sercode.ToUpper = "E20" Or sercode.ToUpper = "E25B" Then
    '        ConsignmentSequenceID = "98"
    '    ElseIf sercode.ToUpper = "E40" Or sercode.ToUpper = "E50" Or sercode.ToUpper = "E60" Or sercode.ToUpper = "PP" Or sercode.ToUpper = "DP" Then
    '        ConsignmentSequenceID = "99"
    '    Else
    '        ConsignmentSequenceID = "01"
    '    End If
    '    '**************************************** LABEL BODY BAR CODE **********************************************************
    '    Dim BarCode As String = "3.CR." & CcCode & "." & CustumerNumber & ". " & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"3.CR.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.U"
    '    Dim checkcode As String = "3.CR." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"3.CR.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.U"
    '    checkcode = checkcode.Replace(".", "")
    '    Dim checkdigit As String = CheckDigit1(checkcode)
    '    BarCode = BarCode & "." & checkdigit
    '    MyGraphics.DrawString(BarCode, MyLine, New SolidBrush(Color.Black), 380, 1000) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    BarCode = BarCode.Replace(".", "")
    '    Dim imgbar As Bitmap
    '    Dim imgbar3 As Bitmap
    '    'Dim imgbar1 As Bitmap
    '    imgbar = createBarcodePDF417(BarCode)
    '    imgbar3 = createBarcodeDataMat(BarCode)
    '    Dim imglogo As New Bitmap(1, 1)
    '    Try
    '        imglogo = DirectCast(System.Drawing.Image.FromFile(labelpath & "Newzland.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo, 600, 840, 840, 140)

    '    Dim imglogo3 As New Bitmap(1, 1)
    '    Try
    '        imglogo3 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Datamat.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo3, 300, 840, 150, 150)

    '    '**************************************** PICKUP PORTION BAR CODE **********************************************************
    '    Dim BarCode1 As String = "3.CM." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CM.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.J"
    '    Dim checkcode1 As String = "3.CM." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CM.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.J"
    '    checkcode1 = checkcode1.Replace(".", "")
    '    Dim checkdigi1 As String = CheckDigit1(checkcode1)
    '    BarCode1 = BarCode1 & "." & checkdigi1
    '    MyGraphics.DrawString(BarCode1, MyLine, New SolidBrush(Color.Black), 380, 1230) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    BarCode1 = BarCode1.Replace(".", "")
    '    Dim imgbar1 As Bitmap
    '    Dim imgbar4 As Bitmap
    '    imgbar1 = createBarcodePDF4171(BarCode1)
    '    imgbar4 = createBarcodeDataMat1(BarCode1)
    '    Dim imglogo1 As New Bitmap(1, 1)
    '    Try
    '        imglogo1 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Newzland1.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo1, 600, 1080, 840, 140)

    '    Dim imglogo4 As New Bitmap(1, 1)
    '    Try
    '        imglogo4 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Datamat1.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo4, 300, 1080, 150, 150)

    '    MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1500, 1120, 110, 60)
    '    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "TD" Then
    '        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 200, 1280, 640, 32)
    '        MyGraphics.DrawString("2 DAY                  - 2 DAY                -  2 DAY", MyDest, New SolidBrush(Color.White), 200, 1280)

    '    End If
    '    MyGraphics.DrawString("P/U", MyCompanyname, New SolidBrush(Color.White), 1500, 1120)


    '    ''**************************************** DELIVERY PORTION BAR CODE **********************************************************
    '    Dim BarCode2 As String = "3.CN." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CN.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.E"
    '    Dim checkCode2 As String = "3.CN." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CN.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.E"
    '    checkCode2 = checkCode2.Replace(".", "")
    '    Dim checkdigit2 As String = CheckDigit1(checkCode2)
    '    BarCode2 = BarCode2 & "." & checkdigit2
    '    MyGraphics.DrawString(BarCode2, MyLine, New SolidBrush(Color.Black), 380, 1450) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    BarCode2 = BarCode2.Replace(".", "")
    '    Dim imgbar2 As Bitmap
    '    Dim imgbar5 As Bitmap
    '    imgbar2 = createBarcodePDF4172(BarCode2)
    '    imgbar5 = createBarcodeDataMat2(BarCode2)
    '    Dim imglogo2 As New Bitmap(1, 1)
    '    Try
    '        imglogo2 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Newzland2.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo2, 600, 1300, 840, 140)

    '    Dim imglogo5 As New Bitmap(1, 1)
    '    Try
    '        imglogo5 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Datamat2.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo5, 300, 1300, 150, 150)
    '    '*****************************************************************************************************************
    '    MyGraphics.DrawString("NAME: " & shipTo.GetElementsByTagName("Contact")(0).InnerText.ToUpper + " , " + shipTo.GetElementsByTagName("Phone")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 300, 1480) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    Try
    '        If Signature = "0" Then
    '            MyGraphics.DrawString("SIGNATURE NOT REQUIRED", Mysig, New SolidBrush(Color.Black), 500, 1440) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '        End If
    '    Catch ex As Exception
    '    End Try
    '    'MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StreetLine3")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("City")(0).InnerText.ToUpper, New Font("Arial", 32, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 1620) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("City")(0).InnerText.ToUpper, New Font("Arial", 32, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 1620) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper

    '    Dim VerticalFont As New Font("Arial", 60, FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '    Dim myText As String = "New Zealand Couriers"
    '    Dim PointF1 = New PointF(-1580, 1750)
    '    'Dim PointF = New PointF(1000, 300)
    '    'Dim StringFormat = New StringFormat()
    '    Dim SolidBrush = New SolidBrush(Color.Black)
    '    'StringFormat.FormatFlags = StringFormatFlags.DirectionVertical
    '    'MyGraphics.DrawString(myText, VerticalFont, SolidBrush, PointF, StringFormat)
    '    MyGraphics.TranslateTransform(CSng(100), CSng(100))
    '    MyGraphics.RotateTransform("270")
    '    MyGraphics.DrawString(myText, VerticalFont, SolidBrush, PointF1)
    '    MyGraphics.ResetTransform()
    '    MyGraphics.Flush()

    '    Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(2000, 1800, Nothing, System.IntPtr.Zero)

    '    thimg.Save(strExportFile, ImageFormat.Jpeg)
    '    thimg.Dispose()
    '    Try
    '        xlabelurl(Palletno) = strExportFile.Replace(labelpath, htmlpath)
    '    Catch ex As Exception

    '    End Try
    '    Try

    '        Dim bm As Image = Image.FromFile(strExportFile)
    '        Dim ms_Final As New MemoryStream
    '        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
    '        Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
    '        Dim finalImageBytes() As Byte = ms_Final.ToArray
    '        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
    '        label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
    '        bm.Dispose()
    '        ms_Final.Dispose()
    '    Catch ex As Exception

    '    End Try
    '    Try
    '        Try
    '            bmpImage.Dispose()
    '        Catch ex As Exception
    '        End Try
    '        Return label_image_byte_code
    '    Catch ex As Exception
    '        PrintDocument2.Dispose()
    '    End Try
    '    PrintDocument2.Dispose()

    '    Return ""
    'End Function

    'Public Function PrintPalletLabelOLD1(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer, ByVal ConsignNumber As String) As String
    '    Dim Imagedata_Tags As String = ""
    '    Dim label_image_byte_code As String = ""

    '    Dim spath As [String]
    '    Dim MyXml As New XmlDocument

    '    MyXml.LoadXml(sxml)
    '    Dim shipFrom As New XmlDocument
    '    shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
    '    Dim shipTo As New XmlDocument
    '    shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)

    '    'Dim PackData As New XmlDocument
    '    'PackData.LoadXml(MyXml.GetElementsByTagName("Packagedetails")(0).OuterXml)

    '    spath = labelpath
    '    Dim LabelUrl As String = ""

    '    Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
    '    Dim ItemNumber As String = ""
    '    If Palletno < 10 Then
    '        ItemNumber = ConsignNumber & "00" & Palletno + 1
    '    ElseIf 100 > Palletno > 9 Then
    '        ItemNumber = ConsignNumber & "0" & Palletno + 1
    '    ElseIf 1000 > Palletno > 99 Then
    '        ItemNumber = ConsignNumber & Palletno + 1
    '    End If
    '    LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".GIF"
    '    Dim strExportFile As String = (spath & sTrackNo & "_" + Palletno.ToString() & ".GIF")
    '    Try
    '        sTrackNo = sTrackNo.Replace("-", "")
    '    Catch ex As Exception

    '    End Try

    '    Dim ServiceType As String = MyXml.GetElementsByTagName("ServiceType")(0).InnerText

    '    Dim img As Bitmap

    '    img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

    '    Dim bmpImage As New Bitmap(1, 1)

    '    Dim MySmallFont As New Font("Arial", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyMediumFont As New Font("Arial", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyHeaderFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyHeaderFontTop As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyFont As New Font("Arial", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyHeaderFontDG As New Font("Arial", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyCompanyname As New Font("Arial", 42, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyLine As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyDate As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyAddress As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyRef As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyPallets As New Font("Arial", 46, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyDest As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim Mysig As New Font("Arial", 54, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

    '    Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
    '    Dim mypen1 As Pen = New System.Drawing.Pen(Color.Black, 1)
    '    Dim MyGraphics As Graphics
    '    MyGraphics = Graphics.FromImage(bmpImage)
    '    bmpImage = New Bitmap(bmpImage, New Size(2000, 1800))
    '    Try
    '        MyGraphics = Graphics.FromImage(bmpImage)
    '    Catch ex As Exception

    '    End Try

    '    MyGraphics.Clear(Color.White)
    '    'MyGraphics.DrawRectangle(mypen1, New Rectangle(0, 0, 1100, 700))
    '    Dim ypos As Integer = 40 ' 20
    '    MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper, MyCompanyname, New SolidBrush(Color.Black), 700, ypos)
    '    ypos = ypos + 70 '50
    '    MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText.ToUpper, MyDate, New SolidBrush(Color.Black), 1000, ypos)
    '    ypos = ypos + 50 '70
    '    MyGraphics.FillRectangle(New SolidBrush(Color.Black), 10, ypos, 2000, 10)
    '    ypos = ypos + 35 '90
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, ypos)
    '    MyGraphics.DrawString("Date: " & System.DateTime.Now.ToString("dd/MM/yyyy"), MyDate, New SolidBrush(Color.Black), 1300, ypos)
    '    ypos = ypos + 60 '110
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, ypos)
    '    MyGraphics.DrawString("YOUR ORDER NO: " & MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 1300, ypos)
    '    ypos = ypos + 60 '130
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, ypos)
    '    ypos = ypos + 40 '140
    '    MyGraphics.DrawString("order ref: " & MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText.ToUpper, MyRef, New SolidBrush(Color.Black), 1300, ypos)
    '    ypos = ypos + 40 '150
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, ypos)
    '    ypos = ypos + 40 '160
    '    MyGraphics.DrawString(Palletno + 1 & " of " & TotalPallets, MyPallets, New SolidBrush(Color.Black), 1300, ypos)
    '    ypos = ypos + 40 '170
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, ypos)
    '    ypos = ypos + 60 '190
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 120, ypos)
    '    MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1300, ypos, 200, 80)
    '    Dim Destination As String = ""
    '    Try
    '        Destination = shipTo.GetElementsByTagName("DestinationCode")(0).InnerText.ToUpper()
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawString(Destination, MyDest, New SolidBrush(Color.White), 1300, ypos)
    '    ypos = ypos + 80 '225
    '    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText.ToUpper = "TD" Then
    '        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1300, 450, 160, 25)
    '        MyGraphics.DrawString("* * 2 DAY * *", MyCompanyname, New SolidBrush(Color.White), 650, 225)
    '    End If
    '    ypos = ypos + 30 '230
    '    MyGraphics.DrawString("delivery instructions: " & MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText.ToUpper, MyRef, New SolidBrush(Color.Black), 120, ypos)




    '    'sercode-->serviceCode
    '    Dim sercode As String = MyXml.GetElementsByTagName("ServiceCode")(0).InnerText
    '    Dim Length As Integer = MyXml.GetElementsByTagName("Length")(Palletno).InnerText
    '    Dim Width As Integer = MyXml.GetElementsByTagName("Width")(Palletno).InnerText
    '    Dim Height As Integer = MyXml.GetElementsByTagName("Height")(Palletno).InnerText
    '    'Dim Dimensions As String = MyXml.GetElementsByTagName("DimensionUnit")(Palletno).InnerText


    '    Dim CubicM3 As String = MeterCubic(Length, Width, Height) ', Dimensions
    '    Dim WeightValue As String = WeightValue1(MyXml.GetElementsByTagName("WeightValue")(Palletno).InnerText)
    '    '******************************************************************************************************************************
    '    'CcCode -->Carrier code

    '    'CubicM3 = CubicM3.Replace(" m3", "")
    '    'CubicM3 = CubicM3.Replace(".", "")
    '    Dim valuem() As String = CubicM3.Split(".")
    '    Dim valuem1 As String = valuem(0)
    '    Dim valuem2 As String = ""
    '    Dim valuem3 As String = ""
    '    Try
    '        valuem2 = valuem(1)
    '    Catch ex As Exception
    '    End Try

    '    If valuem1.Length = 1 Then
    '        valuem1 = "0" & valuem1
    '    ElseIf valuem1.Length = 2 Then
    '        valuem1 = valuem1
    '    ElseIf valuem1.Length = 0 Then
    '        valuem1 = "00"
    '    End If
    '    If valuem2.Length = 1 Then
    '        valuem3 = valuem2 & "000"
    '    ElseIf valuem2.Length = 2 Then
    '        valuem3 = valuem2 & "00"
    '    ElseIf valuem2.Length = 3 Then
    '        valuem3 = valuem2 & "0"
    '    ElseIf valuem2.Length = 4 Then
    '        valuem3 = valuem2
    '    ElseIf valuem2.Length = 0 Then
    '        valuem3 = valuem2 & "0000"
    '    ElseIf valuem2.Length > 4 Then
    '        For i As Integer = 0 To 3
    '            valuem3 = valuem3 & valuem2(i)
    '        Next
    '    End If
    '    Dim VWeight As String = valuem1 & valuem3
    '    '***************************************************************
    '    Dim CcCode As String = CarrierCode(MyXml.GetElementsByTagName("Carrier")(0).InnerText)
    '    Dim connote As String = MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    Dim ConsignmentIDReference As String = Consignment(connote)
    '    Dim ConsignmentIDPalletNumber As String = ConsignmentIDMultiPartNumber(Palletno + 1)
    '    Dim Signature As String = MyXml.GetElementsByTagName("SignatureRequired")(0).InnerText
    '    ypos = ypos + 80 '280
    '    MyGraphics.DrawString("Consignment Ref: " & connote, MyAddress, New SolidBrush(Color.Black), 120, ypos)
    '    MyGraphics.DrawString("ZONE = " & sercode, MyAddress, New SolidBrush(Color.Black), 800, ypos)
    '    If Convert.ToInt32(VWeight) = 0 Then
    '        Dim weight As String = ""
    '        Dim weight1 As String = ""
    '        If WeightValue.Length = 8 Then
    '            weight = WeightValue.Substring(0, 5)
    '            weight = Convert.ToInt32(weight)
    '            weight1 = WeightValue.Substring(5)
    '            weight = weight & "." & weight1
    '        End If
    '        MyGraphics.DrawString("Weight =" & weight & "Kg's", MyAddress, New SolidBrush(Color.Black), 1200, ypos) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper ' & "m3"
    '    Else
    '        MyGraphics.DrawString("Cubic =" & Convert.ToInt32(valuem1) & "." & valuem3 & "m3", MyAddress, New SolidBrush(Color.Black), 1200, ypos) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper ' & "m3"
    '    End If

    '    Dim Ratecode As String = ""
    '    If sercode.Length = 0 Then
    '        Ratecode = sercode & "    "
    '    ElseIf sercode.Length = 1 Then
    '        Ratecode = sercode & "   "
    '    ElseIf sercode.Length = 2 Then
    '        Ratecode = sercode & "  "
    '    ElseIf sercode.Length = 3 Then
    '        Ratecode = sercode & " "
    '    ElseIf sercode.Length = 4 Then
    '        Ratecode = sercode
    '    End If
    '    Dim SaturdayDelivery As String = MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText 'MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText
    '    If SaturdayDelivery.ToUpper = "TRUE" Then
    '        SaturdayDelivery = "S"
    '    ElseIf SaturdayDelivery.ToUpper = "FALSE" Or SaturdayDelivery = "" Then
    '        SaturdayDelivery = " "
    '    End If

    '    valuem1 = valuem1 & valuem3 'valuem combined here

    '    Dim DestinationCode As String = DestinationCode1(Destination)
    '    Dim CustumerNumber As String = CustumerNumber1(MyXml.GetElementsByTagName("AccountNumber")(0).InnerText)
    '    Dim ConsignmentSequenceID As String = ""
    '    If sercode.ToUpper = "E10" Or sercode.ToUpper = "E11" Or sercode.ToUpper = "E20" Or sercode.ToUpper = "E25B" Then
    '        ConsignmentSequenceID = "98"
    '    ElseIf sercode.ToUpper = "E40" Or sercode.ToUpper = "E50" Or sercode.ToUpper = "E60" Or sercode.ToUpper = "PP" Or sercode.ToUpper = "DP" Then
    '        ConsignmentSequenceID = "99"
    '    Else
    '        ConsignmentSequenceID = "01"
    '    End If
    '    '**************************************** LABEL BODY BAR CODE **********************************************************
    '    Dim BarCode As String = "3.CR." & CcCode & "." & CustumerNumber & ". " & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"3.CR.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.U"
    '    Dim checkcode As String = "3.CR." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"3.CR.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.U"
    '    checkcode = checkcode.Replace(".", "")
    '    Dim checkdigit As String = CheckDigit1(checkcode)
    '    BarCode = BarCode & "." & checkdigit
    '    MyGraphics.DrawString(BarCode, MyLine, New SolidBrush(Color.Black), 380, 1000) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    BarCode = BarCode.Replace(".", "")
    '    Dim imgbar As Bitmap
    '    Dim imgbar3 As Bitmap
    '    'Dim imgbar1 As Bitmap
    '    imgbar = createBarcodePDF417(BarCode)
    '    imgbar3 = createBarcodeDataMat(BarCode)
    '    Dim imglogo As New Bitmap(1, 1)
    '    Try
    '        imglogo = DirectCast(System.Drawing.Image.FromFile(labelpath & "Newzland.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo, 600, 860, 700, 120)

    '    Dim imglogo3 As New Bitmap(1, 1)
    '    Try
    '        imglogo3 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Datamat.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo3, 300, 860, 130, 130)

    '    '**************************************** PICKUP PORTION BAR CODE **********************************************************
    '    Dim BarCode1 As String = "3.CM." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CM.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.J"
    '    Dim checkcode1 As String = "3.CM." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CM.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.J"
    '    checkcode1 = checkcode1.Replace(".", "")
    '    Dim checkdigi1 As String = CheckDigit1(checkcode1)
    '    BarCode1 = BarCode1 & "." & checkdigi1
    '    MyGraphics.DrawString(BarCode1, MyLine, New SolidBrush(Color.Black), 380, 1200) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    BarCode1 = BarCode1.Replace(".", "")
    '    Dim imgbar1 As Bitmap
    '    Dim imgbar4 As Bitmap
    '    imgbar1 = createBarcodePDF4171(BarCode1)
    '    imgbar4 = createBarcodeDataMat1(BarCode1)
    '    Dim imglogo1 As New Bitmap(1, 1)
    '    Try
    '        imglogo1 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Newzland1.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo1, 600, 1060, 700, 120)

    '    Dim imglogo4 As New Bitmap(1, 1)
    '    Try
    '        imglogo4 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Datamat1.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo4, 300, 1060, 130, 130)

    '    MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1400, 1120, 110, 60)
    '    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "TD" Then
    '        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 200, 1280, 640, 32)
    '        MyGraphics.DrawString("2 DAY                  - 2 DAY                -  2 DAY", MyDest, New SolidBrush(Color.White), 200, 1280)

    '    End If
    '    MyGraphics.DrawString("P/U", MyCompanyname, New SolidBrush(Color.White), 1400, 1120)


    '    ''**************************************** DELIVERY PORTION BAR CODE **********************************************************
    '    Dim BarCode2 As String = "3.CN." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CN.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.E"
    '    Dim checkCode2 As String = "3.CN." & CcCode & "." & CustumerNumber & "." & ConsignmentSequenceID & "." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CN.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.E"
    '    checkCode2 = checkCode2.Replace(".", "")
    '    Dim checkdigit2 As String = CheckDigit1(checkCode2)
    '    BarCode2 = BarCode2 & "." & checkdigit2
    '    MyGraphics.DrawString(BarCode2, MyLine, New SolidBrush(Color.Black), 380, 1420) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    BarCode2 = BarCode2.Replace(".", "")
    '    Dim imgbar2 As Bitmap
    '    Dim imgbar5 As Bitmap
    '    imgbar2 = createBarcodePDF4172(BarCode2)
    '    imgbar5 = createBarcodeDataMat2(BarCode2)
    '    Dim imglogo2 As New Bitmap(1, 1)
    '    Try
    '        imglogo2 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Newzland2.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo2, 600, 1280, 700, 120)

    '    Dim imglogo5 As New Bitmap(1, 1)
    '    Try
    '        imglogo5 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Datamat2.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo5, 300, 1280, 130, 130)
    '    '*****************************************************************************************************************
    '    MyGraphics.DrawString("NAME: " & shipFrom.GetElementsByTagName("Contact")(0).InnerText.ToUpper, MyAddress, New SolidBrush(Color.Black), 300, 1450) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    Try
    '        If Signature = "0" Then
    '            MyGraphics.DrawString("SIGNATURE NOT REQUIRED", Mysig, New SolidBrush(Color.Black), 500, 1440) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '        End If
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StreetLine3")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("City")(0).InnerText.ToUpper, New Font("Arial", 32, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 1600) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper

    '    Dim VerticalFont As New Font("Arial", 60, FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '    Dim myText As String = "New Zealand Couriers"
    '    Dim PointF1 = New PointF(-1480, 1750)
    '    'Dim PointF = New PointF(1000, 300)
    '    'Dim StringFormat = New StringFormat()
    '    Dim SolidBrush = New SolidBrush(Color.Black)
    '    'StringFormat.FormatFlags = StringFormatFlags.DirectionVertical
    '    'MyGraphics.DrawString(myText, VerticalFont, SolidBrush, PointF, StringFormat)
    '    MyGraphics.TranslateTransform(CSng(100), CSng(100))
    '    MyGraphics.RotateTransform("270")
    '    MyGraphics.DrawString(myText, VerticalFont, SolidBrush, PointF1)
    '    MyGraphics.ResetTransform()
    '    MyGraphics.Flush()

    '    Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(2000, 1800, Nothing, System.IntPtr.Zero)

    '    thimg.Save(strExportFile, ImageFormat.Jpeg)
    '    thimg.Dispose()
    '    Try
    '        xlabelurl(Palletno) = strExportFile.Replace(labelpath, htmlpath)
    '    Catch ex As Exception

    '    End Try
    '    Try

    '        Dim bm As Image = Image.FromFile(strExportFile)
    '        Dim ms_Final As New MemoryStream
    '        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
    '        Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
    '        Dim finalImageBytes() As Byte = ms_Final.ToArray
    '        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
    '        label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
    '        bm.Dispose()
    '        ms_Final.Dispose()
    '    Catch ex As Exception

    '    End Try
    '    Try
    '        Try
    '            bmpImage.Dispose()
    '        Catch ex As Exception
    '        End Try
    '        Return label_image_byte_code
    '    Catch ex As Exception
    '        PrintDocument2.Dispose()
    '    End Try
    '    PrintDocument2.Dispose()

    '    Return ""
    'End Function

    'Public Function PrintPalletLabelpldd(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer, ByVal ConsignNumber As String) As String
    '    Dim Imagedata_Tags As String = ""
    '    Dim label_image_byte_code As String = ""

    '    Dim spath As [String]
    '    Dim MyXml As New XmlDocument

    '    MyXml.LoadXml(sxml)
    '    Dim shipFrom As New XmlDocument
    '    shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
    '    Dim shipTo As New XmlDocument
    '    shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)

    '    'Dim PackData As New XmlDocument
    '    'PackData.LoadXml(MyXml.GetElementsByTagName("Packagedetails")(0).OuterXml)

    '    spath = labelpath
    '    Dim LabelUrl As String = ""

    '    Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
    '    Dim ItemNumber As String = ""
    '    If Palletno < 10 Then
    '        ItemNumber = ConsignNumber & "00" & Palletno + 1
    '    ElseIf 100 > Palletno > 9 Then
    '        ItemNumber = ConsignNumber & "0" & Palletno + 1
    '    ElseIf 1000 > Palletno > 99 Then
    '        ItemNumber = ConsignNumber & Palletno + 1
    '    End If
    '    LabelUrl = htmlpath & "LABEL_" & sTrackNo & "_" + Palletno.ToString() & ".GIF"
    '    Dim strExportFile As String = (spath & sTrackNo & "_" + Palletno.ToString() & ".GIF")
    '    Try
    '        sTrackNo = sTrackNo.Replace("-", "")
    '    Catch ex As Exception

    '    End Try

    '    Dim ServiceType As String = MyXml.GetElementsByTagName("ServiceType")(0).InnerText

    '    Dim img As Bitmap

    '    img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

    '    Dim bmpImage As New Bitmap(1, 1)

    '    Dim MySmallFont As New Font("Arial", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyMediumFont As New Font("Arial", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyHeaderFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyHeaderFontTop As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyFont As New Font("Arial", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyHeaderFontDG As New Font("Arial", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
    '    Dim mypen1 As Pen = New System.Drawing.Pen(Color.Black, 1)
    '    Dim MyGraphics As Graphics
    '    MyGraphics = Graphics.FromImage(bmpImage)
    '    bmpImage = New Bitmap(bmpImage, New Size(1425, 1305))
    '    Try
    '        MyGraphics = Graphics.FromImage(bmpImage)
    '    Catch ex As Exception

    '    End Try

    '    MyGraphics.Clear(Color.White)
    '    'MyGraphics.DrawRectangle(mypen1, New Rectangle(0, 0, 1100, 700))

    '    MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper, New Font("Calibri (Body)", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 350, 20)
    '    MyGraphics.DrawString(shipFrom.GetElementsByTagName("Phone")(0).InnerText.ToUpper, New Font("Calibri (Body)", 14, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 400, 50)
    '    MyGraphics.FillRectangle(New SolidBrush(Color.Black), 40, 70, 1000, 10)
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper, New Font("Calibri (Body)", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 90)
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText.ToUpper, New Font("Calibri (Body)", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 110)
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText.ToUpper, New Font("Calibri (Body)", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 130)
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText.ToUpper, New Font("Calibri (Body)", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 150)
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("CountryCode")(0).InnerText.ToUpper, New Font("Calibri (Body)", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 170)
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText.ToUpper, New Font("Calibri (Body)", 26, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 190)
    '    MyGraphics.DrawString("delivery instractions: " & MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText.ToUpper, New Font("Calibri (Body)", 16, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 230)
    '    Dim Destination As String = ""
    '    Try
    '        Destination = shipTo.GetElementsByTagName("DestinationCode")(0).InnerText.ToUpper()
    '    Catch ex As Exception
    '    End Try

    '    MyGraphics.DrawString("Date: " & System.DateTime.Now.ToString("dd/MM/yyyy"), New Font("Calibri (Body)", 15, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 700, 90)
    '    MyGraphics.DrawString("YOUR ORDER NO: " & MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText.ToUpper, New Font("Calibri (Body)", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 700, 110)
    '    MyGraphics.DrawString("order ref: " & MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText.ToUpper, New Font("Calibri (Body)", 17, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 700, 140)
    '    MyGraphics.DrawString(Palletno + 1 & " of " & TotalPallets, New Font("Calibri (Body)", 26, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 700, 160)
    '    MyGraphics.FillRectangle(New SolidBrush(Color.Black), 700, 190, 120, 30)
    '    MyGraphics.DrawString(Destination, New Font("Calibri (Body)", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 700, 190)
    '    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText.ToUpper = "TD" Then
    '        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 700, 225, 160, 25)
    '        MyGraphics.DrawString("* * 2 DAY * *", New Font("Calibri (Body)", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 700, 225)
    '    End If

    '    'sercode-->serviceCode
    '    Dim sercode As String = MyXml.GetElementsByTagName("ServiceCode")(0).InnerText
    '    Dim Length As Integer = MyXml.GetElementsByTagName("Length")(Palletno).InnerText
    '    Dim Width As Integer = MyXml.GetElementsByTagName("Width")(Palletno).InnerText
    '    Dim Height As Integer = MyXml.GetElementsByTagName("Height")(Palletno).InnerText
    '    'Dim Dimensions As String = MyXml.GetElementsByTagName("DimensionUnit")(Palletno).InnerText


    '    Dim CubicM3 As String = MeterCubic(Length, Width, Height) ', Dimensions
    '    Dim WeightValue As String = WeightValue1(MyXml.GetElementsByTagName("WeightValue")(Palletno).InnerText)
    '    '******************************************************************************************************************************
    '    'CcCode -->Carrier code

    '    'CubicM3 = CubicM3.Replace(" m3", "")
    '    'CubicM3 = CubicM3.Replace(".", "")
    '    Dim valuem() As String = CubicM3.Split(".")
    '    Dim valuem1 As String = valuem(0)
    '    Dim valuem2 As String = ""
    '    Dim valuem3 As String = ""
    '    Try
    '        valuem2 = valuem(1)
    '    Catch ex As Exception
    '    End Try

    '    If valuem1.Length = 1 Then
    '        valuem1 = "0" & valuem1
    '    ElseIf valuem1.Length = 2 Then
    '        valuem1 = valuem1
    '    ElseIf valuem1.Length = 0 Then
    '        valuem1 = "00"
    '    End If
    '    If valuem2.Length = 1 Then
    '        valuem3 = valuem2 & "000"
    '    ElseIf valuem2.Length = 2 Then
    '        valuem3 = valuem2 & "00"
    '    ElseIf valuem2.Length = 3 Then
    '        valuem3 = valuem2 & "0"
    '    ElseIf valuem2.Length = 4 Then
    '        valuem3 = valuem2
    '    ElseIf valuem2.Length = 0 Then
    '        valuem3 = valuem2 & "0000"
    '    ElseIf valuem2.Length > 4 Then
    '        For i As Integer = 0 To 3
    '            valuem3 = valuem3 & valuem2(i)
    '        Next
    '    End If
    '    Dim VWeight As String = valuem1 & valuem3
    '    '***************************************************************
    '    Dim CcCode As String = CarrierCode(MyXml.GetElementsByTagName("Carrier")(0).InnerText)
    '    Dim connote As String = MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    Dim ConsignmentIDReference As String = Consignment(connote)
    '    Dim ConsignmentIDPalletNumber As String = ConsignmentIDMultiPartNumber(Palletno + 1)
    '    Dim Signature As String = MyXml.GetElementsByTagName("SignatureRequired")(0).InnerText

    '    MyGraphics.DrawString("Consignment Ref: " & connote, New Font("Calibri (Body)", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, 250)
    '    MyGraphics.DrawString("ZONE = " & sercode, New Font("Calibri (Body)", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 400, 250)
    '    If Convert.ToInt32(VWeight) = 0 Then
    '        Dim weight As String = ""
    '        Dim weight1 As String = ""
    '        If WeightValue.Length = 8 Then
    '            weight = WeightValue.Substring(0, 5)
    '            weight = Convert.ToInt32(weight)
    '            weight1 = WeightValue.Substring(5)
    '            weight = weight & "." & weight1
    '        End If
    '        MyGraphics.DrawString("Weight =" & weight & "Kg's", New Font("Calibri (Body)", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 600, 250) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper ' & "m3"
    '    Else
    '        MyGraphics.DrawString("Cubic =" & Convert.ToInt32(valuem1) & "." & valuem3 & "m3", New Font("Calibri (Body)", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 600, 250) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper ' & "m3"
    '    End If

    '    Dim Ratecode As String = ""
    '    If sercode.Length = 0 Then
    '        Ratecode = sercode & "    "
    '    ElseIf sercode.Length = 1 Then
    '        Ratecode = sercode & "   "
    '    ElseIf sercode.Length = 2 Then
    '        Ratecode = sercode & "  "
    '    ElseIf sercode.Length = 3 Then
    '        Ratecode = sercode & " "
    '    ElseIf sercode.Length = 4 Then
    '        Ratecode = sercode
    '    End If
    '    Dim SaturdayDelivery As String = MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText 'MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText
    '    If SaturdayDelivery.ToUpper = "TRUE" Then
    '        SaturdayDelivery = "S"
    '    ElseIf SaturdayDelivery.ToUpper = "FALSE" Or SaturdayDelivery = "" Then
    '        SaturdayDelivery = " "
    '    End If

    '    valuem1 = valuem1 & valuem3 'valuem combined here

    '    Dim DestinationCode As String = DestinationCode1(Destination)
    '    Dim CustumerNumber As String = CustumerNumber1(MyXml.GetElementsByTagName("AccountNumber")(0).InnerText)
    '    '**************************************** LABEL BODY BAR CODE **********************************************************
    '    Dim BarCode As String = "3.CR." & CcCode & "." & CustumerNumber & ".01." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"3.CR.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.U"
    '    Dim checkcode As String = "3.CR." & CcCode & "." & CustumerNumber & ".01." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"3.CR.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.U"
    '    checkcode = checkcode.Replace(".", "")
    '    Dim checkdigit As String = CheckDigit1(checkcode)
    '    BarCode = BarCode & "." & checkdigit
    '    MyGraphics.DrawString(BarCode, New Font("Calibri (Body)", 13, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 190, 350) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    BarCode = BarCode.Replace(".", "")
    '    Dim imgbar As Bitmap
    '    Dim imgbar3 As Bitmap
    '    'Dim imgbar1 As Bitmap
    '    imgbar = createBarcodePDF417(BarCode)
    '    imgbar3 = createBarcodeDataMat(BarCode)
    '    Dim imglogo As New Bitmap(1, 1)
    '    Try
    '        imglogo = DirectCast(System.Drawing.Image.FromFile(labelpath & "Newzland.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo, 200, 280, 600, 60)

    '    Dim imglogo3 As New Bitmap(1, 1)
    '    Try
    '        imglogo3 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Datamat.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo3, 40, 280, 70, 70)

    '    '**************************************** PICKUP PORTION BAR CODE **********************************************************
    '    Dim BarCode1 As String = "3.CM." & CcCode & "." & CustumerNumber & ".01." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CM.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.J"
    '    Dim checkcode1 As String = "3.CM." & CcCode & "." & CustumerNumber & ".01." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CM.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.J"
    '    checkcode1 = checkcode1.Replace(".", "")
    '    Dim checkdigi1 As String = CheckDigit1(checkcode1)
    '    BarCode1 = BarCode1 & "." & checkdigi1
    '    MyGraphics.DrawString(BarCode1, New Font("Calibri (Body)", 13, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 190, 450) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    BarCode1 = BarCode1.Replace(".", "")
    '    Dim imgbar1 As Bitmap
    '    Dim imgbar4 As Bitmap
    '    imgbar1 = createBarcodePDF4171(BarCode1)
    '    imgbar4 = createBarcodeDataMat1(BarCode1)
    '    Dim imglogo1 As New Bitmap(1, 1)
    '    Try
    '        imglogo1 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Newzland1.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo1, 200, 380, 600, 60)

    '    Dim imglogo4 As New Bitmap(1, 1)
    '    Try
    '        imglogo4 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Datamat1.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo4, 40, 380, 70, 70)

    '    MyGraphics.FillRectangle(New SolidBrush(Color.Black), 850, 420, 52, 25)
    '    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "TD" Then
    '        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 100, 640, 640, 32)
    '        MyGraphics.DrawString("2 DAY                  - 2 DAY                -  2 DAY", New Font("Calibri (Body)", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 100, 640)

    '    End If
    '    MyGraphics.DrawString("P/U", New Font("Calibri (Body)", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 850, 420)


    '    ''**************************************** DELIVERY PORTION BAR CODE **********************************************************
    '    Dim BarCode2 As String = "3.CN." & CcCode & "." & CustumerNumber & ".01." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CN.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.E"
    '    Dim checkCode2 As String = "3.CN." & CcCode & "." & CustumerNumber & ".01." & ConsignmentIDReference & "." & ConsignmentIDPalletNumber & "." & WeightValue & "." & valuem1 & "." & Ratecode & "." & DestinationCode & ".           .           .STANDARD." & SaturdayDelivery & ".    ." & Signature '"2.CN.A.12345678.01.123456789012.01.00000000.I T.AKL. .1.E"
    '    checkCode2 = checkCode2.Replace(".", "")
    '    Dim checkdigit2 As String = CheckDigit1(checkCode2)
    '    BarCode2 = BarCode2 & "." & checkdigit2
    '    MyGraphics.DrawString(BarCode2, New Font("Calibri (Body)", 13, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 190, 550) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    BarCode2 = BarCode2.Replace(".", "")
    '    Dim imgbar2 As Bitmap
    '    Dim imgbar5 As Bitmap
    '    imgbar2 = createBarcodePDF4172(BarCode2)
    '    imgbar5 = createBarcodeDataMat2(BarCode2)
    '    Dim imglogo2 As New Bitmap(1, 1)
    '    Try
    '        imglogo2 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Newzland2.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo2, 200, 480, 600, 60)

    '    Dim imglogo5 As New Bitmap(1, 1)
    '    Try
    '        imglogo5 = DirectCast(System.Drawing.Image.FromFile(labelpath & "Datamat2.jpg"), Bitmap)
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawImage(imglogo5, 40, 480, 70, 70)
    '    '*****************************************************************************************************************
    '    MyGraphics.DrawString("NAME: " & shipFrom.GetElementsByTagName("Contact")(0).InnerText.ToUpper, New Font("Calibri (Body)", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 40, 580) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '    Try
    '        If Signature = "0" Then
    '            MyGraphics.DrawString("SIGNATURE NOT REQUIRED", New Font("Calibri (Body)", 27, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 250, 570) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper
    '        End If
    '    Catch ex As Exception
    '    End Try
    '    MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper & " " & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText.ToUpper & " " & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText.ToUpper & " " & shipFrom.GetElementsByTagName("StreetLine3")(0).InnerText.ToUpper & " " & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText.ToUpper & " " & shipFrom.GetElementsByTagName("City")(0).InnerText.ToUpper, New Font("Calibri (Body)", 16, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 40, 610) '& MyXml.GetElementsByTagName("connotenumber")(0).InnerText.ToUpper

    '    Dim VerticalFont As New Font("Tahoma", 30, FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '    Dim myText As String = "New Zealand Couriers"
    '    Dim PointF1 = New PointF(-550, 900)
    '    'Dim PointF = New PointF(1000, 300)
    '    'Dim StringFormat = New StringFormat()
    '    Dim SolidBrush = New SolidBrush(Color.Black)
    '    'StringFormat.FormatFlags = StringFormatFlags.DirectionVertical
    '    'MyGraphics.DrawString(myText, VerticalFont, SolidBrush, PointF, StringFormat)
    '    MyGraphics.TranslateTransform(CSng(100), CSng(100))
    '    MyGraphics.RotateTransform("270")
    '    MyGraphics.DrawString(myText, VerticalFont, SolidBrush, PointF1)
    '    MyGraphics.ResetTransform()
    '    MyGraphics.Flush()
    '    Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(1425, 1305, Nothing, System.IntPtr.Zero)
    '    thimg.Save(strExportFile, ImageFormat.Jpeg)
    '    thimg.Dispose()
    '    Try
    '        xlabelurl(Palletno) = strExportFile.Replace(labelpath, htmlpath)
    '    Catch ex As Exception

    '    End Try
    '    Try

    '        Dim bm As Image = Image.FromFile(strExportFile)
    '        Dim ms_Final As New MemoryStream
    '        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
    '        Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & LabelUrl & "</LabelUrl>" & vbCrLf
    '        Dim finalImageBytes() As Byte = ms_Final.ToArray
    '        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
    '        label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & finalImage_base64 & "</ImageData>" & vbCrLf
    '        bm.Dispose()
    '        ms_Final.Dispose()
    '    Catch ex As Exception

    '    End Try
    '    Try
    '        Try
    '            bmpImage.Dispose()
    '        Catch ex As Exception
    '        End Try
    '        Return label_image_byte_code
    '    Catch ex As Exception
    '        PrintDocument2.Dispose()
    '    End Try
    '    PrintDocument2.Dispose()

    '    Return ""
    'End Function

    Function createBarcodePDF417(ByVal TrackingNo As String, ByVal connote As String, palletno As String) As Bitmap
        ' Dim b As New BarcodeLib.Barcode.PDF417.PDF417
        Dim b As New BarcodeLib.Barcode.PDF417.PDF417


        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap 'String '
        barcode = DirectCast(temp, Image)

        b.Data = TrackingNo
        'b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
        Try
            b.drawBarcode(labelpath & connote & palletno & "Newzland.jpg")
        Catch ex As Exception
            'Return ex.Message
        End Try

        Return barcode
        'Return Barcode1
    End Function
    Function createBarcodePDF4171(ByVal TrackingNo As String, ByVal connote As String, palletno As String) As Bitmap
        ' Dim b As New BarcodeLib.Barcode.PDF417.PDF417
        Dim b As New BarcodeLib.Barcode.PDF417.PDF417


        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap 'String '
        barcode = DirectCast(temp, Image)

        b.Data = TrackingNo
        'b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
        Try
            b.drawBarcode(labelpath & connote & palletno & "Newzland1.jpg")
        Catch ex As Exception
            'Return ex.Message
        End Try

        Return barcode
        'Return Barcode1
    End Function
    Function createBarcodePDF4172(ByVal TrackingNo As String, ByVal connote As String, palletno As String) As Bitmap
        ' Dim b As New BarcodeLib.Barcode.PDF417.PDF417
        Dim b As New BarcodeLib.Barcode.PDF417.PDF417


        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap 'String '
        barcode = DirectCast(temp, Image)

        b.Data = TrackingNo
        'b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
        Try
            b.drawBarcode(labelpath & connote & palletno & "Newzland2.jpg")
        Catch ex As Exception
            'Return ex.Message
        End Try

        Return barcode
        'Return Barcode1
    End Function

    Function createBarcodeDataMat(ByVal TrackingNo As String, ByVal connote As String, palletno As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.DataMatrix.DataMatrix
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap 'String '
        barcode = DirectCast(temp, Image)
        b.Data = TrackingNo
        Try
            b.drawBarcode(labelpath & connote & palletno & "Datamat.jpg")
        Catch ex As Exception
        End Try
        Return barcode
    End Function

    Function createBarcodeDataMat1(ByVal TrackingNo As String, ByVal connote As String, palletno As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.DataMatrix.DataMatrix
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap 'String '
        barcode = DirectCast(temp, Image)
        b.Data = TrackingNo
        Try
            b.drawBarcode(labelpath & connote & palletno & "Datamat1.jpg")
        Catch ex As Exception
        End Try
        Return barcode
    End Function

    Function createBarcodeDataMat2(ByVal TrackingNo As String, ByVal connote As String, palletno As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.DataMatrix.DataMatrix
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap 'String '
        barcode = DirectCast(temp, Image)
        b.Data = TrackingNo
        Try
            b.drawBarcode(labelpath & connote & palletno & "Datamat2.jpg")
        Catch ex As Exception
        End Try
        Return barcode
    End Function
    Private Function RemovesplCharacters(ByVal pstrDate As [String]) As [String]
        Dim str As [String] = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function


    'don't change format of check digit method.Weight factor must be after result
    Public Function CheckDigit1(ByVal digit As String) As String
        Dim checked As String = digit
        Dim PlaceDigit As Integer = 0
        Dim WeightFactor As Integer = 131 'starting prime number on carrier
        'Dim WeightFactor As Integer = 0
        'Dim Rweight As String = ""
        Dim Result As Integer = 0
        Dim Rdigit As String = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
        For i As Integer = 0 To checked.Length - 1
            PlaceDigit = Asc(checked(i))
            'WeightFactor = PrimeWeightvalue(i + 1)
            Result = Result + (PlaceDigit * WeightFactor)
            'Rweight = Rweight & " " & WeightFactor 'generTED WEIGHT FACTORS 
            WeightFactor = Primefactor(WeightFactor) 'next prime factor  method
        Next

        Result = Result Mod 36
        Rdigit = Rdigit(Result).ToString
        Return Rdigit
    End Function
    'next prime factor code
    Public Function Primefactor(ByVal i As Integer) As Integer
        Dim weight As Integer = i
        Dim weightResult As Integer = 0
        For k As Integer = 1 To i
            weight = weight + 1
            For j As Integer = 2 To (weight / 2)
                weightResult = weight Mod j
                If weightResult = 0 Then
                    Exit For
                End If
            Next
            If weightResult <> 0 Then
                Return weight
            End If
        Next
        Return ""
    End Function
    Public Function CarrierCode(ByVal Carrier As String) As String

        Dim CarrierCode1 As String = ""

        If Carrier.ToUpper = "NEW ZEALAND COURIERS" Or Carrier.ToUpper = "NEWZEALANDCOURIERS" Then
            CarrierCode1 = "A"
        ElseIf Carrier.ToUpper = "POST HASTE LIMITED" Then
            CarrierCode1 = "B"
        ElseIf Carrier.ToUpper = "NEW ZEALAND DOCUMENT EXCHANGE LIMITED" Then
            CarrierCode1 = "C"
        ElseIf Carrier.ToUpper = "CASTLE PARCELS LIMITED" Then
            CarrierCode1 = "D"
        ElseIf Carrier.ToUpper = "MESSENGER SERVICES LIMITED ( SUB 60 )" Then
            CarrierCode1 = "E"
        ElseIf Carrier.ToUpper = "PARCELINE EXPRESS" Then
            CarrierCode1 = "F"
        ElseIf Carrier.ToUpper = "NOW COURIERS" Then
            CarrierCode1 = "G"
        ElseIf Carrier.ToUpper = "ONLINE SECURITY SERVICES" Then
            CarrierCode1 = "H"
        End If
        Return CarrierCode1
    End Function

    Public Function ServiceCode(ByVal Service As String) As String
        Dim serviceZone As String = ""
        If Service.ToUpper = "LOCAL" Then
            serviceZone = "LT"
        ElseIf Service.ToUpper = "SHORT HAUL" Then
            serviceZone = "SH"
        ElseIf Service.ToUpper = "LONG HAUL" Then
            serviceZone = "LH"
        ElseIf Service.ToUpper = "INTERISLAND" Then
            serviceZone = "NZ"
        ElseIf Service.ToUpper = "2 DAY INTERISLAND" Then
            serviceZone = "TD"
        ElseIf Service.ToUpper = "OUTER AREA" Then
            serviceZone = "OA"
        ElseIf Service.ToUpper = "CAPITAL LINK" Then
            serviceZone = "CAP"
        ElseIf Service.ToUpper = "INTER DISTRICT" Then
            serviceZone = "ID"
        End If
        Return serviceZone
    End Function


    Public Function MeterCubic(ByVal Lenth As Decimal, ByVal Width As Decimal, ByVal Height As Decimal) As String  ', ByVal Dimensions As String
        Dim cubicmeter As Decimal = "0.00"
        Lenth = Lenth / 100
        Width = Width / 100
        Height = Height / 100
        cubicmeter = (Lenth * Width * Height)
        Return cubicmeter.ToString '& " m3" '.ToString & " m3"
    End Function

    Public Function Consignment(ByVal Consign As String) As String

        For Each c As Char In Consign '*******if consign contain ALPHANUMERIC This Will Excute
            If Char.IsLetter(c) = True Then
                If Consign.Length = 0 Then
                    Consign = Consign & "            "
                ElseIf Consign.Length = 1 Then
                    Consign = Consign & "           "
                ElseIf Consign.Length = 2 Then
                    Consign = Consign & "          "
                ElseIf Consign.Length = 3 Then
                    Consign = Consign & "         "
                ElseIf Consign.Length = 4 Then
                    Consign = Consign & "        "
                ElseIf Consign.Length = 5 Then
                    Consign = Consign & "       "
                ElseIf Consign.Length = 6 Then
                    Consign = Consign & "      "
                ElseIf Consign.Length = 7 Then
                    Consign = Consign & "     "
                ElseIf Consign.Length = 8 Then
                    Consign = Consign & "    "
                ElseIf Consign.Length = 9 Then
                    Consign = Consign & "   "
                ElseIf Consign.Length = 10 Then
                    Consign = Consign & "  "
                ElseIf Consign.Length = 11 Then
                    Consign = Consign & " "
                ElseIf Consign.Length = 12 Then
                    Consign = Consign
                End If
                Return Consign
            End If
        Next

        If Consign.Length = 0 Then '*******if consign contain only NUMERIC This Will Excute
            Consign = "000000000000" & Consign
        ElseIf Consign.Length = 1 Then
            Consign = "00000000000" & Consign
        ElseIf Consign.Length = 2 Then
            Consign = "0000000000" & Consign
        ElseIf Consign.Length = 3 Then
            Consign = "000000000" & Consign
        ElseIf Consign.Length = 4 Then
            Consign = "00000000" & Consign
        ElseIf Consign.Length = 5 Then
            Consign = "0000000" & Consign
        ElseIf Consign.Length = 6 Then
            Consign = "000000" & Consign
        ElseIf Consign.Length = 7 Then
            Consign = "00000" & Consign
        ElseIf Consign.Length = 8 Then
            Consign = "0000" & Consign
        ElseIf Consign.Length = 9 Then
            Consign = "000" & Consign
        ElseIf Consign.Length = 10 Then
            Consign = "00" & Consign
        ElseIf Consign.Length = 11 Then
            Consign = "0" & Consign
        ElseIf Consign.Length = 12 Then
            Consign = Consign
        End If

        Return Consign
    End Function

    Public Function ConsignmentIDMultiPartNumber(ByVal pallno As String) As String
        If pallno < 10 Then
            pallno = "0" & pallno
        ElseIf 100 > pallno > 9 Then
            pallno = pallno
        End If
        Return pallno
    End Function

    Public Function WeightValue1(ByVal Weight As String) As String
        Try
            Dim weight1() As String = Weight.Split(".")
            Dim weight2 As String = weight1(0)
            Dim weight3 As String = ""
            Dim weight4 As String = ""
            Try
                weight3 = weight1(1)
            Catch ex As Exception
            End Try

            If weight2.Length = 0 Then
                weight2 = "00000"
            ElseIf weight2.Length = 1 Then
                weight2 = "0000" & weight2
            ElseIf weight2.Length = 2 Then
                weight2 = "000" & weight2
            ElseIf weight2.Length = 3 Then
                weight2 = "00" & weight2
            ElseIf weight2.Length = 4 Then
                weight2 = "0" & weight2
            ElseIf weight2.Length = 5 Then
                weight2 = weight2
            End If
            If weight3.Length = 0 Then
                weight4 = "000"
            ElseIf weight3.Length = 1 Then
                weight4 = weight3 & "00"
            ElseIf weight3.Length = 2 Then
                weight4 = weight3 & "0"
            ElseIf weight3.Length = 3 Then
                weight4 = weight3
            ElseIf weight3.Length > 3 Then
                For i As Integer = 0 To 3
                    weight4 = weight3(i)
                Next
            End If
            weight2 = weight2 & weight4

            Return weight2

        Catch ex As Exception
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>NewZland</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try


    End Function

    Public Function DestinationCode1(ByVal Destination As String) As String
        If Destination.Length = 0 Then
            Destination = Destination & "    "
        ElseIf Destination.Length = 1 Then
            Destination = Destination & "   "
        ElseIf Destination.Length = 2 Then
            Destination = Destination & "  "
        ElseIf Destination.Length = 3 Then
            Destination = Destination & " "
        ElseIf Destination.Length = 4 Then
            Destination = Destination
        End If
        Return Destination
    End Function

    Public Function CustumerNumber1(ByVal CustumerUniqueNumber As String) As String
        If CustumerUniqueNumber.Length = 0 Then
            CustumerUniqueNumber = CustumerUniqueNumber & "        "
        ElseIf CustumerUniqueNumber.Length = 1 Then
            CustumerUniqueNumber = CustumerUniqueNumber & "       "
        ElseIf CustumerUniqueNumber.Length = 2 Then
            CustumerUniqueNumber = CustumerUniqueNumber & "      "
        ElseIf CustumerUniqueNumber.Length = 3 Then
            CustumerUniqueNumber = CustumerUniqueNumber & "     "
        ElseIf CustumerUniqueNumber.Length = 4 Then
            CustumerUniqueNumber = CustumerUniqueNumber & "    "
        ElseIf CustumerUniqueNumber.Length = 5 Then
            CustumerUniqueNumber = CustumerUniqueNumber & "   "
        ElseIf CustumerUniqueNumber.Length = 6 Then
            CustumerUniqueNumber = CustumerUniqueNumber & "  "
        ElseIf CustumerUniqueNumber.Length = 7 Then
            CustumerUniqueNumber = CustumerUniqueNumber & " "
        ElseIf CustumerUniqueNumber.Length = 8 Then
            CustumerUniqueNumber = CustumerUniqueNumber
        End If
        Return CustumerUniqueNumber
    End Function

    'Public Function PrimeWeightvalue(ByVal i As Integer) As Integer 'Dynamic prime factors method
    '    Dim wi As Integer = 0
    '    If i = 1 Then
    '        wi = 131
    '    ElseIf i = 2 Then
    '        wi = 137
    '    ElseIf i = 3 Then
    '        wi = 139
    '    ElseIf i = 4 Then
    '        wi = 149
    '    ElseIf i = 5 Then
    '        wi = 151
    '    ElseIf i = 6 Then
    '        wi = 157
    '    ElseIf i = 7 Then
    '        wi = 163
    '    ElseIf i = 8 Then
    '        wi = 167
    '    ElseIf i = 9 Then
    '        wi = 173
    '    ElseIf i = 10 Then
    '        wi = 179
    '    ElseIf i = 11 Then
    '        wi = 181
    '    ElseIf i = 12 Then
    '        wi = 191
    '    ElseIf i = 13 Then
    '        wi = 193
    '    ElseIf i = 14 Then
    '        wi = 197
    '    ElseIf i = 15 Then
    '        wi = 199
    '    ElseIf i = 16 Then
    '        wi = 211
    '    ElseIf i = 17 Then
    '        wi = 223
    '    ElseIf i = 18 Then
    '        wi = 227
    '    ElseIf i = 19 Then
    '        wi = 229
    '    ElseIf i = 20 Then
    '        wi = 233
    '    ElseIf i = 21 Then
    '        wi = 239
    '    ElseIf i = 22 Then
    '        wi = 241
    '    ElseIf i = 23 Then
    '        wi = 251
    '    ElseIf i = 24 Then
    '        wi = 257
    '    ElseIf i = 25 Then
    '        wi = 263
    '    ElseIf i = 26 Then
    '        wi = 269
    '    ElseIf i = 27 Then
    '        wi = 271
    '    ElseIf i = 28 Then
    '        wi = 277
    '    ElseIf i = 29 Then
    '        wi = 281
    '    ElseIf i = 30 Then
    '        wi = 283
    '    ElseIf i = 31 Then
    '        wi = 293
    '    ElseIf i = 32 Then
    '        wi = 307
    '    ElseIf i = 33 Then
    '        wi = 311
    '    ElseIf i = 34 Then
    '        wi = 313
    '    ElseIf i = 35 Then
    '        wi = 317
    '    ElseIf i = 36 Then
    '        wi = 331
    '    ElseIf i = 37 Then
    '        wi = 337
    '    ElseIf i = 38 Then
    '        wi = 347
    '    ElseIf i = 39 Then
    '        wi = 349
    '    ElseIf i = 40 Then
    '        wi = 353
    '    ElseIf i = 41 Then
    '        wi = 359
    '    ElseIf i = 42 Then
    '        wi = 367
    '    ElseIf i = 43 Then
    '        wi = 373
    '    ElseIf i = 44 Then
    '        wi = 379
    '    ElseIf i = 45 Then
    '        wi = 383
    '    ElseIf i = 46 Then
    '        wi = 389
    '    ElseIf i = 47 Then
    '        wi = 397
    '    ElseIf i = 48 Then
    '        wi = 401
    '    ElseIf i = 49 Then
    '        wi = 409
    '    ElseIf i = 50 Then
    '        wi = 419
    '    ElseIf i = 51 Then
    '        wi = 421
    '    ElseIf i = 52 Then
    '        wi = 431
    '    ElseIf i = 53 Then
    '        wi = 433
    '    ElseIf i = 54 Then
    '        wi = 439
    '    ElseIf i = 55 Then
    '        wi = 443
    '    ElseIf i = 56 Then
    '        wi = 449
    '    ElseIf i = 57 Then
    '        wi = 457
    '    ElseIf i = 58 Then
    '        wi = 461
    '    ElseIf i = 59 Then
    '        wi = 463
    '    ElseIf i = 60 Then
    '        wi = 467
    '    ElseIf i = 61 Then
    '        wi = 479
    '    ElseIf i = 62 Then
    '        wi = 487
    '    ElseIf i = 63 Then
    '        wi = 491
    '    ElseIf i = 64 Then
    '        wi = 499
    '    ElseIf i = 65 Then
    '        wi = 503
    '    ElseIf i = 66 Then
    '        wi = 509
    '    ElseIf i = 67 Then
    '        wi = 521
    '    ElseIf i = 68 Then
    '        wi = 523
    '    ElseIf i = 69 Then
    '        wi = 541
    '    ElseIf i = 70 Then
    '        wi = 547
    '    ElseIf i = 71 Then
    '        wi = 557
    '    ElseIf i = 72 Then
    '        wi = 563
    '    ElseIf i = 73 Then
    '        wi = 569
    '    ElseIf i = 74 Then
    '        wi = 571
    '    ElseIf i = 75 Then
    '        wi = 577
    '    ElseIf i = 76 Then
    '        wi = 587
    '    ElseIf i = 77 Then
    '        wi = 593
    '    ElseIf i = 78 Then
    '        wi = 599
    '    ElseIf i = 79 Then
    '        wi = 601
    '    ElseIf i = 80 Then
    '        wi = 607
    '    ElseIf i = 81 Then
    '        wi = 613
    '    ElseIf i = 82 Then
    '        wi = 617
    '    ElseIf i = 83 Then
    '        wi = 619
    '    ElseIf i = 84 Then
    '        wi = 631
    '    ElseIf i = 85 Then
    '        wi = 641
    '    ElseIf i = 86 Then
    '        wi = 643
    '    ElseIf i = 87 Then
    '        wi = 647
    '    ElseIf i = 88 Then
    '        wi = 653
    '    ElseIf i = 89 Then
    '        wi = 659
    '    ElseIf i = 90 Then
    '        wi = 661
    '    ElseIf i = 91 Then
    '        wi = 673
    '    ElseIf i = 92 Then
    '        wi = 677
    '    ElseIf i = 93 Then
    '        wi = 683
    '    ElseIf i = 94 Then
    '        wi = 691
    '    ElseIf i = 95 Then
    '        wi = 701
    '    ElseIf i = 96 Then
    '        wi = 709
    '    ElseIf i = 97 Then
    '        wi = 719
    '    ElseIf i = 98 Then
    '        wi = 727
    '    ElseIf i = 99 Then
    '        wi = 733
    '    ElseIf i = 100 Then
    '        wi = 739
    '    End If
    '    Return wi
    'End Function

    Public Function addquery(query As String) As [String]
        Try
            Dim strpath As [String] = ""
            strpath = "{0}\LogFile\1.txt"
            strpath = [String].Format(strpath, System.Web.HttpContext.Current.Server.MapPath("~"))
            Dim FILE_NAME As String = (strpath)
            Dim objWriter As New System.IO.StreamWriter(FILE_NAME, True)
            objWriter.WriteLine(System.Environment.NewLine + "************************************************************************" + System.Environment.NewLine + query)
            objWriter.Close()
            ' MsgBox(ex.Message)
        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function ManifestNewZealand(ByRef sXml As String, ByVal tar As String) As String
        Dim myXml As XmlDocument
        Dim strXML As String = Nothing
        Dim CstrXML As String = Nothing
        Dim strResultXML As String = ""
        Dim strReferenceNo As String = ""
        Dim strNEW As String = ""
        Dim padNo As Int32 = 0
        Dim dq As [String] = """"
        myXml = New System.Xml.XmlDocument
        myXml.LoadXml(sXml)
        Dim result As String = ""
        Dim strlinewt As String = ""
        Dim dblVolume As Decimal = 0.0
        Dim dblLength As Decimal = 0.0
        Dim dblWidth As Decimal = 0.0
        Dim dblHeight As Decimal = 0.0
        Dim Volume As String = ""
        Dim Length As String = ""
        Dim Width As String = ""
        Dim Height As String = ""
        Dim VCheckSum As Integer = 0
        Dim VCheckSum1 As Integer = 0
        Dim RecordCheckSum As String = ""

        Try
            strReferenceNo = "C" & System.DateTime.Now.ToString("yyMMDDs")
            strReferenceNo = strReferenceNo & ".TXT"
            Dim shipmentlist As XmlNodeList = myXml.SelectNodes("/EODRequest/ShipmentDetails")
            '*********************************************************************
            strXML = strXML & "CM  " 'Transaction Type
            strXML = strXML & "0002" 'Transaction Version
            strXML = strXML & "EX  " 'Software Module
            strXML = strXML & "0000" 'Software Module Version
            Dim DataCaptureCompany As String = CarrierCode(myXml.GetElementsByTagName("Carrier")(0).InnerText)
            strXML = strXML & DataCaptureCompany & "   "
            strXML = strXML & "CUST" 'Data Capture Device Type
            Dim CustomerNumber As String = myXml.GetElementsByTagName("AccountNo")(0).InnerText
            If CustomerNumber.Length > 12 Then
            ElseIf CustomerNumber.Length = 12 Or CustomerNumber.Length < 12 Then
                padNo = 0
                padNo = 12 - CustomerNumber.Length
                strXML = strXML & CustomerNumber & strNEW.PadRight(padNo, " "c)
            End If
            '**************************************************************************
            For n As Integer = 0 To shipmentlist.Count - 1
                Dim PackCount As Integer = shipmentlist(n).SelectSingleNode("PackageCount").InnerText
                For j As Integer = 0 To PackCount - 1
                    addquery("**************    NewZealand Shipment - " & n & "**************")
                    Dim packlist As XmlNodeList = shipmentlist(n).SelectNodes("Packagedetails")

                    CstrXML = CstrXML & strXML & "  " 'Record Type
                    CstrXML = CstrXML & System.DateTime.Now.ToString("yyyyMMdd") 'Audit Date
                    CstrXML = CstrXML & System.DateTime.Now.ToString("HHmmssff") 'Audit Time
                    If CustomerNumber.Length > 8 Then
                    ElseIf CustomerNumber.Length = 8 Or CustomerNumber.Length < 8 Then
                        padNo = 0
                        padNo = 8 - CustomerNumber.Length
                        CstrXML = CstrXML & CustomerNumber & strNEW.PadRight(padNo, " "c)
                    End If
                    'CstrXML = CstrXML & CustomerNumber
                    CstrXML = CstrXML & "CU"
                    CstrXML = CstrXML & "  " 'Consignment ID 2

                    Dim ConsignmentIDReference As String = packlist(j).SelectSingleNode("TrackingNo").InnerText
                    If ConsignmentIDReference = "" Then
                        CstrXML = CstrXML & ConsignmentIDReference.PadRight(20, " "c)
                    Else
                        If ConsignmentIDReference.Length > 20 Then 'Or ConsignmentIDReference.Length < 20 Then
                        Else
                            padNo = 0
                            padNo = 20 - ConsignmentIDReference.Length
                            CstrXML = CstrXML & ConsignmentIDReference & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & DataCaptureCompany & "   "

                    If CustomerNumber.Length > 8 Then
                    ElseIf CustomerNumber.Length = 8 Or CustomerNumber.Length < 8 Then
                        padNo = 0
                        padNo = 8 - CustomerNumber.Length
                        CstrXML = CstrXML & CustomerNumber & strNEW.PadRight(padNo, " "c)
                    End If
                    Dim ConsignmentReferenceId As String = ""
                    Dim MServiceCode As String = shipmentlist(n).SelectSingleNode("ServiceType").InnerText
                    If MServiceCode.ToUpper = "E10" Or MServiceCode.ToUpper = "E11" Or MServiceCode.ToUpper = "E20" Or MServiceCode.ToUpper = "E25B" Then
                        CstrXML = CstrXML & "98" 'Consignment ID 6
                    ElseIf MServiceCode.ToUpper = "E40" Or MServiceCode.ToUpper = "E50" Or MServiceCode.ToUpper = "E60" Or MServiceCode.ToUpper = "PP" Or MServiceCode.ToUpper = "DP" Then
                        CstrXML = CstrXML & "99" 'Consignment ID 6
                    Else
                        CstrXML = CstrXML & "01" 'Consignment ID 6
                    End If
                    'CstrXML = CstrXML & "01"
                    Dim itemNumber As String = packlist(j).SelectSingleNode("ItemNo").InnerText
                    If Convert.ToInt32(itemNumber) < 10 Then
                        itemNumber = "0" & Convert.ToInt32(itemNumber)
                    ElseIf 9 > Convert.ToInt32(itemNumber) < 100 Then
                        itemNumber = Convert.ToInt32(itemNumber)
                    End If
                    CstrXML = CstrXML & itemNumber
                    Dim totalconsignments As Integer = shipmentlist(n).SelectSingleNode("PackageCount").InnerText
                    If totalconsignments > 9999 Then
                    Else
                        padNo = 0
                        padNo = 4 - totalconsignments.ToString.Length
                        CstrXML = CstrXML & strNEW.PadLeft(padNo, "0"c) & totalconsignments
                    End If
                    CstrXML = CstrXML & "  " 'Multiple Parts Indicator
                    CstrXML = CstrXML & "  " 'Action – Hold for Approval
                    CstrXML = CstrXML & "        " 'Authorization Queue ID
                    CstrXML = CstrXML & "  " 'Action – Book Courier
                    CstrXML = CstrXML & "  " 'Action - Generate Labels
                    CstrXML = CstrXML & "    " 'Charge To Type
                    CstrXML = CstrXML & "                    " 'Charge To ID
                    Dim ConsignmentDate As String = myXml.GetElementsByTagName("ShipDate")(0).InnerText
                    ConsignmentDate = ConsignmentDate.Replace("-", "")
                    CstrXML = CstrXML & ConsignmentDate
                    CstrXML = CstrXML & "    " 'Consignment Pickup
                    CstrXML = CstrXML & System.DateTime.Now.ToString("HHmm") 'Consignment Time From
                    CstrXML = CstrXML & System.DateTime.Now.ToString("HHmm") 'Consignment Time To

                    Dim strShipFromContact As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromContact").InnerText
                    If strShipFromContact = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipFromContact.Length > 40 Then
                            strShipFromContact = strShipFromContact.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipFromContact.Length
                            CstrXML = CstrXML & strShipFromContact & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipFromContact.Length
                            ' MyXML.GetElementsByTagName("ShipToContact")[0].InnerText;
                            CstrXML = CstrXML & strShipFromContact & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    Dim strShipFromPhone As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromPhoneNo").InnerText
                    If strShipFromPhone = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(14, " "c)
                    Else
                        If strShipFromPhone.Length > 14 Then
                            strShipFromPhone = strShipFromPhone.Substring(0, 13)
                            padNo = 0
                            padNo = 14 - strShipFromPhone.Length
                            CstrXML = CstrXML & strShipFromPhone & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 14 - strShipFromPhone.Length
                            CstrXML = CstrXML & strShipFromPhone & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "              " 'Pickup Mobile
                    CstrXML = CstrXML & "  " 'Confirm Pickup Indicator
                    CstrXML = CstrXML & "??    " 'Pickup Street Number
                    '********************************************************************************
                    Dim strShipFromCompany As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromCompanyName").InnerText
                    If strShipFromCompany = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipFromCompany.Length > 40 Then
                            strShipFromCompany = strShipFromCompany.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipFromCompany.Length
                            CstrXML = CstrXML & strShipFromCompany & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipFromCompany.Length
                            CstrXML = CstrXML & strShipFromCompany & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "CO"

                    Dim strShipFromAddressLine1 As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromAddressLine1").InnerText
                    If strShipFromAddressLine1 = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipFromAddressLine1.Length > 40 Then
                            strShipFromAddressLine1 = strShipFromAddressLine1.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipFromAddressLine1.Length
                            CstrXML = CstrXML & strShipFromAddressLine1 & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipFromAddressLine1.Length
                            CstrXML = CstrXML & strShipFromAddressLine1 & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "ST"

                    Dim strShipFromCity As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromCity").InnerText
                    If strShipFromCity = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipFromCity.Length > 40 Then
                            strShipFromCity = strShipFromCity.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipFromCity.Length
                            CstrXML = CstrXML & strShipFromCity & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipFromCity.Length
                            CstrXML = CstrXML & strShipFromCity & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "CI"



                    Dim strShipFromCountry As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromCountry").InnerText
                    If strShipFromCountry = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipFromCountry.Length > 40 Then
                            strShipFromCountry = strShipFromCountry.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipFromCountry.Length
                            CstrXML = CstrXML & strShipFromCountry & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipFromCountry.Length
                            CstrXML = CstrXML & strShipFromCountry & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "CY"

                    Dim strShipFromZipCode As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromZipCode").InnerText
                    If strShipFromZipCode = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipFromZipCode.Length > 40 Then
                            strShipFromZipCode = strShipFromZipCode.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipFromZipCode.Length
                            CstrXML = CstrXML & strShipFromZipCode & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipFromZipCode.Length
                            CstrXML = CstrXML & strShipFromZipCode & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "PC"

                    Dim strShipFromState As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromState").InnerText
                    If strShipFromState = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipFromState.Length > 40 Then
                            strShipFromState = strShipFromState.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipFromState.Length
                            CstrXML = CstrXML & strShipFromState & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipFromState.Length
                            CstrXML = CstrXML & strShipFromState & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "SA"
                    '*****************************************************************************************************
                    Dim strShipToContact As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToContact").InnerText
                    If strShipToContact = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipToContact.Length > 40 Then
                            strShipToContact = strShipToContact.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipToContact.Length
                            CstrXML = CstrXML & strShipToContact & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipToContact.Length
                            ' MyXML.GetElementsByTagName("ShipToContact")[0].InnerText;
                            CstrXML = CstrXML & strShipToContact & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "??    " 'Delivery Street Number
                    Dim strShipToCompany As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToCompanyName").InnerText
                    If strShipToCompany = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipToCompany.Length > 40 Then
                            strShipToCompany = strShipToCompany.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipToCompany.Length
                            CstrXML = CstrXML & strShipToCompany & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipToCompany.Length
                            CstrXML = CstrXML & strShipToCompany & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "CO"

                    Dim strShipToAddressLine1 As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToAddressLine1").InnerText
                    If strShipToAddressLine1 = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipToAddressLine1.Length > 40 Then
                            strShipToAddressLine1 = strShipToAddressLine1.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipToAddressLine1.Length
                            CstrXML = CstrXML & strShipToAddressLine1 & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipToAddressLine1.Length
                            CstrXML = CstrXML & strShipToAddressLine1 & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "ST"

                    Dim strShipToCity As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToState").InnerText
                    If strShipToCity = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipToCity.Length > 40 Then
                            strShipToCity = strShipToCity.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipToCity.Length
                            CstrXML = CstrXML & strShipToCity & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipToCity.Length
                            CstrXML = CstrXML & strShipToCity & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "SA"



                    Dim strShipToCountry As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToCountry").InnerText
                    If strShipToCountry = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipToCountry.Length > 40 Then
                            strShipToCountry = strShipToCountry.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipToCountry.Length
                            CstrXML = CstrXML & strShipToCountry & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipToCountry.Length
                            CstrXML = CstrXML & strShipToCountry & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "CY"

                    Dim strShipToZipCode As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToZipCode").InnerText
                    If strShipToZipCode = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipToZipCode.Length > 40 Then
                            strShipToZipCode = strShipToZipCode.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipToZipCode.Length
                            CstrXML = CstrXML & strShipToZipCode & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipToZipCode.Length
                            CstrXML = CstrXML & strShipToZipCode & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "PC"

                    Dim strShipToState As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToCity").InnerText
                    If strShipToState = "" Then
                        CstrXML = CstrXML & strNEW.PadRight(40, " "c)
                    Else
                        If strShipToState.Length > 40 Then
                            strShipToState = strShipToState.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strShipToState.Length
                            CstrXML = CstrXML & strShipToState & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strShipToState.Length
                            CstrXML = CstrXML & strShipToState & strNEW.PadRight(padNo, " "c)
                        End If
                    End If
                    CstrXML = CstrXML & "CI"

                    CstrXML = CstrXML & strNEW.PadRight(20, " "c) 'Operational Sort Key 1,Operational Sort Key Type 1,Operational Sort Key 2,Operational Sort Key Type 2

                    CstrXML = CstrXML & "C " 'Rating Origin Type
                    Try
                        Dim RatingOriginCode As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromState").InnerText 'myXml.GetElementsByTagName("OriginCode")(0).InnerText '
                        If RatingOriginCode = "" Then
                            CstrXML = CstrXML & strNEW.PadRight(8, " "c)
                        Else
                            If RatingOriginCode.Length > 8 Then
                                RatingOriginCode = RatingOriginCode.Substring(0, 7)
                                padNo = 0
                                padNo = 8 - RatingOriginCode.Length
                                CstrXML = CstrXML & RatingOriginCode & strNEW.PadRight(padNo, " "c)
                            Else
                                padNo = 0
                                padNo = 8 - RatingOriginCode.Length
                                CstrXML = CstrXML & RatingOriginCode & strNEW.PadRight(padNo, " "c)
                            End If
                        End If
                    Catch ex As Exception
                    End Try

                    CstrXML = CstrXML & "C " 'Rating Destination Type
                    Try
                        'Dim RatingDestinationCode As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToState").InnerText ' myXml.GetElementsByTagName("DestinationCode")(0).InnerText '
                        Dim RatingDestinationCode As String = shipmentlist(n).SelectSingleNode("DestinationCode").InnerText ' myXml.GetElementsByTagName("DestinationCode")(0).InnerText '
                        If RatingDestinationCode = "" Then
                            CstrXML = CstrXML & strNEW.PadRight(8, " "c)
                        Else
                            If RatingDestinationCode.Length > 8 Then
                                RatingDestinationCode = RatingDestinationCode.Substring(0, 7)
                                padNo = 0
                                padNo = 8 - RatingDestinationCode.Length
                                CstrXML = CstrXML & RatingDestinationCode & strNEW.PadRight(padNo, " "c)
                            Else
                                padNo = 0
                                padNo = 8 - RatingDestinationCode.Length
                                CstrXML = CstrXML & RatingDestinationCode & strNEW.PadRight(padNo, " "c)
                            End If
                        End If
                    Catch ex As Exception
                    End Try

                    'Dim strLINEWEIGHT As Decimal = 0.0
                    ''strLINEWEIGHT = Convert.ToDouble(packlist(j).SelectSingleNode("WeightValue").InnerText.ToString())
                    'Dim strweightid As String = packlist(j).SelectSingleNode("WeightUnits").InnerText
                    'If strweightid = "LBS" Then
                    '    strLINEWEIGHT = strLINEWEIGHT * 0.45359237
                    'Else
                    '    strLINEWEIGHT = Convert.ToDouble(packlist(j).SelectSingleNode("WeightValue").InnerText.ToString())
                    'End If
                    'strLINEWEIGHT = Math.Round(strLINEWEIGHT, 3)
                    'strlinewt = strLINEWEIGHT
                    'Dim strline1 As String = ""
                    'Dim strline2 As String = ""
                    'Dim strlineInfo() As String = Nothing
                    'If strlinewt.Contains(".") Then
                    '    strlineInfo = strlinewt.Split(".")
                    '    strline1 = strlineInfo(0)
                    '    'strline2 = strlineInfo(1)
                    '    If strlineInfo(1).Length = 1 Then
                    '        strline2 = strlineInfo(1) & "00"
                    '    ElseIf strlineInfo(1).Length = 2 Then
                    '        strline2 = strlineInfo(1) & "0"
                    '    ElseIf strlineInfo(1).Length = 3 Then
                    '        strline2 = strlineInfo(1)
                    '    End If
                    '    If strlineInfo(0).Length = 1 Then
                    '        strline1 = "0000" & strlineInfo(0)
                    '    ElseIf strlineInfo(0).Length = 2 Then
                    '        strline1 = "000" & strlineInfo(0)
                    '    ElseIf strlineInfo(0).Length = 3 Then
                    '        strline1 = "00" & strlineInfo(0)
                    '    ElseIf strlineInfo(0).Length = 4 Then
                    '        strline1 = "0" & strlineInfo(0)
                    '    ElseIf strlineInfo(0).Length = 5 Then
                    '        strline1 = strlineInfo(0)
                    '    ElseIf strlineInfo(0).Length = 0 Then
                    '        strline1 = "00000"
                    '    Else
                    '    End If
                    '    strline1 = strline1 & strline2
                    'Else
                    '    If strlinewt.Length = 0 Then
                    '        strline1 = "00000000"
                    '    ElseIf strlinewt.Length = 1 Then
                    '        strline1 = "0000" & strlinewt & "000"
                    '    ElseIf strlinewt.Length = 2 Then
                    '        strline1 = "000" & strlinewt & "000"
                    '    ElseIf strlinewt.Length = 3 Then
                    '        strline1 = "00" & strlinewt & "000"
                    '    ElseIf strlinewt.Length = 4 Then
                    '        strline1 = "0" & strlinewt & "000"
                    '    ElseIf strlinewt.Length = 5 Then
                    '        strline1 = strlinewt & "000"
                    '    End If
                    'End If
                    'CstrXML = CstrXML & strline1
                    '******************Adding condition to send customer provided volume****************
                    Dim CustomerProvidedVolumeCheck As String = ""
                    Try
                        CustomerProvidedVolumeCheck = myXml.GetElementsByTagName("CustomerProvidedVolumeCheck")(0).InnerText
                    Catch ex As Exception

                    End Try
                    Try
                        If CustomerProvidedVolumeCheck.ToUpper().Trim() = "TRUE" Then
                            CstrXML = CstrXML & "00000000"
                        Else
                            Dim strLINEWEIGHT As Decimal = 0.0
                            'strLINEWEIGHT = Convert.ToDouble(packlist(j).SelectSingleNode("WeightValue").InnerText.ToString())
                            Dim strweightid As String = packlist(j).SelectSingleNode("WeightUnits").InnerText
                            If strweightid = "LBS" Then
                                strLINEWEIGHT = strLINEWEIGHT * 0.45359237
                            Else
                                strLINEWEIGHT = Convert.ToDouble(packlist(j).SelectSingleNode("WeightValue").InnerText.ToString())
                            End If
                            strLINEWEIGHT = Math.Round(strLINEWEIGHT, 3)
                            strlinewt = strLINEWEIGHT
                            Dim strline1 As String = ""
                            Dim strline2 As String = ""
                            Dim strlineInfo() As String = Nothing
                            If strlinewt.Contains(".") Then
                                strlineInfo = strlinewt.Split(".")
                                strline1 = strlineInfo(0)
                                'strline2 = strlineInfo(1)
                                If strlineInfo(1).Length = 1 Then
                                    strline2 = strlineInfo(1) & "00"
                                ElseIf strlineInfo(1).Length = 2 Then
                                    strline2 = strlineInfo(1) & "0"
                                ElseIf strlineInfo(1).Length = 3 Then
                                    strline2 = strlineInfo(1)
                                End If
                                If strlineInfo(0).Length = 1 Then
                                    strline1 = "0000" & strlineInfo(0)
                                ElseIf strlineInfo(0).Length = 2 Then
                                    strline1 = "000" & strlineInfo(0)
                                ElseIf strlineInfo(0).Length = 3 Then
                                    strline1 = "00" & strlineInfo(0)
                                ElseIf strlineInfo(0).Length = 4 Then
                                    strline1 = "0" & strlineInfo(0)
                                ElseIf strlineInfo(0).Length = 5 Then
                                    strline1 = strlineInfo(0)
                                ElseIf strlineInfo(0).Length = 0 Then
                                    strline1 = "00000"
                                Else
                                End If
                                strline1 = strline1 & strline2
                            Else
                                If strlinewt.Length = 0 Then
                                    strline1 = "00000000"
                                ElseIf strlinewt.Length = 1 Then
                                    strline1 = "0000" & strlinewt & "000"
                                ElseIf strlinewt.Length = 2 Then
                                    strline1 = "000" & strlinewt & "000"
                                ElseIf strlinewt.Length = 3 Then
                                    strline1 = "00" & strlinewt & "000"
                                ElseIf strlinewt.Length = 4 Then
                                    strline1 = "0" & strlinewt & "000"
                                ElseIf strlinewt.Length = 5 Then
                                    strline1 = strlinewt & "000"
                                End If
                            End If
                            CstrXML = CstrXML & strline1
                        End If
                    Catch ex As Exception

                    End Try
                    If CustomerProvidedVolumeCheck.ToUpper().Trim() = "TRUE" Then
                        Try
                            Dim strdimensionid As String = packlist(j).SelectSingleNode("DimensionUnit").InnerText
                            If strdimensionid = "Inches" Then
                                dblVolume = 0.0
                                dblLength = 0.0
                                dblWidth = 0.0
                                dblHeight = 0.0
                                'dblVolume = packlist(j).SelectSingleNode("VolumeValue").InnerText * 2.54
                                dblLength = packlist(j).SelectSingleNode("Length").InnerText * 0.0254
                                dblWidth = packlist(j).SelectSingleNode("Width").InnerText * 0.0254
                                dblHeight = packlist(j).SelectSingleNode("Height").InnerText * 0.0254
                                dblLength = dblLength / 100
                                dblWidth = dblWidth / 100
                                dblHeight = dblHeight / 100
                            ElseIf strdimensionid = "CM" Then
                                dblVolume = 0.0
                                dblLength = 0.0
                                dblWidth = 0.0
                                dblHeight = 0.0
                                'dblVolume = packlist(j).SelectSingleNode("VolumeValue").InnerText
                                dblLength = packlist(j).SelectSingleNode("Length").InnerText
                                dblWidth = packlist(j).SelectSingleNode("Width").InnerText
                                dblHeight = packlist(j).SelectSingleNode("Height").InnerText
                                dblLength = dblLength / 100
                                dblWidth = dblWidth / 100
                                dblHeight = dblHeight / 100
                            End If
                            If dblLength = 0.0 Or dblWidth = 0.0 Or dblHeight = 0.0 Then
                                Length = "000000"
                                Width = "000000"
                                Height = "000000"
                                Volume = "00000000"
                                CstrXML = CstrXML & Length
                                CstrXML = CstrXML & Width
                                CstrXML = CstrXML & Height
                                ' CstrXML = CstrXML & Volume
                            Else
                                ' Dim strCubicVolume As Decimal = dblLength * dblHeight * dblWidth
                                'strCubicVolume = strCubicVolume / 1000000   ' to convert cm to metres
                                'strCubicVolume = Math.Round(strCubicVolume, 4)
                                ' Dim RVolume() As String = Nothing
                                Dim RLength() As String = Nothing
                                Dim RWidth() As String = Nothing
                                Dim RHeight() As String = Nothing
                                dblLength = Math.Round(dblLength, 2)
                                Length = dblLength.ToString
                                If Length.Contains(".") Then
                                    RLength = Length.Split(".")
                                    If RLength(0).Length = 0 Then
                                        Length = "0000"
                                    ElseIf RLength(0).Length = 1 Then
                                        Length = "000" & RLength(0)
                                    ElseIf RLength(0).Length = 2 Then
                                        Length = "00" & RLength(0)
                                    ElseIf RLength(0).Length = 3 Then
                                        Length = "0" & RLength(0)
                                    ElseIf RLength(0).Length = 4 Then
                                        Length = RLength(0)
                                    End If
                                    If RLength(1).Length = 0 Then
                                        Length = Length & "00"
                                    ElseIf RLength(1).Length = 1 Then
                                        Length = Length & RLength(1) & "0"
                                    ElseIf RLength(1).Length = 2 Then
                                        Length = Length & RLength(1)
                                    End If
                                Else

                                    If Length.Length = 0 Then
                                        Length = "000000"
                                    ElseIf Length.Length = 1 Then
                                        Length = "000" & Length & "00"
                                    ElseIf Length.Length = 2 Then
                                        Length = "00" & Length & "00"
                                    ElseIf Length.Length = 3 Then
                                        Length = "0" & Length & "00"
                                    ElseIf Length.Length = 4 Then
                                        Length = Length & "00"
                                    End If
                                End If
                                CstrXML = CstrXML & Length

                                dblWidth = Math.Round(dblWidth, 2)
                                Width = dblWidth.ToString
                                If Width.Contains(".") Then
                                    RWidth = Width.Split(".")
                                    If RWidth(0).Length = 0 Then
                                        Width = "0000"
                                    ElseIf RWidth(0).Length = 1 Then
                                        Width = "000" & RWidth(0)
                                    ElseIf RWidth(0).Length = 2 Then
                                        Width = "00" & RWidth(0)
                                    ElseIf RWidth(0).Length = 3 Then
                                        Width = "0" & RWidth(0)
                                    ElseIf RWidth(0).Length = 4 Then
                                        Width = RWidth(0)
                                    End If
                                    If RWidth(1).Length = 0 Then
                                        Width = Width & "00"
                                    ElseIf RWidth(1).Length = 1 Then
                                        Width = Width & RWidth(1) & "0"
                                    ElseIf RWidth(1).Length = 2 Then
                                        Width = Width & RWidth(1)
                                    End If
                                Else
                                    If Width.Length = 0 Then
                                        Width = "000000"
                                    ElseIf Width.Length = 1 Then
                                        Width = "000" & Width & "00"
                                    ElseIf Width.Length = 2 Then
                                        Width = "00" & Width & "00"
                                    ElseIf Width.Length = 3 Then
                                        Width = "0" & Width & "00"
                                    ElseIf Width.Length = 4 Then
                                        Width = Width & "00"
                                    End If
                                End If
                                CstrXML = CstrXML & Width

                                dblHeight = Math.Round(dblHeight, 2)
                                Height = dblHeight.ToString
                                If Height.Contains(".") Then
                                    RHeight = Height.Split(".")
                                    If RHeight(0).Length = 0 Then
                                        Height = "0000"
                                    ElseIf RHeight(0).Length = 1 Then
                                        Height = "000" & RHeight(0)
                                    ElseIf RHeight(0).Length = 2 Then
                                        Height = "00" & RHeight(0)
                                    ElseIf RHeight(0).Length = 3 Then
                                        Height = "0" & RHeight(0)
                                    ElseIf RHeight(0).Length = 4 Then
                                        Height = RHeight(0)
                                    End If
                                    If RHeight(1).Length = 0 Then
                                        Height = Height & "00"
                                    ElseIf RHeight(1).Length = 1 Then
                                        Height = Height & RHeight(1) & "0"
                                    ElseIf RHeight(1).Length = 2 Then
                                        Height = Height & RHeight(1)
                                    End If
                                Else
                                    If Height.Length = 0 Then
                                        Height = "000000"
                                    ElseIf Height.Length = 1 Then
                                        Height = "000" & Height & "00"
                                    ElseIf Height.Length = 2 Then
                                        Height = "00" & Height & "00"
                                    ElseIf Height.Length = 3 Then
                                        Height = "0" & Height & "00"
                                    ElseIf Height.Length = 4 Then
                                        Height = Height & "00"
                                    End If
                                End If
                                CstrXML = CstrXML & Height


                            End If
                            Try
                                Dim VolumeValue As String = "0"
                                Try
                                    VolumeValue = packlist(j).SelectSingleNode("VolumeValue").InnerText
                                    VolumeValue = VolumeValue.ToString().Trim().Replace("M3", "").Trim()

                                Catch ex As Exception

                                End Try
                                If Double.Parse(VolumeValue) > 0 Then
                                    Dim strCubicVolume As Decimal = Double.Parse(VolumeValue)
                                    strCubicVolume = Math.Round(strCubicVolume, 4)
                                    Volume = strCubicVolume.ToString
                                    Dim RVolume() As String = Nothing
                                    If Volume.Contains(".") Then
                                        RVolume = Volume.Split(".")
                                        If RVolume(0).Length = 0 Then
                                            Volume = "0000"
                                        ElseIf RVolume(0).Length = 1 Then
                                            Volume = "000" & RVolume(0)
                                        ElseIf RVolume(0).Length = 2 Then
                                            Volume = "00" & RVolume(0)
                                        ElseIf RVolume(0).Length = 3 Then
                                            Volume = "0" & RVolume(0)
                                        ElseIf RVolume(0).Length = 4 Then
                                            Volume = RVolume(0)
                                        End If
                                        If RVolume(1).Length = 0 Then
                                            Volume = Volume & "0000"
                                        ElseIf RVolume(1).Length = 1 Then
                                            Volume = Volume & RVolume(1) & "000"
                                        ElseIf RVolume(1).Length = 2 Then
                                            Volume = Volume & RVolume(1) & "00"
                                        ElseIf RVolume(1).Length = 3 Then
                                            Volume = Volume & RVolume(1) & "0"
                                        ElseIf RVolume(1).Length = 4 Then
                                            Volume = Volume & RVolume(1)
                                        End If
                                    Else

                                        If Volume.Length = 0 Then
                                            Volume = "00000000"
                                        ElseIf Volume.Length = 1 Then
                                            Volume = "000" & Volume & "0000"
                                        ElseIf Volume.Length = 2 Then
                                            Volume = "00" & Volume & "0000"
                                        ElseIf Volume.Length = 3 Then
                                            Volume = "0" & Volume & "0000"
                                        ElseIf Volume.Length = 4 Then
                                            Volume = Volume & "0000"
                                        End If
                                    End If
                                    CstrXML = CstrXML & Volume
                                Else
                                    Volume = "00000000"
                                    CstrXML = CstrXML & Volume
                                End If

                            Catch ex As Exception
                                Volume = "00000000"
                                CstrXML = CstrXML & Volume
                            End Try
                        Catch ex1 As Exception
                            Length = "000000"
                            Width = "000000"
                            Height = "000000"
                            Volume = "00000000"
                            CstrXML = CstrXML & Length
                            CstrXML = CstrXML & Width
                            CstrXML = CstrXML & Height
                            CstrXML = CstrXML & Volume
                            'Return ex1.Message
                        End Try
                    Else
                        Try
                            Dim strdimensionid As String = packlist(j).SelectSingleNode("DimensionUnit").InnerText
                            If strdimensionid = "Inches" Then
                                dblVolume = 0.0
                                dblLength = 0.0
                                dblWidth = 0.0
                                dblHeight = 0.0
                                'dblVolume = packlist(j).SelectSingleNode("VolumeValue").InnerText * 2.54
                                dblLength = packlist(j).SelectSingleNode("Length").InnerText * 0.0254
                                dblWidth = packlist(j).SelectSingleNode("Width").InnerText * 0.0254
                                dblHeight = packlist(j).SelectSingleNode("Height").InnerText * 0.0254
                                dblLength = dblLength / 100
                                dblWidth = dblWidth / 100
                                dblHeight = dblHeight / 100
                            ElseIf strdimensionid = "CM" Then
                                dblVolume = 0.0
                                dblLength = 0.0
                                dblWidth = 0.0
                                dblHeight = 0.0
                                'dblVolume = packlist(j).SelectSingleNode("VolumeValue").InnerText
                                dblLength = packlist(j).SelectSingleNode("Length").InnerText
                                dblWidth = packlist(j).SelectSingleNode("Width").InnerText
                                dblHeight = packlist(j).SelectSingleNode("Height").InnerText
                                dblLength = dblLength / 100
                                dblWidth = dblWidth / 100
                                dblHeight = dblHeight / 100
                            End If
                            If dblLength = 0.0 Or dblWidth = 0.0 Or dblHeight = 0.0 Then
                                Length = "000000"
                                Width = "000000"
                                Height = "000000"
                                Volume = "00000000"
                                CstrXML = CstrXML & Length
                                CstrXML = CstrXML & Width
                                CstrXML = CstrXML & Height
                                CstrXML = CstrXML & Volume
                            Else
                                Dim strCubicVolume As Decimal = dblLength * dblHeight * dblWidth
                                'strCubicVolume = strCubicVolume / 1000000   ' to convert cm to metres
                                strCubicVolume = Math.Round(strCubicVolume, 4)
                                Dim RVolume() As String = Nothing
                                Dim RLength() As String = Nothing
                                Dim RWidth() As String = Nothing
                                Dim RHeight() As String = Nothing
                                dblLength = Math.Round(dblLength, 2)
                                Length = dblLength.ToString
                                If Length.Contains(".") Then
                                    RLength = Length.Split(".")
                                    If RLength(0).Length = 0 Then
                                        Length = "0000"
                                    ElseIf RLength(0).Length = 1 Then
                                        Length = "000" & RLength(0)
                                    ElseIf RLength(0).Length = 2 Then
                                        Length = "00" & RLength(0)
                                    ElseIf RLength(0).Length = 3 Then
                                        Length = "0" & RLength(0)
                                    ElseIf RLength(0).Length = 4 Then
                                        Length = RLength(0)
                                    End If
                                    If RLength(1).Length = 0 Then
                                        Length = Length & "00"
                                    ElseIf RLength(1).Length = 1 Then
                                        Length = Length & RLength(1) & "0"
                                    ElseIf RLength(1).Length = 2 Then
                                        Length = Length & RLength(1)
                                    End If
                                Else

                                    If Length.Length = 0 Then
                                        Length = "000000"
                                    ElseIf Length.Length = 1 Then
                                        Length = "000" & Length & "00"
                                    ElseIf Length.Length = 2 Then
                                        Length = "00" & Length & "00"
                                    ElseIf Length.Length = 3 Then
                                        Length = "0" & Length & "00"
                                    ElseIf Length.Length = 4 Then
                                        Length = Length & "00"
                                    End If
                                End If
                                CstrXML = CstrXML & Length

                                dblWidth = Math.Round(dblWidth, 2)
                                Width = dblWidth.ToString
                                If Width.Contains(".") Then
                                    RWidth = Width.Split(".")
                                    If RWidth(0).Length = 0 Then
                                        Width = "0000"
                                    ElseIf RWidth(0).Length = 1 Then
                                        Width = "000" & RWidth(0)
                                    ElseIf RWidth(0).Length = 2 Then
                                        Width = "00" & RWidth(0)
                                    ElseIf RWidth(0).Length = 3 Then
                                        Width = "0" & RWidth(0)
                                    ElseIf RWidth(0).Length = 4 Then
                                        Width = RWidth(0)
                                    End If
                                    If RWidth(1).Length = 0 Then
                                        Width = Width & "00"
                                    ElseIf RWidth(1).Length = 1 Then
                                        Width = Width & RWidth(1) & "0"
                                    ElseIf RWidth(1).Length = 2 Then
                                        Width = Width & RWidth(1)
                                    End If
                                Else
                                    If Width.Length = 0 Then
                                        Width = "000000"
                                    ElseIf Width.Length = 1 Then
                                        Width = "000" & Width & "00"
                                    ElseIf Width.Length = 2 Then
                                        Width = "00" & Width & "00"
                                    ElseIf Width.Length = 3 Then
                                        Width = "0" & Width & "00"
                                    ElseIf Width.Length = 4 Then
                                        Width = Width & "00"
                                    End If
                                End If
                                CstrXML = CstrXML & Width

                                dblHeight = Math.Round(dblHeight, 2)
                                Height = dblHeight.ToString
                                If Height.Contains(".") Then
                                    RHeight = Height.Split(".")
                                    If RHeight(0).Length = 0 Then
                                        Height = "0000"
                                    ElseIf RHeight(0).Length = 1 Then
                                        Height = "000" & RHeight(0)
                                    ElseIf RHeight(0).Length = 2 Then
                                        Height = "00" & RHeight(0)
                                    ElseIf RHeight(0).Length = 3 Then
                                        Height = "0" & RHeight(0)
                                    ElseIf RHeight(0).Length = 4 Then
                                        Height = RHeight(0)
                                    End If
                                    If RHeight(1).Length = 0 Then
                                        Height = Height & "00"
                                    ElseIf RHeight(1).Length = 1 Then
                                        Height = Height & RHeight(1) & "0"
                                    ElseIf RHeight(1).Length = 2 Then
                                        Height = Height & RHeight(1)
                                    End If
                                Else
                                    If Height.Length = 0 Then
                                        Height = "000000"
                                    ElseIf Height.Length = 1 Then
                                        Height = "000" & Height & "00"
                                    ElseIf Height.Length = 2 Then
                                        Height = "00" & Height & "00"
                                    ElseIf Height.Length = 3 Then
                                        Height = "0" & Height & "00"
                                    ElseIf Height.Length = 4 Then
                                        Height = Height & "00"
                                    End If
                                End If
                                CstrXML = CstrXML & Height

                                Volume = strCubicVolume.ToString
                                If Volume.Contains(".") Then
                                    RVolume = Volume.Split(".")
                                    If RVolume(0).Length = 0 Then
                                        Volume = "0000"
                                    ElseIf RVolume(0).Length = 1 Then
                                        Volume = "000" & RVolume(0)
                                    ElseIf RVolume(0).Length = 2 Then
                                        Volume = "00" & RVolume(0)
                                    ElseIf RVolume(0).Length = 3 Then
                                        Volume = "0" & RVolume(0)
                                    ElseIf RVolume(0).Length = 4 Then
                                        Volume = RVolume(0)
                                    End If
                                    If RVolume(1).Length = 0 Then
                                        Volume = Volume & "0000"
                                    ElseIf RVolume(1).Length = 1 Then
                                        Volume = Volume & RVolume(1) & "000"
                                    ElseIf RVolume(1).Length = 2 Then
                                        Volume = Volume & RVolume(1) & "00"
                                    ElseIf RVolume(1).Length = 3 Then
                                        Volume = Volume & RVolume(1) & "0"
                                    ElseIf RVolume(1).Length = 4 Then
                                        Volume = Volume & RVolume(1)
                                    End If
                                Else

                                    If Volume.Length = 0 Then
                                        Volume = "00000000"
                                    ElseIf Volume.Length = 1 Then
                                        Volume = "000" & Volume & "0000"
                                    ElseIf Volume.Length = 2 Then
                                        Volume = "00" & Volume & "0000"
                                    ElseIf Volume.Length = 3 Then
                                        Volume = "0" & Volume & "0000"
                                    ElseIf Volume.Length = 4 Then
                                        Volume = Volume & "0000"
                                    End If
                                End If
                                CstrXML = CstrXML & Volume
                            End If

                        Catch ex1 As Exception
                            Length = "000000"
                            Width = "000000"
                            Height = "000000"
                            Volume = "00000000"
                            CstrXML = CstrXML & Length
                            CstrXML = CstrXML & Width
                            CstrXML = CstrXML & Height
                            CstrXML = CstrXML & Volume
                            'Return ex1.Message
                        End Try
                    End If


                    'Dim MServiceCode As String = shipmentlist(n).SelectSingleNode("ServiceType").InnerText 'ServiceCode(shipmentlist(n).SelectSingleNode("ServiceType").InnerText)
                    If MServiceCode = "" Then
                        CstrXML = CstrXML & MServiceCode.PadRight(4, " "c)
                    Else
                        If MServiceCode.Length > 4 Then
                            MServiceCode = MServiceCode.Substring(0, 3)
                            padNo = 0
                            padNo = 4 - MServiceCode.Length
                            CstrXML = CstrXML & MServiceCode & strNEW.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 4 - MServiceCode.Length
                            CstrXML = CstrXML & MServiceCode & strNEW.PadRight(padNo, " "c)
                        End If
                    End If

                    Dim ReplacementCost As String = ""
                    CstrXML = CstrXML & ReplacementCost.PadRight(12, "0"c)
                    Dim InsuranceIndicator As String = ""
                    CstrXML = CstrXML & InsuranceIndicator.PadRight(2, " "c)
                    Dim InsuranceValue As String = ""
                    CstrXML = CstrXML & InsuranceIndicator.PadRight(12, "0"c)
                    Try
                        Dim ItemDescription As String = packlist(j).SelectSingleNode("Description").InnerText
                        If ItemDescription = "" Then
                            CstrXML = CstrXML & ItemDescription.PadRight(30, " "c)
                        Else
                            If ItemDescription.Length > 30 Then
                                ItemDescription = ItemDescription.Substring(0, 29)
                                padNo = 0
                                padNo = 30 - ItemDescription.Length
                                CstrXML = CstrXML & ItemDescription & strNEW.PadRight(padNo, " "c)
                            Else
                                padNo = 0
                                padNo = 30 - ItemDescription.Length
                                CstrXML = CstrXML & ItemDescription & strNEW.PadRight(padNo, " "c)
                            End If
                        End If
                    Catch ex As Exception
                    End Try
                    Dim CustomerProductCode As String = ""
                    CstrXML = CstrXML & CustomerProductCode.PadRight(16, " "c)
                    Dim CustomerProductCategory As String = ""
                    CstrXML = CstrXML & CustomerProductCategory.PadRight(8, " "c)
                    Dim FreightType As String = ""
                    CstrXML = CstrXML & FreightType.PadRight(4, " "c)
                    Dim FreightMovementIndicator As String = ""
                    CstrXML = CstrXML & FreightMovementIndicator.PadRight(2, " "c)
                    Dim ProofofHandling As String = ""
                    CstrXML = CstrXML & ProofofHandling.PadRight(2, " "c)
                    Dim SignatureRequired As String = "1"
                    CstrXML = CstrXML & SignatureRequired & " " 'SignatureRequired 0,1,2,3

                    Dim CostCentreCode As String = ""
                    CstrXML = CstrXML & CostCentreCode.PadRight(16, " "c)
                    Dim OrderReference1 As String = ""
                    CstrXML = CstrXML & OrderReference1.PadRight(12, " "c)
                    Dim OrderReference2 As String = ""
                    CstrXML = CstrXML & OrderReference2.PadRight(12, " "c)
                    Dim OrderReference3 As String = ""
                    CstrXML = CstrXML & OrderReference3.PadRight(12, " "c)
                    Dim PrintReferenceonLabel As String = ""
                    CstrXML = CstrXML & OrderReference3.PadRight(2, " "c)

                    Dim CustomerAuthorityCode As String = ""
                    CstrXML = CstrXML & CustomerAuthorityCode.PadRight(12, " "c)

                    Dim PrintAuthorityonLabel As String = ""
                    CstrXML = CstrXML & PrintAuthorityonLabel.PadRight(2, " "c)

                    Dim ExtraItemsAuthorization As String = ""
                    CstrXML = CstrXML & ExtraItemsAuthorization.PadRight(2, " "c)

                    Dim FileSequenceNumber As String = myXml.GetElementsByTagName("ManifestNumber")(0).InnerText
                    If FileSequenceNumber = "" Then
                        CstrXML = CstrXML & FileSequenceNumber.PadRight(12, "0"c)
                    Else
                        If FileSequenceNumber.Length > 12 Then
                            FileSequenceNumber = FileSequenceNumber.Substring(0, 11)
                            padNo = 0
                            padNo = 12 - FileSequenceNumber.Length
                            CstrXML = CstrXML & strNEW.PadRight(padNo, "0"c) & FileSequenceNumber
                        Else
                            padNo = 0
                            padNo = 12 - FileSequenceNumber.Length
                            CstrXML = CstrXML & strNEW.PadRight(padNo, "0"c) & FileSequenceNumber
                        End If
                    End If


                    Dim BillingControlIndicator As String = ""
                    CstrXML = CstrXML & BillingControlIndicator.PadRight(2, " "c)

                    Dim BillingReasonCode As String = ""
                    CstrXML = CstrXML & BillingReasonCode.PadRight(12, " "c)

                    Dim CustomerCalculatedFee As String = ""
                    Dim CustomerCalculatedFeeDecimal As String = ""
                    Try
                        CustomerCalculatedFee = shipmentlist(n).SelectSingleNode("FreightCost").InnerText
                    Catch ex As Exception
                    End Try
                    Try
                        If CustomerCalculatedFee.Trim().Contains(".") Then
                            Try
                                Dim strdecimal As String() = CustomerCalculatedFee.Split(".")
                                Try
                                    CustomerCalculatedFee = strdecimal(0).ToString()
                                Catch ex As Exception

                                End Try
                                Try
                                    If strdecimal(1).ToString().Length > 2 Then
                                        CustomerCalculatedFeeDecimal = strdecimal(1).ToString().Substring(0, 2)
                                    Else
                                        CustomerCalculatedFeeDecimal = strdecimal(1).ToString()
                                    End If

                                Catch ex As Exception

                                End Try
                            Catch ex As Exception

                            End Try
                        Else
                            CustomerCalculatedFee = CustomerCalculatedFee
                        End If
                    Catch ex As Exception

                    End Try
                    CstrXML = CstrXML & CustomerCalculatedFee.PadLeft(10, "0"c)
                    Try
                        CstrXML = CstrXML & CustomerCalculatedFeeDecimal.PadRight(2, "0"c)
                    Catch ex As Exception

                    End Try
                    Dim CustomerCalculatedGST As String = ""
                    CstrXML = CstrXML & CustomerCalculatedGST.PadRight(12, "0"c)


                    CstrXML = CstrXML & RecordCheckSum.PadRight(8, " "c)
                    'RecordCheckSum = RCheckSum(CstrXML)

                    CstrXML = CstrXML + Environment.NewLine
                Next
                VCheckSum = shipmentlist(n).SelectSingleNode("PackageCount").InnerText
                VCheckSum1 = VCheckSum1 + VCheckSum
            Next
            CstrXML = CstrXML & strXML & "VC" 'Record Type ,RecordCheckSum
            If VCheckSum1 <> 0 Then
                If VCheckSum1.ToString.Length < 13 Then
                    padNo = 0
                    padNo = 12 - VCheckSum1.ToString.Length
                    CstrXML = CstrXML & strNEW.PadLeft(padNo, "0"c) & VCheckSum1
                End If
            End If
            CstrXML = CstrXML & strNEW.PadRight(1030, " "c) & RecordCheckSum.PadRight(8, " "c)
            If CstrXML <> "" Then
                Dim spath As String = Nothing
                spath = labelpath & strReferenceNo '& ".DAT"

                '"BSE00008"
                Dim flatfilename As String = ""
                Try
                    If File.Exists(spath) Then
                        File.Delete(spath)
                    End If
                    'else
                    '{

                    Dim fs As New FileStream(spath, FileMode.Create, FileAccess.Write)
                    flatfilename = fs.Name
                    Dim s As New StreamWriter(fs)
                    s.WriteLine(CstrXML)
                    CstrXML = ""
                    s.Close()
                    ' }
                    fs.Close()
                Catch ex As Exception
                End Try

                Try

                    strResultXML = KNUploadfile(spath, myXml.GetElementsByTagName("FTPUname")(0).InnerText, myXml.GetElementsByTagName("FTPPassword")(0).InnerText, myXml.GetElementsByTagName("FTPURL")(0).InnerText, "", "")
                    Using sw1 As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw1.Write(strResultXML)
                    End Using
                    Return strResultXML
                Catch ex As Exception
                    strResultXML = ""
                    strResultXML = strResultXML & "<Response>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "<StatusMessage>"
                    strResultXML = strResultXML & ex.Message
                    strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</Response>"
                    Using sw1 As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw1.Write(strResultXML)
                    End Using
                    Return strResultXML
                End Try
            End If


        Catch ex As Exception
            strResultXML = ""
            strResultXML = strResultXML & "<Response>" + Environment.NewLine
            strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
            strResultXML = strResultXML & "<StatusMessage>"
            strResultXML = strResultXML & ex.Message
            strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
            strResultXML = strResultXML & "</Response>"
            Using sw1 As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw1.Write(strResultXML)
            End Using
            Return strResultXML
        End Try
        Return strResultXML
    End Function

    Public Function KNUploadfile(filename As String, Userid As String, Password As String, FTPURL As String, proxyurl As String, proxyport As String) As String

        Dim sErrorMsg As String = ""
        Dim strResponse As String = ""
        Dim strResultXML As String = ""
        Dim FTPURL1 As String = ""
        Dim requploadFTP As FtpWebRequest
        Try
            Dim fileInf As New FileInfo(filename)

            Dim strfilename As String = fileInf.Name



            requploadFTP = DirectCast(FtpWebRequest.Create(New Uri(FTPURL + strfilename)), FtpWebRequest)

            requploadFTP.Credentials = New NetworkCredential(Userid, Password)
            requploadFTP.KeepAlive = False  ' if any exception occured like server version etc give True
            requploadFTP.Method = WebRequestMethods.Ftp.UploadFile
            'requploadFTP.UsePassive = False
            requploadFTP.UseBinary = True

            requploadFTP.Proxy = Nothing
            ' Notify the server about the size of the uploaded file
            requploadFTP.ContentLength = fileInf.Length

            ' The buffer size is set to 2kb
            Dim buffLength As Integer = 2048
            Dim buff As Byte() = New Byte(buffLength - 1) {}
            Dim contentLen As Integer


            Dim fs As FileStream = fileInf.OpenRead()


            Try

                'ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(AddressOf CertificateValidationCallBack)
                ' ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(Function() True)
                Dim strm As Stream = requploadFTP.GetRequestStream()

                contentLen = fs.Read(buff, 0, buffLength)

                While contentLen <> 0

                    strm.Write(buff, 0, contentLen)
                    contentLen = fs.Read(buff, 0, buffLength)
                End While


                strm.Close()
                fs.Close()

                Dim ftpuploadResponse As FtpWebResponse = CType(requploadFTP.GetResponse(), FtpWebResponse)
                ftpuploadResponse = requploadFTP.GetResponse()
                Dim status As String = ftpuploadResponse.StatusDescription

                ftpuploadResponse.Close()

                Try
                    Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\ecs\response\" & "Request_FTPstatus_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(status)
                    End Using
                Catch ex As Exception
                    Using sw As New System.IO.StreamWriter(lookupfolder & "shipping\ecs\response\" & "Request_FTPstatus_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                        sw.WriteLine(status)
                    End Using
                End Try

                ' If status.StartsWith("128 File receive OK") Or status.StartsWith("226 Transfer OK") Or status.StartsWith("226 Transfer complete") Then
                If status.StartsWith("128 File receive OK") Or status.StartsWith("226") Then

                    strResultXML = ""
                    strResultXML = strResultXML & "<Response>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "<StatusMessage>EOD Processed Successfully</StatusMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</Response>"

                    Return strResultXML

                End If

            Catch ex As Exception

                strResultXML = ""
                strResultXML = strResultXML & "<Response>" + Environment.NewLine
                strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
                strResultXML = strResultXML & "<StatusMessage>"
                strResultXML = strResultXML & ex.Message
                strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
                strResultXML = strResultXML & "</Response>"
                Return strResultXML
            End Try
        Catch ex1 As Exception
            strResultXML = ""
            strResultXML = strResultXML & "<Response>" + Environment.NewLine
            strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
            strResultXML = strResultXML & "<StatusMessage>"
            strResultXML = strResultXML & ex1.Message
            strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
            strResultXML = strResultXML & "</Response>"
            Return strResultXML
        End Try
        Return ""

    End Function


    Public Function RCheckSum(ByVal check As String) As String
        Dim pad As Integer = 0
        Dim sum As Integer = 0
        Dim RcheckSumR As String = ""
        Dim Csum As String = ""
        Dim Csum1 As String = ""

        For i As Integer = 0 To check.Length - 1
            sum = Asc(check(i)) * i
        Next

        If sum.ToString.Length = "" Then
            sum = sum.ToString.PadRight(32, "0"c)
        Else
            If sum.ToString.Length > 32 Then
                sum = sum.ToString.Substring(0, 31)
                pad = 0
                pad = 32 - sum.ToString.Length
                sum = sum.ToString.PadLeft(pad, "0"c) & sum.ToString
            Else
                pad = 0
                pad = 32 - sum.ToString.Length
                sum = sum.ToString.PadLeft(pad, "0"c) & sum.ToString
            End If
        End If
        Csum = sum
        If Csum.Length < 0 Then

        End If
        Return sum
    End Function

    Public Function removespecialcharacters(ByVal strvalue As String) As String
        Dim sshipto As String = ""
        sshipto = strvalue
        sshipto = sshipto.Replace("&", "")
        sshipto = sshipto.Replace("<", "")
        sshipto = sshipto.Replace(">", "")
        sshipto = sshipto.Replace("""", "")
        sshipto = sshipto.Replace("'", "")
        sshipto = sshipto.Replace("-", "")
        sshipto = sshipto.Replace(".", "")

        Return sshipto
    End Function
End Class
