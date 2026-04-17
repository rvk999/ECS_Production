Imports System.Drawing
Imports System.IO
Imports System.Xml
Imports Microsoft.VisualBasic
Imports GenCode128
Imports System.Drawing.Imaging
Imports BarcodeLib.Barcode
Imports OnBarcode.Barcode
Imports System.Drawing.Printing
Imports System.Net

Public Class TOLL_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""

    Dim Myxml As New XmlDocument()
    Dim strTrackingNo As String = ""
    Dim ConsignmentNumber As String = ""
    Dim xlabelurl() As String = Nothing
    Dim ResultMs As String = ""
    Dim Imagedata_Tags As String = ""
    Dim label_image_byte_code As String = ""
    Public CarrierName As String = ""
    Public ImageData As String = ""
    Public CarrierlabelLength As Integer = 0

    Public Function ProcessShipment(ByVal strxml As String, ByVal tar As String) As String
        Try
            '''''''''  Bar Code Generation 
            Dim BarcodeIdentifier As String = ""
            Dim Barcodeversion As String = ""
            Dim NumericServiceCode As String = ""
            Dim ReceiverPostCode As String = ""
            Dim SenderIdentifier As String = ""     '' 6 digit prefix assigned by TOLL to uniquely identify the Sender 
            Dim ContractNumber As String = ""       '' Assigned by the sender and must be unique per consignment
            Dim ConsignmentNumber As String = ""    '' SenderIdentifier + ContractNumber
            Dim ItemSequenceNumber As String = ""

            Myxml.LoadXml(strxml)

            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim trackingno() As String = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Try
                ReDim Preserve xlabelurl(packcount - 1)
            Catch ex As Exception
            End Try

            Try
                strTrackingNo = Myxml.GetElementsByTagName("TrackingNo")(0).InnerText
            Catch ex As Exception

            End Try
            If strTrackingNo.Trim() = "" Then
                strTrackingNo = RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            End If

            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)

            Try


                Try
                    If Myxml.GetElementsByTagName("TollBarcodeVersion")(0).InnerText = "" Then
                        Barcodeversion = "6"
                    Else
                        Barcodeversion = Myxml.GetElementsByTagName("TollBarcodeVersion")(0).InnerText
                    End If
                Catch ex As Exception
                    Barcodeversion = "6"
                End Try
                Try
                    NumericServiceCode = "4"
                Catch ex As Exception

                End Try
                Try
                    ReceiverPostCode = shipTo.GetElementsByTagName("PostalCode")(0).InnerText

                Catch ex As Exception

                End Try
                Try
                    SenderIdentifier = Myxml.GetElementsByTagName("Prefix")(0).InnerText
                    If SenderIdentifier.Trim() = "" Then
                        SenderIdentifier = "738606"
                    End If
                Catch ex As Exception
                    SenderIdentifier = "738606"
                End Try
                Try
                    ConsignmentNumber = SenderIdentifier + strTrackingNo
                Catch ex As Exception

                End Try
                Try
                    BarcodeIdentifier = Barcodeversion + NumericServiceCode + ReceiverPostCode + ConsignmentNumber
                Catch ex As Exception

                End Try

            Catch ex As Exception

            End Try
            Try
                ConsignmentNumber = Myxml.GetElementsByTagName("ConsignmentNumber")(0).InnerText
            Catch ex As Exception

            End Try

            For pakcount As Integer = 0 To packcount - 1
                Try
                    Dim padNo As String = ""

                    ItemSequenceNumber = (pakcount + 1).ToString()

                    If ItemSequenceNumber = "" Then
                        ItemSequenceNumber = ItemSequenceNumber.PadLeft(3, "0"c)
                    Else
                        If ItemSequenceNumber.Length > 3 Then
                            ItemSequenceNumber = ItemSequenceNumber.Substring(0, 3)
                            padNo = 0
                            padNo = 3 - ItemSequenceNumber.Length
                            ItemSequenceNumber = ItemSequenceNumber.PadLeft(padNo, "0"c)
                        Else
                            padNo = 0
                            padNo = 3 - ItemSequenceNumber.Length

                            ItemSequenceNumber = ItemSequenceNumber.PadLeft(3, "0"c)
                        End If
                    End If
                Catch ex As Exception

                End Try
                Try
                    strTrackingNo = BarcodeIdentifier + ItemSequenceNumber
                    Try
                        trackingno(pakcount) = strTrackingNo
                    Catch ex As Exception

                    End Try
                Catch ex As Exception

                End Try
                PrintPalletLabel(strxml, strTrackingNo, pakcount, packcount, ConsignmentNumber)
            Next

            '......................Printing Documents.................................
            Try
                Dim Printfilename As String = ""
                For pakcount As Integer = 0 To packcount - 1
                    Try
                        Printfilename = labelpath & trackingno(pakcount) & ".GIF"
                        Dim bm As Image = Image.FromFile(Printfilename)
                        Dim ms_Final As New MemoryStream

                        bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)

                        Dim finalImageBytes() As Byte = ms_Final.ToArray
                        Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                        bm.Dispose()
                        ms_Final.Dispose()
                        If finalImage_base64 <> "" Then

                            Try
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

            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & trackingno(0)
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>0.00</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>0.00</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & trackingno(pc) & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>0.00</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>0.00</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                    ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next
                ResultMs = ResultMs & label_image_byte_code & vbCrLf
                ResultMs = ResultMs & Imagedata_Tags & vbCrLf
                ResultMs = ResultMs & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using
                Return ResultMs
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Return ResultMs
    End Function
    Public Function PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer, ByVal ConsignNumber As String) As String

        Dim strThrumbPath As String = ""
        Dim dblVolume As Double = 0.0
        Dim dblLength As Double = 0.0
        Dim dblWidth As Double = 0.0
        Dim dblHeight As Double = 0.0
        Dim dblQunatity As Double = 0.0
        Dim strRFFU As String = "", strQRbarcodedata As String = "", strItembarcodeformat As String = "", padNo As String = "", strITEM_SSCCbarcodeformat As String = ""
        Dim strRecNam1 As String = "", strRecNam2 As String = "", strRecAdd1 As String = "", strRecAdd2 As String = "", strRecLoc As String = "", strRecZipCode As String = ""
        Dim strAccountNo As String = "", servicename As String = "", NumericServiceCode As String = ""

        Dim strSndName1 As String = "", strSndAdd1 As String = "", strSndAdd2 As String = "", strSndPhno As String = "", strSndcity As String = ""
        Dim strSndstate As String = "", strSndZip As String = "", SplIns1 As String = "", SplIns2 As String = "", SplIns3 As String = ""


        Dim strCubicVolume As Decimal = 0.0
        Dim strCubicLength As Integer = 0
        Dim strCubicWidth As Integer = 0
        Dim strCubicHeight As Integer = 0
        Dim strCubicQty As Integer = 0

        Dim strlinewt As String = ""
        Dim strcubicvolume1 As String = ""

        Dim spath As [String]
        Dim MyXml As New XmlDocument

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        spath = labelpath
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & ".GIF"
        Dim strExportFile As String = (spath & sTrackNo & ".GIF")

        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception

        End Try
        Dim img As Bitmap

        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

        Dim bmpImage As New Bitmap(1, 1)

        Dim MySmallFont As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontTop As New Font("Arial", 44, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontDG As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(2000, 3000))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try
        MyGraphics.Clear(Color.White)

        Dim thickPen1 As Pen = New Pen(Color.Black, 4)

        Dim yellowPen As New Pen(Color.Yellow, 40)

        Dim BaseRect3 As New RectangleF(45, 20, 1900, 2940)
        Dim ArcRect3 As New RectangleF(BaseRect3.Location, New SizeF(100, 100))

        MyGraphics.DrawArc(yellowPen, ArcRect3, 180, 90)
        MyGraphics.DrawLine(yellowPen, 45 + CInt(100 / 2), 20, 45 + 1900 - CInt(100 / 2), 20)


        ArcRect3.X = BaseRect3.Right - 100
        MyGraphics.DrawArc(yellowPen, ArcRect3, 270, 90)
        MyGraphics.DrawLine(yellowPen, 45 + 1900, 20 + CInt(100 / 2), 45 + 1900, 20 + 2940 - CInt(100 / 2))

        ArcRect3.Y = BaseRect3.Bottom - 100
        MyGraphics.DrawArc(yellowPen, ArcRect3, 0, 90)
        MyGraphics.DrawLine(yellowPen, 45 + CInt(100 / 2), 20 + 2940, 45 + 1900 - CInt(100 / 2), 20 + 2940)



        ArcRect3.Y = BaseRect3.Bottom - 100
        MyGraphics.DrawArc(yellowPen, ArcRect3, 0, 90)
        MyGraphics.DrawLine(yellowPen, 45 + CInt(100 / 2), 20 + 2940, 45 + 1900 - CInt(100 / 2), 20 + 2940)

        ArcRect3.X = BaseRect3.Left
        MyGraphics.DrawArc(yellowPen, ArcRect3, 90, 90)
        MyGraphics.DrawLine(yellowPen, 45, 20 + CInt(100 / 2), 45, 20 + 2940 - CInt(100 / 2))

        Dim thickPen As Pen = New Pen(Color.Black, 14)
        'Dim thickPen As Pen = New Pen(Color.Black, 7)
        'MyGraphics.DrawRectangle(thickPen, New Rectangle(900, 60, 200, 120))
        'MyGraphics.DrawString("SYD", New Font("Tahoma", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 910, 75)
        'MyGraphics.Clear(Color.White)

        'Dim thickPen1 As Pen = New Pen(Color.Black, 4)

        'Dim yellowPen As New Pen(Color.Yellow, 80)

        'Dim BaseRect3 As New RectangleF(90, 40, 2300, 2360)
        'Dim ArcRect3 As New RectangleF(BaseRect3.Location, New SizeF(200, 200))

        'MyGraphics.DrawArc(yellowPen, ArcRect3, 180, 90)
        'MyGraphics.DrawLine(yellowPen, 90 + CInt(100 / 2), 40, 90 + 22 - CInt(100 / 2), 40)


        'ArcRect3.X = BaseRect3.Right - 200
        'MyGraphics.DrawArc(yellowPen, ArcRect3, 270, 90)
        'MyGraphics.DrawLine(yellowPen, 100, 20 + CInt(100 / 2), 90 + 2300, 40 - CInt(100 / 2)) '+ 2300

        'ArcRect3.Y = BaseRect3.Bottom - 200
        'MyGraphics.DrawArc(yellowPen, ArcRect3, 0, 90)
        'MyGraphics.DrawLine(yellowPen, 90 + CInt(100 / 2), 40 + 4764, 90 + 2300 - CInt(100 / 2), 40 + 4764) '



        'ArcRect3.Y = BaseRect3.Bottom - 200
        'MyGraphics.DrawArc(yellowPen, ArcRect3, 0, 90)
        'MyGraphics.DrawLine(yellowPen, 90 + CInt(100 / 2), 40 + 4764, 90 + 2300 - CInt(100 / 2), 40 + 4764)

        'ArcRect3.X = BaseRect3.Left
        'MyGraphics.DrawArc(yellowPen, ArcRect3, 90, 90)
        'MyGraphics.DrawLine(yellowPen, 90, 40 + CInt(100 / 2), 90, 40 + 4764 - CInt(100 / 2))

        'Dim thickPen As Pen = New Pen(Color.Black, 14)
        Try
            If MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToString().ToUpper() = "Y" Or MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToString().ToUpper() = "TRUE" Then
                MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1360, 120, 540, 120) '150
                MyGraphics.DrawString("DANGEROUS", New Font("Arial", 70, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 1400, 140) '190y
            Else
                MyGraphics.DrawRectangle(thickPen, New Rectangle(1600, 110, 300, 180))
                MyGraphics.DrawString("SYD", New Font("Arial", 90, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1630, 160)

            End If
        Catch ex As Exception
            MyGraphics.DrawRectangle(thickPen, New Rectangle(1600, 110, 300, 180))
            MyGraphics.DrawString("SYD", New Font("Arial", 90, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1630, 160)

        End Try



        MyGraphics.DrawString("Toll IPEC Road Express", New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 150, 120) '140y
        'MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, New Font("Arial", 80, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 700, 140)

        MyGraphics.DrawString("C/N: ", New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 180) 'y264 
        MyGraphics.DrawString(ConsignNumber, New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 330, 180) 'x340y260


        strITEM_SSCCbarcodeformat = sTrackNo

        If strITEM_SSCCbarcodeformat = "" Then
            strQRbarcodedata = strQRbarcodedata & strItembarcodeformat.PadRight(32, " "c)
        Else
            If strITEM_SSCCbarcodeformat.Length > 32 Then
                strITEM_SSCCbarcodeformat = strITEM_SSCCbarcodeformat.Substring(0, 31)
                padNo = 0
                padNo = 32 - strITEM_SSCCbarcodeformat.Length
                strQRbarcodedata = strQRbarcodedata & strITEM_SSCCbarcodeformat & strItembarcodeformat.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 32 - strITEM_SSCCbarcodeformat.Length

                strQRbarcodedata = strQRbarcodedata & strITEM_SSCCbarcodeformat & strItembarcodeformat.PadRight(padNo, " "c)
            End If
        End If


        'strQRbarcodedata = strQRbarcodedata & MyXml.GetElementsByTagName("ServiceType")(0).InnerText
        strQRbarcodedata = strQRbarcodedata & "X "

        Dim strshiptocompany As String = shipTo.GetElementsByTagName("CompanyName")(0).InnerText
        If strshiptocompany = "" Then
            strQRbarcodedata = strQRbarcodedata & strRecNam1.PadRight(40, " "c)
        Else
            If strshiptocompany.Length > 40 Then
                strshiptocompany = strshiptocompany.Substring(0, 39)
                padNo = 0
                padNo = 40 - strshiptocompany.Length
                strQRbarcodedata = strQRbarcodedata & strshiptocompany & strRecNam1.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 40 - strshiptocompany.Length

                strQRbarcodedata = strQRbarcodedata & strshiptocompany & strRecNam1.PadRight(padNo, " "c)
            End If
        End If


        MyGraphics.DrawString(strshiptocompany.ToUpper(), New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 250) 'y400


        Dim strshitoaddline1 As String = shipTo.GetElementsByTagName("StreetLine1")(0).InnerText
        If strshitoaddline1 = "" Then
            strQRbarcodedata = strQRbarcodedata & strRecAdd1.PadRight(30, " "c)
        Else
            If strshitoaddline1.Length > 30 Then
                strshitoaddline1 = strshitoaddline1.Substring(0, 29)
                padNo = 0
                padNo = 30 - strshitoaddline1.Length
                strQRbarcodedata = strQRbarcodedata & strshitoaddline1 & strRecAdd1.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strshitoaddline1.Length
                strQRbarcodedata = strQRbarcodedata & strshitoaddline1 & strRecAdd1.PadRight(padNo, " "c)
            End If
        End If



        MyGraphics.DrawString(strshitoaddline1.ToUpper(), New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 320) '450



        Dim strshitoaddline2 As String = shipTo.GetElementsByTagName("StreetLine2")(0).InnerText
        If strshitoaddline2 = "" Then
            strQRbarcodedata = strQRbarcodedata & strRecAdd2.PadRight(30, " "c)
        Else
            If strshitoaddline2.Length > 30 Then
                strshitoaddline2 = strshitoaddline2.Substring(0, 29)
                padNo = 0
                padNo = 30 - strshitoaddline2.Length
                strQRbarcodedata = strQRbarcodedata & strshitoaddline2 & strRecAdd2.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strshitoaddline2.Length

                strQRbarcodedata = strQRbarcodedata & strshitoaddline2 & strRecAdd2.PadRight(padNo, " "c)
            End If
        End If



        MyGraphics.DrawString(strshitoaddline2.ToUpper(), New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1000, 320)


        Dim strshiptocity As String = shipTo.GetElementsByTagName("City")(0).InnerText
        If strshiptocity = "" Then
            strQRbarcodedata = strQRbarcodedata & strRecLoc.PadRight(30, " "c)
        Else
            If strshiptocity.Length > 30 Then
                strshiptocity = strshiptocity.Substring(0, 29)
                padNo = 0
                padNo = 30 - strshiptocity.Length
                strQRbarcodedata = strQRbarcodedata & strshiptocity & strRecLoc.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strshiptocity.Length

                strQRbarcodedata = strQRbarcodedata & strshiptocity & strRecLoc.PadRight(padNo, " "c)
            End If
        End If




        MyGraphics.DrawString(strshiptocity.ToUpper(), New Font("Arial", 70, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 380)


        Dim strshiptostate As String = shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText
        MyGraphics.DrawString(strshiptostate.ToUpper(), New Font("Arial", 70, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1430, 520)


        Dim strshiptozipcode As String = shipTo.GetElementsByTagName("PostalCode")(0).InnerText

        If strshiptozipcode.Length = 3 Then
            strshiptozipcode = "0" & strshiptozipcode
        End If

        If strshiptozipcode = "" Then
            strQRbarcodedata = strQRbarcodedata & strRecZipCode.PadRight(6, " "c)
        Else
            If strshiptozipcode.Length > 6 Then
                strshiptozipcode = strshiptozipcode.Substring(0, 5)
                padNo = 0
                padNo = 6 - strshiptozipcode.Length
                strQRbarcodedata = strQRbarcodedata & strshiptozipcode & strRecZipCode.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 6 - strshiptozipcode.Length

                strQRbarcodedata = strQRbarcodedata & strshiptozipcode & strRecZipCode.PadRight(padNo, " "c)
            End If
        End If

        MyGraphics.DrawString(strshiptozipcode.ToUpper(), New Font("Arial", 90, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1430, 590)

        Dim strSplIns1 As String = ""
        strSplIns1 = MyXml.GetElementsByTagName("PoNumber")(0).InnerText

        If strSplIns1 = "" Then
            strSplIns1 = strSplIns1 & strSplIns1.PadRight(30, " "c)
        Else
            If strSplIns1.Length > 30 Then
                strSplIns1 = strSplIns1.Substring(0, 29)
                padNo = 0
                padNo = 30 - strSplIns1.Length
                strSplIns1 = strSplIns1 & SplIns1.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strSplIns1.Length

                strSplIns1 = strSplIns1 & SplIns1.PadRight(padNo, " "c)
            End If
        End If

        Dim strSplIns2 As String = ""
        strSplIns2 = MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText

        If strSplIns2 = "" Then
            strSplIns2 = strSplIns2 & strSplIns2.PadRight(30, " "c)
        Else
            If strSplIns2.Length > 30 Then
                strSplIns2 = strSplIns2.Substring(0, 29)
                padNo = 0
                padNo = 30 - strSplIns2.Length
                strSplIns2 = strSplIns2 & SplIns2.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strSplIns2.Length

                strSplIns2 = strSplIns2 & SplIns2.PadRight(padNo, " "c)
            End If
        End If

        Dim strSplIns3 As String = ""
        strSplIns3 = MyXml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText

        If strSplIns3 = "" Then
            strSplIns3 = strSplIns3 & strSplIns3.PadRight(30, " "c)
        Else
            If strSplIns3.Length > 30 Then
                strSplIns3 = strSplIns3.Substring(0, 29)
                padNo = 0
                padNo = 30 - strSplIns3.Length
                strSplIns3 = strSplIns3 & SplIns3.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strSplIns3.Length

                strSplIns3 = strSplIns3 & SplIns3.PadRight(padNo, " "c)
            End If
        End If
        '<-------------ShipFrom Address---------------------->


        Dim strSendername1 As String = ""
        strSendername1 = shipFrom.GetElementsByTagName("CompanyName")(0).InnerText

        If strSendername1 = "" Then
            strSendername1 = strSendername1 & strSendername1.PadRight(30, " "c)
        Else
            If strSendername1.Length > 30 Then
                strSendername1 = strSendername1.Substring(0, 29)
                padNo = 0
                padNo = 30 - strSendername1.Length
                strSendername1 = strSendername1 & strSndPhno.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strSendername1.Length

                strSendername1 = strSendername1 & strSndPhno.PadRight(padNo, " "c)
            End If
        End If

        Dim strSenderPhNo As String = ""
        strSenderPhNo = shipFrom.GetElementsByTagName("Phone")(0).InnerText

        If strSenderPhNo = "" Then
            strSenderPhNo = strSenderPhNo & strSenderPhNo.PadRight(11, " "c)
        Else
            If strSenderPhNo.Length > 11 Then
                strSenderPhNo = strSenderPhNo.Substring(0, 10)
                padNo = 0
                padNo = 11 - strSenderPhNo.Length
                strSenderPhNo = strSenderPhNo & strSndPhno.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 11 - strSenderPhNo.Length

                strSenderPhNo = strSenderPhNo & strSndPhno.PadRight(padNo, " "c)
            End If
        End If

        Dim strSenderAdd1 As String = ""
        strSenderAdd1 = shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText

        If strSenderAdd1 = "" Then
            strSenderAdd1 = strSenderAdd1 & strSenderAdd1.PadRight(20, " "c)
        Else
            If strSenderAdd1.Length > 20 Then
                strSenderAdd1 = strSenderAdd1.Substring(0, 19)
                padNo = 0
                padNo = 20 - strSenderAdd1.Length
                strSenderAdd1 = strSenderAdd1 & strSndAdd1.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 20 - strSenderAdd1.Length

                strSenderAdd1 = strSenderAdd1 & strSndAdd1.PadRight(padNo, " "c)
            End If
        End If



        Dim strSenderAdd2 As String = ""
        strSenderAdd2 = shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText

        If strSenderAdd2 = "" Then
            strSenderAdd2 = strSenderAdd2 & strSenderAdd2.PadRight(20, " "c)
        Else
            If strSenderAdd2.Length > 20 Then
                strSenderAdd2 = strSenderAdd2.Substring(0, 19)
                padNo = 0
                padNo = 20 - strSenderAdd2.Length
                strSenderAdd2 = strSenderAdd2 & strSndAdd2.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 20 - strSenderAdd2.Length

                strSenderAdd2 = strSenderAdd2 & strSndAdd2.PadRight(padNo, " "c)
            End If
        End If



        Dim strSenderCity As String = ""
        strSenderCity = shipFrom.GetElementsByTagName("City")(0).InnerText

        If strSenderCity = "" Then
            strSenderCity = strSenderCity & strSenderCity.PadRight(30, " "c)
        Else
            If strSenderCity.Length > 30 Then
                strSenderCity = strSenderCity.Substring(0, 29)
                padNo = 0
                padNo = 30 - strSenderCity.Length
                strSenderCity = strSenderCity & strSndcity.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strSenderCity.Length

                strSenderCity = strSenderCity & strSndcity.PadRight(padNo, " "c)
            End If
        End If

        Dim strSenderState As String = ""
        strSenderState = shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText

        If strSenderState = "" Then
            strSenderState = strSenderState & strSenderState.PadRight(3, " "c)
        Else
            If strSenderState.Length > 3 Then
                strSenderState = strSenderState.Substring(0, 2)
                padNo = 0
                padNo = 3 - strSenderState.Length
                strSenderState = strSenderState & strSndstate.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 3 - strSenderState.Length

                strSenderState = strSenderState & strSndstate.PadRight(padNo, " "c)
            End If
        End If

        Dim strSenderZipCode As String = ""
        strSenderZipCode = shipFrom.GetElementsByTagName("PostalCode")(0).InnerText

        If strSenderZipCode = "" Then
            strSenderZipCode = strSenderZipCode & strSenderZipCode.PadRight(6, " "c)
        Else
            If strSenderZipCode.Length > 6 Then
                strSenderZipCode = strSenderZipCode.Substring(0, 5)
                padNo = 0
                padNo = 6 - strSenderZipCode.Length
                strSenderZipCode = strSenderZipCode & strSndZip.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 6 - strSenderZipCode.Length

                strSenderZipCode = strSenderZipCode & strSndZip.PadRight(padNo, " "c)
            End If
        End If




        Dim straccountnum As String = ""
        straccountnum = MyXml.GetElementsByTagName("AccountNumber")(0).InnerText

        If straccountnum = "" Then
            strQRbarcodedata = strQRbarcodedata & straccountnum.PadRight(10, " "c)
        Else
            If straccountnum.Length > 10 Then
                straccountnum = straccountnum.Substring(0, 9)
                padNo = 0
                padNo = 10 - straccountnum.Length
                strQRbarcodedata = strQRbarcodedata & straccountnum & strAccountNo.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 10 - straccountnum.Length

                strQRbarcodedata = strQRbarcodedata & straccountnum & strAccountNo.PadRight(padNo, " "c)
            End If
        End If


        Dim strChargeCode As String = MyXml.GetElementsByTagName("PaymentType")(0).InnerText
        If strChargeCode.ToUpper() = "SENDER" Then
            strChargeCode = "S"
        ElseIf strChargeCode.ToUpper() = "RECEIVER" Then
            strChargeCode = "R"
        Else
            strChargeCode = "3" '
        End If

        strQRbarcodedata = strQRbarcodedata & strChargeCode.PadRight(1, " "c)



        Dim strLINEWEIGHT As Decimal = 0.0
        strLINEWEIGHT = Convert.ToDouble(MyXml.GetElementsByTagName("WeightValue")(Palletno).InnerText.ToString())

        Dim strweightid As String = MyXml.GetElementsByTagName("WeightUnits")(0).InnerText

        If strweightid.ToUpper().Contains("LB") Then
            Try
                strLINEWEIGHT = strLINEWEIGHT * 0.45359237
            Catch ex As Exception
            End Try
        End If

        strLINEWEIGHT = Math.Round(strLINEWEIGHT, 1)

        '  Dim strlinewt As String = RemovesplCharacters(strLINEWEIGHT.ToString())
        strlinewt = strLINEWEIGHT.ToString()



        Try

            Dim strdimensionid As String = MyXml.GetElementsByTagName("DimensionUnit")(0).InnerText
            If strdimensionid = "IN" Then

                dblLength = dblLength + Double.Parse(MyXml.GetElementsByTagName("Length")(0).InnerText) * 2.54
                dblWidth = dblWidth + Double.Parse(MyXml.GetElementsByTagName("width")(0).InnerText) * 2.54
                dblHeight = dblHeight + Double.Parse(MyXml.GetElementsByTagName("height")(0).InnerText) * 2.54

            Else

                dblLength = dblLength + Double.Parse(MyXml.GetElementsByTagName("Length")(0).InnerText)
                dblWidth = dblWidth + Double.Parse(MyXml.GetElementsByTagName("width")(0).InnerText)
                dblHeight = dblHeight + Double.Parse(MyXml.GetElementsByTagName("height")(0).InnerText)
            End If


        Catch ex1 As Exception
        End Try
        strCubicLength = Convert.ToInt32(dblLength)
        strCubicWidth = Convert.ToInt32(dblWidth) ' Integer.Parse(dblWidth.ToString())
        strCubicHeight = Convert.ToInt32(dblHeight) ' Integer.Parse(dblHeight.ToString())
        strCubicVolume = dblLength * dblWidth * dblHeight
        ' strCubicVolume = (strCubicLength / 100) * (strCubicWidth / 100) * (strCubicHeight / 100) * strCubicQty

        strCubicVolume = strCubicVolume / 1000000   ' to convert cm to metres
        strCubicVolume = Math.Round(strCubicVolume, 3)
        strcubicvolume1 = removespecialcharacters(strCubicVolume.ToString())







        Dim strlineInfo() As String
        strlineInfo = strlinewt.Split(".")
        If (strlineInfo.Length > 1) Then
            If strlineInfo(1).ToString() = "0" Then
                strlinewt = strlineInfo(0).ToString() + "0"
            Else
                strlinewt = strlineInfo(0).ToString() + strlineInfo(1).ToString()

            End If

        Else
            strlinewt = strlineInfo(0).ToString() + "0"
        End If



        strQRbarcodedata = strQRbarcodedata & strlinewt.PadLeft(6, "0"c)


        Dim strLINECOMMOD As String = ""
        strQRbarcodedata = strQRbarcodedata & strLINECOMMOD.PadRight(2, " "c)


        Dim strDG_FLAG As String = "N"
        Dim strATL_FLAG As String = "N"
        Dim strSEC_FLAG As String = "N"

        strQRbarcodedata = strQRbarcodedata & strDG_FLAG & strATL_FLAG & strSEC_FLAG

        strQRbarcodedata = strQRbarcodedata & strRFFU.PadRight(3, " "c)

        strQRbarcodedata = strQRbarcodedata.ToUpper()

        Dim strlength As String = strQRbarcodedata.Length

        Dim bImage2 As Bitmap
        bImage2 = createQRbarcode(strQRbarcodedata)

        MyGraphics.DrawImage(bImage2, 260, 540, 600, 580) 'w800h768

        Dim strxml As String = ""
        Dim strshitocont As String = shipTo.GetElementsByTagName("Contact")(0).InnerText
        If strshitocont = "" Then
            strxml = strxml & strRecNam2.PadRight(20, " "c)
        Else
            If strshitocont.Length > 20 Then
                strshitocont = strshitocont.Substring(0, 19)
                padNo = 0
                padNo = 20 - strshitocont.Length
                strxml = strxml & strshitocont & strRecNam2.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 20 - strshitocont.Length
                ' MyXML.GetElementsByTagName("ShipToContact")[0].InnerText;
                strxml = strxml & strshitocont & strRecNam2.PadRight(padNo, " "c)
            End If
        End If


        'MyGraphics.DrawString("Att:", New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1100, 1100)
        'MyGraphics.DrawString(strshitocont, New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1200, 1100)
        MyGraphics.DrawString("Att:", New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1000, 700) '1120y'1240x
        MyGraphics.DrawString(strshitocont, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1100, 700) 'x1365
        MyGraphics.DrawString("Ph:", New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1000, 750) '1210
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1100, 750)


        MyGraphics.DrawString(strSplIns1, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1000, 800)
        MyGraphics.DrawString(strSplIns2, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1000, 850)
        MyGraphics.DrawString(strSplIns3, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1000, 900)

        Dim strDate1 As String = ""
        strDate1 = MyXml.GetElementsByTagName("ShipDate")(0).InnerText
        Dim strDate As String = Date.Now.ToString("dd MMM yyyy")



        MyGraphics.DrawRectangle(New Pen(Color.Black, 4), New Rectangle(1580, 960, 310, 260))
        MyGraphics.DrawString("Item No.", New Font("Zurich LtCn BT", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1660, 980)

        MyGraphics.DrawString((Palletno + 1).ToString(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1740, 1020)

        MyGraphics.DrawString("Tot. Items", New Font("Zurich LtCn BT", 45, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1650, 1080)

        MyGraphics.DrawString(TotalPallets, New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1740, 1125)


        MyGraphics.DrawString("Dispatched:", New Font("Zurich LtCn BT", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1380, 1260)

        MyGraphics.DrawString(strDate, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1610, 1260)

        MyGraphics.DrawString("C/N: ", New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1380, 1320)
        MyGraphics.DrawString(ConsignNumber, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1490, 1320)
        Dim Totalweight As Double = 0
        Try
            Totalweight = Convert.ToDouble(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText.ToString())
            Try
                If strweightid.ToUpper().Contains("LB") Then
                    Try
                        Totalweight = Totalweight * 0.45359237
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception

            End Try
            Try
                Totalweight = Math.Round(Totalweight, 1)
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        MyGraphics.DrawString("Total Kg", New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1600, 1430)
        MyGraphics.DrawString(Totalweight.ToString(), New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1600, 1480)
        MyGraphics.DrawString("Total m3", New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1600, 1530)
        MyGraphics.DrawString(strcubicvolume1, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1600, 1580)
        MyGraphics.DrawString("Dispatched:", New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1600, 1630)
        MyGraphics.DrawString(strDate, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1600, 1680)

        Dim pTrackNo As String = ""
        pTrackNo = sTrackNo  '"6420446883340000001001"

        MyGraphics.DrawString("From:", New Font("Zurich LtCn BT", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 150, 1200)
        MyGraphics.DrawString(strSendername1.ToUpper() + "Ph:" + strSenderPhNo, New Font("Zurich LtCn BT", 45, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 280, 1200)
        'MyGraphics.DrawString("Ph:", New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 430, 850)
        'MyGraphics.DrawString(strSenderPhNo, New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 480, 850)
        MyGraphics.DrawString(strSenderAdd1.ToUpper() + ", " + strSenderAdd2.ToUpper(), New Font("Zurich LtCn BT", 45, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 280, 1250)
        'MyGraphics.DrawString(strSenderAdd2.ToUpper(), New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 510, 880)
        MyGraphics.DrawString(strSenderCity.ToUpper() + " " + strSenderState.ToUpper() + " " + strSenderZipCode.ToUpper(), New Font("Zurich LtCn BT", 45, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 280, 1300)
        'MyGraphics.DrawString(strSenderState.ToUpper(), New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 910)
        'MyGraphics.DrawString(strSenderZipCode.ToUpper(), New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 390, 910)



        MyGraphics.DrawRectangle(New Pen(Color.Black, 4), New Rectangle(1300, 1840, 300, 180))
        MyGraphics.DrawString("DGs", New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1360, 1860)
        'MyGraphics.DrawString("NO", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 750, 1280)
        Try
            If MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToString().ToUpper() = "Y" Or MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToString().ToUpper() = "TRUE" Then
                MyGraphics.DrawString("YES", New Font("Zurich LtCn BT", 70, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1360, 1920)
            Else
                MyGraphics.DrawString("NO", New Font("Zurich LtCn BT", 70, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1360, 1920)
            End If

        Catch ex As Exception
            MyGraphics.DrawString("NO", New Font("Zurich LtCn BT", 70, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1400, 2120)
        End Try


        MyGraphics.DrawString("C/N Ref:", New Font("Verdana", 45, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 220, 1350)
        MyGraphics.DrawString(ConsignNumber, New Font("Verdana", 45, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 420, 1350)
        MyGraphics.DrawString("Line Refs:", New Font("Verdana", 45, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 220, 1400)
        MyGraphics.DrawString(MyXml.GetElementsByTagName("PoNumber")(0).InnerText, New Font("Verdana", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 450, 1400)
        MyGraphics.DrawString("Other Refs:", New Font("Verdana", 45, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 220, 1450)
        MyGraphics.DrawString(MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText, New Font("Verdana", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 490, 1450)
        MyGraphics.DrawString("Desc:CARTON", New Font(SystemFonts.DefaultFont.FontFamily, 50, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 220, 1510)

        Dim strToll As String = "Toll IPEC - Road Express"
        MyGraphics.DrawString(strToll, New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 306, 1570)

        MyGraphics.DrawString("FROM:", New Font("Zurich LtCn BT", 45, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 290, 1620)
        MyGraphics.DrawString(strSendername1.ToUpper() + "Ph:" + strSenderPhNo, New Font("Zurich LtCn BT", 45, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 450, 1620)
        'MyGraphics.DrawString("Ph:", New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 520, 1115)
        'MyGraphics.DrawString(strSenderPhNo, New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 570, 1115)
        MyGraphics.DrawString(strSenderAdd1.ToUpper(), New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 450, 1670)
        MyGraphics.DrawString(strSenderAdd2.ToUpper(), New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 450, 1720)
        MyGraphics.DrawString(strSenderCity.ToUpper() + " " + strSenderState.ToUpper() + " " + strSenderZipCode.ToUpper(), New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 450, 1770)
        'MyGraphics.DrawString(strSenderState.ToUpper(), New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 400, 1175)
        'MyGraphics.DrawString(strSenderZipCode.ToUpper(), New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 480, 1175)




        ' Dim strsplinsline1 As String = "Special Instructions Line 1"
        MyGraphics.DrawString(strSplIns1, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 290, 1830)

        ' Dim strsplinsline2 As String = "Special Instructions Line 2"
        MyGraphics.DrawString(strSplIns2, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 290, 1880)

        'Dim strsplinsline3 As String = "Special Instructions Line 3"
        MyGraphics.DrawString(strSplIns3, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 290, 1930)

        MyGraphics.DrawString("C/N Ref:", New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 290, 1980)
        MyGraphics.DrawString(ConsignNumber, New Font("Zurich LtCn BT", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 550, 1980)

        ' -----------------> INNER RECTANGLE  start<------------------------


        'MyGraphics.DrawRectangle(New Pen(Color.Black, 4), New Rectangle(310, 2700, 1860, 960)) 'Receiver rectangle
        'MyGraphics.DrawString(strshiptocompany.ToUpper(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 2720)
        'MyGraphics.DrawString(strshitoaddline1.ToUpper(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 2810)
        'MyGraphics.DrawString(strshitoaddline2.ToUpper(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 2900)
        'MyGraphics.DrawString(strshiptocity.ToUpper(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 2990)
        'MyGraphics.DrawString(strshiptostate.ToUpper(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 890, 2990)
        'MyGraphics.DrawString(strshiptozipcode.ToUpper(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1140, 2990)



        'MyGraphics.DrawString("Received Item In", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 330, 3120)
        'MyGraphics.DrawString("Good Order:", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 330, 3180)
        'MyGraphics.DrawRectangle(New Pen(Color.Black, 4), New Rectangle(350, 3260, 700, 300))
        'MyGraphics.DrawString("Signed", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1070, 3140)
        'MyGraphics.DrawLine(New Pen(Color.Black, 4), 1050, 3260, 2160, 3260)
        'MyGraphics.DrawString("Print Name", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1070, 3310)
        'MyGraphics.DrawLine(New Pen(Color.Black, 4), 1050, 3420, 2160, 3420)
        'MyGraphics.DrawString("Date", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1070, 3490)
        'MyGraphics.DrawString("/", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1300, 3490)
        'MyGraphics.DrawString("/", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1500, 3490)
        'MyGraphics.DrawString("Time", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1620, 3490)
        'MyGraphics.DrawString(":", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1900, 3490)

        'MyGraphics.DrawLine(New Pen(Color.Black, 4), 1050, 3560, 2160, 3560)

        'MyGraphics.DrawLine(New Pen(Color.Black, 4), 700, 3410, 700, 3260)


        'MyGraphics.DrawString(TotalPallets, New Font("Zurich LtCn BT", 90, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 360, 3260)
        'MyGraphics.DrawString("Driver", New Font("Zurich LtCn BT", 56, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 360, 3410)
        'MyGraphics.DrawString("No.", New Font("Zurich LtCn BT", 56, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 360, 3480)
        'MyGraphics.DrawString("THIS ITEM WILL BE SUBJECTED TO SECURITY SCREENING AND CLEARING", New Font("Verdana", 41, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 330, 3590)
        'MyGraphics.DrawLine(New Pen(Color.Black, 4), 350, 3410, 1050, 3410)  'inner rectangle hori

        ' -----------------> INNER RECTANGLE  stop<------------------------

        Dim imgbar As Bitmap
        imgbar = createBarcode128(sTrackNo)

        ' MyGraphics.DrawImage(img, 100, 630, 500, 170)

        MyGraphics.DrawImage(imgbar, 80, 2040, 1800, 900)
        Dim strterms As String = "Carrier's Terms And Conditions Apply. Dangerous Goods Consigned WithIn"
        MyGraphics.DrawString(strterms.ToUpper(), New Font("Verdana", 35, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 2890)


        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(1400, 2200, Nothing, System.IntPtr.Zero)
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

            ''''Printing''''''
            Try

            Catch ex As Exception

            End Try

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

    'Public Function PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer, ByVal ConsignNumber As String) As String

    '    Dim strThrumbPath As String = ""
    '    Dim dblVolume As Double = 0.0
    '    Dim dblLength As Double = 0.0
    '    Dim dblWidth As Double = 0.0
    '    Dim dblHeight As Double = 0.0
    '    Dim dblQunatity As Double = 0.0
    '    Dim strRFFU As String = "", strQRbarcodedata As String = "", strItembarcodeformat As String = "", padNo As String = "", strITEM_SSCCbarcodeformat As String = ""
    '    Dim strRecNam1 As String = "", strRecNam2 As String = "", strRecAdd1 As String = "", strRecAdd2 As String = "", strRecLoc As String = "", strRecZipCode As String = ""
    '    Dim strAccountNo As String = "", servicename As String = "", NumericServiceCode As String = ""

    '    Dim strSndName1 As String = "", strSndAdd1 As String = "", strSndAdd2 As String = "", strSndPhno As String = "", strSndcity As String = ""
    '    Dim strSndstate As String = "", strSndZip As String = "", SplIns1 As String = "", SplIns2 As String = "", SplIns3 As String = ""


    '    Dim strCubicVolume As Decimal = 0.0
    '    Dim strCubicLength As Integer = 0
    '    Dim strCubicWidth As Integer = 0
    '    Dim strCubicHeight As Integer = 0
    '    Dim strCubicQty As Integer = 0

    '    Dim strlinewt As String = ""
    '    Dim strcubicvolume1 As String = ""

    '    Dim spath As [String]
    '    Dim MyXml As New XmlDocument

    '    MyXml.LoadXml(sxml)
    '    Dim shipFrom As New XmlDocument
    '    shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
    '    Dim shipTo As New XmlDocument
    '    shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
    '    spath = labelpath
    '    Dim LabelUrl As String = ""
    '    LabelUrl = htmlpath & "LABEL_" & sTrackNo & ".GIF"
    '    Dim strExportFile As String = (spath & sTrackNo & ".GIF")

    '    Try
    '        sTrackNo = sTrackNo.Replace("-", "")
    '    Catch ex As Exception

    '    End Try
    '    Dim img As Bitmap

    '    img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

    '    Dim bmpImage As New Bitmap(1, 1)

    '    Dim MySmallFont As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyMediumFont As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyHeaderFont As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyHeaderFontTop As New Font("Arial", 44, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim MyHeaderFontDG As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
    '    Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
    '    Dim MyGraphics As Graphics
    '    MyGraphics = Graphics.FromImage(bmpImage)
    '    bmpImage = New Bitmap(bmpImage, New Size(2400, 4800))
    '    Try
    '        MyGraphics = Graphics.FromImage(bmpImage)
    '    Catch ex As Exception

    '    End Try

    '    MyGraphics.Clear(Color.White)

    '    Dim thickPen1 As Pen = New Pen(Color.Black, 4)

    '    Dim yellowPen As New Pen(Color.Yellow, 80)

    '    Dim BaseRect3 As New RectangleF(90, 40, 2300, 4764)
    '    Dim ArcRect3 As New RectangleF(BaseRect3.Location, New SizeF(200, 200))

    '    MyGraphics.DrawArc(yellowPen, ArcRect3, 180, 90)
    '    MyGraphics.DrawLine(yellowPen, 90 + CInt(100 / 2), 40, 90 + 22 - CInt(100 / 2), 40)


    '    ArcRect3.X = BaseRect3.Right - 200
    '    MyGraphics.DrawArc(yellowPen, ArcRect3, 270, 90)
    '    MyGraphics.DrawLine(yellowPen, 90 + 2300, 40 + CInt(100 / 2), 90 + 2300, 40 + 4764 - CInt(100 / 2))

    '    ArcRect3.Y = BaseRect3.Bottom - 200
    '    MyGraphics.DrawArc(yellowPen, ArcRect3, 0, 90)
    '    MyGraphics.DrawLine(yellowPen, 90 + CInt(100 / 2), 40 + 4764, 90 + 2300 - CInt(100 / 2), 40 + 4764)



    '    ArcRect3.Y = BaseRect3.Bottom - 200
    '    MyGraphics.DrawArc(yellowPen, ArcRect3, 0, 90)
    '    MyGraphics.DrawLine(yellowPen, 90 + CInt(100 / 2), 40 + 4764, 90 + 2300 - CInt(100 / 2), 40 + 4764)

    '    ArcRect3.X = BaseRect3.Left
    '    MyGraphics.DrawArc(yellowPen, ArcRect3, 90, 90)
    '    MyGraphics.DrawLine(yellowPen, 90, 40 + CInt(100 / 2), 90, 40 + 4764 - CInt(100 / 2))

    '    Dim thickPen As Pen = New Pen(Color.Black, 14)
    '    Try
    '        If MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToString().ToUpper() = "Y" Or MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToString().ToUpper() = "TRUE" Then
    '            MyGraphics.FillRectangle(New SolidBrush(Color.Black), 1300, 150, 840, 240)
    '            MyGraphics.DrawString("DANGEROUS", New Font("Arial", 120, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 1300, 190)
    '        Else
    '            MyGraphics.DrawRectangle(thickPen, New Rectangle(1800, 120, 800, 480))
    '            MyGraphics.DrawString("SYD", New Font("Arial", 120, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1820, 150)

    '        End If
    '    Catch ex As Exception
    '        MyGraphics.DrawRectangle(thickPen, New Rectangle(1800, 120, 800, 480))
    '        MyGraphics.DrawString("SYD", New Font("Arial", 120, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1820, 150)

    '    End Try



    '    MyGraphics.DrawString("Toll IPEC Road Express", New Font("Arial", 80, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 140)
    '    'MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, New Font("Arial", 80, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 700, 140)

    '    MyGraphics.DrawString("C/N: ", New Font("Arial", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 264)
    '    MyGraphics.DrawString(ConsignNumber, New Font("Arial", 80, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 340, 260)


    '    strITEM_SSCCbarcodeformat = sTrackNo

    '    If strITEM_SSCCbarcodeformat = "" Then
    '        strQRbarcodedata = strQRbarcodedata & strItembarcodeformat.PadRight(32, " "c)
    '    Else
    '        If strITEM_SSCCbarcodeformat.Length > 32 Then
    '            strITEM_SSCCbarcodeformat = strITEM_SSCCbarcodeformat.Substring(0, 31)
    '            padNo = 0
    '            padNo = 32 - strITEM_SSCCbarcodeformat.Length
    '            strQRbarcodedata = strQRbarcodedata & strITEM_SSCCbarcodeformat & strItembarcodeformat.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 32 - strITEM_SSCCbarcodeformat.Length

    '            strQRbarcodedata = strQRbarcodedata & strITEM_SSCCbarcodeformat & strItembarcodeformat.PadRight(padNo, " "c)
    '        End If
    '    End If


    '    'strQRbarcodedata = strQRbarcodedata & MyXml.GetElementsByTagName("ServiceType")(0).InnerText
    '    strQRbarcodedata = strQRbarcodedata & "X "

    '    Dim strshiptocompany As String = shipTo.GetElementsByTagName("CompanyName")(0).InnerText
    '    If strshiptocompany = "" Then
    '        strQRbarcodedata = strQRbarcodedata & strRecNam1.PadRight(40, " "c)
    '    Else
    '        If strshiptocompany.Length > 40 Then
    '            strshiptocompany = strshiptocompany.Substring(0, 39)
    '            padNo = 0
    '            padNo = 40 - strshiptocompany.Length
    '            strQRbarcodedata = strQRbarcodedata & strshiptocompany & strRecNam1.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 40 - strshiptocompany.Length

    '            strQRbarcodedata = strQRbarcodedata & strshiptocompany & strRecNam1.PadRight(padNo, " "c)
    '        End If
    '    End If


    '    MyGraphics.DrawString(strshiptocompany.ToUpper(), New Font("Arial", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 400)


    '    Dim strshitoaddline1 As String = shipTo.GetElementsByTagName("StreetLine1")(0).InnerText
    '    If strshitoaddline1 = "" Then
    '        strQRbarcodedata = strQRbarcodedata & strRecAdd1.PadRight(30, " "c)
    '    Else
    '        If strshitoaddline1.Length > 30 Then
    '            strshitoaddline1 = strshitoaddline1.Substring(0, 29)
    '            padNo = 0
    '            padNo = 30 - strshitoaddline1.Length
    '            strQRbarcodedata = strQRbarcodedata & strshitoaddline1 & strRecAdd1.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 30 - strshitoaddline1.Length
    '            strQRbarcodedata = strQRbarcodedata & strshitoaddline1 & strRecAdd1.PadRight(padNo, " "c)
    '        End If
    '    End If



    '    MyGraphics.DrawString(strshitoaddline1.ToUpper(), New Font("Arial", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 480)



    '    Dim strshitoaddline2 As String = shipTo.GetElementsByTagName("StreetLine2")(0).InnerText
    '    If strshitoaddline2 = "" Then
    '        strQRbarcodedata = strQRbarcodedata & strRecAdd2.PadRight(30, " "c)
    '    Else
    '        If strshitoaddline2.Length > 30 Then
    '            strshitoaddline2 = strshitoaddline2.Substring(0, 29)
    '            padNo = 0
    '            padNo = 30 - strshitoaddline2.Length
    '            strQRbarcodedata = strQRbarcodedata & strshitoaddline2 & strRecAdd2.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 30 - strshitoaddline2.Length

    '            strQRbarcodedata = strQRbarcodedata & strshitoaddline2 & strRecAdd2.PadRight(padNo, " "c)
    '        End If
    '    End If



    '    MyGraphics.DrawString(strshitoaddline2.ToUpper(), New Font("Arial", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 560)


    '    Dim strshiptocity As String = shipTo.GetElementsByTagName("City")(0).InnerText
    '    If strshiptocity = "" Then
    '        strQRbarcodedata = strQRbarcodedata & strRecLoc.PadRight(30, " "c)
    '    Else
    '        If strshiptocity.Length > 30 Then
    '            strshiptocity = strshiptocity.Substring(0, 29)
    '            padNo = 0
    '            padNo = 30 - strshiptocity.Length
    '            strQRbarcodedata = strQRbarcodedata & strshiptocity & strRecLoc.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 30 - strshiptocity.Length

    '            strQRbarcodedata = strQRbarcodedata & strshiptocity & strRecLoc.PadRight(padNo, " "c)
    '        End If
    '    End If




    '    MyGraphics.DrawString(strshiptocity.ToUpper(), New Font("Arial", 80, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 620)


    '    Dim strshiptostate As String = shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText
    '    MyGraphics.DrawString(strshiptostate.ToUpper(), New Font("Arial", 100, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1700, 840)


    '    Dim strshiptozipcode As String = shipTo.GetElementsByTagName("PostalCode")(0).InnerText

    '    If strshiptozipcode.Length = 3 Then
    '        strshiptozipcode = "0" & strshiptozipcode
    '    End If

    '    If strshiptozipcode = "" Then
    '        strQRbarcodedata = strQRbarcodedata & strRecZipCode.PadRight(6, " "c)
    '    Else
    '        If strshiptozipcode.Length > 6 Then
    '            strshiptozipcode = strshiptozipcode.Substring(0, 5)
    '            padNo = 0
    '            padNo = 6 - strshiptozipcode.Length
    '            strQRbarcodedata = strQRbarcodedata & strshiptozipcode & strRecZipCode.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 6 - strshiptozipcode.Length

    '            strQRbarcodedata = strQRbarcodedata & strshiptozipcode & strRecZipCode.PadRight(padNo, " "c)
    '        End If
    '    End If

    '    MyGraphics.DrawString(strshiptozipcode.ToUpper(), New Font("Arial", 120, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1700, 940)

    '    Dim strSplIns1 As String = ""
    '    strSplIns1 = MyXml.GetElementsByTagName("PoNumber")(0).InnerText

    '    If strSplIns1 = "" Then
    '        strSplIns1 = strSplIns1 & strSplIns1.PadRight(30, " "c)
    '    Else
    '        If strSplIns1.Length > 30 Then
    '            strSplIns1 = strSplIns1.Substring(0, 29)
    '            padNo = 0
    '            padNo = 30 - strSplIns1.Length
    '            strSplIns1 = strSplIns1 & SplIns1.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 30 - strSplIns1.Length

    '            strSplIns1 = strSplIns1 & SplIns1.PadRight(padNo, " "c)
    '        End If
    '    End If

    '    Dim strSplIns2 As String = ""
    '    strSplIns2 = MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText

    '    If strSplIns2 = "" Then
    '        strSplIns2 = strSplIns2 & strSplIns2.PadRight(30, " "c)
    '    Else
    '        If strSplIns2.Length > 30 Then
    '            strSplIns2 = strSplIns2.Substring(0, 29)
    '            padNo = 0
    '            padNo = 30 - strSplIns2.Length
    '            strSplIns2 = strSplIns2 & SplIns2.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 30 - strSplIns2.Length

    '            strSplIns2 = strSplIns2 & SplIns2.PadRight(padNo, " "c)
    '        End If
    '    End If

    '    Dim strSplIns3 As String = ""
    '    strSplIns3 = MyXml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText

    '    If strSplIns3 = "" Then
    '        strSplIns3 = strSplIns3 & strSplIns3.PadRight(30, " "c)
    '    Else
    '        If strSplIns3.Length > 30 Then
    '            strSplIns3 = strSplIns3.Substring(0, 29)
    '            padNo = 0
    '            padNo = 30 - strSplIns3.Length
    '            strSplIns3 = strSplIns3 & SplIns3.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 30 - strSplIns3.Length

    '            strSplIns3 = strSplIns3 & SplIns3.PadRight(padNo, " "c)
    '        End If
    '    End If
    '    '<-------------ShipFrom Address---------------------->


    '    Dim strSendername1 As String = ""
    '    strSendername1 = shipFrom.GetElementsByTagName("CompanyName")(0).InnerText

    '    If strSendername1 = "" Then
    '        strSendername1 = strSendername1 & strSendername1.PadRight(30, " "c)
    '    Else
    '        If strSendername1.Length > 30 Then
    '            strSendername1 = strSendername1.Substring(0, 29)
    '            padNo = 0
    '            padNo = 30 - strSendername1.Length
    '            strSendername1 = strSendername1 & strSndPhno.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 30 - strSendername1.Length

    '            strSendername1 = strSendername1 & strSndPhno.PadRight(padNo, " "c)
    '        End If
    '    End If

    '    Dim strSenderPhNo As String = ""
    '    strSenderPhNo = shipFrom.GetElementsByTagName("Phone")(0).InnerText

    '    If strSenderPhNo = "" Then
    '        strSenderPhNo = strSenderPhNo & strSenderPhNo.PadRight(11, " "c)
    '    Else
    '        If strSenderPhNo.Length > 11 Then
    '            strSenderPhNo = strSenderPhNo.Substring(0, 10)
    '            padNo = 0
    '            padNo = 11 - strSenderPhNo.Length
    '            strSenderPhNo = strSenderPhNo & strSndPhno.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 11 - strSenderPhNo.Length

    '            strSenderPhNo = strSenderPhNo & strSndPhno.PadRight(padNo, " "c)
    '        End If
    '    End If

    '    Dim strSenderAdd1 As String = ""
    '    strSenderAdd1 = shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText

    '    If strSenderAdd1 = "" Then
    '        strSenderAdd1 = strSenderAdd1 & strSenderAdd1.PadRight(20, " "c)
    '    Else
    '        If strSenderAdd1.Length > 20 Then
    '            strSenderAdd1 = strSenderAdd1.Substring(0, 19)
    '            padNo = 0
    '            padNo = 20 - strSenderAdd1.Length
    '            strSenderAdd1 = strSenderAdd1 & strSndAdd1.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 20 - strSenderAdd1.Length

    '            strSenderAdd1 = strSenderAdd1 & strSndAdd1.PadRight(padNo, " "c)
    '        End If
    '    End If



    '    Dim strSenderAdd2 As String = ""
    '    strSenderAdd2 = shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText

    '    If strSenderAdd2 = "" Then
    '        strSenderAdd2 = strSenderAdd2 & strSenderAdd2.PadRight(20, " "c)
    '    Else
    '        If strSenderAdd2.Length > 20 Then
    '            strSenderAdd2 = strSenderAdd2.Substring(0, 19)
    '            padNo = 0
    '            padNo = 20 - strSenderAdd2.Length
    '            strSenderAdd2 = strSenderAdd2 & strSndAdd2.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 20 - strSenderAdd2.Length

    '            strSenderAdd2 = strSenderAdd2 & strSndAdd2.PadRight(padNo, " "c)
    '        End If
    '    End If



    '    Dim strSenderCity As String = ""
    '    strSenderCity = shipFrom.GetElementsByTagName("City")(0).InnerText

    '    If strSenderCity = "" Then
    '        strSenderCity = strSenderCity & strSenderCity.PadRight(30, " "c)
    '    Else
    '        If strSenderCity.Length > 30 Then
    '            strSenderCity = strSenderCity.Substring(0, 29)
    '            padNo = 0
    '            padNo = 30 - strSenderCity.Length
    '            strSenderCity = strSenderCity & strSndcity.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 30 - strSenderCity.Length

    '            strSenderCity = strSenderCity & strSndcity.PadRight(padNo, " "c)
    '        End If
    '    End If

    '    Dim strSenderState As String = ""
    '    strSenderState = shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText

    '    If strSenderState = "" Then
    '        strSenderState = strSenderState & strSenderState.PadRight(3, " "c)
    '    Else
    '        If strSenderState.Length > 3 Then
    '            strSenderState = strSenderState.Substring(0, 2)
    '            padNo = 0
    '            padNo = 3 - strSenderState.Length
    '            strSenderState = strSenderState & strSndstate.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 3 - strSenderState.Length

    '            strSenderState = strSenderState & strSndstate.PadRight(padNo, " "c)
    '        End If
    '    End If

    '    Dim strSenderZipCode As String = ""
    '    strSenderZipCode = shipFrom.GetElementsByTagName("PostalCode")(0).InnerText

    '    If strSenderZipCode = "" Then
    '        strSenderZipCode = strSenderZipCode & strSenderZipCode.PadRight(6, " "c)
    '    Else
    '        If strSenderZipCode.Length > 6 Then
    '            strSenderZipCode = strSenderZipCode.Substring(0, 5)
    '            padNo = 0
    '            padNo = 6 - strSenderZipCode.Length
    '            strSenderZipCode = strSenderZipCode & strSndZip.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 6 - strSenderZipCode.Length

    '            strSenderZipCode = strSenderZipCode & strSndZip.PadRight(padNo, " "c)
    '        End If
    '    End If




    '    Dim straccountnum As String = ""
    '    straccountnum = MyXml.GetElementsByTagName("AccountNumber")(0).InnerText

    '    If straccountnum = "" Then
    '        strQRbarcodedata = strQRbarcodedata & straccountnum.PadRight(10, " "c)
    '    Else
    '        If straccountnum.Length > 10 Then
    '            straccountnum = straccountnum.Substring(0, 9)
    '            padNo = 0
    '            padNo = 10 - straccountnum.Length
    '            strQRbarcodedata = strQRbarcodedata & straccountnum & strAccountNo.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 10 - straccountnum.Length

    '            strQRbarcodedata = strQRbarcodedata & straccountnum & strAccountNo.PadRight(padNo, " "c)
    '        End If
    '    End If


    '    Dim strChargeCode As String = MyXml.GetElementsByTagName("PaymentType")(0).InnerText
    '    If strChargeCode.ToUpper() = "SENDER" Then
    '        strChargeCode = "S"
    '    ElseIf strChargeCode.ToUpper() = "RECEIVER" Then
    '        strChargeCode = "R"
    '    Else
    '        strChargeCode = "3"
    '    End If

    '    strQRbarcodedata = strQRbarcodedata & strChargeCode.PadRight(1, " "c)



    '    Dim strLINEWEIGHT As Decimal = 0.0
    '    strLINEWEIGHT = Convert.ToDouble(MyXml.GetElementsByTagName("WeightValue")(Palletno).InnerText.ToString())

    '    Dim strweightid As String = MyXml.GetElementsByTagName("WeightUnits")(0).InnerText

    '    If strweightid.ToUpper().Contains("LB") Then
    '        Try
    '            strLINEWEIGHT = strLINEWEIGHT * 0.45359237
    '        Catch ex As Exception
    '        End Try
    '    End If

    '    strLINEWEIGHT = Math.Round(strLINEWEIGHT, 1)

    '    '  Dim strlinewt As String = RemovesplCharacters(strLINEWEIGHT.ToString())
    '    strlinewt = strLINEWEIGHT.ToString()



    '    Try

    '        Dim strdimensionid As String = MyXml.GetElementsByTagName("DimensionUnit")(0).InnerText
    '        If strdimensionid = "IN" Then

    '            dblLength = dblLength + Double.Parse(MyXml.GetElementsByTagName("Length")(0).InnerText) * 2.54
    '            dblWidth = dblWidth + Double.Parse(MyXml.GetElementsByTagName("width")(0).InnerText) * 2.54
    '            dblHeight = dblHeight + Double.Parse(MyXml.GetElementsByTagName("height")(0).InnerText) * 2.54

    '        Else

    '            dblLength = dblLength + Double.Parse(MyXml.GetElementsByTagName("Length")(0).InnerText)
    '            dblWidth = dblWidth + Double.Parse(MyXml.GetElementsByTagName("width")(0).InnerText)
    '            dblHeight = dblHeight + Double.Parse(MyXml.GetElementsByTagName("height")(0).InnerText)
    '        End If


    '    Catch ex1 As Exception
    '    End Try
    '    strCubicLength = Convert.ToInt32(dblLength)
    '    strCubicWidth = Convert.ToInt32(dblWidth) ' Integer.Parse(dblWidth.ToString())
    '    strCubicHeight = Convert.ToInt32(dblHeight) ' Integer.Parse(dblHeight.ToString())
    '    strCubicVolume = dblLength * dblWidth * dblHeight
    '    ' strCubicVolume = (strCubicLength / 100) * (strCubicWidth / 100) * (strCubicHeight / 100) * strCubicQty

    '    strCubicVolume = strCubicVolume / 1000000   ' to convert cm to metres
    '    strCubicVolume = Math.Round(strCubicVolume, 3)
    '    strcubicvolume1 = removespecialcharacters(strCubicVolume.ToString())







    '    Dim strlineInfo() As String
    '    strlineInfo = strlinewt.Split(".")
    '    If (strlineInfo.Length > 1) Then
    '        If strlineInfo(1).ToString() = "0" Then
    '            strlinewt = strlineInfo(0).ToString() + "0"
    '        Else
    '            strlinewt = strlineInfo(0).ToString() + strlineInfo(1).ToString()

    '        End If

    '    Else
    '        strlinewt = strlineInfo(0).ToString() + "0"
    '    End If



    '    strQRbarcodedata = strQRbarcodedata & strlinewt.PadLeft(6, "0"c)


    '    Dim strLINECOMMOD As String = ""
    '    strQRbarcodedata = strQRbarcodedata & strLINECOMMOD.PadRight(2, " "c)


    '    Dim strDG_FLAG As String = "N"
    '    Dim strATL_FLAG As String = "N"
    '    Dim strSEC_FLAG As String = "N"

    '    strQRbarcodedata = strQRbarcodedata & strDG_FLAG & strATL_FLAG & strSEC_FLAG

    '    strQRbarcodedata = strQRbarcodedata & strRFFU.PadRight(3, " "c)

    '    strQRbarcodedata = strQRbarcodedata.ToUpper()

    '    Dim strlength As String = strQRbarcodedata.Length

    '    Dim bImage2 As Bitmap
    '    bImage2 = createQRbarcode(strQRbarcodedata)

    '    MyGraphics.DrawImage(bImage2, 260, 850, 876, 876)

    '    Dim strxml As String = ""
    '    Dim strshitocont As String = shipTo.GetElementsByTagName("Contact")(0).InnerText
    '    If strshitocont = "" Then
    '        strxml = strxml & strRecNam2.PadRight(20, " "c)
    '    Else
    '        If strshitocont.Length > 20 Then
    '            strshitocont = strshitocont.Substring(0, 19)
    '            padNo = 0
    '            padNo = 20 - strshitocont.Length
    '            strxml = strxml & strshitocont & strRecNam2.PadRight(padNo, " "c)
    '        Else
    '            padNo = 0
    '            padNo = 20 - strshitocont.Length
    '            ' MyXML.GetElementsByTagName("ShipToContact")[0].InnerText;
    '            strxml = strxml & strshitocont & strRecNam2.PadRight(padNo, " "c)
    '        End If
    '    End If


    '    'MyGraphics.DrawString("Att:", New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1100, 1100)
    '    'MyGraphics.DrawString(strshitocont, New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1200, 1100)
    '    MyGraphics.DrawString("Att:", New Font("Zurich LtCn BT", 80, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1240, 1120)
    '    MyGraphics.DrawString(strshitocont, New Font("Zurich LtCn BT", 80, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1365, 1120)
    '    MyGraphics.DrawString("Ph:", New Font("Zurich LtCn BT", 80, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1240, 1210)
    '    MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, New Font("Zurich LtCn BT", 80, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1365, 1210)


    '    MyGraphics.DrawString(strSplIns1, New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1200, 1300)
    '    MyGraphics.DrawString(strSplIns2, New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1200, 1390)
    '    MyGraphics.DrawString(strSplIns3, New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1290, 1480)

    '    Dim strDate1 As String = ""
    '    strDate1 = MyXml.GetElementsByTagName("ShipDate")(0).InnerText
    '    Dim strDate As String = Date.Now.ToString("dd MMM yyyy")



    '    MyGraphics.DrawRectangle(New Pen(Color.Black, 4), New Rectangle(1850, 1600, 360, 400))
    '    MyGraphics.DrawString("Item No.", New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1860, 1620)

    '    MyGraphics.DrawString((Palletno + 1).ToString(), New Font("Zurich LtCn BT", 70, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1960, 1700)

    '    MyGraphics.DrawString("Tot. Items", New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1850, 1790)

    '    MyGraphics.DrawString(TotalPallets, New Font("Zurich LtCn BT", 70, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1960, 1880)


    '    MyGraphics.DrawString("Dispatched:", New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1580, 2030)

    '    MyGraphics.DrawString(strDate, New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1925, 2030)

    '    MyGraphics.DrawString("C/N: ", New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1580, 2110)
    '    MyGraphics.DrawString(ConsignNumber, New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1690, 2110)
    '    Dim Totalweight As Double = 0
    '    Try
    '        Totalweight = Convert.ToDouble(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText.ToString())
    '        Try
    '            If strweightid.ToUpper().Contains("LB") Then
    '                Try
    '                    Totalweight = Totalweight * 0.45359237
    '                Catch ex As Exception
    '                End Try
    '            End If
    '        Catch ex As Exception

    '        End Try
    '        Try
    '            Totalweight = Math.Round(Totalweight, 1)
    '        Catch ex As Exception

    '        End Try
    '    Catch ex As Exception

    '    End Try
    '    MyGraphics.DrawString("Total Kg", New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1855, 2290)
    '    MyGraphics.DrawString(Totalweight.ToString(), New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1855, 2360)
    '    MyGraphics.DrawString("Total m3", New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1855, 2450)
    '    MyGraphics.DrawString(strcubicvolume1, New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1855, 2530)
    '    MyGraphics.DrawString("Dispatched:", New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1855, 2610)
    '    MyGraphics.DrawString(strDate, New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1855, 2690)

    '    Dim pTrackNo As String = ""
    '    pTrackNo = sTrackNo  '"6420446883340000001001"

    '    MyGraphics.DrawString("From:", New Font("Zurich LtCn BT", 62, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 150, 1855)
    '    MyGraphics.DrawString(strSendername1.ToUpper() + "Ph:" + strSenderPhNo, New Font("Zurich LtCn BT", 62, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 330, 1865)
    '    'MyGraphics.DrawString("Ph:", New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 430, 850)
    '    'MyGraphics.DrawString(strSenderPhNo, New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 480, 850)
    '    MyGraphics.DrawString(strSenderAdd1.ToUpper() + ", " + strSenderAdd2.ToUpper(), New Font("Zurich LtCn BT", 62, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 350, 1935)
    '    'MyGraphics.DrawString(strSenderAdd2.ToUpper(), New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 510, 880)
    '    MyGraphics.DrawString(strSenderCity.ToUpper() + " " + strSenderState.ToUpper() + " " + strSenderZipCode.ToUpper(), New Font("Zurich LtCn BT", 62, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 350, 2015)
    '    'MyGraphics.DrawString(strSenderState.ToUpper(), New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 910)
    '    'MyGraphics.DrawString(strSenderZipCode.ToUpper(), New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 390, 910)



    '    MyGraphics.DrawRectangle(New Pen(Color.Black, 4), New Rectangle(1470, 2770, 330, 330))
    '    MyGraphics.DrawString("DGs", New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1540, 2810)
    '    'MyGraphics.DrawString("NO", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 750, 1280)
    '    Try
    '        If MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToString().ToUpper() = "Y" Or MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToString().ToUpper() = "TRUE" Then
    '            MyGraphics.DrawString("YES", New Font("Zurich LtCn BT", 70, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1520, 2895)
    '        Else
    '            MyGraphics.DrawString("NO", New Font("Zurich LtCn BT", 70, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1520, 2895)
    '        End If

    '    Catch ex As Exception
    '        MyGraphics.DrawString("NO", New Font("Zurich LtCn BT", 70, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1500, 2895)
    '    End Try


    '    MyGraphics.DrawString("C/N Ref:", New Font("Verdana", 65, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 220, 2120)
    '    MyGraphics.DrawString(ConsignNumber, New Font("Verdana", 65, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 500, 2120)
    '    MyGraphics.DrawString("Line Refs:", New Font("Verdana", 65, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 220, 2205)
    '    MyGraphics.DrawString(MyXml.GetElementsByTagName("PoNumber")(0).InnerText, New Font("Verdana", 65, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 540, 2205)
    '    MyGraphics.DrawString("Other Refs:", New Font("Verdana", 65, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 220, 2285)
    '    MyGraphics.DrawString(MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText, New Font("Verdana", 65, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 580, 2285)
    '    MyGraphics.DrawString("Desc:CARTON", New Font(SystemFonts.DefaultFont.FontFamily, 65, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 220, 2355)

    '    Dim strToll As String = "Toll IPEC - Road Express"
    '    MyGraphics.DrawString(strToll, New Font("Arial", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 306, 2440)

    '    MyGraphics.DrawString("FROM:", New Font("Zurich LtCn BT", 57, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 300, 2525)
    '    MyGraphics.DrawString(strSendername1.ToUpper() + "Ph:" + strSenderPhNo, New Font("Zurich LtCn BT", 54, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 495, 2525)
    '    'MyGraphics.DrawString("Ph:", New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 520, 1115)
    '    'MyGraphics.DrawString(strSenderPhNo, New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 570, 1115)
    '    MyGraphics.DrawString(strSenderAdd1.ToUpper(), New Font("Zurich LtCn BT", 57, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 495, 2600)
    '    MyGraphics.DrawString(strSenderAdd2.ToUpper(), New Font("Zurich LtCn BT", 57, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 615, 2600)
    '    MyGraphics.DrawString(strSenderCity.ToUpper() + " " + strSenderState.ToUpper() + " " + strSenderZipCode.ToUpper(), New Font("Zurich LtCn BT", 57, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 500, 2670)
    '    'MyGraphics.DrawString(strSenderState.ToUpper(), New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 400, 1175)
    '    'MyGraphics.DrawString(strSenderZipCode.ToUpper(), New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 480, 1175)




    '    ' Dim strsplinsline1 As String = "Special Instructions Line 1"
    '    MyGraphics.DrawString(strSplIns1, New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 324, 2536)

    '    ' Dim strsplinsline2 As String = "Special Instructions Line 2"
    '    MyGraphics.DrawString(strSplIns2, New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 324, 2590)

    '    'Dim strsplinsline3 As String = "Special Instructions Line 3"
    '    MyGraphics.DrawString(strSplIns3, New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 324, 2880)

    '    MyGraphics.DrawString("C/N Ref:", New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 324, 2950)
    '    MyGraphics.DrawString(ConsignNumber, New Font("Zurich LtCn BT", 55, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 550, 2950)

    '    ' -----------------> INNER RECTANGLE  start<------------------------


    '    'MyGraphics.DrawRectangle(New Pen(Color.Black, 4), New Rectangle(310, 2700, 1860, 960)) 'Receiver rectangle
    '    'MyGraphics.DrawString(strshiptocompany.ToUpper(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 2720)
    '    'MyGraphics.DrawString(strshitoaddline1.ToUpper(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 2810)
    '    'MyGraphics.DrawString(strshitoaddline2.ToUpper(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 2900)
    '    'MyGraphics.DrawString(strshiptocity.ToUpper(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 2990)
    '    'MyGraphics.DrawString(strshiptostate.ToUpper(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 890, 2990)
    '    'MyGraphics.DrawString(strshiptozipcode.ToUpper(), New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1140, 2990)



    '    'MyGraphics.DrawString("Received Item In", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 330, 3120)
    '    'MyGraphics.DrawString("Good Order:", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 330, 3180)
    '    'MyGraphics.DrawRectangle(New Pen(Color.Black, 4), New Rectangle(350, 3260, 700, 300))
    '    'MyGraphics.DrawString("Signed", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1070, 3140)
    '    'MyGraphics.DrawLine(New Pen(Color.Black, 4), 1050, 3260, 2160, 3260)
    '    'MyGraphics.DrawString("Print Name", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1070, 3310)
    '    'MyGraphics.DrawLine(New Pen(Color.Black, 4), 1050, 3420, 2160, 3420)
    '    'MyGraphics.DrawString("Date", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1070, 3490)
    '    'MyGraphics.DrawString("/", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1300, 3490)
    '    'MyGraphics.DrawString("/", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1500, 3490)
    '    'MyGraphics.DrawString("Time", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1620, 3490)
    '    'MyGraphics.DrawString(":", New Font("Zurich LtCn BT", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 1900, 3490)

    '    'MyGraphics.DrawLine(New Pen(Color.Black, 4), 1050, 3560, 2160, 3560)

    '    'MyGraphics.DrawLine(New Pen(Color.Black, 4), 700, 3410, 700, 3260)


    '    'MyGraphics.DrawString(TotalPallets, New Font("Zurich LtCn BT", 90, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 360, 3260)
    '    'MyGraphics.DrawString("Driver", New Font("Zurich LtCn BT", 56, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 360, 3410)
    '    'MyGraphics.DrawString("No.", New Font("Zurich LtCn BT", 56, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 360, 3480)
    '    'MyGraphics.DrawString("THIS ITEM WILL BE SUBJECTED TO SECURITY SCREENING AND CLEARING", New Font("Verdana", 41, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 330, 3590)
    '    'MyGraphics.DrawLine(New Pen(Color.Black, 4), 350, 3410, 1050, 3410)  'inner rectangle hori

    '    ' -----------------> INNER RECTANGLE  stop<------------------------

    '    Dim imgbar As Bitmap
    '    imgbar = createBarcode128(sTrackNo)

    '    ' MyGraphics.DrawImage(img, 100, 630, 500, 170)

    '    MyGraphics.DrawImage(imgbar, 100, 3140, 2460, 1500)
    '    Dim strterms As String = "Carrier's Terms And Conditions Apply. Dangerous Goods Consigned WithIn"
    '    MyGraphics.DrawString(strterms.ToUpper(), New Font("Verdana", 41, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 4620)


    '    MyGraphics.Flush()
    '    Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(1400, 2200, Nothing, System.IntPtr.Zero)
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

    '        ''''Printing''''''
    '        Try

    '        Catch ex As Exception

    '        End Try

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

    Public Function PrintPalletLabelOld(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer, ByVal ConsignNumber As String) As String

        Dim strThrumbPath As String = ""
        Dim dblVolume As Double = 0.0
        Dim dblLength As Double = 0.0
        Dim dblWidth As Double = 0.0
        Dim dblHeight As Double = 0.0
        Dim dblQunatity As Double = 0.0
        Dim strRFFU As String = "", strQRbarcodedata As String = "", strItembarcodeformat As String = "", padNo As String = "", strITEM_SSCCbarcodeformat As String = ""
        Dim strRecNam1 As String = "", strRecNam2 As String = "", strRecAdd1 As String = "", strRecAdd2 As String = "", strRecLoc As String = "", strRecZipCode As String = ""
        Dim strAccountNo As String = "", servicename As String = "", NumericServiceCode As String = ""

        Dim strSndName1 As String = "", strSndAdd1 As String = "", strSndAdd2 As String = "", strSndPhno As String = "", strSndcity As String = ""
        Dim strSndstate As String = "", strSndZip As String = "", SplIns1 As String = "", SplIns2 As String = "", SplIns3 As String = ""


        Dim strCubicVolume As Decimal = 0.0
        Dim strCubicLength As Integer = 0
        Dim strCubicWidth As Integer = 0
        Dim strCubicHeight As Integer = 0
        Dim strCubicQty As Integer = 0

        Dim strlinewt As String = ""
        Dim strcubicvolume1 As String = ""

        Dim spath As [String]
        Dim MyXml As New XmlDocument

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
        spath = labelpath
        Dim LabelUrl As String = ""
        LabelUrl = htmlpath & "LABEL_" & sTrackNo & ".GIF"
        Dim strExportFile As String = (spath & sTrackNo & ".GIF")

        Try
            sTrackNo = sTrackNo.Replace("-", "")
        Catch ex As Exception

        End Try
        Dim img As Bitmap

        img = DirectCast(Code128Rendering.MakeBarcodeImage(sTrackNo, 2, True), System.Drawing.Bitmap)

        Dim bmpImage As New Bitmap(1, 1)

        Dim MySmallFont As New Font("Tahoma", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Tahoma", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontTop As New Font("Tahoma", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont As New Font("Tahoma", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFontDG As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(1200, 2400))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)

        Dim thickPen1 As Pen = New Pen(Color.Black, 4)

        Dim yellowPen As New Pen(Color.Yellow, 40)

        Dim BaseRect3 As New RectangleF(45, 20, 1100, 2364)
        Dim ArcRect3 As New RectangleF(BaseRect3.Location, New SizeF(100, 100))

        MyGraphics.DrawArc(yellowPen, ArcRect3, 180, 90)
        MyGraphics.DrawLine(yellowPen, 45 + CInt(100 / 2), 20, 45 + 1100 - CInt(100 / 2), 20)


        ArcRect3.X = BaseRect3.Right - 100
        MyGraphics.DrawArc(yellowPen, ArcRect3, 270, 90)
        MyGraphics.DrawLine(yellowPen, 45 + 1100, 20 + CInt(100 / 2), 45 + 1100, 20 + 2364 - CInt(100 / 2))

        ArcRect3.Y = BaseRect3.Bottom - 100
        MyGraphics.DrawArc(yellowPen, ArcRect3, 0, 90)
        MyGraphics.DrawLine(yellowPen, 45 + CInt(100 / 2), 20 + 2364, 45 + 1100 - CInt(100 / 2), 20 + 2364)



        ArcRect3.Y = BaseRect3.Bottom - 100
        MyGraphics.DrawArc(yellowPen, ArcRect3, 0, 90)
        MyGraphics.DrawLine(yellowPen, 45 + CInt(100 / 2), 20 + 2364, 45 + 1100 - CInt(100 / 2), 20 + 2364)

        ArcRect3.X = BaseRect3.Left
        MyGraphics.DrawArc(yellowPen, ArcRect3, 90, 90)
        MyGraphics.DrawLine(yellowPen, 45, 20 + CInt(100 / 2), 45, 20 + 2364 - CInt(100 / 2))

        Dim thickPen As Pen = New Pen(Color.Black, 7)
        Try
            If MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToString().ToUpper() = "Y" Or MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToString().ToUpper() = "TRUE" Then
                MyGraphics.FillRectangle(New SolidBrush(Color.Black), 650, 75, 410, 120)
                MyGraphics.DrawString("DANGEROUS", New Font("Tahoma", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 650, 95)
            Else
                MyGraphics.DrawRectangle(thickPen, New Rectangle(900, 60, 400, 240))
                MyGraphics.DrawString("SYD", New Font("Tahoma", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 910, 75)

            End If
        Catch ex As Exception
            MyGraphics.DrawRectangle(thickPen, New Rectangle(900, 60, 400, 240))
            MyGraphics.DrawString("SYD", New Font("Tahoma", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 910, 75)

        End Try



        MyGraphics.DrawString("Toll IPEC", New Font("Tahoma", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 85, 70)
        MyGraphics.DrawString(MyXml.GetElementsByTagName("ServiceType")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 350, 70)

        MyGraphics.DrawString("C/N: ", New Font("Tahoma", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 85, 132)
        MyGraphics.DrawString(ConsignNumber, New Font("Tahoma", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 170, 130)


        strITEM_SSCCbarcodeformat = sTrackNo

        If strITEM_SSCCbarcodeformat = "" Then
            strQRbarcodedata = strQRbarcodedata & strItembarcodeformat.PadRight(32, " "c)
        Else
            If strITEM_SSCCbarcodeformat.Length > 32 Then
                strITEM_SSCCbarcodeformat = strITEM_SSCCbarcodeformat.Substring(0, 31)
                padNo = 0
                padNo = 32 - strITEM_SSCCbarcodeformat.Length
                strQRbarcodedata = strQRbarcodedata & strITEM_SSCCbarcodeformat & strItembarcodeformat.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 32 - strITEM_SSCCbarcodeformat.Length

                strQRbarcodedata = strQRbarcodedata & strITEM_SSCCbarcodeformat & strItembarcodeformat.PadRight(padNo, " "c)
            End If
        End If


        strQRbarcodedata = strQRbarcodedata & MyXml.GetElementsByTagName("ServiceType")(0).InnerText

        Dim strshiptocompany As String = shipTo.GetElementsByTagName("CompanyName")(0).InnerText
        If strshiptocompany = "" Then
            strQRbarcodedata = strQRbarcodedata & strRecNam1.PadRight(40, " "c)
        Else
            If strshiptocompany.Length > 40 Then
                strshiptocompany = strshiptocompany.Substring(0, 39)
                padNo = 0
                padNo = 40 - strshiptocompany.Length
                strQRbarcodedata = strQRbarcodedata & strshiptocompany & strRecNam1.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 40 - strshiptocompany.Length

                strQRbarcodedata = strQRbarcodedata & strshiptocompany & strRecNam1.PadRight(padNo, " "c)
            End If
        End If


        MyGraphics.DrawString(strshiptocompany.ToUpper(), New Font("Tahoma", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 85, 200)


        Dim strshitoaddline1 As String = shipTo.GetElementsByTagName("StreetLine1")(0).InnerText
        If strshitoaddline1 = "" Then
            strQRbarcodedata = strQRbarcodedata & strRecAdd1.PadRight(30, " "c)
        Else
            If strshitoaddline1.Length > 30 Then
                strshitoaddline1 = strshitoaddline1.Substring(0, 29)
                padNo = 0
                padNo = 30 - strshitoaddline1.Length
                strQRbarcodedata = strQRbarcodedata & strshitoaddline1 & strRecAdd1.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strshitoaddline1.Length
                strQRbarcodedata = strQRbarcodedata & strshitoaddline1 & strRecAdd1.PadRight(padNo, " "c)
            End If
        End If



        MyGraphics.DrawString(strshitoaddline1.ToUpper(), New Font("Tahoma", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 85, 240)



        Dim strshitoaddline2 As String = shipTo.GetElementsByTagName("StreetLine2")(0).InnerText
        If strshitoaddline2 = "" Then
            strQRbarcodedata = strQRbarcodedata & strRecAdd2.PadRight(30, " "c)
        Else
            If strshitoaddline2.Length > 30 Then
                strshitoaddline2 = strshitoaddline2.Substring(0, 29)
                padNo = 0
                padNo = 30 - strshitoaddline2.Length
                strQRbarcodedata = strQRbarcodedata & strshitoaddline2 & strRecAdd2.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strshitoaddline2.Length

                strQRbarcodedata = strQRbarcodedata & strshitoaddline2 & strRecAdd2.PadRight(padNo, " "c)
            End If
        End If



        MyGraphics.DrawString(strshitoaddline2.ToUpper(), New Font("Tahoma", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 85, 280)


        Dim strshiptocity As String = shipTo.GetElementsByTagName("City")(0).InnerText
        If strshiptocity = "" Then
            strQRbarcodedata = strQRbarcodedata & strRecLoc.PadRight(30, " "c)
        Else
            If strshiptocity.Length > 30 Then
                strshiptocity = strshiptocity.Substring(0, 29)
                padNo = 0
                padNo = 30 - strshiptocity.Length
                strQRbarcodedata = strQRbarcodedata & strshiptocity & strRecLoc.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strshiptocity.Length

                strQRbarcodedata = strQRbarcodedata & strshiptocity & strRecLoc.PadRight(padNo, " "c)
            End If
        End If




        MyGraphics.DrawString(strshiptocity.ToUpper(), New Font("Tahoma", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 85, 320)


        Dim strshiptostate As String = shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText
        MyGraphics.DrawString(strshiptostate.ToUpper(), New Font("Tahoma", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 850, 420)


        Dim strshiptozipcode As String = shipTo.GetElementsByTagName("PostalCode")(0).InnerText

        If strshiptozipcode.Length = 3 Then
            strshiptozipcode = "0" & strshiptozipcode
        End If

        If strshiptozipcode = "" Then
            strQRbarcodedata = strQRbarcodedata & strRecZipCode.PadRight(6, " "c)
        Else
            If strshiptozipcode.Length > 6 Then
                strshiptozipcode = strshiptozipcode.Substring(0, 5)
                padNo = 0
                padNo = 6 - strshiptozipcode.Length
                strQRbarcodedata = strQRbarcodedata & strshiptozipcode & strRecZipCode.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 6 - strshiptozipcode.Length

                strQRbarcodedata = strQRbarcodedata & strshiptozipcode & strRecZipCode.PadRight(padNo, " "c)
            End If
        End If

        MyGraphics.DrawString(strshiptozipcode.ToUpper(), New Font("Tahoma", 65, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 850, 470)

        Dim strSplIns1 As String = ""
        strSplIns1 = MyXml.GetElementsByTagName("PoNumber")(0).InnerText

        If strSplIns1 = "" Then
            strSplIns1 = strSplIns1 & strSplIns1.PadRight(30, " "c)
        Else
            If strSplIns1.Length > 30 Then
                strSplIns1 = strSplIns1.Substring(0, 29)
                padNo = 0
                padNo = 30 - strSplIns1.Length
                strSplIns1 = strSplIns1 & SplIns1.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strSplIns1.Length

                strSplIns1 = strSplIns1 & SplIns1.PadRight(padNo, " "c)
            End If
        End If

        Dim strSplIns2 As String = ""
        strSplIns2 = MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText

        If strSplIns2 = "" Then
            strSplIns2 = strSplIns2 & strSplIns2.PadRight(30, " "c)
        Else
            If strSplIns2.Length > 30 Then
                strSplIns2 = strSplIns2.Substring(0, 29)
                padNo = 0
                padNo = 30 - strSplIns2.Length
                strSplIns2 = strSplIns2 & SplIns2.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strSplIns2.Length

                strSplIns2 = strSplIns2 & SplIns2.PadRight(padNo, " "c)
            End If
        End If

        Dim strSplIns3 As String = ""
        strSplIns3 = MyXml.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText

        If strSplIns3 = "" Then
            strSplIns3 = strSplIns3 & strSplIns3.PadRight(30, " "c)
        Else
            If strSplIns3.Length > 30 Then
                strSplIns3 = strSplIns3.Substring(0, 29)
                padNo = 0
                padNo = 30 - strSplIns3.Length
                strSplIns3 = strSplIns3 & SplIns3.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strSplIns3.Length

                strSplIns3 = strSplIns3 & SplIns3.PadRight(padNo, " "c)
            End If
        End If
        '<-------------ShipFrom Address---------------------->


        Dim strSendername1 As String = ""
        strSendername1 = shipFrom.GetElementsByTagName("CompanyName")(0).InnerText

        If strSendername1 = "" Then
            strSendername1 = strSendername1 & strSendername1.PadRight(30, " "c)
        Else
            If strSendername1.Length > 30 Then
                strSendername1 = strSendername1.Substring(0, 29)
                padNo = 0
                padNo = 30 - strSendername1.Length
                strSendername1 = strSendername1 & strSndPhno.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strSendername1.Length

                strSendername1 = strSendername1 & strSndPhno.PadRight(padNo, " "c)
            End If
        End If

        Dim strSenderPhNo As String = ""
        strSenderPhNo = shipFrom.GetElementsByTagName("Phone")(0).InnerText

        If strSenderPhNo = "" Then
            strSenderPhNo = strSenderPhNo & strSenderPhNo.PadRight(11, " "c)
        Else
            If strSenderPhNo.Length > 11 Then
                strSenderPhNo = strSenderPhNo.Substring(0, 10)
                padNo = 0
                padNo = 11 - strSenderPhNo.Length
                strSenderPhNo = strSenderPhNo & strSndPhno.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 11 - strSenderPhNo.Length

                strSenderPhNo = strSenderPhNo & strSndPhno.PadRight(padNo, " "c)
            End If
        End If

        Dim strSenderAdd1 As String = ""
        strSenderAdd1 = shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText

        If strSenderAdd1 = "" Then
            strSenderAdd1 = strSenderAdd1 & strSenderAdd1.PadRight(20, " "c)
        Else
            If strSenderAdd1.Length > 20 Then
                strSenderAdd1 = strSenderAdd1.Substring(0, 19)
                padNo = 0
                padNo = 20 - strSenderAdd1.Length
                strSenderAdd1 = strSenderAdd1 & strSndAdd1.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 20 - strSenderAdd1.Length

                strSenderAdd1 = strSenderAdd1 & strSndAdd1.PadRight(padNo, " "c)
            End If
        End If



        Dim strSenderAdd2 As String = ""
        strSenderAdd2 = shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText

        If strSenderAdd2 = "" Then
            strSenderAdd2 = strSenderAdd2 & strSenderAdd2.PadRight(20, " "c)
        Else
            If strSenderAdd2.Length > 20 Then
                strSenderAdd2 = strSenderAdd2.Substring(0, 19)
                padNo = 0
                padNo = 20 - strSenderAdd2.Length
                strSenderAdd2 = strSenderAdd2 & strSndAdd2.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 20 - strSenderAdd2.Length

                strSenderAdd2 = strSenderAdd2 & strSndAdd2.PadRight(padNo, " "c)
            End If
        End If



        Dim strSenderCity As String = ""
        strSenderCity = shipFrom.GetElementsByTagName("City")(0).InnerText

        If strSenderCity = "" Then
            strSenderCity = strSenderCity & strSenderCity.PadRight(30, " "c)
        Else
            If strSenderCity.Length > 30 Then
                strSenderCity = strSenderCity.Substring(0, 29)
                padNo = 0
                padNo = 30 - strSenderCity.Length
                strSenderCity = strSenderCity & strSndcity.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 30 - strSenderCity.Length

                strSenderCity = strSenderCity & strSndcity.PadRight(padNo, " "c)
            End If
        End If

        Dim strSenderState As String = ""
        strSenderState = shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText

        If strSenderState = "" Then
            strSenderState = strSenderState & strSenderState.PadRight(3, " "c)
        Else
            If strSenderState.Length > 3 Then
                strSenderState = strSenderState.Substring(0, 2)
                padNo = 0
                padNo = 3 - strSenderState.Length
                strSenderState = strSenderState & strSndstate.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 3 - strSenderState.Length

                strSenderState = strSenderState & strSndstate.PadRight(padNo, " "c)
            End If
        End If

        Dim strSenderZipCode As String = ""
        strSenderZipCode = shipFrom.GetElementsByTagName("PostalCode")(0).InnerText

        If strSenderZipCode = "" Then
            strSenderZipCode = strSenderZipCode & strSenderZipCode.PadRight(6, " "c)
        Else
            If strSenderZipCode.Length > 6 Then
                strSenderZipCode = strSenderZipCode.Substring(0, 5)
                padNo = 0
                padNo = 6 - strSenderZipCode.Length
                strSenderZipCode = strSenderZipCode & strSndZip.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 6 - strSenderZipCode.Length

                strSenderZipCode = strSenderZipCode & strSndZip.PadRight(padNo, " "c)
            End If
        End If

        MyGraphics.DrawString("FROM:", New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 162, 1115)
        MyGraphics.DrawString(strSendername1.ToUpper() + "   Ph:" + strSenderPhNo, New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 260, 1115)
        'MyGraphics.DrawString("Ph:", New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 520, 1115)
        'MyGraphics.DrawString(strSenderPhNo, New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 570, 1115)
        MyGraphics.DrawString(strSenderAdd1.ToUpper(), New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 260, 1145)
        MyGraphics.DrawString(strSenderAdd2.ToUpper(), New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 1145)
        MyGraphics.DrawString(strSenderCity.ToUpper() + " " + strSenderState.ToUpper() + " " + strSenderZipCode.ToUpper(), New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 263, 1175)
        'MyGraphics.DrawString(strSenderState.ToUpper(), New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 400, 1175)
        'MyGraphics.DrawString(strSenderZipCode.ToUpper(), New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 480, 1175)




        Dim straccountnum As String = ""
        straccountnum = MyXml.GetElementsByTagName("AccountNumber")(0).InnerText

        If straccountnum = "" Then
            strQRbarcodedata = strQRbarcodedata & straccountnum.PadRight(10, " "c)
        Else
            If straccountnum.Length > 10 Then
                straccountnum = straccountnum.Substring(0, 9)
                padNo = 0
                padNo = 10 - straccountnum.Length
                strQRbarcodedata = strQRbarcodedata & straccountnum & strAccountNo.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 10 - straccountnum.Length

                strQRbarcodedata = strQRbarcodedata & straccountnum & strAccountNo.PadRight(padNo, " "c)
            End If
        End If


        Dim strChargeCode As String = MyXml.GetElementsByTagName("PaymentType")(0).InnerText
        If strChargeCode.ToUpper() = "SENDER" Then
            strChargeCode = "S"
        ElseIf strChargeCode.ToUpper() = "RECEIVER" Then
            strChargeCode = "R"
        Else
            strChargeCode = "3"
        End If

        strQRbarcodedata = strQRbarcodedata & strChargeCode.PadRight(1, " "c)



        Dim strLINEWEIGHT As Decimal = 0.0
        strLINEWEIGHT = Convert.ToDouble(MyXml.GetElementsByTagName("WeightValue")(Palletno).InnerText.ToString())

        Dim strweightid As String = MyXml.GetElementsByTagName("WeightUnits")(0).InnerText

        If strweightid.ToUpper().Contains("LB") Then
            Try
                strLINEWEIGHT = strLINEWEIGHT * 0.45359237
            Catch ex As Exception
            End Try
        End If

        strLINEWEIGHT = Math.Round(strLINEWEIGHT, 1)

        '  Dim strlinewt As String = RemovesplCharacters(strLINEWEIGHT.ToString())
        strlinewt = strLINEWEIGHT.ToString()



        Try

            Dim strdimensionid As String = MyXml.GetElementsByTagName("DimensionUnit")(0).InnerText
            If strdimensionid = "IN" Then

                dblLength = dblLength + Double.Parse(MyXml.GetElementsByTagName("Length")(0).InnerText) * 2.54
                dblWidth = dblWidth + Double.Parse(MyXml.GetElementsByTagName("width")(0).InnerText) * 2.54
                dblHeight = dblHeight + Double.Parse(MyXml.GetElementsByTagName("height")(0).InnerText) * 2.54

            Else

                dblLength = dblLength + Double.Parse(MyXml.GetElementsByTagName("Length")(0).InnerText)
                dblWidth = dblWidth + Double.Parse(MyXml.GetElementsByTagName("width")(0).InnerText)
                dblHeight = dblHeight + Double.Parse(MyXml.GetElementsByTagName("height")(0).InnerText)
            End If


        Catch ex1 As Exception
        End Try
        strCubicLength = Convert.ToInt32(dblLength)
        strCubicWidth = Convert.ToInt32(dblWidth) ' Integer.Parse(dblWidth.ToString())
        strCubicHeight = Convert.ToInt32(dblHeight) ' Integer.Parse(dblHeight.ToString())
        strCubicVolume = dblLength * dblWidth * dblHeight
        ' strCubicVolume = (strCubicLength / 100) * (strCubicWidth / 100) * (strCubicHeight / 100) * strCubicQty

        strCubicVolume = strCubicVolume / 1000000   ' to convert cm to metres
        strCubicVolume = Math.Round(strCubicVolume, 3)
        strcubicvolume1 = removespecialcharacters(strCubicVolume.ToString())







        Dim strlineInfo() As String
        strlineInfo = strlinewt.Split(".")
        If (strlineInfo.Length > 1) Then
            If strlineInfo(1).ToString() = "0" Then
                strlinewt = strlineInfo(0).ToString() + "0"
            Else
                strlinewt = strlineInfo(0).ToString() + strlineInfo(1).ToString()

            End If

        Else
            strlinewt = strlineInfo(0).ToString() + "0"
        End If



        strQRbarcodedata = strQRbarcodedata & strlinewt.PadLeft(6, "0"c)


        Dim strLINECOMMOD As String = ""
        strQRbarcodedata = strQRbarcodedata & strLINECOMMOD.PadRight(2, " "c)


        Dim strDG_FLAG As String = "N"
        Dim strATL_FLAG As String = "N"
        Dim strSEC_FLAG As String = "N"

        strQRbarcodedata = strQRbarcodedata & strDG_FLAG & strATL_FLAG & strSEC_FLAG

        strQRbarcodedata = strQRbarcodedata & strRFFU.PadRight(3, " "c)

        strQRbarcodedata = strQRbarcodedata.ToUpper()

        Dim strlength As String = strQRbarcodedata.Length

        Dim bImage2 As Bitmap
        bImage2 = createQRbarcode(strQRbarcodedata)

        MyGraphics.DrawImage(bImage2, 130, 450, 380, 380)

        Dim strxml As String = ""
        Dim strshitocont As String = shipTo.GetElementsByTagName("Contact")(0).InnerText
        If strshitocont = "" Then
            strxml = strxml & strRecNam2.PadRight(20, " "c)
        Else
            If strshitocont.Length > 20 Then
                strshitocont = strshitocont.Substring(0, 19)
                padNo = 0
                padNo = 20 - strshitocont.Length
                strxml = strxml & strshitocont & strRecNam2.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = 20 - strshitocont.Length
                ' MyXML.GetElementsByTagName("ShipToContact")[0].InnerText;
                strxml = strxml & strshitocont & strRecNam2.PadRight(padNo, " "c)
            End If
        End If


        MyGraphics.DrawString("Att:", New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 550, 550)
        MyGraphics.DrawString(strshitocont, New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 600, 550)

        MyGraphics.DrawString("Ph:", New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 550, 590)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 600, 590)


        MyGraphics.DrawString(strSplIns1, New Font("Tahoma", 27, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 550, 650)
        MyGraphics.DrawString(strSplIns2, New Font("Tahoma", 27, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 550, 695)
        MyGraphics.DrawString(strSplIns3, New Font("Tahoma", 27, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 550, 740)

        Dim strDate1 As String = ""
        strDate1 = MyXml.GetElementsByTagName("ShipDate")(0).InnerText
        Dim strDate As String = Date.Now.ToString("dd MMM yyyy")



        MyGraphics.DrawRectangle(New Pen(Color.Black, 2), New Rectangle(925, 800, 180, 200))
        MyGraphics.DrawString("Item No.", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 930, 810)

        MyGraphics.DrawString((Palletno + 1).ToString(), New Font("Tahoma", 35, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 980, 850)

        MyGraphics.DrawString("Tot. Items", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 925, 895)

        MyGraphics.DrawString(TotalPallets, New Font("Tahoma", 35, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 980, 940)


        MyGraphics.DrawString("Dispatched:", New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 750, 1015)

        MyGraphics.DrawString(strDate, New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 930, 1015)

        MyGraphics.DrawString("C/N: ", New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 740, 1055)
        MyGraphics.DrawString(ConsignNumber, New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 820, 1055)
        Dim Totalweight As Double = 0
        Try
            Totalweight = Convert.ToDouble(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText.ToString())
            Try
                If strweightid.ToUpper().Contains("LB") Then
                    Try
                        Totalweight = Totalweight * 0.45359237
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception

            End Try
            Try
                Totalweight = Math.Round(Totalweight, 1)
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        MyGraphics.DrawString("Total Kg", New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 900, 1095)
        MyGraphics.DrawString(Totalweight.ToString(), New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 900, 1130)
        MyGraphics.DrawString("Total m3", New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 900, 1175)
        MyGraphics.DrawString(strcubicvolume1, New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 900, 1215)
        MyGraphics.DrawString("Dispatched:", New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 900, 1255)
        MyGraphics.DrawString(strDate, New Font("Tahoma", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 900, 1295)

        Dim pTrackNo As String = ""
        pTrackNo = sTrackNo  '"6420446883340000001001"

        MyGraphics.DrawString("From:", New Font("Tahoma", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 110, 850)
        MyGraphics.DrawString(strSendername1.ToUpper() + "   Ph:" + strSenderPhNo, New Font("Tahoma", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 850)
        'MyGraphics.DrawString("Ph:", New Font("Tahoma", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 430, 850)
        'MyGraphics.DrawString(strSenderPhNo, New Font("Tahoma", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 480, 850)
        MyGraphics.DrawString(strSenderAdd1.ToUpper() + ", " + strSenderAdd2.ToUpper(), New Font("Tahoma", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 210, 880)
        'MyGraphics.DrawString(strSenderAdd2.ToUpper(), New Font("Tahoma", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 510, 880)
        MyGraphics.DrawString(strSenderCity.ToUpper() + " " + strSenderState.ToUpper() + " " + strSenderZipCode.ToUpper(), New Font("Tahoma", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 210, 910)
        'MyGraphics.DrawString(strSenderState.ToUpper(), New Font("Tahoma", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 910)
        'MyGraphics.DrawString(strSenderZipCode.ToUpper(), New Font("Tahoma", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 390, 910)



        MyGraphics.DrawRectangle(New Pen(Color.Black, 2), New Rectangle(750, 1230, 100, 100))
        MyGraphics.DrawString("DGs", New Font("Tahoma", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 770, 1240)
        'MyGraphics.DrawString("NO", New Font("Tahoma", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 750, 1280)
        Try
            If MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToString().ToUpper() = "Y" Or MyXml.GetElementsByTagName("HAZFlag")(0).InnerText.ToString().ToUpper() = "TRUE" Then
                MyGraphics.DrawString("YES", New Font("Tahoma", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 760, 1280)
            Else
                MyGraphics.DrawString("NO", New Font("Tahoma", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 760, 1280)
            End If

        Catch ex As Exception
            MyGraphics.DrawString("NO", New Font("Tahoma", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 750, 1280)
        End Try


        MyGraphics.DrawString("C/N Ref:", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 110, 948)
        MyGraphics.DrawString(ConsignNumber, New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 250, 950)
        MyGraphics.DrawString("Line Refs:", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 110, 979)
        MyGraphics.DrawString(MyXml.GetElementsByTagName("PoNumber")(0).InnerText, New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 270, 980)
        MyGraphics.DrawString("Other Refs:", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 110, 1010)
        MyGraphics.DrawString(MyXml.GetElementsByTagName("InvoiceNumber")(0).InnerText, New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 290, 1010)
        MyGraphics.DrawString("Desc:CARTON", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 110, 1040)

        Dim strToll As String = "Toll IPEC - Road Express"
        MyGraphics.DrawString(strToll, New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 153, 1080)




        ' Dim strsplinsline1 As String = "Special Instructions Line 1"
        MyGraphics.DrawString(strSplIns1, New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 162, 1218)

        ' Dim strsplinsline2 As String = "Special Instructions Line 2"
        MyGraphics.DrawString(strSplIns2, New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 162, 1245)

        'Dim strsplinsline3 As String = "Special Instructions Line 3"
        MyGraphics.DrawString(strSplIns3, New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 162, 1275)

        MyGraphics.DrawString("C/N Ref:", New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 162, 1310)
        MyGraphics.DrawString(ConsignNumber, New Font("Tahoma", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 275, 1310)

        ' -----------------> INNER RECTANGLE  start<------------------------


        MyGraphics.DrawRectangle(Pens.Black, New Rectangle(155, 1350, 930, 480)) 'Receiver rectangle
        MyGraphics.DrawString(strshiptocompany.ToUpper(), New Font("Tahoma", 34, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 160, 1360)
        MyGraphics.DrawString(strshitoaddline1.ToUpper(), New Font("Tahoma", 34, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 160, 1405)
        MyGraphics.DrawString(strshitoaddline2.ToUpper(), New Font("Tahoma", 34, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 160, 1450)
        MyGraphics.DrawString(strshiptocity.ToUpper(), New Font("Tahoma", 34, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 160, 1495)
        MyGraphics.DrawString(strshiptostate.ToUpper(), New Font("Tahoma", 34, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 445, 1495)
        MyGraphics.DrawString(strshiptozipcode.ToUpper(), New Font("Tahoma", 34, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 570, 1495)



        MyGraphics.DrawString("Received Item In", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 165, 1560)
        MyGraphics.DrawString("Good Order:", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 165, 1590)
        MyGraphics.DrawRectangle(Pens.Black, New Rectangle(175, 1630, 350, 150))
        MyGraphics.DrawString("Signed", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 535, 1570)
        MyGraphics.DrawLine(Pens.Black, 535, 1610, 1080, 1610)
        MyGraphics.DrawString("Print Name", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 535, 1655)
        MyGraphics.DrawLine(Pens.Black, 535, 1690, 1080, 1690)
        MyGraphics.DrawString("Date", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 535, 1745)
        MyGraphics.DrawString("/", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 650, 1745)
        MyGraphics.DrawString("/", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 750, 1745)
        MyGraphics.DrawString("Time", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 810, 1745)
        MyGraphics.DrawString(":", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 950, 1745)

        MyGraphics.DrawLine(Pens.Black, 535, 1780, 1080, 1780)

        MyGraphics.DrawLine(Pens.Black, 350, 1705, 350, 1630)


        MyGraphics.DrawString(TotalPallets, New Font("Tahoma", 45, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 180, 1630)
        MyGraphics.DrawString("Driver", New Font("Tahoma", 23, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 180, 1705)
        MyGraphics.DrawString("No.", New Font("Tahoma", 23, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 180, 1740)
        MyGraphics.DrawString("THIS ITEM WILL BE SUBJECTED TO SECURITY SCREENING AND CLEARING", New Font("Tahoma", 17, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 165, 1795)
        MyGraphics.DrawLine(Pens.Black, 175, 1705, 525, 1705)  'inner rectangle hori

        ' -----------------> INNER RECTANGLE  stop<------------------------

        Dim imgbar As Bitmap
        imgbar = createBarcode128(sTrackNo)

        ' MyGraphics.DrawImage(img, 100, 630, 500, 170)

        'MyGraphics.DrawImage(imgbar, 50, 1850, 1080, 500)
        Dim strterms As String = "Carrier's Terms And Conditions Apply. Dangerous Goods Consigned WithIn"
        MyGraphics.DrawString(strterms.ToUpper(), New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 65, 2300)


        MyGraphics.Flush()
        Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(700, 1100, Nothing, System.IntPtr.Zero)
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

            ''''Printing''''''
            Try

            Catch ex As Exception

            End Try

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
    Function createQRbarcode(ByVal QRdata As String) As Bitmap
        Dim barcode As QRCode = New QRCode

        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode1 As Bitmap
        barcode1 = DirectCast(temp, Image)

        barcode.Data = QRdata

        barcode.DataMode = QRCodeDataMode.Auto
        barcode.Version = QRCodeVersion.V1
        barcode.ECL = QRCodeECL.L
        barcode.ProcessTilde = True

        ' Barcode Size Related Settings
        barcode.UOM = UnitOfMeasure.PIXEL
        barcode.X = 3
        barcode.LeftMargin = 0
        barcode.RightMargin = 0
        barcode.TopMargin = 0
        barcode.BottomMargin = 0
        barcode.Resolution = 600 '96
        barcode.Rotate = Rotate.Rotate0
        Try
            barcode1 = barcode.drawBarcode()
        Catch ex As Exception
        End Try
        Return barcode1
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
    Function createBarcode128(ByVal TrackingNo As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.Linear.Linear

        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap
        barcode = DirectCast(temp, Image)

        b.Data = TrackingNo
        b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
        Try
            barcode = b.drawBarcode()
        Catch ex As Exception
        End Try

        Return barcode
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
                    If globalprinter = "" Then
                        PrintDocument1.PrinterSettings.PrinterName = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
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

        Dim strCarrier As String = CarrierName.ToUpper
        Select Case strCarrier
            Case "UPS"
                im.RotateFlip(RotateFlipType.Rotate90FlipNone)

                e.Graphics.DrawImage(im, 0, 8, 390, 590)

            Case "FEDEX"

                e.Graphics.DrawImage(im, 0, 0, 390, labellength)

            Case "DHL"
                im.RotateFlip(RotateFlipType.Rotate270FlipNone)

                e.Graphics.DrawImage(im, -60, -10, 900, 700)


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
                'e.Graphics.DrawImage(im, 0, 0, 390, 600)
                Try
                    If CarrierlabelLength > 0 Then
                        e.Graphics.DrawImage(im, 0, 0, 390, CarrierlabelLength)
                    Else
                        e.Graphics.DrawImage(im, 0, 0, 390, 600)
                    End If
                Catch ex As Exception
                    e.Graphics.DrawImage(im, 0, 0, 390, 600)
                End Try

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try

    End Sub
    Public Function ProcessEOD(ByVal sxml As String, ByVal tar As String)
        Dim strConData As String = ""
        Dim strFilename As String = ""
        Dim strResultXML As String = ""
        Dim ServiceCode As String = ""
        Dim servicename As String
        Try
            Myxml.LoadXml(sxml)
            Dim shipmentlist As New XmlDocument()
            strFilename = "T1250_" & Myxml.GetElementsByTagName("MeterNumber")(0).InnerText & "_" & DateTime.Now.ToString("yyyyMMddHHmss") & ".DAT"
            For i As Integer = 0 To Myxml.GetElementsByTagName("ShipmentDetails").Count - 1
                shipmentlist.LoadXml(Myxml.GetElementsByTagName("ShipmentDetails")(i).OuterXml)
                Dim Packagelist As XmlNodeList = shipmentlist.SelectNodes("ShipmentDetails/Packagedetails")
                For j As Integer = 0 To Packagelist.Count - 1

                    Dim shipfrom As New XmlDocument()
                    Dim shipto As New XmlDocument()
                    Try
                        shipfrom.LoadXml(shipmentlist.GetElementsByTagName("ShipFrom")(0).OuterXml)
                        shipto.LoadXml(shipmentlist.GetElementsByTagName("ShipTo")(0).OuterXml)
                    Catch ex As Exception
                    End Try
                    '*********************************************************
                    Try
                        ServiceCode = shipmentlist.GetElementsByTagName("ServiceType")(0).InnerText
                    Catch ex As Exception
                    End Try


                    Try
                        servicename = "ROAD EXPRESS" 'shipmentlist.GetElementsByTagName("ServiceType")(0).InnerText.Split("-")
                        'ServiceCode = servicename(1).ToString()
                    Catch ex As Exception
                        ServiceCode = shipmentlist.GetElementsByTagName("ServiceType")(0).InnerText
                    End Try
                    '************************************************************
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("TrackingNo")(0).InnerText.Substring(6, 13), 20)
                    strConData = strConData & "00YRDR "
                    strConData = strConData & GetExactStringlength(ServiceCode, 2)
                    strConData = strConData & GetExactStringlength(Myxml.GetElementsByTagName("MeterNumber")(0).InnerText, 4)  ''SystemID
                    strConData = strConData & GetExactStringlength(Convert.ToDateTime(Myxml.GetElementsByTagName("ShipDate")(0).InnerText).ToString("yyMMdd"), 6)  ''Despatch Date
                    strConData = strConData & GetExactStringlength(String.Empty.ToString(), 2)
                    strConData = strConData & GetExactStringlength(shipto.GetElementsByTagName("ShipToCompanyName")(0).InnerText, 40)
                    strConData = strConData & GetExactStringlength(shipto.GetElementsByTagName("ShipToAddressLine1")(0).InnerText, 30)
                    strConData = strConData & GetExactStringlength(shipto.GetElementsByTagName("ShipToAddressLine2")(0).InnerText, 30)
                    strConData = strConData & GetExactStringlength(shipto.GetElementsByTagName("ShipToCity")(0).InnerText, 30)
                    strConData = strConData & GetExactStringlength(shipto.GetElementsByTagName("ShipToZipCode")(0).InnerText, 6)
                    strConData = strConData & GetExactStringlength(Convert.ToDateTime(shipmentlist.GetElementsByTagName("EarlyDelDate")(0).InnerText).ToString("yyMMdd"), 6)
                    strConData = strConData & GetExactStringlength(Convert.ToDateTime(shipmentlist.GetElementsByTagName("LateDelDate")(0).InnerText).ToString("yyMMdd"), 6)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("EarlyDeliveryTime")(0).InnerText, 4)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("LateDeliveryTime")(0).InnerText, 4)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("DeliveryIns")(0).InnerText, 90)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("AltDelivery")(0).InnerText, 1)
                    strConData = strConData & GetExactStringlength(shipto.GetElementsByTagName("ShipToContact")(0).InnerText, 20)
                    strConData = strConData & GetExactStringlength(shipto.GetElementsByTagName("ShipToPhoneNo")(0).InnerText, 11)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("ShipToFax")(0).InnerText, 11)
                    strConData = strConData & GetExactStringlength(shipfrom.GetElementsByTagName("ShipFromCompanyName")(0).InnerText, 30)
                    strConData = strConData & GetExactStringlength(shipfrom.GetElementsByTagName("ShipFromCity")(0).InnerText, 30)
                    strConData = strConData & GetExactStringlength(shipfrom.GetElementsByTagName("ShipFromZipCode")(0).InnerText, 6)
                    strConData = strConData & GetExactStringlength(shipfrom.GetElementsByTagName("ShipFromContact")(0).InnerText, 20)
                    strConData = strConData & GetExactStringlength(shipfrom.GetElementsByTagName("ShipFromPhoneNo")(0).InnerText, 11)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("ShipFromFax")(0).InnerText, 11)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("InvoiceNumber")(0).InnerText, 15)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("RecieverKey")(0).InnerText, 15) & GetExactStringlength(String.Empty.ToString(), 10)
                    strConData = strConData & GetExactStringlength("", 7) 'pos 485
                    'strConData = strConData & GetExactStringlength("S",2)

                    strConData = strConData & GetExactStringlength1(shipmentlist.GetElementsByTagName("PaymentType")(0).InnerText, 1) & "Y" 'SY
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("PayerAccountNumber")(0).InnerText, 10) & GetExactStringlength("", 64) & GetExactStringlength("", 20)
                    Try
                        Dim intcommodity As New XmlDocument()
                        If (shipmentlist.GetElementsByTagName("ServiceType")(i).InnerText = "F") Then
                            intcommodity.LoadXml(shipmentlist.GetElementsByTagName("InternationalDetail")(0).OuterXml)
                            strConData = strConData & GetExactStringlengthLeft(intcommodity.GetElementsByTagName("Commodities").Count, 5)
                        Else
                            strConData = strConData & GetExactStringlengthLeft("", 5)
                        End If
                    Catch ex As Exception
                        strConData = strConData & GetExactStringlengthLeft("", 5)
                    End Try

                    strConData = strConData & GetExactStringlength("", 2)
                    strConData = strConData & "00001" 'GetExactStringlengthLeft(shipmentlist.GetElementsByTagName("PackageCount")(0).InnerText, 5) ''Packagelist(j).SelectSingleNode("Quantity").InnerText
                    Dim totalweight As Double = 0.0
                    If (shipmentlist.GetElementsByTagName("WeightUnits")(j).InnerText.ToUpper() = "LBS") Then
                        totalweight = Convert.ToDouble(Packagelist(j).SelectSingleNode("WeightValue").InnerText) * 0.45359237
                    Else
                        totalweight = Convert.ToDouble(Packagelist(j).SelectSingleNode("WeightValue").InnerText.ToString())
                    End If
                    strConData = strConData & GetExactStringlengthLeft(totalweight.ToString("#0.0").Replace(".", ""), 6)
                    strConData = strConData & "  " 'Commodity (Unit) Code
                    strConData = strConData & " " 'Fill with space
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("PackageType")(j).InnerText, 20)
                    'Dim Packagelist As XmlNodeList = shipmentlist.SelectNodes("ShipmentDetails/Packagedetails")
                    Dim height As Double = 0.0
                    Dim width As Double = 0.0
                    Dim length As Double = 0.0
                    Dim CubicVolume As Double = 0.0
                    Dim CubicQty As Integer = 0
                    'For j As Integer = 0 To Packagelist.Count - 1
                    If (Packagelist(j).SelectSingleNode("Length").InnerText <> "") Then
                        If (Packagelist(j).SelectSingleNode("DimensionUnit").InnerText.ToUpper() = "IN") Then
                            'length = height + (Convert.ToDouble(Packagelist(j).SelectSingleNode("Length").InnerText) * 2.54)
                            'width = width + (Convert.ToDouble(Packagelist(j).SelectSingleNode("Width").InnerText) * 2.54)
                            'height = length + (Convert.ToDouble(Packagelist(j).SelectSingleNode("Height").InnerText) * 2.54)
                            length = (Convert.ToDouble(Packagelist(j).SelectSingleNode("Length").InnerText) * 2.54)
                            width = (Convert.ToDouble(Packagelist(j).SelectSingleNode("Width").InnerText) * 2.54)
                            height = (Convert.ToDouble(Packagelist(j).SelectSingleNode("Height").InnerText) * 2.54)
                        Else
                            'length = height + Convert.ToDouble(Packagelist(j).SelectSingleNode("Length").InnerText)
                            'width = width + Convert.ToDouble(Packagelist(j).SelectSingleNode("Width").InnerText)
                            'height = length + Convert.ToDouble(Packagelist(j).SelectSingleNode("Height").InnerText)
                            length = Convert.ToDouble(Packagelist(j).SelectSingleNode("Length").InnerText)
                            width = Convert.ToDouble(Packagelist(j).SelectSingleNode("Width").InnerText)
                            height = Convert.ToDouble(Packagelist(j).SelectSingleNode("Height").InnerText)
                        End If
                    End If
                    'Next
                    If ((length + width + height) > 0) Then
                        CubicQty = 1
                    Else
                        CubicQty = 0
                    End If
                    CubicVolume = ((length * width * height) / 1000000) * CubicQty
                    strConData = strConData & GetExactStringlengthLeft(Math.Round(length), 5)
                    strConData = strConData & GetExactStringlengthLeft(Math.Round(width), 5)
                    strConData = strConData & GetExactStringlengthLeft(Math.Round(height), 5)
                    strConData = strConData & GetExactStringlengthLeft(CubicQty, 5)
                    strConData = strConData & GetExactStringlengthLeft(Math.Round(CubicVolume, 3).ToString().Replace(".", ""), 5)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("CustomerReferenceNumber")(0).InnerText, 15) & GetExactStringlength("", 7)
                    strConData = strConData & "ROAD EXPRESS             " & GetExactStringlength(shipmentlist.GetElementsByTagName("ExtraChrgCode")(0).InnerText, 10) & " " 'GetExactStringlength(servicename, 25)
                    strConData = strConData & GetExactStringlength(shipfrom.GetElementsByTagName("ShipFromAddressLine1")(0).InnerText, 30)
                    strConData = strConData & GetExactStringlength(shipfrom.GetElementsByTagName("ShipFromAddressLine2")(0).InnerText, 30) & GetExactStringlength("", 96)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("DGClass")(0).InnerText, 10)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("DGPackGroup")(0).InnerText, 10) & GetExactStringlength(shipmentlist.GetElementsByTagName("DGUNCODE")(0).InnerText, 6)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("TrackingNo")(j).InnerText, 32)
                    Try
                        strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("ReleaseDate")(0).InnerText, 6)
                    Catch ex As Exception
                        strConData = strConData & GetExactStringlength("", 6)
                    End Try
                    strConData = strConData & GetExactStringlength(shipto.GetElementsByTagName("ShipToPhoneNo")(0).InnerText, 10)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("DelPointAuthNo")(0).InnerText, 20)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("SMSflag")(0).InnerText, 1)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("DPAuthenticateFlag")(0).InnerText, 1)
                    Try
                        strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("SenderDPID")(0).InnerText, 20)
                        strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("DeliveryDPID")(0).InnerText, 20)
                    Catch ex As Exception
                        strConData = strConData & GetExactStringlength("", 40)
                    End Try
                    strConData = strConData & GetExactStringlength(shipto.GetElementsByTagName("ShipToEmail")(0).InnerText, 60)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("ATLFlag")(0).InnerText, 1) & GetExactStringlength(shipmentlist.GetElementsByTagName("SecurityFlag")(0).InnerText, 1)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("AlternateDelPointID")(0).InnerText, 10)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("BusinessorResidentialFlag")(0).InnerText, 1) & GetExactStringlength("", 123)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("TCSendID")(0).InnerText, 3) & GetExactStringlength(shipmentlist.GetElementsByTagName("TCSendState")(0).InnerText, 3)
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("TCDelState")(0).InnerText, 3)
                    Try
                        strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("ManifestNo")(0).InnerText, 10)
                    Catch ex As Exception
                        strConData = strConData & GetExactStringlength("", 10)
                    End Try
                    strConData = strConData & GetExactStringlength(shipmentlist.GetElementsByTagName("DeleteConnoteFlag")(0).InnerText, 1) & GetExactStringlength("", 12)
                    strConData = strConData & GetExactStringlength(Myxml.GetElementsByTagName("SourceSys")(0).InnerText, 4) & GetExactStringlength(Myxml.GetElementsByTagName("SourceSysVersion")(0).InnerText, 10) & GetExactStringlength("", 9)
                    strConData = strConData & vbCrLf
                Next
            Next
            strConData = strConData & "%%EOF"
            Dim spath As String = labelpath & strFilename
            Dim flatfilename As String = ""
            If strConData <> "" Then
                Try
                    If File.Exists(spath) Then
                        File.Delete(spath)
                    End If
                    Dim fs As New FileStream(spath, FileMode.Create, FileAccess.Write)
                    flatfilename = fs.Name
                    Dim s As New StreamWriter(fs)
                    s.WriteLine(strConData.Trim())
                    s.Close()
                    fs.Close()
                Catch ex As Exception
                End Try
            End If
            Try
                strResultXML = TOLLUploadfile(flatfilename, Myxml.GetElementsByTagName("FTPUname")(0).InnerText, Myxml.GetElementsByTagName("FTPPassword")(0).InnerText, Myxml.GetElementsByTagName("FTPURL")(0).InnerText)
                If (strResultXML.ToUpper() = "TRUE") Then
                    strResultXML = ""
                    strResultXML = strResultXML & "<Response>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "<StatusMessage>EOD Processed Successfully</StatusMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</Response>"

                    Using sw1 As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw1.Write(strResultXML)
                    End Using

                    Return ResultMs
                Else
                    strResultXML = ""
                    strResultXML = strResultXML & "<Response>" + Environment.NewLine
                    strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
                    strResultXML = strResultXML & "<StatusMessage>"
                    strResultXML = strResultXML & strResultXML
                    strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
                    strResultXML = strResultXML & "</Response>"
                    Using sw1 As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw1.Write(strResultXML)
                    End Using
                    Return ResultMs
                End If
            Catch ex As Exception

            End Try
            '    If (Myxml.GetElementsByTagName("Environment")(0).InnerText <> "TEST") Then

            ''Else
            ''strResultXML = ""
            ''strResultXML = strResultXML & "<Response>" + Environment.NewLine
            ''strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
            ''strResultXML = strResultXML & "<StatusMessage>EOD Processed Successfully</StatusMessage>" + Environment.NewLine
            ''strResultXML = strResultXML & "</Response>"

            ''Using sw1 As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            ''    sw1.Write(strResultXML)
            ''End Using
            ''Return ResultMs
            ''End If
        Catch ex As Exception
            strResultXML = ""
            strResultXML = strResultXML & "<Response>" + Environment.NewLine
            strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
            strResultXML = strResultXML & "<StatusMessage>"
            strResultXML = strResultXML & ex.Message.ToString()
            strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
            strResultXML = strResultXML & "</Response>"
            Using sw1 As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw1.Write(strResultXML)
            End Using
            Return ResultMs
        End Try
        Return ""
    End Function
    Public Function GetExactStringlength(ByVal strdata As String, ByVal strlength As Integer) As String
        Dim padNo As String = ""
        If (strdata = "") Then
            strdata = strdata.PadRight(strlength, " "c)
        Else
            If strdata.Length > strlength Then
                strdata = strdata.Substring(0, strlength - 1)
                padNo = 0
                padNo = strlength - strdata.Length
                strdata = strdata & String.Empty.PadRight(padNo, " "c)
            Else
                padNo = 0
                padNo = strlength - strdata.Length
                strdata = strdata & String.Empty.PadRight(padNo, " "c)
            End If
        End If
        Return strdata
    End Function

    Public Function GetExactStringlength1(ByVal strdata As String, ByVal strlength As Integer) As String
        If strdata.ToUpper = "SENDER" Or strdata.ToUpper = "CREDIT" Then
            strdata = "S"
        ElseIf strdata.ToUpper = "RECEVIER" Then 'Receiver
            strdata = "R"
        ElseIf strdata.ToUpper = "3RD PARTY" Then
            strdata = "T"
        Else
            strdata = "S"
        End If
        Return strdata
    End Function
    Public Function TOLLUploadfile(filename As String, Userid As String, Password As String, FTPURL As String) As String
        Twritelog("TOLLUploadfile ___ ")
        Dim sErrorMsg As String = ""
        Dim strResponse As String = ""
        Dim FTPURL1 As String = ""
        ServicePointManager.Expect100Continue = True
        ServicePointManager.SecurityProtocol = CType(3072, SecurityProtocolType)
        ServicePointManager.DefaultConnectionLimit = 9999
        Dim requploadFTP As FtpWebRequest
        Try
            Dim fileInf As New FileInfo(filename)
            Dim strfilename As String = fileInf.Name
            FTPURL1 = FTPURL
            requploadFTP = DirectCast(FtpWebRequest.Create(New Uri(FTPURL1 + strfilename)), FtpWebRequest)
            requploadFTP.Credentials = New NetworkCredential(Userid, Password)
            requploadFTP.KeepAlive = False
            requploadFTP.Method = WebRequestMethods.Ftp.UploadFile
            requploadFTP.UsePassive = False
            requploadFTP.ContentLength = fileInf.Length

            ' The buffer size is set to 4kb
            Dim buffLength As Integer = 4096
            Dim buff As Byte() = New Byte(buffLength - 1) {}
            Dim contentLen As Integer
            Dim fs As FileStream = fileInf.OpenRead()
            Try
                Twritelog("TOLLUploadfile ___OpenRead ")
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
                Twritelog("TOLLUploadfile ___Close ")
                '  If status.StartsWith("226") Then
                If status.StartsWith("128 File receive OK") Or status.StartsWith("226") Then
                    Return True
                Else
                    Twritelog("TOLLUploadfile status " & status)
                    Return "status " & status
                End If
            Catch webExcp As System.Net.WebException
                Dim response As FtpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Twritelog("WebException ___ " & dkerror)
                    Twritelog("response.StatusDescription ___ " & response.StatusDescription)
                    Return response.StatusDescription
                End Using
            Catch ex As Exception
                Return ex.Message
            End Try
        Catch ex1 As Exception
            Return ex1.Message
        End Try
        Return ""
    End Function
    Private Sub Twritelog(ByVal s As String)
        Try
            If File.Exists(lookupfolder & "Shipping\ECSEODTollLogs.txt") Then
                Using sw As New StreamWriter(lookupfolder & "Shipping\ECSEODTollLogs.txt", True)
                    sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & ":" & Now.Millisecond & "  -  " & s)
                End Using
            End If
        Catch ex As Exception
        End Try
    End Sub

    Public Function GetExactStringlengthLeft(ByVal strdata As String, ByVal strlength As Integer) As String
        Dim padNo As String = ""
        If (strdata = "") Then
            strdata = strdata.PadLeft(strlength, "0"c)
        Else
            If strdata.Length > strlength Then
                strdata = strdata.Substring(0, strlength - 1)
                padNo = 0
                padNo = strlength - strdata.Length
                strdata = String.Empty.PadLeft(padNo, "0"c) & strdata
            Else
                padNo = 0
                padNo = strlength - strdata.Length
                strdata = String.Empty.PadLeft(padNo, "0"c) & strdata
            End If
        End If
        Return strdata
    End Function
    'Public Function GetExactStringlengthLeftSpaces(ByVal strdata As String, ByVal strlength As Integer) As String
    '    Dim padNo As String = ""
    '    If (strdata = "") Then
    '        strdata = strdata.PadLeft(strlength, " "c)
    '    Else
    '        If strdata.Length > strlength Then
    '            strdata = strdata.Substring(0, strlength - 1)
    '            padNo = 0
    '            padNo = strlength - strdata.Length
    '            strdata = String.Empty.PadLeft(padNo, " "c) & strdata
    '        Else
    '            padNo = 0
    '            padNo = strlength - strdata.Length
    '            strdata = String.Empty.PadLeft(padNo, " "c) & strdata
    '        End If
    '    End If
    '    Return strdata
    'End Function

    Protected Overrides Sub Finalize()
        MyBase.Finalize()
    End Sub
End Class


