Imports Microsoft.VisualBasic
Imports System.Drawing
Imports System.IO
Imports System.Xml
Imports GenCode128
Imports System.Drawing.Imaging
Imports BarcodeLib.Barcode
Imports OnBarcode.Barcode
Imports System.Net
Imports Renci.SshNet

Public Class TOLLPriority_Process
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
    Dim strPort As String = ""
    Dim FTPRemotePath As String = ""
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



            If packcount > 1 Then
                If ServiceType.ToUpper = "AUSWIDE 1KG SATCHEL" Or ServiceType.ToUpper = "AUSWIDE 3KG SATCHEL" Or ServiceType.ToUpper = "AUSWIDE 5KG SATCHEL" Or ServiceType.ToUpper = "AUSWIDE 3KG LABEL" Or ServiceType.ToUpper = "LOCAL 5KG SATCHEL" Or ServiceType.ToUpper = "OPTICAL 500GM SATCHEL" Or ServiceType.ToUpper = "OPTICAL 3KG SATCHEL" Then
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>TOLLPRIORITY</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ServiceType & " have a maximum of 1 item per consignment"
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ErrorResponse
                End If
            End If
            Try
                If ServiceType.ToUpper = "AUSWIDE 1KG SATCHEL" Or ServiceType.ToUpper = "AUSWIDE 3KG SATCHEL" Or ServiceType.ToUpper = "AUSWIDE 5KG SATCHEL" Or ServiceType.ToUpper = "AUSWIDE 3KG LABEL" Or ServiceType.ToUpper = "LOCAL 5KG SATCHEL" Or ServiceType.ToUpper = "OPTICAL 500GM SATCHEL" Or ServiceType.ToUpper = "OPTICAL 3KG SATCHEL" Then
                    If ServiceType.ToUpper = "AUSWIDE 1KG SATCHEL" Then
                        If TotalWeight > 1 Then
                            Messgae = ServiceType & " restricted to a maximum weight 1kg"
                        End If
                    ElseIf ServiceType.ToUpper = "AUSWIDE 3KG SATCHEL" Then
                        If TotalWeight > 3 Then
                            Messgae = ServiceType & " restricted to a maximum weight 3kg"
                        End If
                    ElseIf ServiceType.ToUpper = "AUSWIDE 5KG SATCHEL" Then
                        If TotalWeight > 5 Then
                            Messgae = ServiceType & " restricted to a maximum weight 5kg"
                        End If
                    ElseIf ServiceType.ToUpper = "AUSWIDE 3KG LABEL" Then
                        If TotalWeight > 3 Then
                            Messgae = ServiceType & " restricted to a maximum weight 3kg"
                        End If
                    ElseIf ServiceType.ToUpper = "LOCAL 5KG SATCHEL" Then
                        If TotalWeight > 5 Then
                            Messgae = ServiceType & " restricted to a maximum weight 5kg"
                        End If
                    ElseIf ServiceType.ToUpper = "OPTICAL 500GM SATCHEL" Then
                        If TotalWeight > 0.5 Then
                            Messgae = ServiceType & " restricted to a maximum weight 0.5kg"
                        End If
                    ElseIf ServiceType.ToUpper = "OPTICAL 3KG SATCHEL" Then
                        If TotalWeight > 3 Then
                            Messgae = ServiceType & " restricted to a maximum weight 3kg"
                        End If
                    End If
                    If Messgae <> "" Then
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>TOLLPRIORITY</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & Messgae
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ErrorResponse
                    End If
                End If
            Catch ex As Exception

            End Try

            Try
                If ServiceType.ToUpper = "PARCELS SAMEDAY DIRECT" Or ServiceType.ToUpper = "PARCELS SAMEDAY" Or ServiceType.ToUpper = "PARCELS OVERNIGHT" Or ServiceType.ToUpper = "PARCELS OFFPEAK" Or ServiceType.ToUpper = "SATURDAY / AFTERHOURS" Or ServiceType.ToUpper = "SUNDAY / PUBLIC HOLIDAYS" Or ServiceType.ToUpper = "DANGEROUS GOODS OVERNIGHT" Or ServiceType.ToUpper = "DANGEROUS GOODS OFFPEAK" Or ServiceType.ToUpper = "AUSWIDE 3KG LABEL" Or ServiceType.ToUpper = "DANGEROUS GOODS SAME DAY" Or ServiceType.ToUpper = "TECHSERV OVERNIGHT" Or ServiceType.ToUpper = "TECHSERV OFFPEAK" Or ServiceType.ToUpper = "GLOBAL – PARCELS EXPRESS" Or ServiceType.ToUpper = "GLOBAL – DOCUMENTS EXPRESS" Then

                    Dim Length As String = ""
                    Dim Width As String = ""
                    Dim Height As String = ""

                    For i As Integer = 0 To packcount - 1
                        Length = Myxml.GetElementsByTagName("Length")(i).InnerText ' packnodelist(i).SelectSingleNode("Length").InnerText '
                        Width = Myxml.GetElementsByTagName("Width")(i).InnerText
                        Height = Myxml.GetElementsByTagName("Height")(i).InnerText
                        If Length = "" Or Width = "" Or Height = "" Then
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>TOLLPRIORITY</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & ServiceType & " package " & i + 1 & " is required cubic dimension"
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
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>TOLLPRIORITY</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ex.Message
            End Try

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


            Try
                For pakcount As Integer = 0 To packcount - 1
                    PrintPalletLabel(strxml, strTrackingNo, pakcount, packcount, ConnoteNumber)
                Next
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>TOLLPRIORITY</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return ex.Message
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
                                Dim obj As New TOLL_Process()
                                obj.CarrierName = "TOLLPriority"
                                obj.ImageData = finalImage_base64
                                obj.PrintLabel("", "")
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
                Dim isReturn As String = ""
                Dim labelurldata As String = ""

                ResultMs = ResultMs & "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>TOLLPRIORITY</Carrier>"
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
            ErrorResponse = ErrorResponse & "<Carrier>TOLLPRIORITY</Carrier>"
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
    Public Function PrintPalletLabel(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer, ByVal ConsignNumber As String) As String
        Dim Imagedata_Tags As String = ""
        Dim label_image_byte_code As String = ""

        Dim spath As [String]
        Dim MyXml As New XmlDocument

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)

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
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim mypen1 As Pen = New System.Drawing.Pen(Color.Black, 1)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(800, 1000))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)
        MyGraphics.DrawRectangle(mypen, New Rectangle(0, 0, 800, 1000))
        'Dim imglogo As New Bitmap(1, 1)
        'Try
        '    imglogo = DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/Images/TOLL.PNG")), Bitmap)
        'Catch ex As Exception
        'End Try
        'Dim imglogo1 As New Bitmap(1, 1)
        'Try
        '    imglogo1 = DirectCast(System.Drawing.Image.FromFile(HttpContext.Current.Server.MapPath("~/Images/priority.png.PNG")), Bitmap)
        'Catch ex As Exception
        'End Try
        'MyGraphics.DrawImage(imglogo, 10, 10, 60, 30)

        'MyGraphics.DrawImage(imglogo1, 80, 20, 60, 20)
        Dim connoteNumber As String = MyXml.GetElementsByTagName("connotenumber")(0).InnerText
        MyGraphics.DrawString("Connote No: " & connoteNumber, New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 280, 20)
        'MyGraphics.DrawString("Connote No: ", New Font("Tahoma", 15, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 160, 20)
        MyGraphics.DrawString("Dispatch Date: " & Date1(), New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 280, 50)
        MyGraphics.DrawString("PRI", New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 660, 50)

        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 20, 80, 700, 30)
        If ServiceType.ToUpper = "BIOLOGICAL SUBSTANCE CATEGORY B OVERNIGHT" Then
            MyGraphics.DrawString(ServiceType.ToUpper, New Font("Arial", 16, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.White), 120, 82)
        Else
            MyGraphics.DrawString(ServiceType.ToUpper, New Font("Tahoma", 20, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.White), 180, 80)
        End If
        'MyGraphics.DrawString(, New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Blue), 20, 20)
        MyGraphics.DrawString("TO: ", New Font("Tahoma", 18, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 25, 110)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 70, 115)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, New Font("Tahoma", 16, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 70, 135)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, New Font("Tahoma", 16, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 70, 155)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText.ToUpper, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 70, 175)
        MyGraphics.DrawString(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & " " & shipTo.GetElementsByTagName("PostalCode")(0).InnerText, New Font("Tahoma", 25, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 500, 150)
        'MyGraphics.DrawString(shipTo.GetElementsByTagName("PostalCode")(0).InnerText, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 310, 150)
        MyGraphics.DrawString("Phone: " & shipTo.GetElementsByTagName("Phone")(0).InnerText, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 70, 200)
        MyGraphics.DrawString("Contact: " & shipTo.GetElementsByTagName("Contact")(0).InnerText, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 300, 200)
        MyGraphics.DrawString("Special Inst: " & MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText, New Font("Tahoma", 12, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 70, 240)
        MyGraphics.DrawString("FROM: ", New Font("Tahoma", 18, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 25, 290)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 110, 295)
        MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText.ToUpper & " " & shipFrom.GetElementsByTagName("City")(0).InnerText.ToUpper & " " & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText.ToUpper & " " & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 110, 320)
        MyGraphics.DrawString("Phone: " & shipFrom.GetElementsByTagName("Phone")(0).InnerText, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 110, 340)
        MyGraphics.DrawString("Charge Acc: " & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText, New Font("Tahoma", 12, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 450, 340)

        If ServiceType.ToUpper <> "AUSWIDE 1KG SATCHEL" And ServiceType.ToUpper <> "AUSWIDE 3KG SATCHEL" And ServiceType.ToUpper <> "AUSWIDE 5KG SATCHEL" And ServiceType.ToUpper <> "AUSWIDE 3KG LABEL" And ServiceType.ToUpper <> "LOCAL 5KG SATCHEL" And ServiceType.ToUpper <> "OPTICAL 500GM SATCHEL" And ServiceType.ToUpper <> "OPTICAL 3KG SATCHEL" And ServiceType.ToUpper <> "TECHSERV OVERNIGHT" And ServiceType.ToUpper <> "TECHSERV OFFPEAK" And ServiceType.ToUpper <> "GLOBAL - PARCELS EXPRESS" And ServiceType.ToUpper <> "GLOBAL - DOCUMENTS EXPRESS" And ServiceType.ToUpper <> "GLOBAL – MAIL" And ServiceType.ToUpper <> "GLOBAL - AIR FREIGHT" And ServiceType.ToUpper <> "BIOLOGICAL SUBSTANCE CATEGORY B OVERNIGHT" Then
            If MyXml.GetElementsByTagName("InsuranceAmount")(Palletno).InnerText.Trim() <> "" Then
                MyGraphics.DrawString("Toll Extra Service:$ " & MyXml.GetElementsByTagName("InsuranceAmount")(Palletno).InnerText, New Font("Tahoma", 12, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 450, 365)
            Else
                MyGraphics.DrawString("Toll Extra Service:", New Font("Tahoma", 12, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 450, 365)
            End If

        End If

        MyGraphics.DrawString("Description of Goods: ", New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 25, 370)
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("Description")(0).InnerText.ToUpper, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 220, 370)
        Catch ex As Exception

        End Try

        MyGraphics.DrawString("Item Ref: ", New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 25, 390)
        MyGraphics.DrawString(MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText.ToUpper, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 110, 390)
        MyGraphics.DrawString("Connote Ref: ", New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 25, 410)
        MyGraphics.DrawString(MyXml.GetElementsByTagName("PONUMBER")(0).InnerText.ToUpper, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 135, 410)
        MyGraphics.DrawString("Total Weight: " & MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & MyXml.GetElementsByTagName("WeightUnits")(0).InnerText, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 25, 430)
        Try
            MyGraphics.DrawString("Cubic (cm): " & MyXml.GetElementsByTagName("Length")(Palletno).InnerText & "X" & MyXml.GetElementsByTagName("Width")(Palletno).InnerText & "X" & MyXml.GetElementsByTagName("Height")(Palletno).InnerText, New Font("Tahoma", 16, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 25, 450)
        Catch ex As Exception

        End Try


        MyGraphics.DrawString("Item " & Palletno + 1 & " of " & TotalPallets, New Font("Tahoma", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 500, 430)

        'MyGraphics.DrawLine(mypen1, 25, 350, 360, 350)
        'MyGraphics.DrawString(shipTo.GetElementsByTagName("CompanyName")(0).InnerText.ToUpper, New Font("Arial", 8, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 35, 360)
        'MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, New Font("Arial", 8, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 35, 375)
        'MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, New Font("Arial", 8, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 35, 390)
        'MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText.ToUpper & " " & shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & " " & shipTo.GetElementsByTagName("PostalCode")(0).InnerText, New Font("Arial", 10, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 35, 405)

        'MyGraphics.DrawString(ServiceType, New Font("Arial", 9, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 35, 430)
        'MyGraphics.DrawString("item: " & ItemNumber, New Font("Arial", 9, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 200, 430)

        'MyGraphics.DrawLine(mypen1, 25, 480, 360, 480)

        Dim RecevierPostalCode As String = shipTo.GetElementsByTagName("PostalCode")(0).InnerText
        Dim serviceCode As String = "" 'ServiceCode(MyXml.GetElementsByTagName("ServiceType")(0).InnerText)
        Dim checkdigit As String = ""

        serviceCode = ServiceCode1(MyXml.GetElementsByTagName("ServiceType")(0).InnerText)

        Dim digit As String = "T" & RecevierPostalCode & serviceCode & ItemNumber


        checkdigit = CHECKDIGIT1(digit)

        Dim BarCode As String = digit & checkdigit

        Dim imgbar As Bitmap
        'Dim imgbar1 As Bitmap
        imgbar = createBarcode128(BarCode)
        'imgbar1 = createBarcode1281(BarCode)
        ' MyGraphics.DrawImage(img, 100, 630, 500, 170)

        MyGraphics.DrawImage(imgbar, 50, 730, 650, 200)
        'MyGraphics.DrawImage(imgbar1, 40, 450, 300, 30)
        Dim Declarationby As String = ""
        Try
            Declarationby = MyXml.GetElementsByTagName("Declarationby")(0).InnerText
        Catch ex As Exception

        End Try
        MyGraphics.DrawString("Declaration by: " & Declarationby, New Font("Tahoma", 14, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 110, 920)

        MyGraphics.DrawString("WARNING:  This item will be subject to security examination and clearing.", New Font("Tahoma", 14, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 110, 940)

        MyGraphics.DrawString("I hereby declare that this consignment does not contain dangerous goods.", New Font("Tahoma", 14, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 110, 960)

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
    Public Function PrintPalletLabel1(ByVal sxml As String, ByVal sTrackNo As [String], ByVal Palletno As Integer, ByVal TotalPallets As Integer, ByVal ConsignNumber As String) As String
        Dim Imagedata_Tags As String = ""
        Dim label_image_byte_code As String = ""

        Dim spath As [String]
        Dim MyXml As New XmlDocument

        MyXml.LoadXml(sxml)
        Dim shipFrom As New XmlDocument
        shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
        Dim shipTo As New XmlDocument
        shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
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
        Dim mypen As Pen = New System.Drawing.Pen(Color.Black, 3)
        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New Bitmap(bmpImage, New Size(1200, 2400))
        Try
            MyGraphics = Graphics.FromImage(bmpImage)
        Catch ex As Exception

        End Try

        MyGraphics.Clear(Color.White)

        Dim thickPen1 As Pen = New Pen(Color.Black, 2)

        Dim thickBlackPen1 As Pen = New Pen(Color.Black, 3)

        Dim BaseRect3 As New RectangleF(45, 20, 1100, 2364)
        Dim ArcRect3 As New RectangleF(BaseRect3.Location, New SizeF(100, 100))
        MyGraphics.DrawLine(thickBlackPen1, 45, 20, 45 + 1100, 20)
        MyGraphics.DrawLine(thickBlackPen1, 45 + 1100, 20, 45 + 1100, 20 + 2364)
        MyGraphics.DrawLine(thickBlackPen1, 45, 20 + 2364, 45 + 1100, 20 + 2364)
        MyGraphics.DrawLine(thickBlackPen1, 45, 20 + 2364, 45 + 1100, 20 + 2364)
        MyGraphics.DrawLine(thickBlackPen1, 45, 20, 45, 20 + 2364)


        Dim thickPen As Pen = New Pen(Color.Black, 5)
        MyGraphics.DrawRectangle(thickPen, New Rectangle(800, 60, 200, 120))
        MyGraphics.DrawString("SYD", New Font("Arial", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 825, 80)


        MyGraphics.DrawString("CARRIER:", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 100, 70)
        MyGraphics.DrawString(MyXml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper, New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 300, 75) 'New Font("Arial", 20, FontStyle.Regular, GraphicsUnit.Point)

        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 100, 130, 670, 60)



        If ServiceType.ToUpper = "TCD ECONOMY EXPRESS 500GM SATCHEL DROP TO TCP" Or ServiceType.ToUpper = "TCD ECONOMY EXPRESS 1KG SATCHEL DROP TO TCP" Or ServiceType.ToUpper = "TCD ECONOMY EXPRESS 3KG SATCHEL DROP TO TCP" Or ServiceType.ToUpper = "TCD ECONOMY EXPRESS 5KG SATCHEL DROP TO TCP" Or ServiceType.ToUpper = "TCD ECONOMY EXPRESS PARCEL SELECT TCP" Or ServiceType.ToUpper = "TCD ECONOMY EXPRESS PARCEL SINGLE STEP - NSR" Or ServiceType.ToUpper = "TCD ECONOMY EXPRESS PARCEL SINGLE STEP - SR" Then
            MyGraphics.DrawString("SERVICE:" & "ECONOMY EXPRESS", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.White), 100, 140)
        ElseIf ServiceType.ToUpper = "TCD OVERNIGHT PARCEL SELECT TCP" Or ServiceType.ToUpper = "TCD OVERNIGHT PARCEL SINGLE STEP - NSR" Or ServiceType.ToUpper = "TCD OVERNIGHT PARCEL SINGLE STEP - SR" Then
            MyGraphics.DrawString("SERVICE:" & "OVERNIGHT", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.White), 100, 140)
            'ElseIf ServiceType.ToUpper = "GLOBAL - DOCUMENTS EXPRESS" Or ServiceType.ToUpper = "BIOLOGICAL SUBSTANCE CATEGORY B OVERNIGHT" Or ServiceType.ToUpper = "DANGEROUS GOODS OFFPEAK" Or ServiceType.ToUpper = "DANGEROUS GOODS OVERNIGHT" Then
        Else
            MyGraphics.DrawString("SERVICE:" & ServiceType, New Font("Arial", 25, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.White), 100, 140)
        End If
        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 130, 1300, 850, 100)
        If ServiceType.ToUpper.Contains("NSR") Then
            MyGraphics.DrawString("NSR-NO SIGNATURE REQUIRED", New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 160, 1320)
        ElseIf ServiceType.ToUpper.Contains("SR") Then
            MyGraphics.DrawString("SIGNATURE REQUIRED", New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 160, 1320)
        ElseIf ServiceType.ToUpper.Contains("DROP") Then
            MyGraphics.DrawString("FOR CONSUMER PICKUP AT ADP", New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 160, 1320)
        End If
        MyGraphics.DrawString("CONNOTE #: ", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 100, 190)
        MyGraphics.DrawString(ConsignNumber, New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 300, 190)

        MyGraphics.FillRectangle(New SolidBrush(Color.Black), 840, 190, 160, 100)
        MyGraphics.DrawString("ADP", New Font("Arial", 60, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 850, 200)

        MyGraphics.DrawRectangle(thickPen1, New Rectangle(840, 320, 180, 150))
        MyGraphics.DrawString("DG'S:", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 870, 340)
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("")(0).InnerText, New Font("Arial", 50, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 880, 400)
        Catch ex As Exception
            MyGraphics.DrawString("NO", New Font("Arial", 50, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 880, 400)
        End Try

        MyGraphics.DrawRectangle(thickPen1, New Rectangle(840, 480, 180, 150))
        MyGraphics.DrawString("item No.", New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 850, 500)
        Try
            MyGraphics.DrawString(Palletno + 1 & "of" & packcount, New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 860, 540)
        Catch ex As Exception
            'MyGraphics.DrawString("1 of 1", New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 880, 540)
        End Try
        MyGraphics.DrawRectangle(thickPen1, New Rectangle(810, 640, 210, 200))
        MyGraphics.DrawString("DESPATCH", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 830, 660)
        MyGraphics.DrawString("DATE:", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 850, 720)
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("ShipDate")(0).InnerText, New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 810, 760)
        Catch ex As Exception
            MyGraphics.DrawString(System.DateTime.Now.ToString("MM/dd/yyyy"), New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 810, 760)
        End Try

        MyGraphics.DrawRectangle(thickPen1, New Rectangle(820, 850, 200, 400))
        MyGraphics.DrawString("CON", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 900, 860)
        MyGraphics.DrawString("WEIGHT", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 870, 900)
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & MyXml.GetElementsByTagName("WeightUnits")(0).InnerText, New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 890, 940)
        Catch ex As Exception
            MyGraphics.DrawString("1.0kg", New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 890, 940)
        End Try
        MyGraphics.DrawString("CON CUBIC", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 830, 980)
        MyGraphics.DrawString("3", New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 955, 1010)
        MyGraphics.DrawString("(m ):", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 920, 1020)
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("WeightValue")(Palletno).InnerText, New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 900, 1060)
        Catch ex As Exception
            MyGraphics.DrawString("0.0001", New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 900, 1060)
        End Try
        MyGraphics.DrawString("ITEM", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 900, 1100)
        MyGraphics.DrawString("WEIGHT", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 870, 1140)
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("WeightValue")(Palletno).InnerText & "kg", New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 900, 1180)
        Catch ex As Exception
            MyGraphics.DrawString("1.0kg", New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 900, 1180)
        End Try


        MyGraphics.DrawString("TO:", New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 40, 250)
        Try
            MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 250)
        Catch ex As Exception
            MyGraphics.DrawString("CONSUMER NAME", New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 250)
        End Try
        Try
            MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText, New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 290)
        Catch ex As Exception
            MyGraphics.DrawString("ADDRESS LINE 1", New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 290)
        End Try
        Try
            MyGraphics.DrawString(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText, New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 330)
        Catch ex As Exception
            MyGraphics.DrawString("ADDRESS LINE 2", New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 330)
        End Try
        Try
            MyGraphics.DrawString(shipTo.GetElementsByTagName("City")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 370)
        Catch ex As Exception
            MyGraphics.DrawString("SUBURB", New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 370)
        End Try
        Try
            MyGraphics.DrawString(shipTo.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & "," & shipTo.GetElementsByTagName("PostalCode")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 410)
        Catch ex As Exception
            MyGraphics.DrawString("STATE,P/C", New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 410)
        End Try
        'Try
        '    MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 250)
        'Catch ex As Exception
        MyGraphics.DrawString("Consumer Mobile:", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 380, 410)
        'End Try
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CountryCode")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 450)
        Catch ex As Exception
            MyGraphics.DrawString("COUNTRY", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 450)
        End Try
        Try
            MyGraphics.DrawString(shipTo.GetElementsByTagName("Phone")(0).InnerText, New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 380, 450)
        Catch ex As Exception
            MyGraphics.DrawString("04XX XXX XXXX", New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 380, 450)
        End Try


        MyGraphics.DrawString("Special Instructions:", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 550)

        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("ShippingInstructions")(0).InnerText, New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 590)
        Catch ex As Exception
            MyGraphics.DrawString("insert any special delivary instructions here.", New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 590)
        End Try

        MyGraphics.DrawString("FROM:", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 700)
        MyGraphics.DrawString("ACCOUNT #:", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 700)
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("AccountNumber")(0).InnerText, New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 500, 700)
        Catch ex As Exception
            MyGraphics.DrawString("NNNNNNNN", New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 510, 700)
        End Try

        Try
            MyGraphics.DrawString(shipFrom.GetElementsByTagName("Contact")(0).InnerText, New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 740)
        Catch ex As Exception
            MyGraphics.DrawString("CUSTOMER NAME", New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 740)
        End Try

        Try
            MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText, New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 780)
        Catch ex As Exception
            MyGraphics.DrawString("ADDRESS LINE 1", New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 780)
        End Try

        Try
            MyGraphics.DrawString(shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText, New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 820)
        Catch ex As Exception
            MyGraphics.DrawString("ADDRESS LINE 2", New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 820)
        End Try

        Try
            MyGraphics.DrawString(shipFrom.GetElementsByTagName("City")(0).InnerText & " " & shipFrom.GetElementsByTagName("StateOrProvinceCode")(0).InnerText & " " & shipFrom.GetElementsByTagName("PostalCode")(0).InnerText, New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 860)
        Catch ex As Exception
            MyGraphics.DrawString("SUBURB STATE POSTALCODE", New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 860)
        End Try

        Try
            MyGraphics.DrawString(shipFrom.GetElementsByTagName("CountryCode")(0).InnerText, New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 900)
        Catch ex As Exception
            MyGraphics.DrawString("COUNTRY", New Font("Arial", 40, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 900)
        End Try


        MyGraphics.DrawString("For any issues, Please Contact:", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 1020)
        Try
            MyGraphics.DrawString(shipTo.GetElementsByTagName("Contact")(0).InnerText & " ," & shipTo.GetElementsByTagName("Phone")(0).InnerText, New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 1060)
        Catch ex As Exception
            MyGraphics.DrawString("CUSTOMER CONTACT,COUSTOMER PHONE", New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 1060)
        End Try
        MyGraphics.DrawString("Desscription of Goods: ", New Font("Arial", 20, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 1100)
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("Description")(0).InnerText, New Font("Arial", 20, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 400, 1100)
        Catch ex As Exception
            MyGraphics.DrawString("Non-Hazardous Cargo", New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 360, 1100)
        End Try
        MyGraphics.DrawString("For Order: ", New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 130, 1140)
        Try
            MyGraphics.DrawString(MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText, New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 320, 1140)
        Catch ex As Exception
            MyGraphics.DrawString("Consumer order number or Reference", New Font("Arial", 30, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 260, 1140)
        End Try


        'Try
        '    MyGraphics.DrawString(MyXml.GetElementsByTagName("")(0).InnerText, New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 160, 1320)
        'Catch ex As Exception
        '    MyGraphics.DrawString("NSR-NO SIGNATURE REQUIRED", New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.White), 160, 1320)
        'End Try

        MyGraphics.DrawString("Item no:", New Font("Arial", 35, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 650, 1450)

        Try
            MyGraphics.DrawString(ItemNumber, New Font("Arial", 35, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 650, 1500)
        Catch ex As Exception
            MyGraphics.DrawString("ET00000623001", New Font("Arial", 50, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 650, 1500)
        End Try

        Dim VerticalFont As New Font("Arial", 30, FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

        Dim myText As String = "Carrier's Terms And Conditions Apply. Dangerous Goods Consigned WithIn"
        Dim myText1 As String = "THIS ITEM WILL BE SUBJECT TO SECURITY SCREENING AND CLEARING" '"ƃuıɹɐǝןɔ puɐ ƃuıuǝǝɹɔs ʎʇıɹnɔǝs oʇ ʇɔǝɾqns ǝq ןןıʍ ɯǝʇı sıɥʇ" '"⅁NIᴚ∀Ǝ˥Ɔ ◖N∀ ⅁NINƎƎᴚƆS ⅄⊥Iᴚ∩ƆƎS O⊥ ⊥ƆƎſ𐐒∩S Ǝ𐐒 ˥˥IM WƎ⊥I SIH⊥" '
        'Dim label1 As New Rotate
        'label1 = "THIS ITEM WILL BE SUBJECT TO SECURITY SCREENING AND CLEARING"
        ' FontFamily FontFamily = New FontFamily("Lucida Console");
        'Font Font = New Font(FontFamily, 14, FontStyle.Regular,
        'GraphicsUnit.Point);
        Dim PointF = New PointF(1080, 300)
        Dim StringFormat = New StringFormat()
        Dim SolidBrush = New SolidBrush(Color.Black)
        StringFormat.FormatFlags = StringFormatFlags.DirectionVertical
        MyGraphics.DrawString(myText.ToUpper, VerticalFont, SolidBrush, PointF, StringFormat)

        Dim PointF1 = New PointF(-1800, -42)
        MyGraphics.TranslateTransform(CSng(100), CSng(100))
        MyGraphics.RotateTransform("-90")
        MyGraphics.DrawString(myText1.ToUpper, VerticalFont, SolidBrush, PointF1)
        MyGraphics.ResetTransform()


        Dim RecevierPostalCode As String = shipTo.GetElementsByTagName("PostalCode")(0).InnerText
        Dim serviceCode As String = "" 'ServiceCode(MyXml.GetElementsByTagName("ServiceType")(0).InnerText)
        Dim checkdigit As String = ""

        serviceCode = ServiceCode1(MyXml.GetElementsByTagName("ServiceType")(0).InnerText)

        Dim digit As String = "T" & RecevierPostalCode & serviceCode & ItemNumber


        checkdigit = CHECKDIGIT1(digit)

        Dim BarCode As String = digit & checkdigit

        Dim imgbar As Bitmap
        imgbar = createBarcode128(BarCode)

        ' MyGraphics.DrawImage(img, 100, 630, 500, 170)

        MyGraphics.DrawImage(imgbar, 100, 1600, 980, 500)
        Dim strterms As String = ""
        Try
            strterms = strterms & shipTo.GetElementsByTagName("Contact")(0).InnerText
        Catch ex As Exception
            strterms = "Declaring person's name"
        End Try
        MyGraphics.DrawString("DECLARATION BY:", New Font("Arial", 25, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 400, 2200)
        MyGraphics.DrawString(strterms, New Font("Arial", 25, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 640, 2200)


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
    Public Function ProcessTollManifest(ByVal strShipxml As String, ByVal tar As String) As String ', ByVal strshipDirectoryPath As String, Optional ByVal ishtmllabel As String = "N", Optional ByVal htmlpath As String = "", Optional ByVal proxyurl1 As String = "", Optional ByVal proxyport1 As String = "0", Optional ByVal asn As String = "") As String

        Dim strXML As String = Nothing
        Dim dq As [String] = """"

        Dim strnowDate As String = ""
        Dim strconsignno As String = ""
        Dim padNo As String = ""
        Dim strRFFU As String = ""
        Dim strRecNam1 As String = ""
        Dim strRecAdd1 As String = ""
        Dim strRecAdd2 As String = ""
        Dim strRecLoc As String = ""
        Dim strRecZipCode As String = ""
        Dim dblVolume As Double = 0.0
        Dim dblLength As Double = 0.0
        Dim dblWidth As Double = 0.0
        Dim dblHeight As Double = 0.0
        Dim dblQunatity As Double = 0.0
        Dim strCubicVolume As Decimal = 0.0
        Dim strCubicLength As Integer = 0
        Dim strCubicWidth As Integer = 0
        Dim strCubicHeight As Integer = 0
        Dim strCubicQty As Integer = 0
        Dim strResultXML As String
        Dim strReferenceNo As String
        Dim strLineRef2 As String = ""
        Dim strSendNam1 As String = "", strSendAdd1 As String = "", strSendAdd2 As String = "", strSendCity As String = "", strSendZipCode As String = "", strSendCont As String = "", strSendPh As String = "", strSendFax As String = ""
        Dim strDANGERCLASS As String = ""

        Dim strDGPACKGROUP As String = ""
        Dim strFileRefDate As String
        Dim strDGUNCODE As String = ""
        Dim strRecPh As String = "", strRecFax As String = ""
        Dim strRecNam2 As String = ""
        Dim strSplInS As String = ""
        Dim strSendConnoteRef As String = "", strRecKey As String = ""
        Dim strlinewt As String = ""
        Dim strcubicvolume1 As String = ""
        Dim strExtraSerAmt As String = ""
        Dim strAccount As String = ""
        Dim strLabelPath As [String] = ""

        Try
            Myxml = New System.Xml.XmlDocument()
            Dim strResponse As String = ""
            Myxml.LoadXml(strShipxml)
            Dim result As String = ""

        Catch ex As Exception
            strResultXML = ""
            strResultXML = strResultXML & "<Response>" + Environment.NewLine
            strResultXML = strResultXML & "<Status>Error</Status>" + Environment.NewLine
            strResultXML = strResultXML & "<StatusMessage>"
            strResultXML = strResultXML & ex.Message
            strResultXML = strResultXML & "</StatusMessage>" + Environment.NewLine
            strResultXML = strResultXML & "</Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strResultXML)
            End Using

            Return strResultXML
        End Try

        Try



            strFileRefDate = System.DateTime.Now.ToString()
            strFileRefDate = RemovesplCharacters(System.DateTime.Now.ToString("yyyyMMddhhmmss"))

            strReferenceNo = "T1250_" & "AXPK_" & strFileRefDate
            strReferenceNo = strReferenceNo & ".DAT"


            strnowDate = RemovesplCharacters(System.DateTime.Now.ToString("yyMMdd"))

            Dim shipmentlist As XmlNodeList = Myxml.SelectNodes("/EODRequest/ShipmentDetails")

            For n As Integer = 0 To shipmentlist.Count - 1
                Dim PackCount As Integer = shipmentlist(n).SelectSingleNode("PackageCount").InnerText
                For j As Integer = 0 To PackCount - 1

                    Dim packlist As XmlNodeList = shipmentlist(n).SelectNodes("Packagedetails")

                    Dim strCONNOTEID As String = packlist(j).SelectSingleNode("TrackingNo").InnerText 'CONNOTEID
                    If strCONNOTEID = "" Then
                        strXML = strXML & strconsignno.PadRight(20, " "c)
                    Else
                        If strCONNOTEID.Length > 20 Then
                            strCONNOTEID = strCONNOTEID.Substring(0, 19)
                            padNo = 0
                            padNo = 20 - strCONNOTEID.Length
                            strXML = strXML & strCONNOTEID & strconsignno.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 20 - strCONNOTEID.Length
                            ' MyXML.GetElementsByTagName("ShipToContact")[0].InnerText;
                            strXML = strXML & strCONNOTEID & strconsignno.PadRight(padNo, " "c)
                        End If
                    End If
                    If PackCount = 1 Then
                        strXML = strXML & "00" ''Hard code line item
                    Else
                        If 9 > j Then
                            strXML = strXML & "0" & 1 + j
                        ElseIf 99 > j Or j = 9 Then
                            strXML = strXML & 1 + j
                        End If
                    End If
                    'strXML = strXML & "00"  ''Hard code line item
                    strXML = strXML & "Y"   ''Hard code Connote Entered Code
                    strXML = strXML & "RD"  ''Hard code Activity Code
                    strXML = strXML & "R "   ''Hard code Segment Code


                    Dim _TempServiceType As [String] = "", _ServiceMode As [String] = ""
                    _TempServiceType = shipmentlist(n).SelectSingleNode("ServiceType").InnerText 'Service


                    If _TempServiceType.ToUpper = "AUSWIDE 1KG SATCHEL" Then
                        _ServiceMode = "20"
                    ElseIf _TempServiceType.ToUpper = "AUSWIDE 3KG SATCHEL" Then
                        _ServiceMode = "21"
                    ElseIf _TempServiceType.ToUpper = "AUSWIDE 5KG SATCHEL" Then
                        _ServiceMode = "22"
                    ElseIf _TempServiceType.ToUpper = "PARCELS OVERNIGHT" Then
                        _ServiceMode = "11"
                    ElseIf _TempServiceType.ToUpper = "PARCELS SAMEDAY" Then
                        _ServiceMode = "10"
                    ElseIf _TempServiceType.ToUpper = "SATURDAY/AFTERHOURS" Then
                        _ServiceMode = "13"
                    ElseIf _TempServiceType.ToUpper = "SUNDAY/PUBLIC HOLIDAYS" Then
                        _ServiceMode = "14"
                    ElseIf _TempServiceType.ToUpper = "OPTICAL 500GM SATCHEL" Then
                        _ServiceMode = "79"
                    Else
                        _ServiceMode = "  "
                    End If



                    strXML = strXML & _ServiceMode

                    Dim strSYSTEMID As String = "AXPK" 'shipmentlist(n).SelectSingleNode("SYSTEMID").InnerText   ''System Identifier 
                    strXML = strXML & strSYSTEMID.PadRight(4, " "c)
                    Dim strDESPATCHDATE As String = shipmentlist(n).SelectSingleNode("PickupInformation/PickupDate").InnerText  'strnowDate 'DESPATCHDATE
                    Dim strDESPATCHDATE1 As String = ""
                    strDESPATCHDATE = strDESPATCHDATE.Replace("-", "")
                    If strDESPATCHDATE = "" Then
                        strXML = strXML & strDESPATCHDATE.PadRight(6, System.DateTime.Now.ToString("yyMMdd")) 'set YYMMDD
                    Else
                        If strDESPATCHDATE.Length > 6 Then
                            strDESPATCHDATE = strDESPATCHDATE.Substring(2)
                            padNo = 0
                            padNo = 6 - strDESPATCHDATE.Length
                            strXML = strXML & strDESPATCHDATE & strRFFU.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 6 - strDESPATCHDATE.Length
                            strXML = strXML & strDESPATCHDATE.PadRight(6, " "c)
                        End If
                    End If
                    'strXML = st
                    'strXML = strXML & strDESPATCHDATE.PadRight(6, " "c)

                    strXML = strXML & strRFFU.PadRight(1, " "c) 'SPECL HANDLING

                    '******************************************
                    Dim strSTATUSFLAG As String = " " 'shipmentlist(n).SelectSingleNode("STATUSFLAG").InnerText 'shipmentlist(n).SelectSingleNode("ConnoteRecordStatus").InnerText
                    strXML = strXML & strSTATUSFLAG.PadRight(1, " "c)

                    '***********************************************

                    Dim strshiptocompany As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToCompanyName").InnerText
                    If strshiptocompany = "" Then
                        strXML = strXML & strRecNam1.PadRight(40, " "c)
                    Else
                        If strshiptocompany.Length > 40 Then
                            strshiptocompany = strshiptocompany.Substring(0, 39)
                            padNo = 0
                            padNo = 40 - strshiptocompany.Length
                            strXML = strXML & strshiptocompany & strRecNam1.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 40 - strshiptocompany.Length
                            ' MyXML.GetElementsByTagName("ShipToContact")[0].InnerText;
                            strXML = strXML & strshiptocompany & strRecNam1.PadRight(padNo, " "c)
                        End If
                    End If
                    Dim strshitoaddline1 As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToAddressLine1").InnerText
                    If strshitoaddline1 = "" Then
                        strXML = strXML & strRecAdd1.PadRight(30, " "c)
                    Else
                        If strshitoaddline1.Length > 30 Then
                            strshitoaddline1 = strshitoaddline1.Substring(0, 29)
                            padNo = 0
                            padNo = 30 - strshitoaddline1.Length
                            strXML = strXML & strshitoaddline1 & strRecAdd1.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 30 - strshitoaddline1.Length
                            ' objProperties.ReceiverAddress1;// MyXML.GetElementsByTagName("ShipToAddressLine1")[0].InnerText;
                            strXML = strXML & strshitoaddline1 & strRecAdd1.PadRight(padNo, " "c)
                        End If
                    End If
                    Dim strshitoaddline2 As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToAddressLine2").InnerText
                    If strshitoaddline2 = "" Then
                        strXML = strXML & strRecAdd2.PadRight(30, " "c)
                    Else
                        If strshitoaddline2.Length > 30 Then
                            strshitoaddline2 = strshitoaddline2.Substring(0, 29)
                            padNo = 0
                            padNo = 30 - strshitoaddline2.Length
                            strXML = strXML & strshitoaddline2 & strRecAdd2.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 30 - strshitoaddline2.Length
                            ' MyXML.GetElementsByTagName("ShipToAddressLine2")[0].InnerText;
                            strXML = strXML & strshitoaddline2 & strRecAdd2.PadRight(padNo, " "c)
                        End If
                    End If
                    Dim stsuburb As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToCity").InnerText
                    If stsuburb = "" Then
                        strXML = strXML & strRecLoc.PadRight(30, " "c)
                    Else
                        If stsuburb.Length > 30 Then
                            stsuburb = stsuburb.Substring(0, 29)
                            padNo = 0
                            padNo = 30 - stsuburb.Length
                            strXML = strXML & stsuburb & strRecLoc.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 30 - stsuburb.Length
                            ' MyXML.GetElementsByTagName("ShipToCity")[0].InnerText;
                            strXML = strXML & stsuburb & strRecLoc.PadRight(padNo, " "c)
                        End If
                    End If
                    Dim strshiptozipcode As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToZipCode").InnerText
                    If strshiptozipcode = "" Then
                        strXML = strXML & strRecZipCode.PadRight(6, " "c)
                    Else
                        If strshiptozipcode.Length > 6 Then
                            strshiptozipcode = strshiptozipcode.Substring(0, 5)
                            padNo = 0
                            padNo = 6 - strshiptozipcode.Length
                            strXML = strXML & strshiptozipcode & strRecZipCode.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 6 - strshiptozipcode.Length
                            ' MyXML.GetElementsByTagName("ShipToZipCode")[0].InnerText;
                            strXML = strXML & strshiptozipcode & strRecZipCode.PadRight(padNo, " "c)
                        End If
                    End If
                    strXML = strXML & "      " 'DELV EARLY DATE
                    strXML = strXML & "      "  'DELV LATE DATE
                    strXML = strXML & "    " 'DELV EARLY TIME
                    strXML = strXML & "    " 'DELV LATE TIME

                    Dim strSpecialInstructions As String = "                                                                                          " 'shipmentlist(n).SelectSingleNode("Reason").InnerText
                    If strSpecialInstructions = "" Then
                        strXML = strXML & strSplInS.PadRight(90, " "c)
                    Else
                        If strSpecialInstructions.Length > 90 Then
                            strshiptocompany = strSpecialInstructions.Substring(0, 89)
                            padNo = 0
                            padNo = 90 - strSpecialInstructions.Length
                            strXML = strXML & strSpecialInstructions & strSplInS.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 90 - strSpecialInstructions.Length
                            ' MyXML.GetElementsByTagName("ShipToContact")[0].InnerText;
                            strXML = strXML & strSpecialInstructions & strSplInS.PadRight(padNo, " "c)
                        End If
                    End If
                    strXML = strXML & strRFFU.PadRight(1, " "c) ' "N"  'ALLOW ALTERNATE DELIVERY FLAG  “Y” = Allow alternate delivery “N” = Do not allow alternate delivery


                    Dim strshitocont As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToContact").InnerText
                    If strshitocont = "" Then
                        strXML = strXML & strRecNam2.PadRight(20, " "c)
                    Else
                        If strshitocont.Length > 20 Then
                            strshitocont = strshitocont.Substring(0, 19)
                            padNo = 0
                            padNo = 20 - strshitocont.Length
                            strXML = strXML & strshitocont & strRecNam2.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 20 - strshitocont.Length
                            ' MyXML.GetElementsByTagName("ShipToContact")[0].InnerText;
                            strXML = strXML & strshitocont & strRecNam2.PadRight(padNo, " "c)
                        End If
                    End If

                    strXML = strXML & strRecPh.PadRight(11, " "c) 'RECEIVER CONTACT PHONE
                    strXML = strXML & strRecFax.PadRight(11, " "c) 'RECEIVER CONT FAX

                    Dim strshipfromocompany As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromCompanyName").InnerText
                    If strshipfromocompany = "" Then
                        strXML = strXML & strSendNam1.PadRight(30, " "c)
                    Else
                        If strshipfromocompany.Length > 30 Then
                            strshipfromocompany = strshipfromocompany.Substring(0, 29)
                            padNo = 0
                            padNo = 30 - strshipfromocompany.Length
                            strXML = strXML & strshiptocompany & strSendNam1.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 30 - strshipfromocompany.Length
                            ' MyXML.GetElementsByTagName("ShipToContact")[0].InnerText;
                            strXML = strXML & strshipfromocompany & strSendNam1.PadRight(padNo, " "c)
                        End If
                    End If

                    Dim strshipfromsubrub As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromCity").InnerText
                    If strshipfromsubrub = "" Then
                        strXML = strXML & strSendCity.PadRight(30, " "c)
                    Else
                        If strshipfromsubrub.Length > 30 Then
                            strshipfromsubrub = strshipfromsubrub.Substring(0, 29)
                            padNo = 0
                            padNo = 30 - strshiptocompany.Length
                            strXML = strXML & strshipfromsubrub & strSendCity.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 30 - strshipfromsubrub.Length
                            ' MyXML.GetElementsByTagName("ShipToContact")[0].InnerText;
                            strXML = strXML & strshipfromsubrub & strSendCity.PadRight(padNo, " "c)
                        End If
                    End If

                    Dim strshipfromzipcode As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromZipCode").InnerText
                    If strshipfromzipcode = "" Then
                        strXML = strXML & strSendZipCode.PadRight(6, " "c)
                    Else
                        If strshipfromzipcode.Length > 6 Then
                            strshipfromzipcode = strshipfromzipcode.Substring(0, 5)
                            padNo = 0
                            padNo = 6 - strshipfromzipcode.Length
                            strXML = strXML & strshipfromzipcode & strSendZipCode.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 6 - strshipfromzipcode.Length
                            ' MyXML.GetElementsByTagName("ShipToZipCode")[0].InnerText;
                            strXML = strXML & strshipfromzipcode & strSendZipCode.PadRight(padNo, " "c)
                        End If
                    End If
                    Dim strshipfromcontact As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromContact").InnerText
                    If strshipfromcontact = "" Then
                        strXML = strXML & strSendCont.PadRight(20, " "c)
                    Else
                        If strshipfromcontact.Length > 20 Then
                            strshipfromcontact = strshipfromcontact.Substring(0, 19)
                            padNo = 0
                            padNo = 20 - strshipfromcontact.Length
                            strXML = strXML & strshipfromcontact & strSendCont.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 20 - strshipfromcontact.Length
                            strXML = strXML & strshipfromcontact & strSendCont.PadRight(padNo, " "c)
                        End If
                    End If


                    strXML = strXML & strSendPh.PadRight(11, " "c) 'SENDER CONTACT PHONE
                    strXML = strXML & strSendFax.PadRight(11, " "c) 'SENDER CONT  FAX


                    strXML = strXML & strSendConnoteRef.PadRight(15, " "c)   'CONNOTE REFERENCE'' Invoice or PO   need to do it dynamic
                    strXML = strXML & strRecKey.PadRight(15, " "c) ' Receivers Key
                    strXML = strXML & strRFFU.PadRight(3, " "c) 'PALLET CHEP
                    strXML = strXML & strRFFU.PadRight(3, " "c) 'PALLET LOSCAM
                    strXML = strXML & strRFFU.PadRight(3, " "c) 'PALLET OTHER
                    strXML = strXML & strRFFU.PadRight(1, " "c) 'INSUR CLASS
                    strXML = strXML & strExtraSerAmt.PadRight(7, "0"c) 'INSUR COVER

                    ' CHRGCODE “S” = Sender to Pay “R” = Receiver to Pay “3” = 3rd Party
                    Dim strChargeCode As String = shipmentlist(n).SelectSingleNode("Paymentinformation/PaymentType").InnerText
                    If strChargeCode.ToUpper() = "SENDER" Then
                        strChargeCode = "S"
                    ElseIf strChargeCode.ToUpper() = "RECEIVER" Then
                        strChargeCode = "R"
                    ElseIf strChargeCode.ToUpper() = "THIRDPARTY" Then
                        strChargeCode = "T"
                    Else
                        strChargeCode = "S"
                    End If
                    strXML = strXML & strChargeCode.PadRight(1, " "c)

                    strXML = strXML & "Y" 'BasicCharge   Hard code

                    ' Charge Account Numberaccount number of the Sender, Receiver or 3rd Party who is paying for the freight.
                    Dim strCarrierAccountNo As String = shipmentlist(n).SelectSingleNode("Paymentinformation/PayerAccountNumber").InnerText ' myxml.SelectSingleNode("/EODRequest/Credentials/AccountNo").InnerText 'shipmentlist(n).SelectSingleNode("AccountNo").InnerText
                    If strCarrierAccountNo = "" Then
                        strXML = strXML & strAccount.PadRight(10, " "c)
                    Else
                        If strCarrierAccountNo.Length > 10 Then
                            strCarrierAccountNo = strCarrierAccountNo.Substring(0, 9)
                            padNo = 0
                            padNo = 10 - strCarrierAccountNo.Length
                            strXML = strXML & strCarrierAccountNo & strAccount.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 10 - strCarrierAccountNo.Length
                            strXML = strXML & strCarrierAccountNo & strAccount.PadRight(padNo, " "c)
                        End If
                    End If

                    ' strXML = strXML & strCarrierAccountNo.PadRight(10, " "c)

                    strXML = strXML & strRFFU.PadRight(64, " "c)

                    strXML = strXML & strLineRef2.PadRight(20, " "c)   '( LineRef2 - Reserved for future purpose)



                    ''''''''''''''''''''''
                    'LINE UNIT COMMOD ITEMS COUNT
                    If shipmentlist(n).SelectSingleNode("ServiceType").InnerText = "Fashion" Then '_TempServiceType.ToUpper = "PARCELS OVERNIGHT" Or _TempServiceType.ToUpper = "PARCELS SAMEDAY" Or _TempServiceType.ToUpper = "SATURDAY/AFTERHOURS" Or _TempServiceType.ToUpper = "SUNDAY/PUBLIC HOLIDAYS" Then 'shipmentlist(n).SelectSingleNode("ServiceType").InnerText
                        Dim strLineItemsCount As String = shipmentlist(n).SelectSingleNode("PackageCount").InnerText  'LINEUnitCOMMODItemsCOUNT
                        strXML = strXML & strLineItemsCount.PadLeft(5, "0"c)
                    Else
                        Dim strLineItemsCount As String = "  " 'packlist(l).SelectSingleNode("PackageCount").InnerText  'LINEUnitCOMMODItemsCOUNT
                        strXML = strXML & strLineItemsCount.PadLeft(5, "0"c)
                    End If

                    strXML = strXML & strRFFU.PadRight(2, " "c)
                    strXML = strXML & "00001" 'This value will always be ‘00001’ for Toll Priority,'NUMBER OF ITEMS

                    Dim strLINEWEIGHT As Decimal = 0.0
                    strLINEWEIGHT = Convert.ToDouble(shipmentlist(n).SelectSingleNode("TotalWeight").InnerText.ToString())

                    Dim strweightid As String = packlist(j).SelectSingleNode("WeightUnits").InnerText

                    If strweightid = "LBS" Then

                        strLINEWEIGHT = strLINEWEIGHT * 0.45359237
                    Else
                        strLINEWEIGHT = Convert.ToDouble(packlist(j).SelectSingleNode("WeightValue").InnerText.ToString())
                    End If

                    strLINEWEIGHT = Math.Round(strLINEWEIGHT, 1)

                    '  Dim strlinewt As String = RemovesplCharacters(strLINEWEIGHT.ToString())
                    strlinewt = strLINEWEIGHT.ToString()
                    Dim strline1 As String
                    Dim strline2 As String = ""
                    Dim strlineInfo() As String
                    If strlinewt.Contains(".") Then
                        strlineInfo = strlinewt.Split(".")
                        strline1 = strlineInfo(1)
                        strlineInfo(0) = strlineInfo(0) & strline1
                        If strlineInfo(0).Length = "0" Then
                            strlineInfo(0) = "000000" 'Return "item Weight Minimum vlaue is 00000.1"
                        ElseIf strlineInfo(0).Length = "1" Then
                            strlineInfo(0) = "00000" & strlineInfo(0)
                        ElseIf strlineInfo(0).Length = "2" Then
                            strlineInfo(0) = "0000" & strlineInfo(0)
                        ElseIf strlineInfo(0).Length = "3" Then
                            strlineInfo(0) = "000" & strlineInfo(0)
                        ElseIf strlineInfo(0).Length = "4" Then
                            strlineInfo(0) = "00" & strlineInfo(0)
                        ElseIf strlineInfo(0).Length = "5" Then
                            strlineInfo(0) = "0" & strlineInfo(0)
                        ElseIf strlineInfo(0).Length = "6" Then
                            strlineInfo(0) = strlineInfo(0)
                        ElseIf strlineInfo(0).Length > 6 Then
                            For k As Integer = 0 To 5
                                strline2 = strlineInfo(k)
                            Next
                            'Return "item Weight exceded vlaue"
                        End If
                        strline2 = strlineInfo(0)
                    Else
                        If strlinewt.Length = "0" Then
                            strlinewt = "000000"
                        ElseIf strlinewt.Length = "1" Then
                            strlinewt = "0000" & strlinewt & "0"
                        ElseIf strlinewt.Length = "2" Then
                            strlinewt = "000" & strlinewt & "0"
                        ElseIf strlinewt.Length = "3" Then
                            strlinewt = "00" & strlinewt & "0"
                        ElseIf strlinewt.Length = "4" Then
                            strlinewt = "0" & strlinewt & "0"
                        ElseIf strlinewt.Length = "5" Then
                            strlinewt = strlinewt & "0"
                        ElseIf strlinewt.Length = "6" Then
                            strlinewt = strlinewt
                        End If
                        strline2 = strlinewt
                    End If

                    'If (strlineInfo.Length > 1) Then
                    '    If strlineInfo(1).ToString() = "0" Then
                    '        strlinewt = strlineInfo(0).ToString() + "0"
                    '    Else
                    '        strlinewt = strlineInfo(0).ToString() + strlineInfo(1).ToString()

                    '    End If

                    'Else
                    '    strlinewt = strlineInfo(0).ToString() + "0"
                    'End If


                    If strline2 = "000000" Then
                        strline2 = "000001"
                    End If
                    strXML = strXML & strline2.PadLeft(6, "0"c)

                    Dim strLINECOMMOD As String = "" 'shipmentlist(n).SelectSingleNode("LINECOMMOD").InnerText
                    strXML = strXML & strLINECOMMOD.PadRight(2, " "c)

                    Dim PackageType As String = packlist(j).SelectSingleNode("PackageType").InnerText.ToString() 'DESCOFGOODS'strXML = strXML & strRFFU.PadRight(1, " "c)
                    If PackageType = "" Then
                        strXML = strXML & PackageType.PadRight(1, " "c)
                    Else
                        If PackageType.Length > 1 Then
                            PackageType = PackageType.Substring(0, 1)
                            padNo = 0
                            padNo = 1 - PackageType.Length
                            strXML = strXML & PackageType.PadRight(1, " "c)
                        Else
                            padNo = 0
                            padNo = 1 - PackageType.Length
                            strXML = strXML & PackageType.PadRight(1, " "c)
                        End If
                    End If
                    Dim strDESCOFGOODS As String = packlist(j).SelectSingleNode("Description").InnerText 'DESCOFGOODS  '"Pallet" '
                    If strDESCOFGOODS = "" Then
                        strDESCOFGOODS = "Pallet"
                    End If
                    strXML = strXML & strDESCOFGOODS.PadRight(20, " "c)


                    Try
                        Dim strdimensionid As String = packlist(j).SelectSingleNode("DimensionUnit").InnerText

                        If strdimensionid = "IN" Then
                            dblVolume = 0.0
                            dblLength = 0.0
                            dblWidth = 0.0
                            dblHeight = 0.0
                            'dblVolume = dblVolume + Double.Parse(packlist(j).SelectSingleNode("VolumeValue").InnerText) * 2.54
                            dblLength = dblLength + Double.Parse(packlist(j).SelectSingleNode("Length").InnerText) * 2.54
                            dblWidth = dblWidth + Double.Parse(packlist(j).SelectSingleNode("Width").InnerText) * 2.54
                            dblHeight = dblHeight + Double.Parse(packlist(j).SelectSingleNode("Height").InnerText) * 2.54

                        Else
                            dblVolume = 0.0
                            dblLength = 0.0
                            dblWidth = 0.0
                            dblHeight = 0.0
                            'dblVolume = dblVolume + Double.Parse(packlist(j).SelectSingleNode("VolumeValue").InnerText)
                            dblLength = dblLength + Double.Parse(packlist(j).SelectSingleNode("Length").InnerText)
                            dblWidth = dblWidth + Double.Parse(packlist(j).SelectSingleNode("Width").InnerText)
                            dblHeight = dblHeight + Double.Parse(packlist(j).SelectSingleNode("Height").InnerText)
                        End If

                    Catch ex1 As Exception
                    End Try

                    Try
                        strCubicQty = packlist(j).SelectSingleNode("Quantity").InnerText '1

                    Catch ex As Exception
                        strCubicQty = 0.0
                    End Try

                    Try

                        If (dblLength = 0.0 Or dblWidth = 0.0 Or dblHeight = 0.0 Or strCubicQty = 0.0) Then
                            strCubicLength = 0.0
                            strCubicWidth = 0.0
                            strCubicHeight = 0.0
                            strCubicVolume = 0.0

                        Else

                            strCubicLength = Convert.ToInt32(dblLength)
                            strCubicWidth = Convert.ToInt32(dblWidth) ' Integer.Parse(dblWidth.ToString())
                            strCubicHeight = Convert.ToInt32(dblHeight) ' Integer.Parse(dblHeight.ToString())
                            strCubicVolume = dblLength * dblWidth * dblHeight * strCubicQty
                            ' strCubicVolume = (strCubicLength / 100) * (strCubicWidth / 100) * (strCubicHeight / 100) * strCubicQty

                            strCubicVolume = strCubicVolume / 1000000   ' to convert cm to metres
                            strCubicVolume = Math.Round(strCubicVolume, 3)
                            strcubicvolume1 = removespecialcharacters(strCubicVolume.ToString())


                        End If
                    Catch ex As Exception
                        strCubicLength = 0.0
                        strCubicWidth = 0.0
                        strCubicHeight = 0.0
                        strCubicVolume = 0.0
                    End Try

                    strXML = strXML & strCubicLength.ToString().PadLeft(5, "0"c)
                    strXML = strXML & strCubicWidth.ToString().PadLeft(5, "0"c)
                    strXML = strXML & strCubicHeight.ToString().PadLeft(5, "0"c)
                    strXML = strXML & strCubicQty.ToString().PadLeft(5, "0"c)

                    If strCubicVolume <> 0.0 Then
                        Try
                            If strcubicvolume1.Contains(".") Then
                                strXML = strXML & strcubicvolume1.Replace(".", "").PadLeft(5, "0"c)
                            Else
                                strXML = strXML & strcubicvolume1.PadLeft(5, "0"c)
                            End If

                        Catch ex As Exception
                            strXML = strXML & strCubicVolume.ToString().PadLeft(5, "0"c)
                        End Try

                    Else
                        Try
                            If strCubicVolume.ToString().Contains(".") Then
                                strXML = strXML & strCubicVolume.ToString().Replace(".", "").PadLeft(5, "0"c)
                            Else
                                strXML = strXML & strCubicVolume.ToString().PadLeft(5, "0"c)
                            End If

                        Catch ex As Exception
                            strXML = strXML & strCubicVolume.ToString().PadLeft(5, "0"c)
                        End Try

                    End If



                    '''''''''''''''''''''''''


                    Dim strSENDERREFERENCE As String = "" 'shipmentlist(n).SelectSingleNode("").InnerText 'SENDERREFERENCE
                    strXML = strXML & strSENDERREFERENCE.PadRight(15, " "c)

                    strXML = strXML & strRFFU.PadRight(7, " "c)

                    'Road Express, Priority, Local, Fashion,Sensitive, VIC Express.
                    Dim strServiceDESCRIPTION As String = shipmentlist(n).SelectSingleNode("ServiceType").InnerText
                    'strServiceDESCRIPTION = strServiceDESCRIPTION ' _ServiceMode &
                    strXML = strXML & strServiceDESCRIPTION.PadRight(25, " "c) '_ServiceMode
                    strXML = strXML & strRFFU.PadRight(1, " "c) 'SMS REQUIRED Space - functionality not used

                    Dim strEXTRACHARGECODES As String = "         " 'shipmentlist(n).SelectSingleNode("EXTRACHARGECODES").InnerText
                    strXML = strXML & strEXTRACHARGECODES.PadRight(9, " "c)


                    strXML = strXML & strRFFU.PadRight(1, " "c)

                    Dim strshipfromaddline1 As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromAddressLine1").InnerText
                    If strshipfromaddline1 = "" Then
                        '40 ch space see doc  71,40 in page 25 of WhatIf doc--> ReceiverName2
                        strXML = strXML & strSendAdd1.PadRight(30, " "c)
                    Else
                        If strshipfromaddline1.Length > 30 Then
                            strshipfromaddline1 = strshipfromaddline1.Substring(0, 29)
                            'padNo = 0
                            ' padNo = 30 - strshipfromaddline1.Length
                            strXML = strXML & strshipfromaddline1.PadRight(30, " "c)
                        Else
                            padNo = 0
                            padNo = 30 - strshipfromaddline1.Length
                            ' objProperties.ReceiverAddress1;// MyXML.GetElementsByTagName("ShipToAddressLine1")[0].InnerText;
                            ' strXML = strXML & strshitoaddline1 & strSendAdd1.PadRight(padNo, " "c)
                            strXML = strXML & strshipfromaddline1.PadRight(30, " "c)
                        End If
                    End If
                    Dim strshifromaddline2 As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromAddressLine2").InnerText
                    If strshifromaddline2 = "" Then
                        '40 ch space see doc  71,40 in page 25 of WhatIf doc--> ReceiverName2
                        strXML = strXML & strSendAdd2.PadRight(30, " "c)
                    Else
                        If strshifromaddline2.Length > 30 Then
                            strshifromaddline2 = strshifromaddline2.Substring(0, 29)
                            padNo = 0
                            padNo = 30 - strshifromaddline2.Length
                            ' strXML = strXML & strshifromaddline2 & strSendAdd2.PadRight(padNo, " "c)

                            strXML = strXML & strshifromaddline2.PadRight(30, " "c)

                        Else
                            padNo = 0
                            padNo = 30 - strshifromaddline2.Length
                            ' MyXML.GetElementsByTagName("ShipToAddressLine2")[0].InnerText;
                            '  strXML = strXML & strshifromaddline2 & strSendAdd2.PadRight(padNo, " "c)

                            strXML = strXML & strshifromaddline2.PadRight(30, " "c)
                        End If
                    End If

                    strXML = strXML & strRFFU.PadRight(96, " "c)

                    ' Dim strDANGERCLASS As String = shipmentlist(n).SelectSingleNode("DANGERCLASS").InnerText
                    strXML = strXML & strDANGERCLASS.PadRight(10, " "c)



                    ' Dim strDGPACKGROUP As String = shipmentlist(n).SelectSingleNode("DGPACKGROUP").InnerText
                    strXML = strXML & strDGPACKGROUP.PadRight(10, " "c)

                    ' Dim strDGUNCODE As String = shipmentlist(n).SelectSingleNode("DGUNCODE").InnerText
                    strXML = strXML & strDGUNCODE.PadRight(6, " "c)

                    Dim strITEMSSCC As String = strCONNOTEID & "00" & packlist(j).SelectSingleNode("ItemNo").InnerText
                    strXML = strXML & strITEMSSCC.PadRight(32, " "c)
                    strXML = strXML & strRFFU.PadRight(40, " "c) 'Extended Customers Reference at a connote Level
                    '***************************************************************
                    Dim strSenderContry As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromCountry").InnerText
                    If strSenderContry = "" Then
                        strXML = strXML & strSenderContry.PadRight(30, " "c)
                    Else
                        If strSenderContry.Length > 30 Then
                            strSenderContry = strSenderContry.Substring(0, 29)
                            padNo = 0
                            padNo = 30 - strSenderContry.Length
                            strXML = strXML & strSenderContry.PadRight(30, " "c)
                        Else
                            padNo = 0
                            padNo = 30 - strSenderContry.Length
                            strXML = strXML & strSenderContry.PadRight(30, " "c)
                        End If
                    End If

                    Dim strReciverContry As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToCountry").InnerText
                    If strReciverContry = "" Then
                        strXML = strXML & strReciverContry.PadRight(30, " "c)
                    Else
                        If strReciverContry.Length > 30 Then
                            strReciverContry = strReciverContry.Substring(0, 29)
                            padNo = 0
                            padNo = 30 - strReciverContry.PadRight(30, " "c)
                        Else
                            padNo = 0
                            padNo = 30 - strReciverContry.Length
                            strXML = strXML & strReciverContry.PadRight(30, " "c)
                        End If
                    End If


                    '**************************************************************
                    strXML = strXML & strRFFU.PadRight(20, "0"c)
                    strXML = strXML & strRFFU.PadRight(65, " "c)

                    Dim strRELEASEDATE As String = shipmentlist(n).SelectSingleNode("PickupInformation/PickupDate").InnerText 'Receipt Date
                    strRELEASEDATE = strRELEASEDATE.Replace("-", "")
                    If strRELEASEDATE = "" Then
                        strXML = strXML & strRELEASEDATE.PadRight(6, System.DateTime.Now.ToString("yyMMdd")) 'set YYMMDD
                    Else
                        If strRELEASEDATE.Length > 6 Then
                            strRELEASEDATE = strRELEASEDATE.Substring(2)
                            padNo = 0
                            padNo = 6 - strRELEASEDATE.Length
                            strXML = strXML & strRELEASEDATE & strRFFU.PadRight(padNo, " "c)
                        Else
                            padNo = 0
                            padNo = 6 - strRELEASEDATE.Length
                            strXML = strXML & strRELEASEDATE.PadRight(6, " "c)
                        End If
                    End If
                    'strXML = strXML & strRELEASEDATE.PadRight(6, " "c)

                    strXML = strXML & strRFFU.PadRight(30, " "c)

                    Dim ExternalFreightAmount As String = "000000000" 'This field is in Dollars & Cents ie. 000015000 is $150.00
                    strXML = strXML & ExternalFreightAmount.PadRight(9, " "c)

                    Dim ExternalSurchargeAmount As String = "000000000" 'This field is in Dollars & Cents ie. 000015000 is $150.00
                    strXML = strXML & ExternalSurchargeAmount.PadRight(9, " "c)

                    Dim ExternalGSTAmount As String = "000000000" 'This field is in Dollars & Cents ie. 000015000 is $150.00
                    strXML = strXML & ExternalGSTAmount.PadRight(9, " "c)

                    strXML = strXML & strRFFU.PadRight(29, " "c)

                    Dim strTCSENDSTATE As String = shipmentlist(n).SelectSingleNode("ShipFrom/ShipFromState").InnerText
                    strXML = strXML & strTCSENDSTATE.PadRight(3, " "c)

                    Dim strTCDELVSTATE As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToState").InnerText
                    strXML = strXML & strTCDELVSTATE.PadRight(3, " "c)

                    Dim strMANIFESTNUMBER As String = shipmentlist(n).SelectSingleNode("DeliveryNo").InnerText 'MANIFESTNUMBER
                    If strMANIFESTNUMBER = "" Then
                        strXML = strXML & strMANIFESTNUMBER.PadLeft(10, "0"c)
                    Else
                        If strMANIFESTNUMBER.Length > 10 Then
                            strReciverContry = strMANIFESTNUMBER.Substring(0, 9)
                            padNo = 0
                            padNo = 10 - strMANIFESTNUMBER.PadLeft(10, "0"c)
                        Else
                            padNo = 0
                            padNo = 10 - strMANIFESTNUMBER.Length
                            strXML = strXML & strMANIFESTNUMBER.PadLeft(10, "0"c)
                        End If
                    End If

                    'strXML = strXML & strMANIFESTNUMBER.PadLeft(10, " "c)

                    strXML = strXML & strRFFU.PadRight(5, " "c)
                    '-	Note that SMS notification number at position 1218 is not used in this case and will be ignored for B2B services
                    'Dim strSMSMOBILENUMBER As String = shipmentlist(n).SelectSingleNode("ShipTo/ShipToPhoneNo").InnerText
                    'strXML = strXML & strSMSMOBILENUMBER.PadRight(28, " "c)

                    strXML = strXML & strRFFU.PadLeft(28, " "c)

                    strXML = strXML & strRFFU.PadRight(3, " "c)

                    'Dim strTERMINATOR As String = "\r" ' shipmentlist(n).SelectSingleNode("TERMINATOR").InnerText
                    'strXML = strXML & strTERMINATOR.PadLeft(2, " "c)
                    strXML = strXML + Environment.NewLine

                    'addquery("77777 " & strXML)

                Next
            Next
            strXML = strXML & "%%EOF"

            If strXML <> "" Then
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
                    s.WriteLine(strXML.Trim())
                    strXML = ""
                    s.Close()
                    ' }
                    fs.Close()
                Catch ex As Exception
                End Try

                Try
                    Try
                        strPort = Myxml.GetElementsByTagName("FTPPortNo")(0).InnerText
                    Catch ex As Exception
                    End Try
                    Try
                        FTPRemotePath = Myxml.GetElementsByTagName("RemotePath")(0).InnerText
                    Catch ex As Exception
                    End Try
                    If Myxml.GetElementsByTagName("FTPURL")(0).InnerText.ToUpper().Contains("FTP:") Then
                        strResultXML = KNUploadfile(spath, Myxml.GetElementsByTagName("FTPUname")(0).InnerText, Myxml.GetElementsByTagName("FTPPassword")(0).InnerText, Myxml.GetElementsByTagName("FTPURL")(0).InnerText, "", "")
                    Else
                        strResultXML = KNUploadSFTPfile(spath, Myxml.GetElementsByTagName("FTPUname")(0).InnerText, Myxml.GetElementsByTagName("FTPPassword")(0).InnerText, Myxml.GetElementsByTagName("FTPURL")(0).InnerText, "", "")
                    End If

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strResultXML)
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
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(strResultXML)
                    End Using
                    Return strResultXML
                End Try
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
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(strResultXML)
            End Using
            Return strResultXML
        End Try
        Return ""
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
    Public Function KNUploadSFTPfile(filename As String, Userid As String, Password As String, FTPURL As String, proxyurl As String, proxyport As String) As String

        Dim sErrorMsg As String = ""
        Dim strResponse As String = ""
        Dim strResultXML As String = ""
        Dim status As Boolean = False
        Try
            Dim fileInf As New FileInfo(filename)

            Dim strfilename As String = fileInf.Name
            Dim remoteFile As String = FTPRemotePath & strfilename
            Dim Client As SftpClient
            If strPort = "" Then
                Client = New SftpClient(FTPURL, Userid, Password)
            Else
                Client = New SftpClient(FTPURL, strPort, Userid, Password)
            End If
            If Not Client.IsConnected Then
                Client.Connect()
            End If
            Dim fileInfo As New FileInfo(filename)
            Dim fileStream As FileStream = fileInfo.OpenRead()

            Dim bufferLength As Integer = fileStream.Length
            Dim buffer As Byte() = New Byte(bufferLength - 1) {}
            fileStream.Read(buffer, 0, bufferLength)

            Dim fs As New MemoryStream(buffer)
            Client.UploadFile(fs, remoteFile, status)
            Client.Disconnect()
            fileStream.Close()
            fileStream.Dispose()
            If status = False Then
                strResultXML = ""
                strResultXML = strResultXML & "<Response>" + Environment.NewLine
                strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                strResultXML = strResultXML & "<StatusMessage>EOD Processed Successfully</StatusMessage>" + Environment.NewLine
                strResultXML = strResultXML & "</Response>"
                Return strResultXML
            Else
                strResultXML = ""
                strResultXML = strResultXML & "<Response>" + Environment.NewLine
                strResultXML = strResultXML & "<Status>SUCCESS</Status>" + Environment.NewLine
                strResultXML = strResultXML & "<StatusMessage>Unable to upload the file</StatusMessage>" + Environment.NewLine
                strResultXML = strResultXML & "</Response>"
                Return strResultXML
            End If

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
    Private Function RemovesplCharacters(ByVal pstrDate As [String]) As [String]
        Dim str As [String] = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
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
    Function createBarcode128(ByVal TrackingNo As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.Linear.Linear

        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap
        barcode = DirectCast(temp, Image)

        b.Data = TrackingNo
        b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
        Try
            barcode = b.drawBarcode()
        Catch ex As Exception
        End Try

        Return barcode
    End Function

    Function createBarcode1281(ByVal TrackingNo As String) As Bitmap
        Dim b As New BarcodeLib.Barcode.Linear.Linear
        'Dim c As New BarcodeLib.Barcode.DataMatrix.
        ' Dim sBarcodeNo As str
        Dim temp As New Bitmap(1, 1)
        temp.SetPixel(0, 0, Color.White)
        Dim barcode As Bitmap
        barcode = DirectCast(temp, Image)
        b.ShowText = False
        b.Data = TrackingNo
        b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128
        Try
            barcode = b.drawBarcode() 'b.drawBarcode()
        Catch ex As Exception
        End Try

        Return barcode
    End Function
    Public Function ServiceCode1(ByVal service As String) As String

        If service.ToUpper = "PARCELS SAMEDAY" Then
            Return "10"
        ElseIf service.ToUpper = "PARCELS SAMEDAY DIRECT" Then
            Return "2A"
        ElseIf service.ToUpper = "PARCELS OVERNIGHT" Then
            Return "11"
        ElseIf service.ToUpper = "PARCEL OFFPEAK" Then
            Return "12"
        ElseIf service.ToUpper = "SATURDAY/AFTERHOURS" Then
            Return "13"
        ElseIf service.ToUpper = "SUNDAY/PUBLIC HOLIDAYS" Then
            Return "14"
        ElseIf service.ToUpper = "DANGEROUS GOODS OVERNIGHT" Then
            Return "15"
        ElseIf service.ToUpper = "DANGEROUS GOODS OFFPEAK" Then
            Return "16"
        ElseIf service.ToUpper = "AUSWIDE 1KG SATCHEL" Then
            Return "20"
        ElseIf service.ToUpper = "AUSWIDE 3KG SATCHEL" Then
            Return "21"
        ElseIf service.ToUpper = "AUSWIDE 5KG SATCHEL" Then
            Return "22"
        ElseIf service.ToUpper = "AUSWIDE 3KG LABEL" Then
            Return "26"
        ElseIf service.ToUpper = "LOCAL 5KG SATCHEL" Then
            Return "30"
        ElseIf service.ToUpper = "OPTICAL 500GM SATCHEL" Then
            Return "79"
        ElseIf service.ToUpper = "OPTICAL 3KG SATCHEL" Then
            Return "80"
        ElseIf service.ToUpper = "DANGEROUS GOODS SAME DAY" Then
            Return "89"
        ElseIf service.ToUpper = "BIOLOGICAL SUBSTANCE CATEGORY B OVERNIGHT" Then
            Return "92"
        ElseIf service.ToUpper = "TECHSERV OVERNIGHT" Then
            Return "1S"
        ElseIf service.ToUpper = "TECHSERV OFFPEAK" Then
            Return "1T"
        ElseIf service.ToUpper = "GLOBAL - PARCELS EXPRESS" Then
            Return "02"
        ElseIf service.ToUpper = "GLOBAL - DOCUMENTS EXPRESS" Then
            Return "01"
        ElseIf service.ToUpper = "GLOBAL – MAIL" Then
            Return "03"
        ElseIf service.ToUpper = "GLOBAL - AIR FREIGHT" Then
            Return "X5"
        ElseIf service.ToUpper = "TCD ECONOMY EXPRESS 500GM SATCHEL DROP TO TCP" Then
            Return "JP"
        ElseIf service.ToUpper = "TCD ECONOMY EXPRESS 1KG SATCHEL DROP TO TCP" Then
            Return "JT"
        ElseIf service.ToUpper = "TCD ECONOMY EXPRESS 3KG SATCHEL DROP TO TCP" Then
            Return "JX"
        ElseIf service.ToUpper = "TCD ECONOMY EXPRESS 5KG SATCHEL DROP TO TCP" Then
            Return "UE"
        ElseIf service.ToUpper = "TCD OVERNIGHT PARCEL SELECT TCP" Then ' Or service.ToUpper = "PRIMARY ELECT" 
            Return "CL"
        ElseIf service.ToUpper = "TCD OVERNIGHT PARCEL SINGLE STEP - NSR" Then
            Return "CN"
        ElseIf service.ToUpper = "TCD ECONOMY EXPRESS PARCEL SELECT TCP" Then
            Return "IV"
        ElseIf service.ToUpper = "TCD ECONOMY EXPRESS PARCEL SINGLE STEP - NSR" Then
            Return "IW"
        ElseIf service.ToUpper = "TCD OVERNIGHT PARCEL SINGLE STEP - SR" Then
            Return "UW"
        ElseIf service.ToUpper = "TCD ECONOMY EXPRESS PARCEL SINGLE STEP - SR" Then
            Return "UX"
        End If
        Return ""
    End Function

    Public Function CHECKDIGIT1(ByVal checked As String) As String

        Dim LAST_DIGIT As Integer = 0
        Dim CALC As Integer = 0
        Dim CHECK_DIGIT As Integer = 0
        Dim ACCUMULATION As Integer = 0
        Dim MULTIPLIER As Integer = 3
        Dim CONNOTE As String = ""
        Dim TEMP As Integer = 0


        Dim Rchecked As String = Reverse(checked) 'checked"T320711ALDL044287001"T2000R4ET00000623001 T290021ETCM105122001 T320711ALDL044287001
        For i As Integer = 0 To Rchecked.Length - 1
            CONNOTE = Rchecked(i)
            If CONNOTE = "A" Or CONNOTE = "B" Or CONNOTE = "C" Or CONNOTE = "D" Or CONNOTE = "E" Or CONNOTE = "F" Or CONNOTE = "G" Or CONNOTE = "H" Or CONNOTE = "I" Or CONNOTE = "J" Or CONNOTE = "K" Or CONNOTE = "L" Or CONNOTE = "M" Or CONNOTE = "N" Or CONNOTE = "O" Or CONNOTE = "P" Or CONNOTE = "Q" Or CONNOTE = "R" Or CONNOTE = "S" Or CONNOTE = "T" Or CONNOTE = "U" Or CONNOTE = "V" Or CONNOTE = "W" Or CONNOTE = "X" Or CONNOTE = "Y" Or CONNOTE = "Z" Then
                TEMP = Asc(CONNOTE) - Asc("A")
                'Return Asc(CONNOTE)
            ElseIf CONNOTE = "0" Or CONNOTE = "1" Or CONNOTE = "2" Or CONNOTE = "3" Or CONNOTE = "4" Or CONNOTE = "5" Or CONNOTE = "6" Or CONNOTE = "7" Or CONNOTE = "8" Or CONNOTE = "9" Then
                TEMP = Asc(CONNOTE) - Asc(0)
            End If

            TEMP = TEMP Mod 10

            ACCUMULATION = ACCUMULATION + (TEMP * MULTIPLIER)

            If MULTIPLIER = 3 Then
                MULTIPLIER = 1
            ElseIf MULTIPLIER = 1 Then
                MULTIPLIER = 3
            End If
        Next
        ACCUMULATION = ACCUMULATION Mod 10
        LAST_DIGIT = ACCUMULATION
        CALC = Asc(LAST_DIGIT) - Asc(0)
        CHECK_DIGIT = 10 - CALC

        If CHECK_DIGIT = 10 Then
            CHECK_DIGIT = 0
        Else
            CHECK_DIGIT = CHECK_DIGIT
        End If

        Return CHECK_DIGIT
    End Function
    Public Function Date1() As String
        Dim month As String = System.DateTime.Now.ToString("MM")
        Dim date2 As String = ""
        If month = "01" Then
            date2 = System.DateTime.Now.ToString("dd") & " " & "Jan" & " " & System.DateTime.Now.ToString("yyyy")
        ElseIf month = "02" Then
            date2 = System.DateTime.Now.ToString("dd") & " " & "Feb" & " " & System.DateTime.Now.ToString("yyyy")
        ElseIf month = "03" Then
            date2 = System.DateTime.Now.ToString("dd") & " " & "Mar" & " " & System.DateTime.Now.ToString("yyyy")
        ElseIf month = "04" Then
            date2 = System.DateTime.Now.ToString("dd") & " " & "Apr" & " " & System.DateTime.Now.ToString("yyyy")
        ElseIf month = "05" Then
            date2 = System.DateTime.Now.ToString("dd") & " " & "May" & " " & System.DateTime.Now.ToString("yyyy")
        ElseIf month = "06" Then
            date2 = System.DateTime.Now.ToString("dd") & " " & "Jun" & " " & System.DateTime.Now.ToString("yyyy")
        ElseIf month = "07" Then
            date2 = System.DateTime.Now.ToString("dd") & " " & "Jul" & " " & System.DateTime.Now.ToString("yyyy")
        ElseIf month = "08" Then
            date2 = System.DateTime.Now.ToString("dd") & " " & "Aug" & " " & System.DateTime.Now.ToString("yyyy")
        ElseIf month = "09" Then
            date2 = System.DateTime.Now.ToString("dd") & " " & "Sep" & " " & System.DateTime.Now.ToString("yyyy")
        ElseIf month = "10" Then
            date2 = System.DateTime.Now.ToString("dd") & " " & "Oct" & " " & System.DateTime.Now.ToString("yyyy")
        ElseIf month = "11" Then
            date2 = System.DateTime.Now.ToString("dd") & " " & "Nov" & " " & System.DateTime.Now.ToString("yyyy")
        ElseIf month = "12" Then
            date2 = System.DateTime.Now.ToString("dd") & " " & "Dec" & " " & System.DateTime.Now.ToString("yyyy")
        End If
        Return date2
    End Function

    Function Reverse(ByVal value As String) As String
        Dim arr() As Char = value.ToCharArray()
        Array.Reverse(arr)
        Return New String(arr)
    End Function
End Class
