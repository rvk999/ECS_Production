Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports GenCode128
Imports System.Windows.Forms

Public Class TNTLabelGenerator123

    Dim sPrinterID As String = "ECSSHIP"
    Dim marketDisplay As String = ""
    Dim marketrenderInstructions As String = ""

    Dim transportDisplay As String = ""
    Dim transportrenderInstructions As String = ""


    Dim freeCirculationDisplay As String = ""
    Dim freerenderInstructions As String = ""


    Dim totalnumberofpieces As String = "1"


    Dim sortSplitText As String = ""
    Dim consignmentNumber As String = ""
    Dim product As String = ""
    Dim pieceNumber As String = ""
    Dim weight As String = ""
    Dim weightDisplay As String = ""
    Dim Options As String = ""
    Dim pieceReference As String = ""
    Dim AccoutnNumber As String = ""
    Dim collectionDate As String = ""
    Dim originDepot As String = ""
    Dim transitDepot As String = ""
    Dim sortDepot As String = ""
    Dim actionDepot As String = ""
    Dim sortLocationCode As String = ""
    Dim clusterCode As String = ""
    Dim destinationDepot As String = ""
    Dim barcode() As String
    Dim originDepotCode As String = ""
    Dim senderName As String = ""
    Dim S_addrLine1 As String = ""
    Dim S_addrLine2 As String = ""
    Dim S_town As String = ""
    Dim s_province As String = ""
    Dim s_postcode As String = ""
    Dim s_country As String = ""
    Dim DeliveryName As String = ""
    Dim D_addrLine1 As String = ""
    Dim d_addrLine2 As String = ""
    Dim d_town As String = ""
    Dim d_province As String = ""
    Dim d_postcode As String = ""
    Dim d_country As String = ""
    Dim strClusterCode As String = ""
    Dim DepotCode As String = ""
    Dim dueDayOfMonth As String = ""
    Dim Myxmldoc As New Xml.XmlDocument
    Dim user As String = ""
    Dim password As String = ""


    Dim labelresponse As String = ""


    Public Function processLabelRequest(ByVal sxml As String, ByVal cons_number As String, ByVal proxyaddress As String, ByVal pno As Integer, ByVal printerid As String, ByVal dgoption As String) As String


        Try
            '  System.IO.File.WriteAllText(lookupfolder & "Shipping\ECSLOG.txt", "")
        Catch ex As Exception
        End Try

        Dim xmldoc As New XmlDocument
        xmldoc.LoadXml(sxml)
        Try
            sPrinterID = printerid
        Catch ex As Exception

        End Try
        user = xmldoc.GetElementsByTagName("COMPANY")(0).InnerText
        password = xmldoc.GetElementsByTagName("PASSWORD")(0).InnerText

        Dim lxml As String = ""
        Try
            lxml = "<?xml version='1.0' encoding='UTF-8' standalone='no'?>" & vbCrLf
            lxml = lxml & "<labelRequest>" & vbCrLf
            lxml = lxml & "<consignment key='" & xmldoc.GetElementsByTagName("CONREF")(0).InnerText & "'>" & vbCrLf
            lxml = lxml & "<consignmentIdentity>" & vbCrLf
            lxml = lxml & "<consignmentNumber>" & cons_number & "</consignmentNumber>" & vbCrLf
            lxml = lxml & "<customerReference>" & xmldoc.GetElementsByTagName("CONREF")(0).InnerText & "</customerReference>" & vbCrLf
            lxml = lxml & "</consignmentIdentity>" & vbCrLf


            Dim month As String = ""
            Dim day As String = ""


            If Now.Month < 10 Then
                month = "0" & Now.Month
            Else
                month = "" & Now.Month
            End If

            If Now.Day < 10 Then
                day = "0" & Now.Day
            Else
                day = "" & Now.Day
            End If
            Dim ldate As String = Now.Year & "-" & month & "-" & day

            'Try
            '    Dim sdate As String = xmldoc.GetElementsByTagName("SHIPDATE")(0).InnerText & vbCrLf
            '    Dim s() As String = sdate.Split("\")
            '    If s(1).Trim.Length = 0 Then
            '        s(1) = "0" & s(1)
            '    End If

            '    If s(0).Trim.Length = 0 Then
            '        s(0) = "0" & s(0)
            '    End If

            '    ldate = s(2) & "-" & s(1) & "-" & s(0)



            'Catch ex As Exception

            'End Try
            lxml = lxml & "<collectionDateTime>" & ldate & "T13:00:00</collectionDateTime>" & vbCrLf
            lxml = lxml & "<sender>" & vbCrLf
            lxml = lxml & "<name>" & xmldoc.GetElementsByTagName("COMPANYNAME")(0).InnerText & "</name>" & vbCrLf
            lxml = lxml & "<addressLine1>" & xmldoc.GetElementsByTagName("STREETADDRESS1")(0).InnerText & "</addressLine1>" & vbCrLf
            Try
                lxml = lxml & "<addressLine2>" & xmldoc.GetElementsByTagName("STREETADDRESS2")(0).InnerText & "</addressLine2>" & vbCrLf
            Catch ex As Exception
            End Try
            Try
                lxml = lxml & "<addressLine3>" & xmldoc.GetElementsByTagName("STREETADDRESS3")(0).InnerText & "</addressLine3>" & vbCrLf
            Catch ex As Exception
            End Try

            lxml = lxml & "<town>" & xmldoc.GetElementsByTagName("CITY")(0).InnerText & "</town>" & vbCrLf
            lxml = lxml & "<exactMatch>Y</exactMatch>" & vbCrLf
            Try
                lxml = lxml & "<province>" & xmldoc.GetElementsByTagName("PROVINCE")(0).InnerText & "</province>" & vbCrLf
            Catch ex As Exception
            End Try

            lxml = lxml & "<postcode>" & xmldoc.GetElementsByTagName("POSTCODE")(0).InnerText & "</postcode>" & vbCrLf
            lxml = lxml & "<country>" & xmldoc.GetElementsByTagName("COUNTRY")(0).InnerText & "</country>" & vbCrLf
            lxml = lxml & "</sender>" & vbCrLf

            lxml = lxml & "<delivery>" & vbCrLf
            lxml = lxml & "<name>" & xmldoc.GetElementsByTagName("COMPANYNAME")(1).InnerText & "</name>" & vbCrLf
            lxml = lxml & "<addressLine1>" & xmldoc.GetElementsByTagName("STREETADDRESS1")(1).InnerText & "</addressLine1>" & vbCrLf
            Try
                lxml = lxml & "<addressLine2>" & xmldoc.GetElementsByTagName("STREETADDRESS2")(1).InnerText & "</addressLine2>" & vbCrLf
            Catch ex As Exception
            End Try
            lxml = lxml & "<town>" & xmldoc.GetElementsByTagName("CITY")(1).InnerText & "</town>" & vbCrLf
            lxml = lxml & "<exactMatch>Y</exactMatch>" & vbCrLf
            Try
                lxml = lxml & "<province>" & xmldoc.GetElementsByTagName("PROVINCE")(1).InnerText & "</province>" & vbCrLf
            Catch ex As Exception
            End Try

            lxml = lxml & "<postcode>" & xmldoc.GetElementsByTagName("POSTCODE")(1).InnerText & "</postcode>" & vbCrLf
            lxml = lxml & "<country>" & xmldoc.GetElementsByTagName("COUNTRY")(1).InnerText & "</country>" & vbCrLf
            lxml = lxml & "</delivery>" & vbCrLf

            lxml = lxml & "<product>" & vbCrLf

            Try

                If xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "9" Or xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "09" Then
                    lxml = lxml & "<lineOfBusiness>1</lineOfBusiness>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "10" Then
                    lxml = lxml & "<lineOfBusiness>1</lineOfBusiness>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "12" Then
                    lxml = lxml & "<lineOfBusiness>1</lineOfBusiness>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "15" Then
                    lxml = lxml & "<lineOfBusiness>1</lineOfBusiness>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "48N" Then
                    lxml = lxml & "<lineOfBusiness>2</lineOfBusiness>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "412" Then
                    lxml = lxml & "<lineOfBusiness>2</lineOfBusiness>" & vbCrLf

                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "09N" Then
                    lxml = lxml & "<lineOfBusiness>2</lineOfBusiness>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "10N" Then
                    lxml = lxml & "<lineOfBusiness>2</lineOfBusiness>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "12N" Then
                    lxml = lxml & "<lineOfBusiness>2</lineOfBusiness>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "15N" Then
                    lxml = lxml & "<lineOfBusiness>2</lineOfBusiness>" & vbCrLf
                End If

            Catch ex As Exception
                lxml = lxml & "<lineOfBusiness>1</lineOfBusiness>" & vbCrLf
            End Try

            lxml = lxml & "<groupId>0</groupId>" & vbCrLf
            lxml = lxml & "<subGroupId>0</subGroupId>" & vbCrLf


            Try

                If xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "9" Or xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "09" Then
                    lxml = lxml & "<id>EX09</id>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "10" Then
                    lxml = lxml & "<id>EX10</id>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "12" Then
                    lxml = lxml & "<id>EX12</id>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "15" Then
                    lxml = lxml & "<id>EX</id>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "48N" Then
                    lxml = lxml & "<id>EC</id>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "412" Then
                    lxml = lxml & "<id>EC12</id>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "09N" Then
                    lxml = lxml & "<id>EX09</id>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "10N" Then
                    lxml = lxml & "<id>EX10</id>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "12N" Then
                    lxml = lxml & "<id>EX12</id>" & vbCrLf
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "15N" Then
                    lxml = lxml & "<id>EX</id>" & vbCrLf
                End If

            Catch ex As Exception
                lxml = lxml & "<id>EX</id>" & vbCrLf
            End Try



            lxml = lxml & "<type>" & xmldoc.GetElementsByTagName("CONTYPE")(0).InnerText & "</type>" & vbCrLf

            Try
                If dgoption <> "" Then
                    lxml = lxml & "<option>" & dgoption & "</option>" & vbCrLf
                End If

            Catch ex As Exception

            End Try

            lxml = lxml & "</product>" & vbCrLf

            lxml = lxml & "<account>" & vbCrLf
            lxml = lxml & "<accountNumber>" & xmldoc.GetElementsByTagName("ACCOUNT")(0).InnerText & "</accountNumber>" & vbCrLf
            lxml = lxml & "<accountCountry>" & xmldoc.GetElementsByTagName("COUNTRY")(0).InnerText & "</accountCountry>" & vbCrLf
            lxml = lxml & "</account>" & vbCrLf

            lxml = lxml & "<totalNumberOfPieces>" & xmldoc.GetElementsByTagName("PACKAGE").Count & "</totalNumberOfPieces>" & vbCrLf

            For packindex As Integer = 0 To xmldoc.GetElementsByTagName("PACKAGE").Count - 1
                lxml = lxml & "<pieceLine>" & vbCrLf
                lxml = lxml & "<identifier>" & packindex + 1 & "</identifier>" & vbCrLf
                Try
                    lxml = lxml & "<goodsDescription>" & xmldoc.GetElementsByTagName("DESCRIPTION")(0).InnerText & "</goodsDescription>" & vbCrLf
                Catch ex As Exception
                    lxml = lxml & "<goodsDescription>INTERMEC PRODUCTS</goodsDescription>" & vbCrLf
                End Try


                lxml = lxml & "<pieceMeasurements>" & vbCrLf
                lxml = lxml & "<length>" & xmldoc.GetElementsByTagName("LENGTH")(packindex).InnerText & "</length>" & vbCrLf
                lxml = lxml & "<width>" & xmldoc.GetElementsByTagName("WIDTH")(packindex).InnerText & "</width>" & vbCrLf
                lxml = lxml & "<height>" & xmldoc.GetElementsByTagName("HEIGHT")(packindex).InnerText & "</height>" & vbCrLf
                lxml = lxml & "<weight>" & xmldoc.GetElementsByTagName("WEIGHT")(packindex).InnerText & "</weight>" & vbCrLf
                lxml = lxml & "</pieceMeasurements>" & vbCrLf

                lxml = lxml & "<pieces>" & vbCrLf
                lxml = lxml & "<sequenceNumbers>" & packindex + 1 & "</sequenceNumbers>" & vbCrLf
                lxml = lxml & "<pieceReference>" & xmldoc.GetElementsByTagName("CONREF")(0).InnerText & "</pieceReference>" & vbCrLf
                lxml = lxml & "</pieces>" & vbCrLf

                lxml = lxml & "</pieceLine>" & vbCrLf
            Next

            lxml = lxml & "</consignment>" & vbCrLf
            lxml = lxml & "</labelRequest>" & vbCrLf
            'Try
            '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            '    objWriter.WriteLine(" '((((((((((((((((  LABEL REQUEST FILE  )))))))))))))))))))))))")
            '    objWriter.WriteLine(lxml)

            '    objWriter.Close()
            'Catch ex1 As Exception
            'End Try
            Dim labelresponsexml As String = sxmlTNTWebRequest("https://express.tnt.com/expresslabel/documentation/getlabel", lxml, proxyaddress, pno)

            ' MsgBox("labelresponsexml is : " & labelresponsexml)
            If labelresponsexml <> "" Or labelresponsexml <> Nothing Then
                Try
                    labelresponse = labelresponsexml
                Catch ex As Exception

                End Try
                Try
                    Dim labelxml As New XmlDocument
                    labelxml.LoadXml(labelresponsexml)

                    If labelxml.GetElementsByTagName("errorDescription").Count > 0 Then
                        Return labelxml.GetElementsByTagName("errorDescription")(0).InnerText
                    Else
                        preparelabels(labelresponsexml)
                        PrintIPLLabels()
                        Return ""
                    End If
                Catch ex As Exception

                End Try






            End If


        Catch ex As Exception
            MsgBox("Exception @ process Label gen " & ex.Message)
        End Try
        Return ""
    End Function
    Public Function printLabels()
        '  MsgBox(totalnumberofpieces)
        Try
            For labelindex As Integer = 0 To totalnumberofpieces - 1
                Dim bmpImage As System.Drawing.Bitmap
                bmpImage = New System.Drawing.Bitmap(1, 1)
                weight = Myxmldoc.GetElementsByTagName("weightDisplay")(labelindex).InnerText
                pieceNumber = Myxmldoc.GetElementsByTagName("pieceNumber")(labelindex).InnerText
                Dim DocTypeFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim DocTypeFont1 As New Font("Arial", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont2 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont3 As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim DocTypeFont4 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont5 As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont6 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont7 As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont8 As New Font("Arial", 32, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont9 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont10 As New Font("Arial", 44, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont11 As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)


                Dim MySmallFontBold As New Font("Calibri", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)

                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)

                Dim myBrush As New SolidBrush(Color.Black)
                Dim myPen As New Pen(myBrush, 2)
                MyGraphics.DrawRectangle(Pens.Black, 1, 1, 800, 950)

                MyGraphics.DrawLine(myPen, 210, 1, 210, 100)   '***stright line
                MyGraphics.DrawLine(Pens.Black, 1, 100, 800, 100)


                MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.Black, 320, 15)




                Dim bmpImageLogo As System.Drawing.Bitmap
                bmpImageLogo = New System.Drawing.Bitmap(1, 1)

                bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\TNTLOGO.JPG")

                MyGraphics.DrawImage(bmpImageLogo, 40, 20, 120, 65)

                'C in Rectangle box
                Dim myBrushC As New SolidBrush(Color.Black)
                Dim myBrush3 As New SolidBrush(Color.White)
                Dim myPenc As New Pen(myBrush3, 2)
                MyGraphics.FillRectangle(myBrushC, 580, 10, 100, 100)
                MyGraphics.DrawString(freeCirculationDisplay, DocTypeFont1, myBrush3, 580, 20)


                MyGraphics.DrawString(sortSplitText, DocTypeFont1, Brushes.Black, 700, 20)

                MyGraphics.DrawString("Con No", DocTypeFont3, Brushes.Black, 25, 100) 's


                MyGraphics.DrawString(consignmentNumber, DocTypeFont7, Brushes.Black, 25, 115) 'D
                MyGraphics.DrawString("Piece", DocTypeFont3, Brushes.Black, 25, 160) 's
                MyGraphics.DrawString(pieceNumber & " / " & totalnumberofpieces, DocTypeFont4, Brushes.Black, 25, 180) 'd peace no
                MyGraphics.DrawString("Weight", DocTypeFont3, Brushes.Black, 180, 160) 's
                MyGraphics.DrawString(weight, DocTypeFont4, Brushes.Black, 180, 180) 'd


                Dim myBrushS As New SolidBrush(Color.Black)
                Dim myBrush4 As New SolidBrush(Color.White)
                Dim myPens As New Pen(myBrush4, 2)
                MyGraphics.FillRectangle(myBrushS, 390, 100, 420, 150)

                MyGraphics.DrawString("service", DocTypeFont3, myBrush4, 390, 100) 's
                MyGraphics.DrawString(product, DocTypeFont4, myBrush4, 390, 115) 'D product
                MyGraphics.DrawString("Options", DocTypeFont3, myBrush4, 390, 160) 's
                MyGraphics.DrawString(Options, DocTypeFont7, myBrush4, 390, 180) 'd product

                MyGraphics.DrawLine(Pens.Black, 1, 250, 800, 250)

                MyGraphics.DrawString("customer Reference", DocTypeFont3, Brushes.Black, 25, 260) 's
                MyGraphics.DrawString(pieceReference, DocTypeFont, Brushes.Black, 25, 280) 'D
                MyGraphics.DrawString(AccoutnNumber, DocTypeFont, Brushes.Black, 25, 320) 'D
                MyGraphics.DrawLine(Pens.Black, 10, 343, 390, 343)
                MyGraphics.DrawLine(myPen, 390, 250, 390, 700) '---------------v line

                MyGraphics.DrawString("Origin", DocTypeFont3, Brushes.Black, 390, 260) 's
                MyGraphics.DrawString(originDepotCode, DocTypeFont8, Brushes.Black, 450, 260) 'D ORIGIN DEPOT
                MyGraphics.DrawString("Pickup date", DocTypeFont3, Brushes.Black, 600, 260) 's
                MyGraphics.DrawString(collectionDate, DocTypeFont3, Brushes.Black, 600, 280) 'd Collection Date
                MyGraphics.DrawString("-------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 320)
                '3rd row
                MyGraphics.DrawString("Sender Address", DocTypeFont3, Brushes.Black, 25, 350) 'S
                MyGraphics.DrawString(senderName, DocTypeFont3, Brushes.Black, 80, 370)
                MyGraphics.DrawString(S_addrLine1, DocTypeFont3, Brushes.Black, 80, 390)
                MyGraphics.DrawString(S_addrLine2, DocTypeFont3, Brushes.Black, 80, 420) 'd Sender Addtress
                MyGraphics.DrawString(S_town + " " + s_province + " " + s_postcode, DocTypeFont3, Brushes.Black, 80, 440)
                MyGraphics.DrawString(s_country, DocTypeFont3, Brushes.Black, 80, 460)
                ' MyGraphics.DrawString("--------------------------------------------------------------------", DocTypeFont, Brushes.Black, 10, 480)

                Dim pen As New Pen(Brushes.Black, 2)
                pen.DashStyle = Drawing2D.DashStyle.Dash


                MyGraphics.DrawLine(pen, 1, 485, 390, 485)
                MyGraphics.DrawString("Routing", DocTypeFont3, Brushes.Black, 390, 350) 's 
                MyGraphics.DrawString(transitDepot, DocTypeFont9, Brushes.Black, 450, 370) 'D TRANSIT DEPOTE
                MyGraphics.DrawString("QAR-1", DocTypeFont9, Brushes.Black, 450, 430) 'D SORT CELL IND

                MyGraphics.DrawString("Delivery Address", DocTypeFont3, Brushes.Black, 25, 500) 'S
                MyGraphics.DrawString(DeliveryName, DocTypeFont3, Brushes.Black, 80, 520) 'd Sender Addtress
                MyGraphics.DrawString(D_addrLine1, DocTypeFont3, Brushes.Black, 80, 540)
                MyGraphics.DrawString(d_addrLine2, DocTypeFont3, Brushes.Black, 80, 560)
                MyGraphics.DrawString(d_town + " " + d_province + " " + d_postcode, DocTypeFont3, Brushes.Black, 80, 580)
                MyGraphics.DrawString(d_country, DocTypeFont3, Brushes.Black, 80, 600)

                MyGraphics.DrawLine(Pens.Black, 1, 630, 380, 630) 'H LINE
                MyGraphics.DrawString("--------------------------------------------------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 550)
                MyGraphics.DrawString("Sort", DocTypeFont, Brushes.Black, 390, 570) 's AirPortsort code
                MyGraphics.DrawString("--------------------------------------------------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 610)

                MyGraphics.DrawString("Postcode/", DocTypeFont3, Brushes.Black, 25, 630)
                MyGraphics.DrawString("Clustercode", DocTypeFont3, Brushes.Black, 25, 650)

                'Dim myRect1 As New SolidBrush(Color.Black)
                'Dim myPen1 As New Pen(myRect1, 2)
                'MyGraphics.FillRectangle(myPen1, 200, 630, 50, 100)

                Dim myBrush1 As New SolidBrush(Color.Black)
                Dim myBrush2 As New SolidBrush(Color.White)
                Dim myPen1 As New Pen(myBrush2, 2)
                MyGraphics.FillRectangle(myBrush1, 200, 630, 188, 80)

                MyGraphics.DrawString(strClusterCode, DocTypeFont8, myBrush2, 200, 630)

                MyGraphics.DrawString("Dest", DocTypeFont3, Brushes.Black, 390, 650) 's
                MyGraphics.DrawString("Depot", DocTypeFont3, Brushes.Black, 390, 670) 's
                MyGraphics.DrawString(DepotCode + "-" + dueDayOfMonth, DocTypeFont10, Brushes.Black, 470, 650) 'd
                MyGraphics.DrawLine(Pens.Black, 1, 710, 800, 710) 'H LINE

                Dim imgPONO As New System.Drawing.Bitmap(1, 1)
                imgPONO = DirectCast(Code128Rendering.MakeBarcodeImage(barcode(labelindex), 2, True), System.Drawing.Bitmap)
                MyGraphics.DrawImage(imgPONO, 50, 730, 700, 150)
                MyGraphics.DrawString(barcode(labelindex), DocTypeFont11, Brushes.Black, 250, 900) 'd

                'MsgBox("Label is Ready to save")
                Dim imgzip As System.Drawing.Bitmap = Nothing

                Dim strExportFile As String = lookupfolder & "shipping\" & consignmentNumber & "-" & labelindex + 1 & ".Gif"
                '' MsgBox("Label Path is : " & strExportFile)
                MyGraphics.Flush()
                Try
                    bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)
                Catch ex As Exception
                    ' MsgBox("Exception @ Label Save: " & ex.Message)
                End Try
                Try
                    Try
                        bmpImage.Dispose()
                    Catch ex As Exception

                    End Try

                    printstr = strExportFile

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


            Next
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try


        Return ""
    End Function


    Public Function preparelabels(ByVal sxml As String)
        Dim pieceCount As String = "1"

        Try

            ''  barcodeweight = weig
            Myxmldoc.LoadXml(sxml)
            Try
                marketDisplay = Myxmldoc.GetElementsByTagName("marketDisplay")(0).InnerText ' & "/" & Myxmldoc.GetElementsByTagName("transportDisplay")(0).InnerText
            Catch ex As Exception
            End Try
            Dim xnode As XmlNode
            Try
                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/marketDisplay")
                marketrenderInstructions = xnode.Attributes("renderInstructions").Value
            Catch ex As Exception

            End Try

            Try

                transportDisplay = Myxmldoc.GetElementsByTagName("transportDisplay")(0).InnerText
                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/transportDisplay")
                transportrenderInstructions = xnode.Attributes("renderInstructions").Value
            Catch ex As Exception
            End Try

            Try
                freeCirculationDisplay = Myxmldoc.GetElementsByTagName("freeCirculationDisplay")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/freeCirculationDisplay")
                freerenderInstructions = xnode.Attributes("renderInstructions").Value
            Catch ex As Exception
            End Try
            Try
                sortSplitText = Myxmldoc.GetElementsByTagName("sortSplitText")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                consignmentNumber = Myxmldoc.GetElementsByTagName("consignmentNumber")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                product = Myxmldoc.GetElementsByTagName("product")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                pieceNumber = Myxmldoc.GetElementsByTagName("pieceNumber")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                weight = Myxmldoc.GetElementsByTagName("weightDisplay")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/pieceLabelData/weightDisplay")
                weightDisplay = xnode.Attributes("renderInstructions").Value
            Catch ex As Exception
            End Try

            Try
                Options = Myxmldoc.GetElementsByTagName("option")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                pieceReference = Myxmldoc.GetElementsByTagName("pieceReference")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                AccoutnNumber = Myxmldoc.GetElementsByTagName("accountNumber")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                originDepotCode = Myxmldoc.GetElementsByTagName("depotCode")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                sortLocationCode = Myxmldoc.GetElementsByTagName("sortLocationCode")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                collectionDate = Myxmldoc.GetElementsByTagName("collectionDate")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                ReDim Preserve barcode(Myxmldoc.GetElementsByTagName("barcode").Count - 1)

                For bi As Integer = 0 To Myxmldoc.GetElementsByTagName("barcode").Count - 1
                    barcode(bi) = Myxmldoc.GetElementsByTagName("barcode")(bi).InnerText
                Next

                '  barcode = Myxmldoc.GetElementsByTagName("barcode")(0).InnerText
            Catch ex As Exception
            End Try
            'Try
            '    barcode = Myxmldoc.GetElementsByTagName("barcode")(0).InnerText
            'Catch ex As Exception
            'End Try

            Try
                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/sender")
            Catch ex As Exception
            End Try
            Try
                senderName = Myxmldoc.GetElementsByTagName("name")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                S_addrLine1 = Myxmldoc.GetElementsByTagName("addressLine1")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                S_addrLine2 = Myxmldoc.GetElementsByTagName("addressLine2")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                S_town = Myxmldoc.GetElementsByTagName("town")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                s_province = Myxmldoc.GetElementsByTagName("province")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                s_postcode = Myxmldoc.GetElementsByTagName("postcode")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                s_country = Myxmldoc.GetElementsByTagName("country")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/delivery")
            Catch ex As Exception
            End Try

            Try
                DeliveryName = Myxmldoc.GetElementsByTagName("name")(1).InnerText
            Catch ex As Exception
            End Try

            Try
                D_addrLine1 = Myxmldoc.GetElementsByTagName("addressLine1")(1).InnerText
            Catch ex As Exception
            End Try

            Try
                d_addrLine2 = Myxmldoc.GetElementsByTagName("addressLine2")(1).InnerText
            Catch ex As Exception
            End Try
            Try
                d_town = Myxmldoc.GetElementsByTagName("town")(1).InnerText
            Catch ex As Exception
            End Try

            Try
                d_province = Myxmldoc.GetElementsByTagName("province")(1).InnerText
            Catch ex As Exception
            End Try

            Try
                d_postcode = Myxmldoc.GetElementsByTagName("postcode")(1).InnerText
            Catch ex As Exception
            End Try

            Try
                d_country = Myxmldoc.GetElementsByTagName("country")(1).InnerText
            Catch ex As Exception
            End Try
            ' xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData")

            Try
                strClusterCode = Myxmldoc.GetElementsByTagName("clusterCode")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                DepotCode = Myxmldoc.GetElementsByTagName("depotCode")(0).InnerText
            Catch ex As Exception

            End Try

            Try

                Dim p As String = "<A>" & Myxmldoc.GetElementsByTagName("actionDepot")(0).InnerXml & "</A>"
                Dim pxml As New XmlDocument
                pxml.LoadXml(p)

                actionDepot = pxml.GetElementsByTagName("depotCode")(0).InnerXml & " - " & pxml.GetElementsByTagName("actionDayOfWeek")(0).InnerXml
            Catch ex As Exception
            End Try
            Try


                Dim Q As String = "<A>" & Myxmldoc.GetElementsByTagName("sortDepot")(0).InnerXml & "</A>"
                Dim qxml As New XmlDocument
                qxml.LoadXml(Q)

                sortDepot = qxml.GetElementsByTagName("depotCode")(0).InnerXml & " - " & qxml.GetElementsByTagName("sortCellIndicator")(0).InnerXml
            Catch ex As Exception
            End Try
            Try
                transitDepot = Myxmldoc.GetElementsByTagName("transitDepot")(0).InnerText
            Catch ex As Exception
            End Try


            Try
                Dim k As String = "<A>" & Myxmldoc.GetElementsByTagName("destinationDepot")(0).InnerXml & "</A>"
                Dim kxml As New XmlDocument
                kxml.LoadXml(k)


                destinationDepot = kxml.GetElementsByTagName("depotCode")(0).InnerXml & " - " & kxml.GetElementsByTagName("dueDayOfMonth")(0).InnerXml
            Catch ex As Exception

            End Try
            Try
                dueDayOfMonth = Myxmldoc.GetElementsByTagName("dueDayOfMonth")(0).InnerText
            Catch ex As Exception

            End Try


            '*****************'prepare label***************************************************

            Try
                totalnumberofpieces = Myxmldoc.GetElementsByTagName("pieceLabelData").Count
            Catch ex As Exception

            End Try

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

        Try
            '  printLabels()

        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function PrintIPLLabels()

        Try
            For labelindex As Integer = 0 To totalnumberofpieces - 1


                Try

                    Dim myxmldoc As New XmlDocument
                    myxmldoc.LoadXml(labelresponse)
                    Try
                        weight = myxmldoc.GetElementsByTagName("weightDisplay")(labelindex).InnerText
                    Catch ex As Exception
                    End Try
                    Try
                        Dim xnode As XmlNode
                        xnode = myxmldoc.SelectSingleNode("/labelResponse/consignment/pieceLabelData/weightDisplay")
                        weightDisplay = xnode.Attributes("renderInstructions").Value
                    Catch ex As Exception
                    End Try


                    Try
                        pieceNumber = myxmldoc.GetElementsByTagName("pieceNumber")(labelindex).InnerText
                    Catch ex As Exception
                    End Try
                Catch ex As Exception

                End Try


                Dim iplstr As String = ""

                iplstr = "<STX><ESC>C<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>P<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>E4;F4;<ETX>" & vbCrLf

                iplstr = iplstr & "<STX>H0;o1225,30;f3;c25,-15;h46;w65;d0,3;<ETX>" & vbCrLf  ' Logo OOO
                iplstr = iplstr & "<STX>H1;o1190,46;f3;c34,23;h1.5;w2;d0,3;<ETX>" & vbCrLf

                iplstr = iplstr & "<STX>B4;o270,140;f0;h202;w3;f3;c6,0;r1;d0,28;<ETX>" & vbCrLf  ' BAR CODE

                iplstr = iplstr & "<STX>H7;o1215,263;f3;h1;w0;c22;r0;b0;d0,7;<ETX> " & vbCrLf  ' Market Display (INT)
                iplstr = iplstr & "<STX>H71;o1215,263;f3;h1;w0;c22;r0;b3;d0,7;<ETX> " & vbCrLf  ' Market Display Heighlite(INT)

                iplstr = iplstr & "<STX>H72;o1215,360;f3;h1;w1;c22;r0;b0;d0,1;<ETX> " & vbCrLf  ' Mark \ Transport

                iplstr = iplstr & "<STX>H70;o1215,383;f3;h1;w1;c22;r0;b0;d0,7;<ETX> " & vbCrLf  ' Transport Display (INT)
                iplstr = iplstr & "<STX>H73;o1215,383;f3;h1;w1;c22;r0;b3;d0,7;<ETX> " & vbCrLf  ' Transport Heighlite (INT)


                iplstr = iplstr & "<STX>H9;o50,183;f3;h3;w2;c0;r0;b0;d0,30;<ETX> " & vbCrLf

                iplstr = iplstr & "<STX>L5;o1100,7;f3;l840;w3;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>L6;o1100,247;f0;l120;w3;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>L8;o1100,547;f0;l120;w3;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>L10;o350,7;f3;l840;w3;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>L11;o350,397;f0;l750;w3;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>L12;o930,7;f3;l840;w3;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>L13;o810,7;f3;l395;w3;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>L15;o830,395;f3;l395;w2;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>L16;o550,395;f3;l395;w2;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>L17;o470,395;f3;l395;w2;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>L18;o450,7;f3;l395;w2;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>L19;o450,7;f3;l395;w2;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX>L20;o630,7;f3;l395;w2;<ETX>" & vbCrLf



                If freerenderInstructions = "yes" Then
                    iplstr = iplstr & "<STX>H21;o1218,545;f3;h48;w40;c25;r0;b0;d3, " & freeCirculationDisplay & " ;<ETX>" & vbCrLf
                ElseIf freerenderInstructions = "highlighted" Then
                    iplstr = iplstr & "<STX>H21;o1218,545;f3;h48;w40;c25;r0;b3;d3, " & freeCirculationDisplay & " ;<ETX>" & vbCrLf
                End If


                '------------------------------Service And Options Data --------------------------------------
                iplstr = iplstr & "<STX>H22;o1100,395;f3;h70;w250;c25;r0;b3;d3,  ;<ETX>" & vbCrLf  ' Black Box fro Service & Oprions
                iplstr = iplstr & "<STX>H24;o1070,395;f3;h24;w20;c26;r0;b3;d3," & product & " ;<ETX>" & vbCrLf '' Service name  or Product
                iplstr = iplstr & "<STX>H74;o990,395;f3;h24;w20;c26;r0;b3;d3," & Options & " ;<ETX>" & vbCrLf  '  Option instructions
                iplstr = iplstr & "<STX>H23;o1100,395;f3;h12;w13;c26;r0;b3;d3,Service ;<ETX>" & vbCrLf  ' Service Label
                iplstr = iplstr & "<STX>H25;o1020,395;f3;h12;w13;c26;r0;b3;d3,Options ;<ETX>" & vbCrLf  ' Option  Label
                '---------------------------------------------------------------------------------------------

                '-------------------------  Consignment , Piece, Weight Information --------------------------
                iplstr = iplstr & "<STX>H26;o1100,30;f3;h12;w13;c26;b0;d0,7 ;<ETX>" & vbCrLf  '------------- consignmentNumber-----------------------------
                iplstr = iplstr & "<STX>H27;o1070,30;f3;h24;w20;c26;b0;d0,14 ;<ETX>" & vbCrLf   ' consignmentNumber Value
                iplstr = iplstr & "<STX>H28;o1020,30;f3;h12;w13;c26;b0;d0,7 ;<ETX>" & vbCrLf    'Piece Label
                iplstr = iplstr & "<STX>H29;o1020,230;f3;h12;w13;c26;b0;d0,7 ;<ETX>" & vbCrLf   ' Weight Label
                iplstr = iplstr & "<STX>H30;o980,30;f3;h20;w20;c26;b0;d0,6;<ETX>" & vbCrLf  ' Piece Information

                'iplstr = iplstr & "<STX>H300;o980,240;f3;h20;w15;c26;b0;d0,8 ;<ETX>" & vbCrLf  ' Weight
                'iplstr = iplstr & "<STX>H301;o980,240;f3;h20;w15;c26;b3;d0,8 ;<ETX>" & vbCrLf  ' Weight Highlighted

                iplstr = iplstr & "<STX>H88;o980,240;f3;h20;w15;c26;b0;d0,8 ;<ETX>" & vbCrLf  ' Weight
                iplstr = iplstr & "<STX>H99;o980,240;f3;h20;w15;c26;b3;d0,8 ;<ETX>" & vbCrLf  ' Weight Highlighted


                iplstr = iplstr & "<STX>H31;o920,30;f3;h12;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf   'Customer Reference,Origin,Pickup date Labels
                iplstr = iplstr & "<STX>H32;o895,30;f3;h12;w13;c26;b0;d0,37 ;<ETX>" & vbCrLf  ' CON NO value
                '---------------------------------------------------------------------------------------------


                iplstr = iplstr & "<STX>H33;o840,30;f3;h12;w13;c26;b0;d0,37 ;<ETX>" & vbCrLf    'S/R Account No and Value
                iplstr = iplstr & "<STX>H34;o905,460;f3;h2;w3;c24,-18;b0;d0,4 ;<ETX>" & vbCrLf  ' originDepotCode 
                iplstr = iplstr & "<STX>H35;o890,645;f3;h12;w13;c26;b0;d0,17 ;<ETX>" & vbCrLf   'collectionDate or Pickup Date


                iplstr = iplstr & "<STX>H36;o810,30;f3;h12;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf  ' SENDER ADDRESS
                'iplstr = iplstr & "<STX>H37;o780,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf  ' SENDER COMPANY
                iplstr = iplstr & "<STX>H37;o780,40;f3;h12;w11;c26,-2;b0;d0,35 ;<ETX>" & vbCrLf  ' SENDER COMPANY
                iplstr = iplstr & "<STX>H38;o750,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf ' SENDER ADDRESS 1
                iplstr = iplstr & "<STX>H39;o720,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf ' SENDER Address 2
                iplstr = iplstr & "<STX>H40;o690,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf ' SENDER Cuty State  ZipCode
                iplstr = iplstr & "<STX>H41;o660,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf ' Sender Country

                iplstr = iplstr & "<STX>H42;o630,30;f3;h12;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf   ' DELIVERY ADDRESS
                'iplstr = iplstr & "<STX>H43;o600,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf  ' DELIVERY COMPANY
                iplstr = iplstr & "<STX>H43;o600,30;f3;h12;w11;c26,-2;b0;d0,35 ;<ETX>" & vbCrLf  ' DELIVERY COMPANY
                iplstr = iplstr & "<STX>H44;o570,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf  ' DELIVERY ADDRESS 1
                iplstr = iplstr & "<STX>H45;o540,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf  ' DELIVERY ADDRESS 2
                iplstr = iplstr & "<STX>H46;o510,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf  ' DELIVERY CITY STATE ZIP CODE
                iplstr = iplstr & "<STX>H47;o480,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf  ' DELIVERY Country




                '-------------------------------ROUTING INFORMATION ----------------------------------------------------
                iplstr = iplstr & "<STX>H48;o825,420;f3;h12;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf  ' Routing Label
                iplstr = iplstr & "<STX>H49;o800,460;f3;h2;w3;c24,-18;b0;d0,67 ;<ETX>" & vbCrLf   ' transitDepot Value Right Middle 1
                iplstr = iplstr & "<STX>H50;o745,460;f3;h2;w3;c24,-18;b0;d0,67 ;<ETX>" & vbCrLf    ' transitDepot Value Right Middle 2
                iplstr = iplstr & "<STX>H51;o690,460;f3;h2;w3;c24,-18;b0;d0,67 ;<ETX>" & vbCrLf    ' transitDepot Value Right Middle 3
                '-------------------------------------------------------------------------------------------------------



                iplstr = iplstr & "<STX>H52;o450,30;f3;h15;w16;c26;b0;d0,67 ;<ETX>" & vbCrLf    ' Postal Code Label
                iplstr = iplstr & "<STX>H53;o420,30;f3;h15;w14;c26;b0;d0,67 ;<ETX>" & vbCrLf    ' Cluster Code Label

                Try
                    If strClusterCode.Length > 2 Then
                        iplstr = iplstr & "<STX>H54;o450,245;f3;h39;w26;c25,0;r0;b3;d3," & strClusterCode & ";<ETX>" & vbCrLf  ' Postal Code or Clustoer Code
                    Else
                        iplstr = iplstr & "<STX>H54;o450,255;f3;h40;w60;c25,0;r0;b3;d3," & strClusterCode & ";<ETX>" & vbCrLf  ' Postal Code or Clustoer Code
                    End If

                Catch ex As Exception
                End Try


                iplstr = iplstr & "<STX>H55;o540,420;f3;h13;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf   ' Sort Label
                iplstr = iplstr & "<STX>H56;o450,420;f3;h15;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf   ' DEST Label
                iplstr = iplstr & "<STX>H57;o410,430;f3;h15;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf   ' Depot Label
                iplstr = iplstr & "<STX>H58;o460,510;f3;h4;w2;c20;b0;d0,67 ;<ETX>" & vbCrLf  ' DEST DEPOT CODE
                iplstr = iplstr & "<STX>H76;o566,510;f3;h4;w3;c20;b0;d0,67 ;<ETX>" & vbCrLf  'SORT Description CODE

                iplstr = iplstr & "<STX>H59;o1218,665;f3;h48;w40;c25;r0;b0;d3, " & sortSplitText & " ;<ETX>" & vbCrLf  ' Sort Split  Top Right Corner 1 or 2
                iplstr = iplstr & "<STX>R;<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>E4<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><CAN><ETX>" & vbCrLf




                iplstr = iplstr & "<STX><ESC>F0<LF>OOO<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F1<LF>TNT<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F4<LF>" & barcode(labelindex) & "<ETX>" & vbCrLf

                ' MARK DISPLAY
                If marketrenderInstructions = "yes" Then
                    iplstr = iplstr & "<STX><ESC>F7<LF>" & marketDisplay & "<ETX>" & vbCrLf
                ElseIf marketrenderInstructions = "highlighted" Then
                    iplstr = iplstr & "<STX><ESC>F71<LF>" & marketDisplay & "<ETX>" & vbCrLf
                End If

                iplstr = iplstr & "<STX><ESC>F72<LF>/<ETX>" & vbCrLf

                ' TRANSPORT DISPLAY
                If transportrenderInstructions = "yes" Then
                    iplstr = iplstr & "<STX><ESC>F70<LF>" & transportDisplay & "<ETX>" & vbCrLf
                ElseIf transportrenderInstructions = "highlighted" Then
                    iplstr = iplstr & "<STX><ESC>F73<LF>" & transportDisplay & "<ETX>" & vbCrLf
                End If

                iplstr = iplstr & "<STX><ESC>F9<LF>" & barcode(labelindex) & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F26<LF>Con No<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F27<LF>" & consignmentNumber & "<ETX>" & vbCrLf



                iplstr = iplstr & "<STX><ESC>F28<LF>Piece<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F29<LF>Weight<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F30<LF>" & pieceNumber & "/" & totalnumberofpieces & "<ETX>" & vbCrLf

                'Weight Diplay Logic
                If weightDisplay = "yes" Then
                    iplstr = iplstr & "<STX><ESC>F88<LF>" & weight & "<ETX>" & vbCrLf
                ElseIf weightDisplay = "highlighted" Then
                    iplstr = iplstr & "<STX><ESC>F99<LF>" & weight & "<ETX>" & vbCrLf
                End If


                '
                iplstr = iplstr & "<STX><ESC>F31<LF>Customer Reference          Origin           Pickup date<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F32<LF>" & pieceReference & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F33<LF>S/R Account No " & AccoutnNumber & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F34<LF>" & originDepotCode & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F35<LF>" & collectionDate & "<ETX>" & vbCrLf

                iplstr = iplstr & "<STX><ESC>F36<LF>Sender Address<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F37<LF>" & senderName & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F38<LF>" & S_addrLine1 & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F39<LF>" & S_addrLine2 & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F40<LF>" & S_town + " " + s_province + " " + s_postcode & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F41<LF>" & s_country & "<ETX>" & vbCrLf


                iplstr = iplstr & "<STX><ESC>F42<LF>Delivery Address<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F43<LF>" & DeliveryName & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F44<LF>" & D_addrLine1 & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F45<LF>" & d_addrLine2 & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F46<LF>" & d_town + " " + d_province + " " + d_postcode & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F47<LF>" & d_country & "<ETX>" & vbCrLf

                iplstr = iplstr & "<STX><ESC>F48<LF>Routing<ETX>" & vbCrLf

                iplstr = iplstr & "<STX><ESC>F49<LF>" & transitDepot & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F50<LF>" & sortDepot & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F51<LF>" & actionDepot & "<ETX>" & vbCrLf

                iplstr = iplstr & "<STX><ESC>F52<LF>Postcode\<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F53<LF>Cluster code<ETX>" & vbCrLf



                iplstr = iplstr & "<STX><ESC>F55<LF>Sort<ETX>" & vbCrLf

                iplstr = iplstr & "<STX><ESC>F56<LF> Dest<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F57<LF>Depot<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F76<LF>" & sortLocationCode & "<ETX>" & vbCrLf
                'iplstr = iplstr & "<STX><ESC>F58<LF>" & DepotCode + "-" + dueDayOfMonth & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F58<LF>" & destinationDepot & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ETB><FF><ETX>"
                'iplstr = iplstr & "<STX><ETB><ETX>"


                Try
                    'Dim strExportFile As String = lookupfolder & "shipping\" & consignmentNumber & "-" & labelindex + 1 & ".JPEG"

                    Dim printstr As String
                    If labelindex = 0 Then
                        printstr = labelpath & consignmentNumber & ".txt"
                    Else
                        printstr = labelpath & consignmentNumber & "_" & labelindex + 1 & ".txt"
                    End If


                    Dim oWrite As System.IO.StreamWriter
                    oWrite = File.CreateText(printstr)
                    oWrite.Write(iplstr)
                    oWrite.Dispose()
                    Dim printerid As String = sPrinterID

                    Dim sIPAdd As String = GetIP_by_Printer(printerid)

                    If Not sIPAdd Is Nothing Then
                        printerid = "\\" & sIPAdd & "\" & printerid
                    End If
                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("Printer Name is : copy " & printstr & " " & printerid & "")
                        objWriter.Close()
                    Catch ex As Exception

                    End Try

                    Shell("cmd.exe /k copy " & printstr & " " & printerid & "", AppWinStyle.Hide, False, 1000)

                Catch ex As Exception

                End Try

            Next
        Catch ex As Exception

        End Try

        Return ""
    End Function

    Public Function preparelabels1(ByVal sxml As String)
        Dim pieceCount As String = "1"
        Try


            Myxmldoc.LoadXml(sxml)
            Try
                marketDisplay = Myxmldoc.GetElementsByTagName("marketDisplay")(0).InnerText & " / " & Myxmldoc.GetElementsByTagName("transportDisplay")(0).InnerText
            Catch ex As Exception
            End Try
            Dim xnode As XmlNode
            Try
                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/transportDisplay")
                marketrenderInstructions = xnode.Attributes("renderInstructions").Value
            Catch ex As Exception
            End Try

            Try
                freeCirculationDisplay = Myxmldoc.GetElementsByTagName("freeCirculationDisplay")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/freeCirculationDisplay")
                freerenderInstructions = xnode.Attributes("renderInstructions").Value
            Catch ex As Exception
            End Try
            Try
                sortSplitText = Myxmldoc.GetElementsByTagName("sortSplitText")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                consignmentNumber = Myxmldoc.GetElementsByTagName("consignmentNumber")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                product = Myxmldoc.GetElementsByTagName("product")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                pieceNumber = Myxmldoc.GetElementsByTagName("pieceNumber")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                weight = Myxmldoc.GetElementsByTagName("weightDisplay")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/pieceLabelData/weightDisplay")
                weightDisplay = xnode.Attributes("renderInstructions").Value
            Catch ex As Exception
            End Try

            Try
                Options = Myxmldoc.GetElementsByTagName("option")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                pieceReference = Myxmldoc.GetElementsByTagName("pieceReference")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                AccoutnNumber = Myxmldoc.GetElementsByTagName("accountNumber")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                originDepotCode = Myxmldoc.GetElementsByTagName("depotCode")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                collectionDate = Myxmldoc.GetElementsByTagName("collectionDate")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                ReDim Preserve barcode(Myxmldoc.GetElementsByTagName("barcode").Count - 1)

                For bi As Integer = 0 To Myxmldoc.GetElementsByTagName("barcode").Count - 1
                    barcode(bi) = Myxmldoc.GetElementsByTagName("barcode")(bi).InnerText
                Next

                '  barcode = Myxmldoc.GetElementsByTagName("barcode")(0).InnerText
            Catch ex As Exception
            End Try
            'Try
            '    barcode = Myxmldoc.GetElementsByTagName("barcode")(0).InnerText
            'Catch ex As Exception
            'End Try

            Try
                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/sender")
            Catch ex As Exception
            End Try
            Try
                senderName = Myxmldoc.GetElementsByTagName("name")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                S_addrLine1 = Myxmldoc.GetElementsByTagName("addressLine1")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                S_addrLine2 = Myxmldoc.GetElementsByTagName("addressLine2")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                S_town = Myxmldoc.GetElementsByTagName("town")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                s_province = Myxmldoc.GetElementsByTagName("province")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                s_postcode = Myxmldoc.GetElementsByTagName("postcode")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                s_country = Myxmldoc.GetElementsByTagName("country")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/delivery")
            Catch ex As Exception
            End Try

            Try
                DeliveryName = Myxmldoc.GetElementsByTagName("name")(1).InnerText
            Catch ex As Exception
            End Try

            Try
                D_addrLine1 = Myxmldoc.GetElementsByTagName("addressLine1")(1).InnerText
            Catch ex As Exception
            End Try

            Try
                d_addrLine2 = Myxmldoc.GetElementsByTagName("addressLine2")(1).InnerText
            Catch ex As Exception
            End Try
            Try
                d_town = Myxmldoc.GetElementsByTagName("town")(1).InnerText
            Catch ex As Exception
            End Try

            Try
                d_province = Myxmldoc.GetElementsByTagName("province")(1).InnerText
            Catch ex As Exception
            End Try

            Try
                d_postcode = Myxmldoc.GetElementsByTagName("postcode")(1).InnerText
            Catch ex As Exception
            End Try

            Try
                d_country = Myxmldoc.GetElementsByTagName("country")(1).InnerText
            Catch ex As Exception
            End Try
            ' xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData")

            Try
                strClusterCode = Myxmldoc.GetElementsByTagName("clusterCode")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                DepotCode = Myxmldoc.GetElementsByTagName("depotCode")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                transitDepot = Myxmldoc.GetElementsByTagName("transitDepot")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                dueDayOfMonth = Myxmldoc.GetElementsByTagName("dueDayOfMonth")(0).InnerText
            Catch ex As Exception

            End Try


            '*****************'prepare label***************************************************

            Try
                totalnumberofpieces = Myxmldoc.GetElementsByTagName("pieceLabelData").Count
            Catch ex As Exception

            End Try

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try




        Return ""
    End Function
    Public Function sxmlTNTWebRequest(ByVal sURL As String, ByVal sXML As String, ByVal proxyurl As String, ByVal pno As Integer)
        Try

            Dim myRequest As HttpWebRequest = Nothing
            myRequest = CType(HttpWebRequest.Create(sURL), HttpWebRequest)
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("URL Is: " & sURL)
                objWriter.Close()
            Catch ex As Exception
            End Try

            Try
                If proxyurl <> "" And proxyurl.Length > 0 Then
                    Dim pry As New System.Net.WebProxy(proxyurl, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    myRequest.Proxy = pry
                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("PROXY WAS SET: " & proxyurl & "   /   " & pno)
                        objWriter.Close()
                    Catch ex As Exception
                    End Try

                End If
            Catch ex As Exception
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("NO PROXY")
                    objWriter.Close()
                Catch ex1 As Exception
                End Try
            End Try


            Dim upid As String = user & ":" & password

            Dim authBytes As Byte() = Encoding.UTF8.GetBytes(upid.ToCharArray())
            myRequest.Headers("Authorization") = "Basic " & Convert.ToBase64String(authBytes)
            ' MsgBox(upid)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.Accept = "*/*"
            myRequest.UserAgent = "ShipperGate_socket/1.0"
            myRequest.ContentType = "application/x-www-form-urlencoded"
            ' myRequest.ContentLength = (sXML.Length + 7)
            ' MsgBox("Request Stream Preparing ")
            Try
                '  sXML = "xml_in=" & sXML
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes As [Byte]() = Encoding.UTF8.GetBytes(sXML)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()

                'Try
                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                '    objWriter.WriteLine("REQUEST IS  : " & sXML)
                '    objWriter.Close()
                'Catch ex1 As Exception
                'End Try
            Catch ex As Exception
                MsgBox("XML EXCEPTION : " & ex.Message)
            End Try

            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponse As HttpWebResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)

            '' MsgBox("Received response from url")
            If myResponse.StatusCode = HttpStatusCode.OK Then
                'Get the stream.
                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader.
                Dim readStream As New StreamReader(ReceiveStream, encode)
                'Read the result
                Dim Result As [String] = readStream.ReadToEnd()
                System.Threading.Thread.Sleep(500)
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("RESPONSE IS : " & Result)
                    objWriter.Close()
                Catch ex As Exception
                End Try
                '  MsgBox(Result)
                Try
                    Result = Result.Replace("><", ">" & vbCrLf & "<")
                Catch ex As Exception

                End Try
                'Try
                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                '    objWriter.WriteLine("*********************  LABEL RESPONSE*************************")
                '    objWriter.WriteLine("Label Response  IS  : " & Result)
                '    objWriter.Close()
                'Catch ex1 As Exception
                'End Try

                Return (Result)
            Else
                ' MsgBox("Nodata")
                Return ""
            End If



        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("*********************  LABEL EXCEPTION *************************")
                objWriter.WriteLine("Label Response  IS  : " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
            'MsgBox(ex.Message)
            Return ""
        End Try
        Return ""
    End Function
End Class
