Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports GenCode128
Imports System.Windows.Forms

Public Class TNTLabelGenerator


    Public reference1 As String = ""
    Public reqxml As String = ""
    Public reference2 As String = ""
    Dim sPrinterID As String = "ECSSHIP"
    Dim marketDisplay As String = ""
    Dim marketrenderInstructions As String = ""
    Public configxml As String = ""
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
    Dim transitdepotarray() As String = Nothing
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
    Dim d_Contact As String = ""
    Dim D_addrLine1 As String = ""
    Dim d_addrLine2 As String = ""
    Dim d_town As String = ""
    Dim d_province As String = ""
    Dim d_postcode As String = ""
    Dim d_country As String = ""
    Dim d_phone As String = ""
    Dim strClusterCode As String = ""
    Dim DepotCode As String = ""
    Dim dueDayOfMonth As String = ""
    Dim Myxmldoc As New Xml.XmlDocument
    Dim user As String = ""
    Dim password As String = ""

    Dim customer_reference_number As String = ""
    Dim labelresponse As String = ""
    Dim transitxml As New XmlDocument
    Public dgopt As String = ""
    Dim Originalxmldoc As New Xml.XmlDocument

    Dim xcons_number As String = ""
    Public Function processLabelRequest(ByVal sxml As String, ByVal cons_number As String, ByVal proxyaddress As String, ByVal pno As Integer, ByVal printerid As String, ByVal dgoption As String, ByVal wxml As String) As String

        Try
            xcons_number = cons_number
        Catch ex As Exception

        End Try
        Try
            dgopt = dgoption

        Catch ex As Exception
        End Try
        Try

            If dgoption = "EU CLEARANCE" Then
                dgoption = "SL"
            End If
        Catch ex As Exception

        End Try
        Dim xmldoc As New XmlDocument
        xmldoc.LoadXml(sxml)
        Try
            Originalxmldoc.LoadXml(sxml)
        Catch ex As Exception

        End Try
        Try
            sPrinterID = printerid
        Catch ex As Exception

        End Try
        user = xmldoc.GetElementsByTagName("COMPANY")(0).InnerText
        password = xmldoc.GetElementsByTagName("PASSWORD")(0).InnerText

        Dim lxml As String = ""
        Try
            lxml = "<?xml version='1.0' encoding='ISO-8859-1' standalone='no'?>" & vbCrLf
            lxml = lxml & "<labelRequest>" & vbCrLf
            lxml = lxml & "<consignment key='" & xmldoc.GetElementsByTagName("CONREF")(0).InnerText & "'>" & vbCrLf
            lxml = lxml & "<consignmentIdentity>" & vbCrLf
            lxml = lxml & "<consignmentNumber>" & cons_number & "</consignmentNumber>" & vbCrLf
            lxml = lxml & "<customerReference>" & xmldoc.GetElementsByTagName("CONREF")(0).InnerText & "</customerReference>" & vbCrLf
            Try
                customer_reference_number = xmldoc.GetElementsByTagName("CUSTOMERREF")(0).InnerText
            Catch ex As Exception
            End Try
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

            Dim dxml As String = "<?xml version='1.0' encoding='ISO-8859-1' standalone='no'?>"


            Try
                dxml = dxml & "<A>" & xmldoc.GetElementsByTagName("DELIVERY")(0).InnerXml & "</A>"

            Catch ex As Exception
                dxml = dxml & "<A>" & xmldoc.GetElementsByTagName("RECEIVER")(0).InnerXml & "</A>"

            End Try

            Dim dxmldoc As New XmlDocument
            dxmldoc.LoadXml(dxml)

            lxml = lxml & "<name>" & dxmldoc.GetElementsByTagName("COMPANYNAME")(0).InnerText & "</name>" & vbCrLf
            lxml = lxml & "<addressLine1>" & dxmldoc.GetElementsByTagName("STREETADDRESS1")(0).InnerText & "</addressLine1>" & vbCrLf
            Try
                lxml = lxml & "<addressLine2>" & dxmldoc.GetElementsByTagName("STREETADDRESS2")(0).InnerText & "</addressLine2>" & vbCrLf
            Catch ex As Exception
            End Try
            Try

                d_Contact = dxmldoc.GetElementsByTagName("CONTACTNAME")(0).InnerText
            Catch ex As Exception

            End Try
            lxml = lxml & "<town>" & dxmldoc.GetElementsByTagName("CITY")(0).InnerText & "</town>" & vbCrLf
            lxml = lxml & "<exactMatch>Y</exactMatch>" & vbCrLf
            Try
                lxml = lxml & "<province>" & dxmldoc.GetElementsByTagName("PROVINCE")(0).InnerText & "</province>" & vbCrLf
            Catch ex As Exception
            End Try

            lxml = lxml & "<postcode>" & dxmldoc.GetElementsByTagName("POSTCODE")(0).InnerText & "</postcode>" & vbCrLf
            lxml = lxml & "<country>" & dxmldoc.GetElementsByTagName("COUNTRY")(0).InnerText & "</country>" & vbCrLf
            lxml = lxml & "</delivery>" & vbCrLf

            lxml = lxml & "<product>" & vbCrLf
            Dim linebcode As String = "1"

            Try

                If xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "9" Or xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "09" Then
                    linebcode = "1"
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "10" Then
                    linebcode = "1"
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "12" Then
                    linebcode = "1"
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "15" Then
                    linebcode = "1"
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "48N" Then
                    linebcode = "2"
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "412" Then
                    linebcode = "2"
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "09N" Then
                    linebcode = "2"
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "10N" Then
                    linebcode = "2"
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "12N" Then
                    linebcode = "2"
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "15N" Then
                    linebcode = "2"
                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "76" Then
                    linebcode = "1"
                End If

            Catch ex As Exception

            End Try

            Try
                linebcode = xmldoc.GetElementsByTagName("lineOfBusiness")(0).InnerText
            Catch ex As Exception
            End Try

            lxml = lxml & "<lineOfBusiness>" & linebcode & "</lineOfBusiness>" & vbCrLf
            Try
                lxml = lxml & "<groupId>" & xmldoc.GetElementsByTagName("groupId")(0).InnerText & "</groupId>" & vbCrLf
            Catch ex As Exception
                lxml = lxml & "<groupId>0</groupId>" & vbCrLf
            End Try

            Try
                lxml = lxml & "<subGroupId>" & xmldoc.GetElementsByTagName("subGroupId")(0).InnerText & "</subGroupId>" & vbCrLf
            Catch ex As Exception
                lxml = lxml & "<subGroupId>0</subGroupId>" & vbCrLf
            End Try


            Dim idcount As Integer = 0
            Try
                idcount = xmldoc.GetElementsByTagName("id").Count
            Catch ex As Exception
            End Try
            Try
                If idcount <> 0 Then
                    lxml = lxml & "<id>" & xmldoc.GetElementsByTagName("id")(0).InnerText & "</id>" & vbCrLf
                Else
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
                    ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "76" Then
                        lxml = lxml & "<id>REX</id>" & vbCrLf
                    End If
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
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(" '((((((((((((((((  LABEL REQUEST FILE  )))))))))))))))))))))))")
                objWriter.WriteLine(lxml)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
            Dim labelresponsexml As String = sxmlTNTWebRequest("https://express.tnt.com/expresslabel/documentation/getlabel", lxml, proxyaddress, pno)



            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Label Response IS : " & labelresponsexml)
                objWriter.Close()
            Catch ex As Exception

            End Try
            'MsgBox("labelresponsexml is : " & labelresponsexml)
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

                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine("ASSIGN PROPERTIES FOR LABEL")
                            objWriter.Close()
                        Catch ex1 As Exception

                        End Try
                        Try
                            Dim clabxml As New XmlDocument
                            clabxml.LoadXml(labelresponsexml)

                            If d_Contact <> "" Then
                                Try
                                    Dim contentElement1 As XmlElement = clabxml.CreateElement("dcontact")
                                    clabxml.DocumentElement.AppendChild(contentElement1)
                                    clabxml.GetElementsByTagName("dcontact")(0).InnerText = d_Contact
                                Catch ex As Exception

                                End Try
                                labelresponsexml = clabxml.OuterXml
                            End If
                        Catch ex As Exception

                        End Try
                        preparelabels(labelresponsexml)


                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                            objWriter.WriteLine("LABEL CREATION STARTED")
                            objWriter.Close()
                        Catch ex1 As Exception

                        End Try
                        printLabels(wxml)
                        'PrintIPLLabels()
                        Return ""
                    End If
                Catch ex As Exception
                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("Label Response parsing error: " & ex.Message)
                        objWriter.Close()
                    Catch ex1 As Exception

                    End Try
                End Try






            End If


        Catch ex As Exception
            MsgBox("Exception @ process Label gen " & ex.Message)
        End Try
        Return ""
    End Function

    Public Function printLabels(ByVal wxml As String)
        Dim myxml As New XmlDocument
        Try
            myxml.LoadXml(reqxml)
        Catch ex As Exception

        End Try
        Try
            If Originalxmldoc.GetElementsByTagName("PointGraphicUnitFlag")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                printLabels_PointGraphicUnits(wxml)
                Return ""
            End If
        Catch ex As Exception

        End Try

        Try

            Dim wxmldoc As New XmlDocument
            Dim totlabels As Integer = 1
            If wxml <> "" Then
                wxmldoc.LoadXml(wxml)
                totlabels = wxmldoc.GetElementsByTagName("Weight").Count
            Else
                totlabels = totalnumberofpieces
            End If



            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("TOTAL NUMBER OF PIECES: " & totalnumberofpieces)
                objWriter.Close()
            Catch ex As Exception

            End Try
            For labelindex As Integer = 0 To totlabels - 1
                'For labelindex As Integer = 0 To totalnumberofpieces - 1
                Dim bmpImage As System.Drawing.Bitmap
                bmpImage = New System.Drawing.Bitmap(1, 1)

                If wxml <> "" Then
                    weight = wxmldoc.GetElementsByTagName("Weight")(labelindex).InnerText
                    pieceNumber = labelindex + 1 'Myxmldoc.GetElementsByTagName("pieceNumber")(labelindex).InnerText

                Else
                    weight = Myxmldoc.GetElementsByTagName("weightDisplay")(labelindex).InnerText
                    pieceNumber = Myxmldoc.GetElementsByTagName("pieceNumber")(labelindex).InnerText

                End If
                'Dim DocTypeFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                'Dim DocTypeFont1 As New Font("Arial", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Dim DocTypeFont2 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Dim DocTypeFont3 As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                'Dim barcodetextfomnt As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                'Dim DocTypeFont4 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Dim DocTypeFont5 As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Dim DocTypeFont6 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Dim DocTypeFont7 As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Dim DocTypeFont8 As New Font("Arial", 32, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Dim DocTypeFont9 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Dim DocTypeFont10 As New Font("Arial", 44, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Dim DocTypeFont11 As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                'Dim MySmallFontBold As New Font("Calibri", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim DocTypeFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)

                Dim DocTypeFont1 As New Font("Arial", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim DocTypeFont2 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim DocTypeFont3 As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

                Dim barcodetextfomnt As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

                Dim DocTypeFont4 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim DocTypeFont5 As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim DocTypeFont6 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim DocTypeFont7 As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim DocTypeFont8 As New Font("Arial", 32, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim DocTypeFont9 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim DocTypeFont10 As New Font("Arial", 44, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                Dim DocTypeFont11 As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
                Dim MySmallFontBold As New Font("Calibri", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("Label fonts created")
                    objWriter.Close()
                Catch ex As Exception

                End Try
                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)

                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))

                '    bmpImage = New Bitmap(bmpImage, New Size(1600, 1200))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)
                Dim myBrushC As New SolidBrush(Color.Black)
                Dim myBrush3 As New SolidBrush(Color.White)
                Dim myPenc As New Pen(myBrush3, 2)
                Dim myBrush As New SolidBrush(Color.Black)
                Dim myPen As New Pen(myBrush, 2)
                '' MyGraphics.DrawRectangle(Pens.Black, 1, 1, 800, 950)

                MyGraphics.DrawLine(myPen, 210, 1, 210, 100)   '***stright line
                MyGraphics.DrawLine(Pens.Black, 1, 100, 800, 100)


                MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.Black, 320, 15)

                If marketrenderInstructions = "yes" Then
                    MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.Black, 320, 15)
                ElseIf marketrenderInstructions = "highlighted" Then
                    MyGraphics.FillRectangle(myBrushC, 310, 10, 90, 50)
                    MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.White, 320, 15)
                End If


                MyGraphics.DrawString("/", DocTypeFont4, Brushes.Black, 400, 15)



                If transportrenderInstructions = "yes" Then
                    MyGraphics.DrawString(transportDisplay, DocTypeFont4, Brushes.Black, 420, 15)
                ElseIf transportrenderInstructions = "highlighted" Then
                    MyGraphics.FillRectangle(myBrushC, 420, 10, 130, 50)
                    MyGraphics.DrawString(transportDisplay, DocTypeFont4, Brushes.White, 430, 15)
                End If







                Dim bmpImageLogo As System.Drawing.Bitmap
                bmpImageLogo = New System.Drawing.Bitmap(1, 1)

                bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\TNTLOGO.JPG")

                MyGraphics.DrawImage(bmpImageLogo, 40, 20, 120, 65)

                'C in Rectangle box

                Try

                    If freerenderInstructions = "yes" Then
                        ' MyGraphics.DrawRectangle(Pens.White, 5, 500, 20, 20)
                        MyGraphics.FillRectangle(myBrush3, 580, 10, 100, 100)
                        MyGraphics.DrawString(freeCirculationDisplay, DocTypeFont1, myBrushC, 580, 20)
                    ElseIf freerenderInstructions = "highlighted" Then
                        MyGraphics.FillRectangle(myBrushC, 580, 10, 100, 100)
                        MyGraphics.DrawString(freeCirculationDisplay, DocTypeFont1, myBrush3, 580, 20)
                    End If

                Catch ex As Exception
                End Try


                MyGraphics.DrawString(sortSplitText, DocTypeFont1, Brushes.Black, 700, 20)

                MyGraphics.DrawString("Con No", DocTypeFont3, Brushes.Black, 25, 100) 's


                MyGraphics.DrawString(consignmentNumber, DocTypeFont7, Brushes.Black, 25, 115) 'D
                MyGraphics.DrawString("Piece", DocTypeFont3, Brushes.Black, 25, 160) 's


                If wxml <> "" Then
                    MyGraphics.DrawString(pieceNumber & " / " & totlabels, DocTypeFont4, Brushes.Black, 25, 180) 'd peace no
                Else
                    MyGraphics.DrawString(pieceNumber & " / " & totalnumberofpieces, DocTypeFont4, Brushes.Black, 25, 180) 'd peace no
                End If

                MyGraphics.DrawString("Weight", DocTypeFont3, Brushes.Black, 180, 160) 's


                If weightDisplay = "yes" Then

                    If wxml <> "" Then
                        MyGraphics.DrawString(wxmldoc.GetElementsByTagName("Weight")(labelindex).InnerText, DocTypeFont4, Brushes.Black, 180, 180) 'd
                    Else
                        MyGraphics.DrawString(weight, DocTypeFont4, Brushes.Black, 180, 180) 'd
                    End If

                ElseIf weightDisplay = "highlighted" Then
                    MyGraphics.FillRectangle(myBrushC, 180, 180, 150, 50)

                    If wxml <> "" Then
                        MyGraphics.DrawString(wxmldoc.GetElementsByTagName("Weight")(labelindex).InnerText, DocTypeFont4, Brushes.White, 180, 180) 'd
                    Else
                        MyGraphics.DrawString(weight, DocTypeFont4, Brushes.White, 180, 180) 'd
                    End If

                End If



                Dim myBrushS As New SolidBrush(Color.Black)
                Dim myBrush4 As New SolidBrush(Color.White)
                Dim myPens As New Pen(myBrush4, 2)
                MyGraphics.FillRectangle(myBrushS, 390, 100, 420, 150)

                MyGraphics.DrawString("service", DocTypeFont3, myBrush4, 390, 100) 's
                MyGraphics.DrawString(product, DocTypeFont4, myBrush4, 390, 115) 'D product
                MyGraphics.DrawString("Options", DocTypeFont3, myBrush4, 390, 160) 's

                'Try
                '    If Options = "" Then
                '        Options = dgopt
                '    End If
                'Catch ex As Exception

                'End Try
                MyGraphics.DrawString(Options, DocTypeFont7, myBrush4, 390, 180) 'd product

                MyGraphics.DrawLine(Pens.Black, 1, 250, 800, 250)

                MyGraphics.DrawString("Customer Reference", DocTypeFont3, Brushes.Black, 25, 260) 's
                '  MyGraphics.DrawString(pieceReference, DocTypeFont, Brushes.Black, 25, 280) 'D      customer_reference_number

                MyGraphics.DrawString(customer_reference_number, DocTypeFont, Brushes.Black, 25, 280)
                MyGraphics.DrawString("S/R Account No: " & AccoutnNumber, DocTypeFont, Brushes.Black, 25, 320) 'D
                MyGraphics.DrawLine(Pens.Black, 10, 343, 390, 343)
                MyGraphics.DrawLine(myPen, 390, 250, 390, 700) '---------------v line

                MyGraphics.DrawString("Origin", DocTypeFont3, Brushes.Black, 390, 260) 's
                MyGraphics.DrawString(originDepotCode, DocTypeFont8, Brushes.Black, 450, 260) 'D ORIGIN DEPOT
                MyGraphics.DrawString("Pickup date", DocTypeFont3, Brushes.Black, 600, 260) 's
                MyGraphics.DrawString(collectionDate, DocTypeFont3, Brushes.Black, 600, 280) 'd Collection Date
                MyGraphics.DrawString("-------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 320)
                '3rd row
                Dim px As Integer = 370
                MyGraphics.DrawString("Sender Address", DocTypeFont3, Brushes.Black, 25, 350) 'S
                If senderName <> "" Then
                    MyGraphics.DrawString(senderName, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
                    px = px + 20
                End If

                If S_addrLine1 <> "" Then
                    MyGraphics.DrawString(S_addrLine1, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
                    px = px + 20
                End If

                If S_addrLine2 <> "" Then
                    MyGraphics.DrawString(S_addrLine2, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
                    px = px + 20
                End If
                Try
                    If S_town <> "" Then
                        MyGraphics.DrawString(S_town + " " + s_province + " " + s_postcode, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
                        px = px + 20
                    End If
                Catch ex As Exception
                End Try
                If s_country <> "" Then
                    MyGraphics.DrawString(s_country, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
                    px = px + 20
                End If
                'MyGraphics.DrawString(senderName, DocTypeFont3, Brushes.Black, 30, 370) '----------old value is 80 instead of 30 @ column)
                'MyGraphics.DrawString(S_addrLine1, DocTypeFont3, Brushes.Black, 30, 390)
                'MyGraphics.DrawString(S_addrLine2, DocTypeFont3, Brushes.Black, 30, 420) 'd Sender Addtress
                'MyGraphics.DrawString(S_town + " " + s_province + " " + s_postcode, DocTypeFont3, Brushes.Black, 30, 440)
                'MyGraphics.DrawString(s_country, DocTypeFont3, Brushes.Black, 30, 460)
                ' MyGraphics.DrawString("--------------------------------------------------------------------", DocTypeFont, Brushes.Black, 10, 480)

                Dim pen As New Pen(Brushes.Black, 2)
                pen.DashStyle = Drawing2D.DashStyle.Dash


                MyGraphics.DrawLine(pen, 1, 485, 390, 485)
                MyGraphics.DrawString("Routing", DocTypeFont3, Brushes.Black, 390, 350) 's 
                ' GETTING ROUTING CODES LIST
                '++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
                Dim doc As New XmlDocument
                doc.LoadXml(transitxml.OuterXml)

                Dim root As XmlNode = doc.FirstChild
                Dim rootcodes() As String = Nothing

                If root.HasChildNodes Then
                    Dim i As Integer
                    Dim tindex As Integer = 0
                    Dim sindex As Integer = 0
                    For i = 0 To root.ChildNodes.Count - 1
                        ReDim Preserve rootcodes(i)
                        If root.ChildNodes(i).Name = "transitDepot" Then
                            Dim codexml As New XmlDocument
                            codexml.LoadXml(doc.GetElementsByTagName("transitDepot")(tindex).OuterXml)
                            tindex = tindex + 1
                            rootcodes(i) = codexml.GetElementsByTagName("depotCode")(0).InnerText

                        End If



                        If root.ChildNodes(i).Name = "sortDepot" Then
                            Dim codexml As New XmlDocument
                            codexml.LoadXml(doc.GetElementsByTagName("sortDepot")(sindex).OuterXml)
                            sindex = sindex + 1
                            Try
                                rootcodes(i) = codexml.GetElementsByTagName("depotCode")(0).InnerText & "-" & codexml.GetElementsByTagName("sortCellIndicator")(0).InnerXml
                            Catch ex As Exception
                                rootcodes(i) = codexml.GetElementsByTagName("depotCode")(0).InnerText '& "-" & codexml.GetElementsByTagName("sortCellIndicator")(0).InnerXml
                            End Try


                        End If



                    Next i


                    If rootcodes.Length > 0 Then
                        Dim yposition As Integer = 370

                        'MyGraphics.DrawString(actionDepot, DocTypeFont8, Brushes.Black, 450, yposition) 'D SORT CELL IND
                        'yposition = yposition + 50
                        For x As Integer = 0 To rootcodes.Length - 1
                            MyGraphics.DrawString(rootcodes(x), DocTypeFont8, Brushes.Black, 450, yposition) 'D TRANSIT DEPOTE
                            yposition = yposition + 50
                        Next
                    End If
                End If




                '+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

                'Try
                '    If transitdepotarray.Length > 0 Then
                '        Dim yposition As Integer = 370

                '        MyGraphics.DrawString(actionDepot, DocTypeFont8, Brushes.Black, 450, yposition) 'D SORT CELL IND
                '        yposition = yposition + 50
                '        For x As Integer = 0 To transitdepotarray.Length - 1
                '            MyGraphics.DrawString(transitdepotarray(x), DocTypeFont8, Brushes.Black, 450, yposition) 'D TRANSIT DEPOTE
                '            yposition = yposition + 50
                '        Next

                '        MyGraphics.DrawString(sortDepot, DocTypeFont8, Brushes.Black, 450, yposition) 'D SORT CELL IND
                '    End If

                'Catch ex As Exception
                '    Try
                '        MyGraphics.DrawString(transitDepot, DocTypeFont8, Brushes.Black, 450, 370) 'D TRANSIT DEPOTE
                '        MyGraphics.DrawString(actionDepot, DocTypeFont8, Brushes.Black, 450, 430) 'D SORT CELL IND
                '        MyGraphics.DrawString(sortDepot, DocTypeFont8, Brushes.Black, 450, 470) 'D SORT CELL IND
                '    Catch ex1 As Exception
                '    End Try
                'End Try


                'Dim deliveryfont As New Font("Arial", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim deliveryfont As New Font("Arial", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

                px = 510
                Dim py As Integer = 17 'previously 20 added contact and telphone number
                MyGraphics.DrawString("Delivery Address", deliveryfont, Brushes.Black, 25, 490) 'S
                If DeliveryName <> "" Then
                    MyGraphics.DrawString(DeliveryName, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
                    px = px + py
                End If
                Try
                    If d_Contact <> "" Then
                        MyGraphics.DrawString(d_Contact, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
                        px = px + py
                    End If
                Catch ex As Exception
                End Try
                If D_addrLine1 <> "" Then
                    MyGraphics.DrawString(D_addrLine1, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
                    px = px + py
                End If


                If d_addrLine2 <> "" Then
                    MyGraphics.DrawString(d_addrLine2, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
                    px = px + py
                End If

                Try
                    If d_town <> "" Then
                        MyGraphics.DrawString(d_town + " " + d_province + " " + d_postcode, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
                        px = px + py
                    End If
                Catch ex As Exception
                End Try

                If d_country <> "" Then
                    MyGraphics.DrawString(d_country, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
                    px = px + py
                End If
                Try

                    MyGraphics.DrawString(myxml.GetElementsByTagName("CONTACTDIALCODE")(2).InnerText & " " & myxml.GetElementsByTagName("CONTACTTELEPHONE")(2).InnerText, DocTypeFont3, Brushes.Black, 30, px)
                    px = px + py
                Catch ex As Exception
                End Try
                'MyGraphics.DrawString(DeliveryName, deliveryfont, Brushes.Black, 30, 520) 'd Sender Addtress
                'MyGraphics.DrawString(D_addrLine1, deliveryfont, Brushes.Black, 30, 540)
                'MyGraphics.DrawString(d_addrLine2, deliveryfont, Brushes.Black, 30, 560)
                'MyGraphics.DrawString(d_town + " " + d_province + " " + d_postcode, deliveryfont, Brushes.Black, 30, 580)
                'MyGraphics.DrawString(d_country, deliveryfont, Brushes.Black, 30, 600)

                MyGraphics.DrawLine(Pens.Black, 1, 630, 380, 630) 'H LINE
                MyGraphics.DrawString("--------------------------------------------------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 550)
                MyGraphics.DrawString("Sort", DocTypeFont, Brushes.Black, 390, 570) 's AirPortsort code
                MyGraphics.DrawString("--------------------------------------------------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 610)
                MyGraphics.DrawString(sortLocationCode, DocTypeFont9, Brushes.Black, 430, 560) 'D SORT CELL IND

                Try
                    If Originalxmldoc.GetElementsByTagName("SpecialInstructionsDisplay")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                        If Originalxmldoc.GetElementsByTagName("DELIVERYINST")(0).InnerText.Trim() <> "" Then
                            Dim DeliveryInst As String = Originalxmldoc.GetElementsByTagName("DELIVERYINST")(0).InnerText.Trim()
                            Try
                                DeliveryInst = DeliveryInst.Insert(16, Environment.NewLine)
                                If DeliveryInst.Length > 51 Then
                                    DeliveryInst = DeliveryInst.Insert(51, Environment.NewLine)
                                End If
                            Catch ex As Exception
                            End Try
                            MyGraphics.DrawString("Special Instructions :" & DeliveryInst, DocTypeFont3, Brushes.Black, 390, 500)
                        End If
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString("Postcode/", DocTypeFont3, Brushes.Black, 25, 630)
                If strClusterCode <> "" Then
                    MyGraphics.DrawString("Clustercode", DocTypeFont3, Brushes.Black, 25, 650)
                End If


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
                'MyGraphics.DrawString(DepotCode + "-" + dueDayOfMonth, DocTypeFont10, Brushes.Black, 470, 650) 'd  destinationDepot
                MyGraphics.DrawString(destinationDepot, DocTypeFont10, Brushes.Black, 470, 650)
                MyGraphics.DrawLine(Pens.Black, 1, 710, 800, 710) 'H LINE

                Dim obj As Code128Code = Nothing

                '/////BAR CODE IMAGE //////////////////
                Dim imgPONO As New System.Drawing.Bitmap(1, 1)
                imgPONO = DirectCast(Code128Rendering.MakeBarcodeImage(barcode(labelindex), 2, True), System.Drawing.Bitmap)

                Dim b As New BarcodeLib.Barcode.Linear.Linear

                b.Data = barcode(labelindex)
                b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                b.BarWidth = 3
                b.BarHeight = 200
                'b.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point)
                b.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Pixel)

                Dim imgPONO1 As New System.Drawing.Bitmap(1, 1)
                imgPONO1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcode(labelindex), 2, True), System.Drawing.Bitmap)
                If wxml <> "" Then

                    Dim b1 As New BarcodeLib.Barcode.Linear.Linear

                    b1.Data = barcode(labelindex)
                    b1.BarWidth = 3
                    b1.BarHeight = 200
                    b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                    'b1.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point)
                    b1.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Pixel)

                    'MyGraphics.DrawImage(b1.drawBarcode(), 80, 800)
                    Dim BarcodeWidth As Single = 0, BarcodeHeight As Single = 0
                    Try
                        If Double.Parse(Originalxmldoc.GetElementsByTagName("LabelBarcodeWidth")(0).InnerText.Trim()) > 0 Then
                            BarcodeWidth = Single.Parse(Originalxmldoc.GetElementsByTagName("LabelBarcodeWidth")(0).InnerText.Trim())
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If Double.Parse(Originalxmldoc.GetElementsByTagName("LabelBarcodeHeight")(0).InnerText.Trim()) > 0 Then
                            BarcodeHeight = Single.Parse(Originalxmldoc.GetElementsByTagName("LabelBarcodeHeight")(0).InnerText.Trim())
                        End If
                    Catch ex As Exception
                    End Try
                    'MyGraphics.DrawImage(b1.drawBarcode(), 80, 800)
                    Try
                        If BarcodeWidth > 0 And BarcodeHeight > 0 Then
                            MyGraphics.DrawImage(b1.drawBarcode(), 80, 800, BarcodeWidth, BarcodeHeight)
                        Else
                            MyGraphics.DrawImage(b1.drawBarcode(), 80, 800)
                        End If
                    Catch ex As Exception
                        MyGraphics.DrawImage(b1.drawBarcode(), 80, 800)
                    End Try
                    'MyGraphics.DrawImage(imgPONO1, 50, 730, imgPONO1.Width, imgPONO1.Height * 2)
                    'MyGraphics.DrawString(barcode(labelindex), DocTypeFont11, Brushes.Black, 250, 740 + (imgPONO1.Height * 2)) 'd

                Else
                    MyGraphics.DrawImage(b.drawBarcode(), 80, 800)
                    'MyGraphics.DrawImage(imgPONO, 20, 730, imgPONO.Width, imgPONO.Height * 2)
                    'MyGraphics.DrawString(barcode(labelindex), DocTypeFont11, Brushes.Black, 250, 740 + (imgPONO1.Height * 2)) 'd

                End If


                '' addding doc tab

                Try


                    ' MyGraphics.DrawLine(Pens.Black, 1, 880, 800, 880)

                    Dim cxml As New XmlDocument
                    cxml.LoadXml(configxml)
                    Dim barcodevalue As String = cxml.GetElementsByTagName("HU")(labelindex).InnerText
                    Dim img1 As System.Drawing.Bitmap = Nothing
                    Dim bvalue As String = barcodevalue.Replace("(", "")
                    bvalue = bvalue.Replace(")", "")
                    bvalue = bvalue.Replace(" ", "")
                    Try
                        labellength = cxml.GetElementsByTagName("LabelLength")(labelindex).InnerText
                    Catch ex As Exception

                    End Try
                    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                    MyGraphics.DrawImage(img1, 200, 1080, 400, 70)
                    MyGraphics.DrawString(barcodevalue, barcodetextfomnt, New SolidBrush(Color.Black), 300, 1150)
                    'labellength = labellength + 70

                Catch ex As Exception

                End Try
                Try
                    MyGraphics.DrawString(reference1, barcodetextfomnt, New SolidBrush(Color.Black), 30, 1060)
                    MyGraphics.DrawString(reference2, barcodetextfomnt, New SolidBrush(Color.Black), 30, 1100)
                Catch ex As Exception
                End Try
                Dim imgzip As System.Drawing.Bitmap = Nothing

                Dim strExportFile As String = labelpath & consignmentNumber & "-" & labelindex + 1 & ".JPEG"

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("Label Path is : " & strExportFile)
                    objWriter.Close()
                Catch ex As Exception

                End Try
                Try
                    bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

                    MyGraphics.Flush()
                Catch ex As Exception
                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("Label save exception  : " & ex.Message)
                        objWriter.Close()
                    Catch ex1 As Exception

                    End Try
                End Try
                Try
                    Try
                        bmpImage.Dispose()
                    Catch ex As Exception

                    End Try

                    printstr = strExportFile

                    If Not sPrinterID Is Nothing Then

                        carrier = "WACKERLTL"
                        carrier = "TNTDOC"
                        Try
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            '   PrintDocument2.PrinterSettings.PrinterName = "ZDesigner LP 2844-Z"

                            Try
                                If globalprinter <> "" Then
                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                Else
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                End If
                            Catch ex As Exception

                            End Try


                            Try
                                If xcons_number <> "1234556" Then
                                    PrintDocument2.Print()
                                End If
                            Catch ex As Exception

                            End Try



                            'If File.Exists(printstr) Then
                            '    File.Delete(printstr)
                            'End If
                        Catch ex As Exception
                            If xcons_number <> "1234556" Then
                                PrintDocument2.Print()
                            End If
                        End Try
                    End If


                Catch ex As Exception
                    If xcons_number <> "1234556" Then
                        PrintDocument2.Print()
                    End If
                End Try


            Next
        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Label properties read  exception  : " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception

            End Try ''
        End Try

        Try
            '  PrintIPLLabels()
        Catch ex As Exception

        End Try
        Return ""
    End Function

    Public Function printLabels_PointGraphicUnits(ByVal wxml As String)
        Dim myxml As New XmlDocument
        Try
            myxml.LoadXml(reqxml)
        Catch ex As Exception

        End Try

        Try

            Dim wxmldoc As New XmlDocument
            Dim totlabels As Integer = 1
            If wxml <> "" Then
                wxmldoc.LoadXml(wxml)
                totlabels = wxmldoc.GetElementsByTagName("Weight").Count
            Else
                totlabels = totalnumberofpieces
            End If



            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("TOTAL NUMBER OF PIECES: " & totalnumberofpieces)
                objWriter.Close()
            Catch ex As Exception

            End Try
            For labelindex As Integer = 0 To totlabels - 1
                'For labelindex As Integer = 0 To totalnumberofpieces - 1
                Dim bmpImage As System.Drawing.Bitmap
                bmpImage = New System.Drawing.Bitmap(1, 1)

                If wxml <> "" Then
                    weight = wxmldoc.GetElementsByTagName("Weight")(labelindex).InnerText
                    pieceNumber = labelindex + 1 'Myxmldoc.GetElementsByTagName("pieceNumber")(labelindex).InnerText

                Else
                    weight = Myxmldoc.GetElementsByTagName("weightDisplay")(labelindex).InnerText
                    pieceNumber = Myxmldoc.GetElementsByTagName("pieceNumber")(labelindex).InnerText

                End If
                Dim DocTypeFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim DocTypeFont1 As New Font("Arial", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont2 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont3 As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim barcodetextfomnt As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim DocTypeFont4 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont5 As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont6 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont7 As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont8 As New Font("Arial", 32, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont9 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont10 As New Font("Arial", 44, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim DocTypeFont11 As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MySmallFontBold As New Font("Calibri", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                'Dim DocTypeFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)

                'Dim DocTypeFont1 As New Font("Arial", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                'Dim DocTypeFont2 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                'Dim DocTypeFont3 As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

                'Dim barcodetextfomnt As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

                'Dim DocTypeFont4 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                'Dim DocTypeFont5 As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                'Dim DocTypeFont6 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                'Dim DocTypeFont7 As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                'Dim DocTypeFont8 As New Font("Arial", 32, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                'Dim DocTypeFont9 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                'Dim DocTypeFont10 As New Font("Arial", 44, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
                'Dim DocTypeFont11 As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
                'Dim MySmallFontBold As New Font("Calibri", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("Label fonts created")
                    objWriter.Close()
                Catch ex As Exception

                End Try
                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)

                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))

                '    bmpImage = New Bitmap(bmpImage, New Size(1600, 1200))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)
                Dim myBrushC As New SolidBrush(Color.Black)
                Dim myBrush3 As New SolidBrush(Color.White)
                Dim myPenc As New Pen(myBrush3, 2)
                Dim myBrush As New SolidBrush(Color.Black)
                Dim myPen As New Pen(myBrush, 2)
                '' MyGraphics.DrawRectangle(Pens.Black, 1, 1, 800, 950)

                MyGraphics.DrawLine(myPen, 210, 1, 210, 100)   '***stright line
                MyGraphics.DrawLine(Pens.Black, 1, 100, 800, 100)


                MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.Black, 320, 15)

                If marketrenderInstructions = "yes" Then
                    MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.Black, 320, 15)
                ElseIf marketrenderInstructions = "highlighted" Then
                    MyGraphics.FillRectangle(myBrushC, 310, 10, 90, 50)
                    MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.White, 320, 15)
                End If


                MyGraphics.DrawString("/", DocTypeFont4, Brushes.Black, 400, 15)



                If transportrenderInstructions = "yes" Then
                    MyGraphics.DrawString(transportDisplay, DocTypeFont4, Brushes.Black, 420, 15)
                ElseIf transportrenderInstructions = "highlighted" Then
                    MyGraphics.FillRectangle(myBrushC, 420, 10, 130, 50)
                    MyGraphics.DrawString(transportDisplay, DocTypeFont4, Brushes.White, 430, 15)
                End If







                Dim bmpImageLogo As System.Drawing.Bitmap
                bmpImageLogo = New System.Drawing.Bitmap(1, 1)

                bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\TNTLOGO.JPG")

                MyGraphics.DrawImage(bmpImageLogo, 40, 20, 120, 65)

                'C in Rectangle box

                Try

                    If freerenderInstructions = "yes" Then
                        ' MyGraphics.DrawRectangle(Pens.White, 5, 500, 20, 20)
                        MyGraphics.FillRectangle(myBrush3, 580, 10, 100, 100)
                        MyGraphics.DrawString(freeCirculationDisplay, DocTypeFont1, myBrushC, 580, 20)
                    ElseIf freerenderInstructions = "highlighted" Then
                        MyGraphics.FillRectangle(myBrushC, 580, 10, 100, 100)
                        MyGraphics.DrawString(freeCirculationDisplay, DocTypeFont1, myBrush3, 580, 20)
                    End If

                Catch ex As Exception
                End Try


                MyGraphics.DrawString(sortSplitText, DocTypeFont1, Brushes.Black, 700, 20)

                MyGraphics.DrawString("Con No", DocTypeFont3, Brushes.Black, 25, 100) 's


                MyGraphics.DrawString(consignmentNumber, DocTypeFont7, Brushes.Black, 25, 115) 'D
                MyGraphics.DrawString("Piece", DocTypeFont3, Brushes.Black, 25, 160) 's


                If wxml <> "" Then
                    MyGraphics.DrawString(pieceNumber & " / " & totlabels, DocTypeFont4, Brushes.Black, 25, 180) 'd peace no
                Else
                    MyGraphics.DrawString(pieceNumber & " / " & totalnumberofpieces, DocTypeFont4, Brushes.Black, 25, 180) 'd peace no
                End If

                MyGraphics.DrawString("Weight", DocTypeFont3, Brushes.Black, 180, 160) 's


                If weightDisplay = "yes" Then

                    If wxml <> "" Then
                        MyGraphics.DrawString(wxmldoc.GetElementsByTagName("Weight")(labelindex).InnerText, DocTypeFont4, Brushes.Black, 180, 180) 'd
                    Else
                        MyGraphics.DrawString(weight, DocTypeFont4, Brushes.Black, 180, 180) 'd
                    End If

                ElseIf weightDisplay = "highlighted" Then
                    MyGraphics.FillRectangle(myBrushC, 180, 180, 150, 50)

                    If wxml <> "" Then
                        MyGraphics.DrawString(wxmldoc.GetElementsByTagName("Weight")(labelindex).InnerText, DocTypeFont4, Brushes.White, 180, 180) 'd
                    Else
                        MyGraphics.DrawString(weight, DocTypeFont4, Brushes.White, 180, 180) 'd
                    End If

                End If



                Dim myBrushS As New SolidBrush(Color.Black)
                Dim myBrush4 As New SolidBrush(Color.White)
                Dim myPens As New Pen(myBrush4, 2)
                MyGraphics.FillRectangle(myBrushS, 390, 100, 420, 150)

                MyGraphics.DrawString("service", DocTypeFont3, myBrush4, 390, 100) 's
                MyGraphics.DrawString(product, DocTypeFont4, myBrush4, 390, 115) 'D product
                MyGraphics.DrawString("Options", DocTypeFont3, myBrush4, 390, 160) 's

                'Try
                '    If Options = "" Then
                '        Options = dgopt
                '    End If
                'Catch ex As Exception

                'End Try
                MyGraphics.DrawString(Options, DocTypeFont7, myBrush4, 390, 180) 'd product

                MyGraphics.DrawLine(Pens.Black, 1, 250, 800, 250)

                MyGraphics.DrawString("Customer Reference", DocTypeFont3, Brushes.Black, 25, 260) 's
                '  MyGraphics.DrawString(pieceReference, DocTypeFont, Brushes.Black, 25, 280) 'D      customer_reference_number

                MyGraphics.DrawString(customer_reference_number, DocTypeFont, Brushes.Black, 25, 280)
                MyGraphics.DrawString("S/R Account No: " & AccoutnNumber, DocTypeFont, Brushes.Black, 25, 320) 'D
                MyGraphics.DrawLine(Pens.Black, 10, 343, 390, 343)
                MyGraphics.DrawLine(myPen, 390, 250, 390, 700) '---------------v line

                MyGraphics.DrawString("Origin", DocTypeFont3, Brushes.Black, 390, 260) 's
                MyGraphics.DrawString(originDepotCode, DocTypeFont8, Brushes.Black, 450, 260) 'D ORIGIN DEPOT
                MyGraphics.DrawString("Pickup date", DocTypeFont3, Brushes.Black, 600, 260) 's
                MyGraphics.DrawString(collectionDate, DocTypeFont3, Brushes.Black, 600, 280) 'd Collection Date
                MyGraphics.DrawString("-------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 320)
                '3rd row
                Dim px As Integer = 370
                MyGraphics.DrawString("Sender Address", DocTypeFont3, Brushes.Black, 25, 350) 'S
                If senderName <> "" Then
                    MyGraphics.DrawString(senderName, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
                    px = px + 20
                End If

                If S_addrLine1 <> "" Then
                    MyGraphics.DrawString(S_addrLine1, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
                    px = px + 20
                End If

                If S_addrLine2 <> "" Then
                    MyGraphics.DrawString(S_addrLine2, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
                    px = px + 20
                End If
                Try
                    If S_town <> "" Then
                        MyGraphics.DrawString(S_town + " " + s_province + " " + s_postcode, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
                        px = px + 20
                    End If
                Catch ex As Exception
                End Try
                If s_country <> "" Then
                    MyGraphics.DrawString(s_country, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
                    px = px + 20
                End If
                'MyGraphics.DrawString(senderName, DocTypeFont3, Brushes.Black, 30, 370) '----------old value is 80 instead of 30 @ column)
                'MyGraphics.DrawString(S_addrLine1, DocTypeFont3, Brushes.Black, 30, 390)
                'MyGraphics.DrawString(S_addrLine2, DocTypeFont3, Brushes.Black, 30, 420) 'd Sender Addtress
                'MyGraphics.DrawString(S_town + " " + s_province + " " + s_postcode, DocTypeFont3, Brushes.Black, 30, 440)
                'MyGraphics.DrawString(s_country, DocTypeFont3, Brushes.Black, 30, 460)
                ' MyGraphics.DrawString("--------------------------------------------------------------------", DocTypeFont, Brushes.Black, 10, 480)

                Dim pen As New Pen(Brushes.Black, 2)
                pen.DashStyle = Drawing2D.DashStyle.Dash


                MyGraphics.DrawLine(pen, 1, 485, 390, 485)
                MyGraphics.DrawString("Routing", DocTypeFont3, Brushes.Black, 390, 350) 's 
                ' GETTING ROUTING CODES LIST
                '++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
                Dim doc As New XmlDocument
                doc.LoadXml(transitxml.OuterXml)

                Dim root As XmlNode = doc.FirstChild
                Dim rootcodes() As String = Nothing

                If root.HasChildNodes Then
                    Dim i As Integer
                    Dim tindex As Integer = 0
                    Dim sindex As Integer = 0
                    For i = 0 To root.ChildNodes.Count - 1
                        ReDim Preserve rootcodes(i)
                        If root.ChildNodes(i).Name = "transitDepot" Then
                            Dim codexml As New XmlDocument
                            codexml.LoadXml(doc.GetElementsByTagName("transitDepot")(tindex).OuterXml)
                            tindex = tindex + 1
                            rootcodes(i) = codexml.GetElementsByTagName("depotCode")(0).InnerText

                        End If



                        If root.ChildNodes(i).Name = "sortDepot" Then
                            Dim codexml As New XmlDocument
                            codexml.LoadXml(doc.GetElementsByTagName("sortDepot")(sindex).OuterXml)
                            sindex = sindex + 1
                            Try
                                rootcodes(i) = codexml.GetElementsByTagName("depotCode")(0).InnerText & "-" & codexml.GetElementsByTagName("sortCellIndicator")(0).InnerXml
                            Catch ex As Exception
                                rootcodes(i) = codexml.GetElementsByTagName("depotCode")(0).InnerText '& "-" & codexml.GetElementsByTagName("sortCellIndicator")(0).InnerXml
                            End Try


                        End If



                    Next i


                    If rootcodes.Length > 0 Then
                        Dim yposition As Integer = 370

                        'MyGraphics.DrawString(actionDepot, DocTypeFont8, Brushes.Black, 450, yposition) 'D SORT CELL IND
                        'yposition = yposition + 50
                        For x As Integer = 0 To rootcodes.Length - 1
                            MyGraphics.DrawString(rootcodes(x), DocTypeFont8, Brushes.Black, 450, yposition) 'D TRANSIT DEPOTE
                            yposition = yposition + 50
                        Next
                    End If
                End If




                '+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

                'Try
                '    If transitdepotarray.Length > 0 Then
                '        Dim yposition As Integer = 370

                '        MyGraphics.DrawString(actionDepot, DocTypeFont8, Brushes.Black, 450, yposition) 'D SORT CELL IND
                '        yposition = yposition + 50
                '        For x As Integer = 0 To transitdepotarray.Length - 1
                '            MyGraphics.DrawString(transitdepotarray(x), DocTypeFont8, Brushes.Black, 450, yposition) 'D TRANSIT DEPOTE
                '            yposition = yposition + 50
                '        Next

                '        MyGraphics.DrawString(sortDepot, DocTypeFont8, Brushes.Black, 450, yposition) 'D SORT CELL IND
                '    End If

                'Catch ex As Exception
                '    Try
                '        MyGraphics.DrawString(transitDepot, DocTypeFont8, Brushes.Black, 450, 370) 'D TRANSIT DEPOTE
                '        MyGraphics.DrawString(actionDepot, DocTypeFont8, Brushes.Black, 450, 430) 'D SORT CELL IND
                '        MyGraphics.DrawString(sortDepot, DocTypeFont8, Brushes.Black, 450, 470) 'D SORT CELL IND
                '    Catch ex1 As Exception
                '    End Try
                'End Try


                Dim deliveryfont As New Font("Arial", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Dim deliveryfont As New Font("Arial", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

                px = 510
                Dim py As Integer = 17 'previously 20 added contact and telphone number
                MyGraphics.DrawString("Delivery Address", deliveryfont, Brushes.Black, 25, 490) 'S
                If DeliveryName <> "" Then
                    MyGraphics.DrawString(DeliveryName, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
                    px = px + py
                End If
                Try
                    If d_Contact <> "" Then
                        MyGraphics.DrawString(d_Contact, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
                        px = px + py
                    End If
                Catch ex As Exception
                End Try
                If D_addrLine1 <> "" Then
                    MyGraphics.DrawString(D_addrLine1, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
                    px = px + py
                End If


                If d_addrLine2 <> "" Then
                    MyGraphics.DrawString(d_addrLine2, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
                    px = px + py
                End If

                Try
                    If d_town <> "" Then
                        MyGraphics.DrawString(d_town + " " + d_province + " " + d_postcode, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
                        px = px + py
                    End If
                Catch ex As Exception
                End Try

                If d_country <> "" Then
                    MyGraphics.DrawString(d_country, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
                    px = px + py
                End If
                Try

                    MyGraphics.DrawString(myxml.GetElementsByTagName("CONTACTDIALCODE")(2).InnerText & " " & myxml.GetElementsByTagName("CONTACTTELEPHONE")(2).InnerText, DocTypeFont3, Brushes.Black, 30, px)
                    px = px + py
                Catch ex As Exception
                End Try
                'MyGraphics.DrawString(DeliveryName, deliveryfont, Brushes.Black, 30, 520) 'd Sender Addtress
                'MyGraphics.DrawString(D_addrLine1, deliveryfont, Brushes.Black, 30, 540)
                'MyGraphics.DrawString(d_addrLine2, deliveryfont, Brushes.Black, 30, 560)
                'MyGraphics.DrawString(d_town + " " + d_province + " " + d_postcode, deliveryfont, Brushes.Black, 30, 580)
                'MyGraphics.DrawString(d_country, deliveryfont, Brushes.Black, 30, 600)

                MyGraphics.DrawLine(Pens.Black, 1, 630, 380, 630) 'H LINE
                MyGraphics.DrawString("--------------------------------------------------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 550)
                MyGraphics.DrawString("Sort", DocTypeFont, Brushes.Black, 390, 570) 's AirPortsort code
                MyGraphics.DrawString("--------------------------------------------------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 610)
                MyGraphics.DrawString(sortLocationCode, DocTypeFont9, Brushes.Black, 430, 560) 'D SORT CELL IND

                Try
                    If Originalxmldoc.GetElementsByTagName("SpecialInstructionsDisplay")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                        If Originalxmldoc.GetElementsByTagName("DELIVERYINST")(0).InnerText.Trim() <> "" Then
                            Dim DeliveryInst As String = Originalxmldoc.GetElementsByTagName("DELIVERYINST")(0).InnerText.Trim()
                            Try
                                DeliveryInst = DeliveryInst.Insert(16, Environment.NewLine)
                                If DeliveryInst.Length > 51 Then
                                    DeliveryInst = DeliveryInst.Insert(51, Environment.NewLine)
                                End If
                            Catch ex As Exception
                            End Try
                            MyGraphics.DrawString("Special Instructions :" & DeliveryInst, DocTypeFont3, Brushes.Black, 390, 500)
                        End If
                    End If
                Catch ex As Exception
                End Try

                MyGraphics.DrawString("Postcode/", DocTypeFont3, Brushes.Black, 25, 630)
                If strClusterCode <> "" Then
                    MyGraphics.DrawString("Clustercode", DocTypeFont3, Brushes.Black, 25, 650)
                End If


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
                'MyGraphics.DrawString(DepotCode + "-" + dueDayOfMonth, DocTypeFont10, Brushes.Black, 470, 650) 'd  destinationDepot
                MyGraphics.DrawString(destinationDepot, DocTypeFont10, Brushes.Black, 470, 650)
                MyGraphics.DrawLine(Pens.Black, 1, 710, 800, 710) 'H LINE

                Dim obj As Code128Code = Nothing

                '/////BAR CODE IMAGE //////////////////
                Dim imgPONO As New System.Drawing.Bitmap(1, 1)
                imgPONO = DirectCast(Code128Rendering.MakeBarcodeImage(barcode(labelindex), 2, True), System.Drawing.Bitmap)

                Dim b As New BarcodeLib.Barcode.Linear.Linear

                b.Data = barcode(labelindex)
                b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                b.BarWidth = 3
                b.BarHeight = 200
                b.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point)
                'b.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Pixel)

                Dim imgPONO1 As New System.Drawing.Bitmap(1, 1)
                imgPONO1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcode(labelindex), 2, True), System.Drawing.Bitmap)
                If wxml <> "" Then

                    Dim b1 As New BarcodeLib.Barcode.Linear.Linear

                    b1.Data = barcode(labelindex)
                    b1.BarWidth = 3
                    b1.BarHeight = 200
                    b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                    b1.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point)
                    'b1.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Pixel)

                    MyGraphics.DrawImage(b1.drawBarcode(), 80, 800)
                    'MyGraphics.DrawImage(imgPONO1, 50, 730, imgPONO1.Width, imgPONO1.Height * 2)
                    'MyGraphics.DrawString(barcode(labelindex), DocTypeFont11, Brushes.Black, 250, 740 + (imgPONO1.Height * 2)) 'd

                Else
                    MyGraphics.DrawImage(b.drawBarcode(), 80, 800)
                    'MyGraphics.DrawImage(imgPONO, 20, 730, imgPONO.Width, imgPONO.Height * 2)
                    'MyGraphics.DrawString(barcode(labelindex), DocTypeFont11, Brushes.Black, 250, 740 + (imgPONO1.Height * 2)) 'd

                End If


                '' addding doc tab

                Try


                    ' MyGraphics.DrawLine(Pens.Black, 1, 880, 800, 880)

                    Dim cxml As New XmlDocument
                    cxml.LoadXml(configxml)
                    Dim barcodevalue As String = cxml.GetElementsByTagName("HU")(labelindex).InnerText
                    Dim img1 As System.Drawing.Bitmap = Nothing
                    Dim bvalue As String = barcodevalue.Replace("(", "")
                    bvalue = bvalue.Replace(")", "")
                    bvalue = bvalue.Replace(" ", "")
                    Try
                        labellength = cxml.GetElementsByTagName("LabelLength")(labelindex).InnerText
                    Catch ex As Exception

                    End Try
                    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                    MyGraphics.DrawImage(img1, 200, 1080, 400, 70)
                    MyGraphics.DrawString(barcodevalue, barcodetextfomnt, New SolidBrush(Color.Black), 300, 1150)
                    'labellength = labellength + 70

                Catch ex As Exception

                End Try
                Try
                    MyGraphics.DrawString(reference1, barcodetextfomnt, New SolidBrush(Color.Black), 30, 1060)
                    MyGraphics.DrawString(reference2, barcodetextfomnt, New SolidBrush(Color.Black), 30, 1100)
                Catch ex As Exception
                End Try
                Dim imgzip As System.Drawing.Bitmap = Nothing

                Dim strExportFile As String = labelpath & consignmentNumber & "-" & labelindex + 1 & ".JPEG"

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine("Label Path is : " & strExportFile)
                    objWriter.Close()
                Catch ex As Exception

                End Try
                Try
                    bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

                    MyGraphics.Flush()
                Catch ex As Exception
                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine("Label save exception  : " & ex.Message)
                        objWriter.Close()
                    Catch ex1 As Exception

                    End Try
                End Try
                Try
                    Try
                        bmpImage.Dispose()
                    Catch ex As Exception

                    End Try

                    printstr = strExportFile

                    If Not sPrinterID Is Nothing Then

                        carrier = "WACKERLTL"
                        carrier = "TNTDOC"
                        Try
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            '   PrintDocument2.PrinterSettings.PrinterName = "ZDesigner LP 2844-Z"

                            Try
                                If globalprinter <> "" Then
                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
                                Else
                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                End If
                            Catch ex As Exception

                            End Try


                            Try
                                If xcons_number <> "1234556" Then
                                    PrintDocument2.Print()
                                End If
                            Catch ex As Exception

                            End Try



                            'If File.Exists(printstr) Then
                            '    File.Delete(printstr)
                            'End If
                        Catch ex As Exception
                            If xcons_number <> "1234556" Then
                                PrintDocument2.Print()
                            End If
                        End Try
                    End If


                Catch ex As Exception
                    If xcons_number <> "1234556" Then
                        PrintDocument2.Print()
                    End If
                End Try


            Next
        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Label properties read  exception  : " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception

            End Try ''
        End Try

        Try
            '  PrintIPLLabels()
        Catch ex As Exception

        End Try
        Return ""
    End Function

    'Public Function printLabels(ByVal wxml As String)

    '    Try

    '        Dim wxmldoc As New XmlDocument
    '        Dim totlabels As Integer = 1
    '        If wxml <> "" Then
    '            wxmldoc.LoadXml(wxml)
    '            totlabels = wxmldoc.GetElementsByTagName("Weight").Count
    '        Else
    '            totlabels = totalnumberofpieces
    '        End If



    '        Try
    '            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    '            objWriter.WriteLine("TOTAL NUMBER OF PIECES: " & totalnumberofpieces)
    '            objWriter.Close()
    '        Catch ex As Exception

    '        End Try
    '        For labelindex As Integer = 0 To totlabels - 1
    '            'For labelindex As Integer = 0 To totalnumberofpieces - 1
    '            Dim bmpImage As System.Drawing.Bitmap
    '            bmpImage = New System.Drawing.Bitmap(1, 1)

    '            If wxml <> "" Then
    '                weight = wxmldoc.GetElementsByTagName("Weight")(labelindex).InnerText
    '                pieceNumber = labelindex + 1 'Myxmldoc.GetElementsByTagName("pieceNumber")(labelindex).InnerText

    '            Else
    '                weight = Myxmldoc.GetElementsByTagName("weightDisplay")(labelindex).InnerText
    '                pieceNumber = Myxmldoc.GetElementsByTagName("pieceNumber")(labelindex).InnerText

    '            End If
    '            Dim DocTypeFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

    '            Dim DocTypeFont1 As New Font("Arial", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim DocTypeFont2 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim DocTypeFont3 As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

    '            Dim barcodetextfomnt As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

    '            Dim DocTypeFont4 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim DocTypeFont5 As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim DocTypeFont6 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim DocTypeFont7 As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim DocTypeFont8 As New Font("Arial", 32, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim DocTypeFont9 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim DocTypeFont10 As New Font("Arial", 44, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Dim DocTypeFont11 As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '            Dim MySmallFontBold As New Font("Calibri", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

    '            'Dim DocTypeFont1 As New Font("Arial", 50, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '            'Dim DocTypeFont2 As New Font("Arial", 48, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '            'Dim DocTypeFont3 As New Font("Arial", 16, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

    '            'Dim DocTypeFont4 As New Font("Arial", 28, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '            'Dim DocTypeFont5 As New Font("Arial", 36, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '            'Dim DocTypeFont6 As New Font("Arial", 28, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '            'Dim DocTypeFont7 As New Font("Arial", 24, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '            'Dim DocTypeFont8 As New Font("Arial", 32, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '            'Dim DocTypeFont9 As New Font("Arial", 48, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '            'Dim DocTypeFont10 As New Font("Arial", 44, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '            'Dim DocTypeFont11 As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)


    '            'Dim MySmallFontBold As New Font("Calibri", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
    '            Try
    '                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    '                objWriter.WriteLine("Label fonts created")
    '                objWriter.Close()
    '            Catch ex As Exception

    '            End Try
    '            Dim MyGraphics As Graphics = Nothing
    '            MyGraphics = Graphics.FromImage(bmpImage)

    '            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))

    '            '    bmpImage = New Bitmap(bmpImage, New Size(1600, 1200))
    '            MyGraphics = Graphics.FromImage(bmpImage)
    '            MyGraphics.Clear(Color.White)
    '            Dim myBrushC As New SolidBrush(Color.Black)
    '            Dim myBrush3 As New SolidBrush(Color.White)
    '            Dim myPenc As New Pen(myBrush3, 2)
    '            Dim myBrush As New SolidBrush(Color.Black)
    '            Dim myPen As New Pen(myBrush, 2)
    '            '' MyGraphics.DrawRectangle(Pens.Black, 1, 1, 800, 950)

    '            MyGraphics.DrawLine(myPen, 210, 1, 210, 100)   '***stright line
    '            MyGraphics.DrawLine(Pens.Black, 1, 100, 800, 100)


    '            MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.Black, 320, 15)

    '            If marketrenderInstructions = "yes" Then
    '                MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.Black, 320, 15)
    '            ElseIf marketrenderInstructions = "highlighted" Then
    '                MyGraphics.FillRectangle(myBrushC, 310, 10, 90, 50)
    '                MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.White, 320, 15)
    '            End If


    '            MyGraphics.DrawString("/", DocTypeFont4, Brushes.Black, 400, 15)



    '            If transportrenderInstructions = "yes" Then
    '                MyGraphics.DrawString(transportDisplay, DocTypeFont4, Brushes.Black, 420, 15)
    '            ElseIf transportrenderInstructions = "highlighted" Then
    '                MyGraphics.FillRectangle(myBrushC, 420, 10, 130, 50)
    '                MyGraphics.DrawString(transportDisplay, DocTypeFont4, Brushes.White, 430, 15)
    '            End If







    '            Dim bmpImageLogo As System.Drawing.Bitmap
    '            bmpImageLogo = New System.Drawing.Bitmap(1, 1)

    '            bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\TNTLOGO.JPG")

    '            MyGraphics.DrawImage(bmpImageLogo, 40, 20, 120, 65)

    '            'C in Rectangle box

    '            Try

    '                If freerenderInstructions = "yes" Then
    '                    ' MyGraphics.DrawRectangle(Pens.White, 5, 500, 20, 20)
    '                    MyGraphics.FillRectangle(myBrush3, 580, 10, 100, 100)
    '                    MyGraphics.DrawString(freeCirculationDisplay, DocTypeFont1, myBrushC, 580, 20)
    '                ElseIf freerenderInstructions = "highlighted" Then
    '                    MyGraphics.FillRectangle(myBrushC, 580, 10, 100, 100)
    '                    MyGraphics.DrawString(freeCirculationDisplay, DocTypeFont1, myBrush3, 580, 20)
    '                End If

    '            Catch ex As Exception
    '            End Try


    '            MyGraphics.DrawString(sortSplitText, DocTypeFont1, Brushes.Black, 700, 20)

    '            MyGraphics.DrawString("Con No", DocTypeFont3, Brushes.Black, 25, 100) 's


    '            MyGraphics.DrawString(consignmentNumber, DocTypeFont7, Brushes.Black, 25, 115) 'D
    '            MyGraphics.DrawString("Piece", DocTypeFont3, Brushes.Black, 25, 160) 's


    '            If wxml <> "" Then
    '                MyGraphics.DrawString(pieceNumber & " / " & totlabels, DocTypeFont4, Brushes.Black, 25, 180) 'd peace no
    '            Else
    '                MyGraphics.DrawString(pieceNumber & " / " & totalnumberofpieces, DocTypeFont4, Brushes.Black, 25, 180) 'd peace no
    '            End If

    '            MyGraphics.DrawString("Weight", DocTypeFont3, Brushes.Black, 180, 160) 's


    '            If weightDisplay = "yes" Then

    '                If wxml <> "" Then
    '                    MyGraphics.DrawString(wxmldoc.GetElementsByTagName("Weight")(labelindex).InnerText, DocTypeFont4, Brushes.Black, 180, 180) 'd
    '                Else
    '                    MyGraphics.DrawString(weight, DocTypeFont4, Brushes.Black, 180, 180) 'd
    '                End If

    '            ElseIf weightDisplay = "highlighted" Then
    '                MyGraphics.FillRectangle(myBrushC, 180, 180, 150, 50)

    '                If wxml <> "" Then
    '                    MyGraphics.DrawString(wxmldoc.GetElementsByTagName("Weight")(labelindex).InnerText, DocTypeFont4, Brushes.White, 180, 180) 'd
    '                Else
    '                    MyGraphics.DrawString(weight, DocTypeFont4, Brushes.White, 180, 180) 'd
    '                End If

    '            End If



    '            Dim myBrushS As New SolidBrush(Color.Black)
    '            Dim myBrush4 As New SolidBrush(Color.White)
    '            Dim myPens As New Pen(myBrush4, 2)
    '            MyGraphics.FillRectangle(myBrushS, 390, 100, 420, 150)

    '            MyGraphics.DrawString("service", DocTypeFont3, myBrush4, 390, 100) 's
    '            MyGraphics.DrawString(product, DocTypeFont4, myBrush4, 390, 115) 'D product
    '            MyGraphics.DrawString("Options", DocTypeFont3, myBrush4, 390, 160) 's

    '            'Try
    '            '    If Options = "" Then
    '            '        Options = dgopt
    '            '    End If
    '            'Catch ex As Exception

    '            'End Try
    '            MyGraphics.DrawString(Options, DocTypeFont7, myBrush4, 390, 180) 'd product

    '            MyGraphics.DrawLine(Pens.Black, 1, 250, 800, 250)

    '            MyGraphics.DrawString("Customer Reference", DocTypeFont3, Brushes.Black, 25, 260) 's
    '            '  MyGraphics.DrawString(pieceReference, DocTypeFont, Brushes.Black, 25, 280) 'D      customer_reference_number

    '            MyGraphics.DrawString(customer_reference_number, DocTypeFont, Brushes.Black, 25, 280)
    '            MyGraphics.DrawString("S/R Account No: " & AccoutnNumber, DocTypeFont, Brushes.Black, 25, 320) 'D
    '            MyGraphics.DrawLine(Pens.Black, 10, 343, 390, 343)
    '            MyGraphics.DrawLine(myPen, 390, 250, 390, 700) '---------------v line

    '            MyGraphics.DrawString("Origin", DocTypeFont3, Brushes.Black, 390, 260) 's
    '            MyGraphics.DrawString(originDepotCode, DocTypeFont8, Brushes.Black, 450, 260) 'D ORIGIN DEPOT
    '            MyGraphics.DrawString("Pickup date", DocTypeFont3, Brushes.Black, 600, 260) 's
    '            MyGraphics.DrawString(collectionDate, DocTypeFont3, Brushes.Black, 600, 280) 'd Collection Date
    '            MyGraphics.DrawString("-------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 320)
    '            '3rd row
    '            Dim px As Integer = 370
    '            MyGraphics.DrawString("Sender Address", DocTypeFont3, Brushes.Black, 25, 350) 'S
    '            If senderName <> "" Then
    '                MyGraphics.DrawString(senderName, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
    '                px = px + 20
    '            End If

    '            If S_addrLine1 <> "" Then
    '                MyGraphics.DrawString(S_addrLine1, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
    '                px = px + 20
    '            End If

    '            If S_addrLine2 <> "" Then
    '                MyGraphics.DrawString(S_addrLine2, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
    '                px = px + 20
    '            End If
    '            Try
    '                If S_town <> "" Then
    '                    MyGraphics.DrawString(S_town + " " + s_province + " " + s_postcode, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
    '                    px = px + 20
    '                End If
    '            Catch ex As Exception
    '            End Try
    '            If s_country <> "" Then
    '                MyGraphics.DrawString(s_country, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
    '                px = px + 20
    '            End If
    '            'MyGraphics.DrawString(senderName, DocTypeFont3, Brushes.Black, 30, 370) '----------old value is 80 instead of 30 @ column)
    '            'MyGraphics.DrawString(S_addrLine1, DocTypeFont3, Brushes.Black, 30, 390)
    '            'MyGraphics.DrawString(S_addrLine2, DocTypeFont3, Brushes.Black, 30, 420) 'd Sender Addtress
    '            'MyGraphics.DrawString(S_town + " " + s_province + " " + s_postcode, DocTypeFont3, Brushes.Black, 30, 440)
    '            'MyGraphics.DrawString(s_country, DocTypeFont3, Brushes.Black, 30, 460)
    '            ' MyGraphics.DrawString("--------------------------------------------------------------------", DocTypeFont, Brushes.Black, 10, 480)

    '            Dim pen As New Pen(Brushes.Black, 2)
    '            pen.DashStyle = Drawing2D.DashStyle.Dash


    '            MyGraphics.DrawLine(pen, 1, 485, 390, 485)
    '            MyGraphics.DrawString("Routing", DocTypeFont3, Brushes.Black, 390, 350) 's 
    '            ' GETTING ROUTING CODES LIST
    '            '++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
    '            Dim doc As New XmlDocument
    '            doc.LoadXml(transitxml.OuterXml)

    '            Dim root As XmlNode = doc.FirstChild
    '            Dim rootcodes() As String = Nothing

    '            If root.HasChildNodes Then
    '                Dim i As Integer
    '                Dim tindex As Integer = 0
    '                Dim sindex As Integer = 0
    '                For i = 0 To root.ChildNodes.Count - 1
    '                    ReDim Preserve rootcodes(i)
    '                    If root.ChildNodes(i).Name = "transitDepot" Then
    '                        Dim codexml As New XmlDocument
    '                        codexml.LoadXml(doc.GetElementsByTagName("transitDepot")(tindex).OuterXml)
    '                        tindex = tindex + 1
    '                        rootcodes(i) = codexml.GetElementsByTagName("depotCode")(0).InnerText

    '                    End If



    '                    If root.ChildNodes(i).Name = "sortDepot" Then
    '                        Dim codexml As New XmlDocument
    '                        codexml.LoadXml(doc.GetElementsByTagName("sortDepot")(sindex).OuterXml)
    '                        sindex = sindex + 1
    '                        Try
    '                            rootcodes(i) = codexml.GetElementsByTagName("depotCode")(0).InnerText & "-" & codexml.GetElementsByTagName("sortCellIndicator")(0).InnerXml
    '                        Catch ex As Exception
    '                            rootcodes(i) = codexml.GetElementsByTagName("depotCode")(0).InnerText '& "-" & codexml.GetElementsByTagName("sortCellIndicator")(0).InnerXml
    '                        End Try


    '                    End If



    '                Next i


    '                If rootcodes.Length > 0 Then
    '                    Dim yposition As Integer = 370

    '                    'MyGraphics.DrawString(actionDepot, DocTypeFont8, Brushes.Black, 450, yposition) 'D SORT CELL IND
    '                    'yposition = yposition + 50
    '                    For x As Integer = 0 To rootcodes.Length - 1
    '                        MyGraphics.DrawString(rootcodes(x), DocTypeFont8, Brushes.Black, 450, yposition) 'D TRANSIT DEPOTE
    '                        yposition = yposition + 50
    '                    Next
    '                End If
    '            End If




    '            '+++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

    '            'Try
    '            '    If transitdepotarray.Length > 0 Then
    '            '        Dim yposition As Integer = 370

    '            '        MyGraphics.DrawString(actionDepot, DocTypeFont8, Brushes.Black, 450, yposition) 'D SORT CELL IND
    '            '        yposition = yposition + 50
    '            '        For x As Integer = 0 To transitdepotarray.Length - 1
    '            '            MyGraphics.DrawString(transitdepotarray(x), DocTypeFont8, Brushes.Black, 450, yposition) 'D TRANSIT DEPOTE
    '            '            yposition = yposition + 50
    '            '        Next

    '            '        MyGraphics.DrawString(sortDepot, DocTypeFont8, Brushes.Black, 450, yposition) 'D SORT CELL IND
    '            '    End If

    '            'Catch ex As Exception
    '            '    Try
    '            '        MyGraphics.DrawString(transitDepot, DocTypeFont8, Brushes.Black, 450, 370) 'D TRANSIT DEPOTE
    '            '        MyGraphics.DrawString(actionDepot, DocTypeFont8, Brushes.Black, 450, 430) 'D SORT CELL IND
    '            '        MyGraphics.DrawString(sortDepot, DocTypeFont8, Brushes.Black, 450, 470) 'D SORT CELL IND
    '            '    Catch ex1 As Exception
    '            '    End Try
    '            'End Try


    '            Dim deliveryfont As New Font("Arial", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

    '            px = 520
    '            MyGraphics.DrawString("Delivery Address", deliveryfont, Brushes.Black, 25, 500) 'S
    '            If DeliveryName <> "" Then
    '                MyGraphics.DrawString(DeliveryName, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
    '                px = px + 20
    '            End If

    '            If D_addrLine1 <> "" Then
    '                MyGraphics.DrawString(D_addrLine1, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
    '                px = px + 20
    '            End If


    '            If d_addrLine2 <> "" Then
    '                MyGraphics.DrawString(d_addrLine2, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
    '                px = px + 20
    '            End If

    '            Try
    '                If d_town <> "" Then
    '                    MyGraphics.DrawString(d_town + " " + d_province + " " + d_postcode, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
    '                    px = px + 20
    '                End If
    '            Catch ex As Exception
    '            End Try

    '            If d_country <> "" Then
    '                MyGraphics.DrawString(d_country, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
    '                px = px + 20
    '            End If

    '            'MyGraphics.DrawString(DeliveryName, deliveryfont, Brushes.Black, 30, 520) 'd Sender Addtress
    '            'MyGraphics.DrawString(D_addrLine1, deliveryfont, Brushes.Black, 30, 540)
    '            'MyGraphics.DrawString(d_addrLine2, deliveryfont, Brushes.Black, 30, 560)
    '            'MyGraphics.DrawString(d_town + " " + d_province + " " + d_postcode, deliveryfont, Brushes.Black, 30, 580)
    '            'MyGraphics.DrawString(d_country, deliveryfont, Brushes.Black, 30, 600)

    '            MyGraphics.DrawLine(Pens.Black, 1, 630, 380, 630) 'H LINE
    '            MyGraphics.DrawString("--------------------------------------------------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 550)
    '            MyGraphics.DrawString("Sort", DocTypeFont, Brushes.Black, 390, 570) 's AirPortsort code
    '            MyGraphics.DrawString("--------------------------------------------------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 610)
    '            MyGraphics.DrawString(sortLocationCode, DocTypeFont9, Brushes.Black, 430, 560) 'D SORT CELL IND



    '            MyGraphics.DrawString("Postcode/", DocTypeFont3, Brushes.Black, 25, 630)
    '            MyGraphics.DrawString("Clustercode", DocTypeFont3, Brushes.Black, 25, 650)

    '            'Dim myRect1 As New SolidBrush(Color.Black)
    '            'Dim myPen1 As New Pen(myRect1, 2)
    '            'MyGraphics.FillRectangle(myPen1, 200, 630, 50, 100)

    '            Dim myBrush1 As New SolidBrush(Color.Black)
    '            Dim myBrush2 As New SolidBrush(Color.White)
    '            Dim myPen1 As New Pen(myBrush2, 2)
    '            MyGraphics.FillRectangle(myBrush1, 200, 630, 188, 80)

    '            MyGraphics.DrawString(strClusterCode, DocTypeFont8, myBrush2, 200, 630)

    '            MyGraphics.DrawString("Dest", DocTypeFont3, Brushes.Black, 390, 650) 's
    '            MyGraphics.DrawString("Depot", DocTypeFont3, Brushes.Black, 390, 670) 's
    '            'MyGraphics.DrawString(DepotCode + "-" + dueDayOfMonth, DocTypeFont10, Brushes.Black, 470, 650) 'd  destinationDepot
    '            MyGraphics.DrawString(destinationDepot, DocTypeFont10, Brushes.Black, 470, 650)
    '            MyGraphics.DrawLine(Pens.Black, 1, 710, 800, 710) 'H LINE

    '            Dim obj As Code128Code = Nothing

    '            '/////BAR CODE IMAGE //////////////////
    '            Dim imgPONO As New System.Drawing.Bitmap(1, 1)
    '            imgPONO = DirectCast(Code128Rendering.MakeBarcodeImage(barcode(labelindex), 2, True), System.Drawing.Bitmap)

    '            Dim b As New BarcodeLib.Barcode.Linear.Linear

    '            b.Data = barcode(labelindex)
    '            b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
    '            b.BarWidth = 3
    '            b.BarHeight = 200
    '            b.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point)

    '            Dim imgPONO1 As New System.Drawing.Bitmap(1, 1)
    '            imgPONO1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcode(labelindex), 2, True), System.Drawing.Bitmap)
    '            If wxml <> "" Then

    '                Dim b1 As New BarcodeLib.Barcode.Linear.Linear

    '                b1.Data = barcode(labelindex)
    '                b1.BarWidth = 3
    '                b1.BarHeight = 200
    '                b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
    '                b1.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point)

    '                MyGraphics.DrawImage(b1.drawBarcode(), 80, 800)
    '                'MyGraphics.DrawImage(imgPONO1, 50, 730, imgPONO1.Width, imgPONO1.Height * 2)
    '                'MyGraphics.DrawString(barcode(labelindex), DocTypeFont11, Brushes.Black, 250, 740 + (imgPONO1.Height * 2)) 'd

    '            Else
    '                MyGraphics.DrawImage(b.drawBarcode(), 80, 800)
    '                'MyGraphics.DrawImage(imgPONO, 20, 730, imgPONO.Width, imgPONO.Height * 2)
    '                'MyGraphics.DrawString(barcode(labelindex), DocTypeFont11, Brushes.Black, 250, 740 + (imgPONO1.Height * 2)) 'd

    '            End If


    '            '' addding doc tab

    '            Try


    '                ' MyGraphics.DrawLine(Pens.Black, 1, 880, 800, 880)

    '                Dim cxml As New XmlDocument
    '                cxml.LoadXml(configxml)
    '                Dim barcodevalue As String = cxml.GetElementsByTagName("HU")(labelindex).InnerText
    '                Dim img1 As System.Drawing.Bitmap = Nothing
    '                Dim bvalue As String = barcodevalue.Replace("(", "")
    '                bvalue = bvalue.Replace(")", "")
    '                bvalue = bvalue.Replace(" ", "")
    '                Try
    '                    labellength = cxml.GetElementsByTagName("LabelLength")(labelindex).InnerText
    '                Catch ex As Exception

    '                End Try
    '                img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
    '                MyGraphics.DrawImage(img1, 200, 1080, 400, 70)
    '                MyGraphics.DrawString(barcodevalue, barcodetextfomnt, New SolidBrush(Color.Black), 300, 1150)
    '                'labellength = labellength + 70

    '            Catch ex As Exception

    '            End Try
    '            Try
    '                MyGraphics.DrawString(reference1, barcodetextfomnt, New SolidBrush(Color.Black), 30, 1060)
    '                MyGraphics.DrawString(reference2, barcodetextfomnt, New SolidBrush(Color.Black), 30, 1100)
    '            Catch ex As Exception
    '            End Try
    '            Dim imgzip As System.Drawing.Bitmap = Nothing

    '            Dim strExportFile As String = labelpath & consignmentNumber & "-" & labelindex + 1 & ".JPEG"

    '            Try
    '                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    '                objWriter.WriteLine("Label Path is : " & strExportFile)
    '                objWriter.Close()
    '            Catch ex As Exception

    '            End Try
    '            Try
    '                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

    '                MyGraphics.Flush()
    '            Catch ex As Exception
    '                Try
    '                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    '                    objWriter.WriteLine("Label save exception  : " & ex.Message)
    '                    objWriter.Close()
    '                Catch ex1 As Exception

    '                End Try
    '            End Try
    '            Try
    '                Try
    '                    bmpImage.Dispose()
    '                Catch ex As Exception

    '                End Try

    '                printstr = strExportFile

    '                If Not sPrinterID Is Nothing Then

    '                    carrier = "WACKERLTL"
    '                    carrier = "TNTDOC"
    '                    Try
    '                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
    '                        PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
    '                        PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
    '                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
    '                        '   PrintDocument2.PrinterSettings.PrinterName = "ZDesigner LP 2844-Z"

    '                        Try
    '                            If globalprinter <> "" Then
    '                                PrintDocument2.PrinterSettings.PrinterName = globalprinter
    '                            Else
    '                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
    '                            End If
    '                        Catch ex As Exception

    '                        End Try


    '                        Try
    '                            If xcons_number <> "1234556" Then
    '                                PrintDocument2.Print()
    '                            End If
    '                        Catch ex As Exception

    '                        End Try



    '                        'If File.Exists(printstr) Then
    '                        '    File.Delete(printstr)
    '                        'End If
    '                    Catch ex As Exception
    '                        If xcons_number <> "1234556" Then
    '                            PrintDocument2.Print()
    '                        End If
    '                    End Try
    '                End If


    '            Catch ex As Exception
    '                If xcons_number <> "1234556" Then
    '                    PrintDocument2.Print()
    '                End If
    '            End Try


    '        Next
    '    Catch ex As Exception
    '        Try
    '            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
    '            objWriter.WriteLine("Label properties read  exception  : " & ex.Message)
    '            objWriter.Close()
    '        Catch ex1 As Exception

    '        End Try ''
    '    End Try

    '    Try
    '        '  PrintIPLLabels()
    '    Catch ex As Exception

    '    End Try
    '    Return ""
    'End Function



    Public Function preparelabels(ByVal sxml As String)
        Dim pieceCount As String = "1"

        Try

            ''  barcodeweight = weig
            Myxmldoc.LoadXml(sxml)

            Try
                transitxml.LoadXml(Myxmldoc.GetElementsByTagName("transitDepots")(0).OuterXml)
            Catch ex As Exception

            End Try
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
                d_Contact = Myxmldoc.GetElementsByTagName("dcontact")(1).InnerText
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

                Try

                    ReDim Preserve transitdepotarray(Myxmldoc.GetElementsByTagName("transitDepot").Count - 1)


                    For t As Integer = 0 To Myxmldoc.GetElementsByTagName("transitDepot").Count - 1
                        transitdepotarray(t) = Myxmldoc.GetElementsByTagName("transitDepot")(t).InnerText
                    Next
                Catch ex As Exception

                End Try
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

                iplstr = iplstr & "<STX>H54;o450,255;f3;h40;w60;c25,0;r0;b3;d3," & strClusterCode & ";<ETX>" & vbCrLf  ' Postal Code or Clustoer Code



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
                iplstr = iplstr & "<STX><ESC>F50<LF>" & actionDepot & "<ETX>" & vbCrLf
                iplstr = iplstr & "<STX><ESC>F51<LF>" & sortDepot & "<ETX>" & vbCrLf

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
                '  barcode = Myxmldoc.GetElementsByTagName("barcode")(0).InnerText
            Catch ex As Exception
            End Try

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





'Imports System.Net
'Imports System.IO
'Imports System.Text
'Imports System.Xml
'Imports System.Drawing
'Imports GenCode128
'Imports System.Windows.Forms

'Public Class TNTLabelGenerator


'    Public reference1 As String = ""
'    Public reference2 As String = ""
'    Dim sPrinterID As String = "ECSSHIP"
'    Dim marketDisplay As String = ""
'    Dim marketrenderInstructions As String = ""
'    Public configxml As String = ""
'    Dim transportDisplay As String = ""
'    Dim transportrenderInstructions As String = ""


'    Dim freeCirculationDisplay As String = ""
'    Dim freerenderInstructions As String = ""


'    Dim totalnumberofpieces As String = "1"


'    Dim sortSplitText As String = ""
'    Dim consignmentNumber As String = ""
'    Dim product As String = ""
'    Dim pieceNumber As String = ""
'    Dim weight As String = ""
'    Dim weightDisplay As String = ""
'    Dim Options As String = ""
'    Dim pieceReference As String = ""
'    Dim AccoutnNumber As String = ""
'    Dim collectionDate As String = ""
'    Dim originDepot As String = ""
'    Dim transitDepot As String = ""
'    Dim transitdepotarray() As String = Nothing
'    Dim sortDepot As String = ""
'    Dim actionDepot As String = ""
'    Dim sortLocationCode As String = ""
'    Dim clusterCode As String = ""
'    Dim destinationDepot As String = ""
'    Dim barcode() As String
'    Dim originDepotCode As String = ""
'    Dim senderName As String = ""
'    Dim S_addrLine1 As String = ""
'    Dim S_addrLine2 As String = ""
'    Dim S_town As String = ""
'    Dim s_province As String = ""
'    Dim s_postcode As String = ""
'    Dim s_country As String = ""
'    Dim DeliveryName As String = ""
'    Dim D_addrLine1 As String = ""
'    Dim d_addrLine2 As String = ""
'    Dim d_town As String = ""
'    Dim d_province As String = ""
'    Dim d_postcode As String = ""
'    Dim d_country As String = ""
'    Dim strClusterCode As String = ""
'    Dim DepotCode As String = ""
'    Dim dueDayOfMonth As String = ""
'    Dim Myxmldoc As New Xml.XmlDocument
'    Dim user As String = ""
'    Dim password As String = ""

'    Dim customer_reference_number As String = ""
'    Dim labelresponse As String = ""

'    Public dgopt As String = ""

'    Dim xcons_number As String = ""
'    Public Function processLabelRequest(ByVal sxml As String, ByVal cons_number As String, ByVal proxyaddress As String, ByVal pno As Integer, ByVal printerid As String, ByVal dgoption As String, ByVal wxml As String) As String

'        Try
'            xcons_number = cons_number
'        Catch ex As Exception

'        End Try
'        Try
'            dgopt = dgoption

'        Catch ex As Exception
'        End Try
'        Try

'            If dgoption = "EU CLEARANCE" Then
'                dgoption = "SL"
'            End If
'        Catch ex As Exception

'        End Try
'        Dim xmldoc As New XmlDocument
'        xmldoc.LoadXml(sxml)
'        Try
'            sPrinterID = printerid
'        Catch ex As Exception

'        End Try
'        user = xmldoc.GetElementsByTagName("COMPANY")(0).InnerText
'        password = xmldoc.GetElementsByTagName("PASSWORD")(0).InnerText

'        Dim lxml As String = ""
'        Try
'            lxml = "<?xml version='1.0' encoding='ISO-8859-1' standalone='no'?>" & vbCrLf
'            lxml = lxml & "<labelRequest>" & vbCrLf
'            lxml = lxml & "<consignment key='" & xmldoc.GetElementsByTagName("CONREF")(0).InnerText & "'>" & vbCrLf
'            lxml = lxml & "<consignmentIdentity>" & vbCrLf
'            lxml = lxml & "<consignmentNumber>" & cons_number & "</consignmentNumber>" & vbCrLf
'            lxml = lxml & "<customerReference>" & xmldoc.GetElementsByTagName("CONREF")(0).InnerText & "</customerReference>" & vbCrLf
'            Try
'                customer_reference_number = xmldoc.GetElementsByTagName("CUSTOMERREF")(0).InnerText
'            Catch ex As Exception
'            End Try
'            lxml = lxml & "</consignmentIdentity>" & vbCrLf


'            Dim month As String = ""
'            Dim day As String = ""


'            If Now.Month < 10 Then
'                month = "0" & Now.Month
'            Else
'                month = "" & Now.Month
'            End If

'            If Now.Day < 10 Then
'                day = "0" & Now.Day
'            Else
'                day = "" & Now.Day
'            End If
'            Dim ldate As String = Now.Year & "-" & month & "-" & day

'            'Try
'            '    Dim sdate As String = xmldoc.GetElementsByTagName("SHIPDATE")(0).InnerText & vbCrLf
'            '    Dim s() As String = sdate.Split("\")
'            '    If s(1).Trim.Length = 0 Then
'            '        s(1) = "0" & s(1)
'            '    End If

'            '    If s(0).Trim.Length = 0 Then
'            '        s(0) = "0" & s(0)
'            '    End If

'            '    ldate = s(2) & "-" & s(1) & "-" & s(0)



'            'Catch ex As Exception

'            'End Try
'            lxml = lxml & "<collectionDateTime>" & ldate & "T13:00:00</collectionDateTime>" & vbCrLf
'            lxml = lxml & "<sender>" & vbCrLf
'            lxml = lxml & "<name>" & xmldoc.GetElementsByTagName("COMPANYNAME")(0).InnerText & "</name>" & vbCrLf
'            lxml = lxml & "<addressLine1>" & xmldoc.GetElementsByTagName("STREETADDRESS1")(0).InnerText & "</addressLine1>" & vbCrLf
'            Try
'                lxml = lxml & "<addressLine2>" & xmldoc.GetElementsByTagName("STREETADDRESS2")(0).InnerText & "</addressLine2>" & vbCrLf
'            Catch ex As Exception
'            End Try
'            Try
'                lxml = lxml & "<addressLine3>" & xmldoc.GetElementsByTagName("STREETADDRESS3")(0).InnerText & "</addressLine3>" & vbCrLf
'            Catch ex As Exception
'            End Try

'            lxml = lxml & "<town>" & xmldoc.GetElementsByTagName("CITY")(0).InnerText & "</town>" & vbCrLf
'            lxml = lxml & "<exactMatch>Y</exactMatch>" & vbCrLf
'            Try
'                lxml = lxml & "<province>" & xmldoc.GetElementsByTagName("PROVINCE")(0).InnerText & "</province>" & vbCrLf
'            Catch ex As Exception
'            End Try

'            lxml = lxml & "<postcode>" & xmldoc.GetElementsByTagName("POSTCODE")(0).InnerText & "</postcode>" & vbCrLf
'            lxml = lxml & "<country>" & xmldoc.GetElementsByTagName("COUNTRY")(0).InnerText & "</country>" & vbCrLf
'            lxml = lxml & "</sender>" & vbCrLf

'            lxml = lxml & "<delivery>" & vbCrLf

'            Dim dxml As String = "<?xml version='1.0' encoding='ISO-8859-1' standalone='no'?>"


'            Try
'                dxml = dxml & "<A>" & xmldoc.GetElementsByTagName("DELIVERY")(0).InnerXml & "</A>"

'            Catch ex As Exception
'                dxml = dxml & "<A>" & xmldoc.GetElementsByTagName("RECEIVER")(0).InnerXml & "</A>"

'            End Try

'            Dim dxmldoc As New XmlDocument
'            dxmldoc.LoadXml(dxml)

'            lxml = lxml & "<name>" & dxmldoc.GetElementsByTagName("COMPANYNAME")(0).InnerText & "</name>" & vbCrLf
'            lxml = lxml & "<addressLine1>" & dxmldoc.GetElementsByTagName("STREETADDRESS1")(0).InnerText & "</addressLine1>" & vbCrLf
'            Try
'                lxml = lxml & "<addressLine2>" & dxmldoc.GetElementsByTagName("STREETADDRESS2")(0).InnerText & "</addressLine2>" & vbCrLf
'            Catch ex As Exception
'            End Try
'            lxml = lxml & "<town>" & dxmldoc.GetElementsByTagName("CITY")(0).InnerText & "</town>" & vbCrLf
'            lxml = lxml & "<exactMatch>Y</exactMatch>" & vbCrLf
'            Try
'                lxml = lxml & "<province>" & dxmldoc.GetElementsByTagName("PROVINCE")(0).InnerText & "</province>" & vbCrLf
'            Catch ex As Exception
'            End Try

'            lxml = lxml & "<postcode>" & dxmldoc.GetElementsByTagName("POSTCODE")(0).InnerText & "</postcode>" & vbCrLf
'            lxml = lxml & "<country>" & dxmldoc.GetElementsByTagName("COUNTRY")(0).InnerText & "</country>" & vbCrLf
'            lxml = lxml & "</delivery>" & vbCrLf

'            lxml = lxml & "<product>" & vbCrLf
'            Dim linebcode As String = "1"

'            Try

'                If xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "9" Or xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "09" Then
'                    linebcode = "1"
'                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "10" Then
'                    linebcode = "1"
'                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "12" Then
'                    linebcode = "1"
'                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "15" Then
'                    linebcode = "1"
'                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "48N" Then
'                    linebcode = "2"
'                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "412" Then
'                    linebcode = "2"
'                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "09N" Then
'                    linebcode = "2"
'                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "10N" Then
'                    linebcode = "2"
'                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "12N" Then
'                    linebcode = "2"
'                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "15N" Then
'                    linebcode = "2"
'                ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "76" Then
'                    linebcode = "1"
'                End If

'            Catch ex As Exception

'            End Try

'            Try
'                linebcode = xmldoc.GetElementsByTagName("lineOfBusiness")(0).InnerText
'            Catch ex As Exception
'            End Try

'            lxml = lxml & "<lineOfBusiness>" & linebcode & "</lineOfBusiness>" & vbCrLf
'            Try
'                lxml = lxml & "<groupId>" & xmldoc.GetElementsByTagName("groupId")(0).InnerText & "</groupId>" & vbCrLf
'            Catch ex As Exception
'                lxml = lxml & "<groupId>0</groupId>" & vbCrLf
'            End Try

'            Try
'                lxml = lxml & "<subGroupId>" & xmldoc.GetElementsByTagName("subGroupId")(0).InnerText & "</subGroupId>" & vbCrLf
'            Catch ex As Exception
'                lxml = lxml & "<subGroupId>0</subGroupId>" & vbCrLf
'            End Try


'            Dim idcount As Integer = 0
'            Try
'                idcount = xmldoc.GetElementsByTagName("id").Count
'            Catch ex As Exception
'            End Try
'            Try
'                If idcount <> 0 Then
'                    lxml = lxml & "<id>" & xmldoc.GetElementsByTagName("id")(0).InnerText & "</id>" & vbCrLf
'                Else
'                    If xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "9" Or xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "09" Then
'                        lxml = lxml & "<id>EX09</id>" & vbCrLf
'                    ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "10" Then
'                        lxml = lxml & "<id>EX10</id>" & vbCrLf
'                    ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "12" Then
'                        lxml = lxml & "<id>EX12</id>" & vbCrLf
'                    ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "15" Then
'                        lxml = lxml & "<id>EX</id>" & vbCrLf
'                    ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "48N" Then
'                        lxml = lxml & "<id>EC</id>" & vbCrLf
'                    ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "412" Then
'                        lxml = lxml & "<id>EC12</id>" & vbCrLf
'                    ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "09N" Then
'                        lxml = lxml & "<id>EX09</id>" & vbCrLf
'                    ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "10N" Then
'                        lxml = lxml & "<id>EX10</id>" & vbCrLf
'                    ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "12N" Then
'                        lxml = lxml & "<id>EX12</id>" & vbCrLf
'                    ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "15N" Then
'                        lxml = lxml & "<id>EX</id>" & vbCrLf
'                    ElseIf xmldoc.GetElementsByTagName("SERVICE")(0).InnerText = "76" Then
'                        lxml = lxml & "<id>REX</id>" & vbCrLf
'                    End If
'                End If


'            Catch ex As Exception
'                lxml = lxml & "<id>EX</id>" & vbCrLf
'            End Try



'            lxml = lxml & "<type>" & xmldoc.GetElementsByTagName("CONTYPE")(0).InnerText & "</type>" & vbCrLf

'            Try
'                If dgoption <> "" Then
'                    lxml = lxml & "<option>" & dgoption & "</option>" & vbCrLf
'                End If

'            Catch ex As Exception

'            End Try

'            lxml = lxml & "</product>" & vbCrLf

'            lxml = lxml & "<account>" & vbCrLf
'            lxml = lxml & "<accountNumber>" & xmldoc.GetElementsByTagName("ACCOUNT")(0).InnerText & "</accountNumber>" & vbCrLf
'            lxml = lxml & "<accountCountry>" & xmldoc.GetElementsByTagName("COUNTRY")(0).InnerText & "</accountCountry>" & vbCrLf
'            lxml = lxml & "</account>" & vbCrLf

'            lxml = lxml & "<totalNumberOfPieces>" & xmldoc.GetElementsByTagName("PACKAGE").Count & "</totalNumberOfPieces>" & vbCrLf

'            For packindex As Integer = 0 To xmldoc.GetElementsByTagName("PACKAGE").Count - 1
'                lxml = lxml & "<pieceLine>" & vbCrLf
'                lxml = lxml & "<identifier>" & packindex + 1 & "</identifier>" & vbCrLf
'                Try
'                    lxml = lxml & "<goodsDescription>" & xmldoc.GetElementsByTagName("DESCRIPTION")(0).InnerText & "</goodsDescription>" & vbCrLf
'                Catch ex As Exception
'                    lxml = lxml & "<goodsDescription>INTERMEC PRODUCTS</goodsDescription>" & vbCrLf
'                End Try


'                lxml = lxml & "<pieceMeasurements>" & vbCrLf
'                lxml = lxml & "<length>" & xmldoc.GetElementsByTagName("LENGTH")(packindex).InnerText & "</length>" & vbCrLf
'                lxml = lxml & "<width>" & xmldoc.GetElementsByTagName("WIDTH")(packindex).InnerText & "</width>" & vbCrLf
'                lxml = lxml & "<height>" & xmldoc.GetElementsByTagName("HEIGHT")(packindex).InnerText & "</height>" & vbCrLf
'                lxml = lxml & "<weight>" & xmldoc.GetElementsByTagName("WEIGHT")(packindex).InnerText & "</weight>" & vbCrLf
'                lxml = lxml & "</pieceMeasurements>" & vbCrLf

'                lxml = lxml & "<pieces>" & vbCrLf
'                lxml = lxml & "<sequenceNumbers>" & packindex + 1 & "</sequenceNumbers>" & vbCrLf
'                lxml = lxml & "<pieceReference>" & xmldoc.GetElementsByTagName("CONREF")(0).InnerText & "</pieceReference>" & vbCrLf
'                lxml = lxml & "</pieces>" & vbCrLf

'                lxml = lxml & "</pieceLine>" & vbCrLf
'            Next

'            lxml = lxml & "</consignment>" & vbCrLf
'            lxml = lxml & "</labelRequest>" & vbCrLf
'            Try
'                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                objWriter.WriteLine(" '((((((((((((((((  LABEL REQUEST FILE  )))))))))))))))))))))))")
'                objWriter.WriteLine(lxml)
'                objWriter.Close()
'            Catch ex1 As Exception
'            End Try
'            Dim labelresponsexml As String = sxmlTNTWebRequest("https://express.tnt.com/expresslabel/documentation/getlabel", lxml, proxyaddress, pno)



'            Try
'                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                objWriter.WriteLine("Label Response IS : " & labelresponsexml)
'                objWriter.Close()
'            Catch ex As Exception

'            End Try
'            '''  MsgBox("labelresponsexml is : " & labelresponsexml)
'            If labelresponsexml <> "" Or labelresponsexml <> Nothing Then
'                Try
'                    labelresponse = labelresponsexml
'                Catch ex As Exception

'                End Try
'                Try
'                    Dim labelxml As New XmlDocument
'                    labelxml.LoadXml(labelresponsexml)

'                    If labelxml.GetElementsByTagName("errorDescription").Count > 0 Then
'                        Return labelxml.GetElementsByTagName("errorDescription")(0).InnerText
'                    Else

'                        Try
'                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                            objWriter.WriteLine("ASSIGN PROPERTIES FOR LABEL")
'                            objWriter.Close()
'                        Catch ex1 As Exception

'                        End Try
'                        preparelabels(labelresponsexml)


'                        Try
'                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                            objWriter.WriteLine("LABEL CREATION STARTED")
'                            objWriter.Close()
'                        Catch ex1 As Exception

'                        End Try
'                        printLabels(wxml)
'                        'PrintIPLLabels()
'                        Return ""
'                    End If
'                Catch ex As Exception
'                    Try
'                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                        objWriter.WriteLine("Label Response parsing error: " & ex.Message)
'                        objWriter.Close()
'                    Catch ex1 As Exception

'                    End Try
'                End Try






'            End If


'        Catch ex As Exception
'            MsgBox("Exception @ process Label gen " & ex.Message)
'        End Try
'        Return ""
'    End Function



'    Public Function printLabels(ByVal wxml As String)

'        Try

'            Dim wxmldoc As New XmlDocument
'            Dim totlabels As Integer = 1
'            If wxml <> "" Then
'                wxmldoc.LoadXml(wxml)
'                totlabels = wxmldoc.GetElementsByTagName("Weight").Count
'            Else
'                totlabels = totalnumberofpieces
'            End If



'            Try
'                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                objWriter.WriteLine("TOTAL NUMBER OF PIECES: " & totalnumberofpieces)
'                objWriter.Close()
'            Catch ex As Exception

'            End Try
'            For labelindex As Integer = 0 To totlabels - 1
'                'For labelindex As Integer = 0 To totalnumberofpieces - 1
'                Dim bmpImage As System.Drawing.Bitmap
'                bmpImage = New System.Drawing.Bitmap(1, 1)

'                If wxml <> "" Then
'                    weight = wxmldoc.GetElementsByTagName("Weight")(labelindex).InnerText
'                    pieceNumber = labelindex + 1 'Myxmldoc.GetElementsByTagName("pieceNumber")(labelindex).InnerText

'                Else
'                    weight = Myxmldoc.GetElementsByTagName("weightDisplay")(labelindex).InnerText
'                    pieceNumber = Myxmldoc.GetElementsByTagName("pieceNumber")(labelindex).InnerText

'                End If
'                Dim DocTypeFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

'                Dim DocTypeFont1 As New Font("Arial", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
'                Dim DocTypeFont2 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
'                Dim DocTypeFont3 As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

'                Dim barcodetextfomnt As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

'                Dim DocTypeFont4 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
'                Dim DocTypeFont5 As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
'                Dim DocTypeFont6 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
'                Dim DocTypeFont7 As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
'                Dim DocTypeFont8 As New Font("Arial", 32, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
'                Dim DocTypeFont9 As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
'                Dim DocTypeFont10 As New Font("Arial", 44, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
'                Dim DocTypeFont11 As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
'                Dim MySmallFontBold As New Font("Calibri", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

'                'Dim DocTypeFont1 As New Font("Arial", 50, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
'                'Dim DocTypeFont2 As New Font("Arial", 48, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
'                'Dim DocTypeFont3 As New Font("Arial", 16, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

'                'Dim DocTypeFont4 As New Font("Arial", 28, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
'                'Dim DocTypeFont5 As New Font("Arial", 36, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
'                'Dim DocTypeFont6 As New Font("Arial", 28, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
'                'Dim DocTypeFont7 As New Font("Arial", 24, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
'                'Dim DocTypeFont8 As New Font("Arial", 32, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
'                'Dim DocTypeFont9 As New Font("Arial", 48, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
'                'Dim DocTypeFont10 As New Font("Arial", 44, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
'                'Dim DocTypeFont11 As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)


'                'Dim MySmallFontBold As New Font("Calibri", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
'                Try
'                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                    objWriter.WriteLine("Label fonts created")
'                    objWriter.Close()
'                Catch ex As Exception

'                End Try
'                Dim MyGraphics As Graphics = Nothing
'                MyGraphics = Graphics.FromImage(bmpImage)

'                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1200))

'                '    bmpImage = New Bitmap(bmpImage, New Size(1600, 1200))
'                MyGraphics = Graphics.FromImage(bmpImage)
'                MyGraphics.Clear(Color.White)
'                Dim myBrushC As New SolidBrush(Color.Black)
'                Dim myBrush3 As New SolidBrush(Color.White)
'                Dim myPenc As New Pen(myBrush3, 2)
'                Dim myBrush As New SolidBrush(Color.Black)
'                Dim myPen As New Pen(myBrush, 2)
'                '' MyGraphics.DrawRectangle(Pens.Black, 1, 1, 800, 950)

'                MyGraphics.DrawLine(myPen, 210, 1, 210, 100)   '***stright line
'                MyGraphics.DrawLine(Pens.Black, 1, 100, 800, 100)


'                MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.Black, 320, 15)

'                If marketrenderInstructions = "yes" Then
'                    MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.Black, 320, 15)
'                ElseIf marketrenderInstructions = "highlighted" Then
'                    MyGraphics.FillRectangle(myBrushC, 310, 10, 90, 50)
'                    MyGraphics.DrawString(marketDisplay, DocTypeFont4, Brushes.White, 320, 15)
'                End If


'                MyGraphics.DrawString("/", DocTypeFont4, Brushes.Black, 400, 15)



'                If transportrenderInstructions = "yes" Then
'                    MyGraphics.DrawString(transportDisplay, DocTypeFont4, Brushes.Black, 420, 15)
'                ElseIf transportrenderInstructions = "highlighted" Then
'                    MyGraphics.FillRectangle(myBrushC, 420, 10, 130, 50)
'                    MyGraphics.DrawString(transportDisplay, DocTypeFont4, Brushes.White, 430, 15)
'                End If







'                Dim bmpImageLogo As System.Drawing.Bitmap
'                bmpImageLogo = New System.Drawing.Bitmap(1, 1)

'                bmpImageLogo = System.Drawing.Bitmap.FromFile(Application.StartupPath & "\TNTLOGO.JPG")

'                MyGraphics.DrawImage(bmpImageLogo, 40, 20, 120, 65)

'                'C in Rectangle box

'                Try

'                    If freerenderInstructions = "yes" Then
'                        ' MyGraphics.DrawRectangle(Pens.White, 5, 500, 20, 20)
'                        MyGraphics.FillRectangle(myBrush3, 580, 10, 100, 100)
'                        MyGraphics.DrawString(freeCirculationDisplay, DocTypeFont1, myBrushC, 580, 20)
'                    ElseIf freerenderInstructions = "highlighted" Then
'                        MyGraphics.FillRectangle(myBrushC, 580, 10, 100, 100)
'                        MyGraphics.DrawString(freeCirculationDisplay, DocTypeFont1, myBrush3, 580, 20)
'                    End If

'                Catch ex As Exception
'                End Try


'                MyGraphics.DrawString(sortSplitText, DocTypeFont1, Brushes.Black, 700, 20)

'                MyGraphics.DrawString("Con No", DocTypeFont3, Brushes.Black, 25, 100) 's


'                MyGraphics.DrawString(consignmentNumber, DocTypeFont7, Brushes.Black, 25, 115) 'D
'                MyGraphics.DrawString("Piece", DocTypeFont3, Brushes.Black, 25, 160) 's


'                If wxml <> "" Then
'                    MyGraphics.DrawString(pieceNumber & " / " & totlabels, DocTypeFont4, Brushes.Black, 25, 180) 'd peace no
'                Else
'                    MyGraphics.DrawString(pieceNumber & " / " & totalnumberofpieces, DocTypeFont4, Brushes.Black, 25, 180) 'd peace no
'                End If

'                MyGraphics.DrawString("Weight", DocTypeFont3, Brushes.Black, 180, 160) 's


'                If weightDisplay = "yes" Then

'                    If wxml <> "" Then
'                        MyGraphics.DrawString(wxmldoc.GetElementsByTagName("Weight")(labelindex).InnerText, DocTypeFont4, Brushes.Black, 180, 180) 'd
'                    Else
'                        MyGraphics.DrawString(weight, DocTypeFont4, Brushes.Black, 180, 180) 'd
'                    End If

'                ElseIf weightDisplay = "highlighted" Then
'                    MyGraphics.FillRectangle(myBrushC, 180, 180, 150, 50)

'                    If wxml <> "" Then
'                        MyGraphics.DrawString(wxmldoc.GetElementsByTagName("Weight")(labelindex).InnerText, DocTypeFont4, Brushes.White, 180, 180) 'd
'                    Else
'                        MyGraphics.DrawString(weight, DocTypeFont4, Brushes.White, 180, 180) 'd
'                    End If

'                End If



'                Dim myBrushS As New SolidBrush(Color.Black)
'                Dim myBrush4 As New SolidBrush(Color.White)
'                Dim myPens As New Pen(myBrush4, 2)
'                MyGraphics.FillRectangle(myBrushS, 390, 100, 420, 150)

'                MyGraphics.DrawString("service", DocTypeFont3, myBrush4, 390, 100) 's
'                MyGraphics.DrawString(product, DocTypeFont4, myBrush4, 390, 115) 'D product
'                MyGraphics.DrawString("Options", DocTypeFont3, myBrush4, 390, 160) 's

'                'Try
'                '    If Options = "" Then
'                '        Options = dgopt
'                '    End If
'                'Catch ex As Exception

'                'End Try
'                MyGraphics.DrawString(Options, DocTypeFont7, myBrush4, 390, 180) 'd product

'                MyGraphics.DrawLine(Pens.Black, 1, 250, 800, 250)

'                MyGraphics.DrawString("Customer Reference", DocTypeFont3, Brushes.Black, 25, 260) 's
'                '  MyGraphics.DrawString(pieceReference, DocTypeFont, Brushes.Black, 25, 280) 'D      customer_reference_number

'                MyGraphics.DrawString(customer_reference_number, DocTypeFont, Brushes.Black, 25, 280)
'                MyGraphics.DrawString("S/R Account No: " & AccoutnNumber, DocTypeFont, Brushes.Black, 25, 320) 'D
'                MyGraphics.DrawLine(Pens.Black, 10, 343, 390, 343)
'                MyGraphics.DrawLine(myPen, 390, 250, 390, 700) '---------------v line

'                MyGraphics.DrawString("Origin", DocTypeFont3, Brushes.Black, 390, 260) 's
'                MyGraphics.DrawString(originDepotCode, DocTypeFont8, Brushes.Black, 450, 260) 'D ORIGIN DEPOT
'                MyGraphics.DrawString("Pickup date", DocTypeFont3, Brushes.Black, 600, 260) 's
'                MyGraphics.DrawString(collectionDate, DocTypeFont3, Brushes.Black, 600, 280) 'd Collection Date
'                MyGraphics.DrawString("-------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 320)
'                '3rd row
'                Dim px As Integer = 370
'                MyGraphics.DrawString("Sender Address", DocTypeFont3, Brushes.Black, 25, 350) 'S
'                If senderName <> "" Then
'                    MyGraphics.DrawString(senderName, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
'                    px = px + 20
'                End If

'                If S_addrLine1 <> "" Then
'                    MyGraphics.DrawString(S_addrLine1, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
'                    px = px + 20
'                End If

'                If S_addrLine2 <> "" Then
'                    MyGraphics.DrawString(S_addrLine2, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
'                    px = px + 20
'                End If
'                Try
'                    If S_town <> "" Then
'                        MyGraphics.DrawString(S_town + " " + s_province + " " + s_postcode, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
'                        px = px + 20
'                    End If
'                Catch ex As Exception
'                End Try
'                If s_country <> "" Then
'                    MyGraphics.DrawString(s_country, DocTypeFont3, Brushes.Black, 30, px) '----------old value is 80 instead of 30 @ column)
'                    px = px + 20
'                End If
'                'MyGraphics.DrawString(senderName, DocTypeFont3, Brushes.Black, 30, 370) '----------old value is 80 instead of 30 @ column)
'                'MyGraphics.DrawString(S_addrLine1, DocTypeFont3, Brushes.Black, 30, 390)
'                'MyGraphics.DrawString(S_addrLine2, DocTypeFont3, Brushes.Black, 30, 420) 'd Sender Addtress
'                'MyGraphics.DrawString(S_town + " " + s_province + " " + s_postcode, DocTypeFont3, Brushes.Black, 30, 440)
'                'MyGraphics.DrawString(s_country, DocTypeFont3, Brushes.Black, 30, 460)
'                ' MyGraphics.DrawString("--------------------------------------------------------------------", DocTypeFont, Brushes.Black, 10, 480)

'                Dim pen As New Pen(Brushes.Black, 2)
'                pen.DashStyle = Drawing2D.DashStyle.Dash


'                MyGraphics.DrawLine(pen, 1, 485, 390, 485)
'                MyGraphics.DrawString("Routing", DocTypeFont3, Brushes.Black, 390, 350) 's 


'                Try
'                    If transitdepotarray.Length > 0 Then
'                        Dim yposition As Integer = 370

'                        MyGraphics.DrawString(actionDepot, DocTypeFont8, Brushes.Black, 450, yposition) 'D SORT CELL IND
'                        yposition = yposition + 50
'                        For x As Integer = 0 To transitdepotarray.Length - 1
'                            MyGraphics.DrawString(transitdepotarray(x), DocTypeFont8, Brushes.Black, 450, yposition) 'D TRANSIT DEPOTE
'                            yposition = yposition + 50
'                        Next

'                        MyGraphics.DrawString(sortDepot, DocTypeFont8, Brushes.Black, 450, yposition) 'D SORT CELL IND
'                    End If

'                Catch ex As Exception
'                    Try
'                        MyGraphics.DrawString(transitDepot, DocTypeFont8, Brushes.Black, 450, 370) 'D TRANSIT DEPOTE
'                        MyGraphics.DrawString(actionDepot, DocTypeFont8, Brushes.Black, 450, 430) 'D SORT CELL IND
'                        MyGraphics.DrawString(sortDepot, DocTypeFont8, Brushes.Black, 450, 470) 'D SORT CELL IND
'                    Catch ex1 As Exception
'                    End Try
'                End Try


'                Dim deliveryfont As New Font("Arial", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

'                px = 520
'                MyGraphics.DrawString("Delivery Address", deliveryfont, Brushes.Black, 25, 500) 'S
'                If DeliveryName <> "" Then
'                    MyGraphics.DrawString(DeliveryName, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
'                    px = px + 20
'                End If

'                If D_addrLine1 <> "" Then
'                    MyGraphics.DrawString(D_addrLine1, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
'                    px = px + 20
'                End If


'                If d_addrLine2 <> "" Then
'                    MyGraphics.DrawString(d_addrLine2, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
'                    px = px + 20
'                End If

'                Try
'                    If d_town <> "" Then
'                        MyGraphics.DrawString(d_town + " " + d_province + " " + d_postcode, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
'                        px = px + 20
'                    End If
'                Catch ex As Exception
'                End Try

'                If d_country <> "" Then
'                    MyGraphics.DrawString(d_country, deliveryfont, Brushes.Black, 30, px) 'd Sender Addtress
'                    px = px + 20
'                End If

'                'MyGraphics.DrawString(DeliveryName, deliveryfont, Brushes.Black, 30, 520) 'd Sender Addtress
'                'MyGraphics.DrawString(D_addrLine1, deliveryfont, Brushes.Black, 30, 540)
'                'MyGraphics.DrawString(d_addrLine2, deliveryfont, Brushes.Black, 30, 560)
'                'MyGraphics.DrawString(d_town + " " + d_province + " " + d_postcode, deliveryfont, Brushes.Black, 30, 580)
'                'MyGraphics.DrawString(d_country, deliveryfont, Brushes.Black, 30, 600)

'                MyGraphics.DrawLine(Pens.Black, 1, 630, 380, 630) 'H LINE
'                MyGraphics.DrawString("--------------------------------------------------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 550)
'                MyGraphics.DrawString("Sort", DocTypeFont, Brushes.Black, 390, 570) 's AirPortsort code
'                MyGraphics.DrawString("--------------------------------------------------------------------------------------------------------------", DocTypeFont, Brushes.Black, 390, 610)
'                MyGraphics.DrawString(sortLocationCode, DocTypeFont9, Brushes.Black, 430, 560) 'D SORT CELL IND



'                MyGraphics.DrawString("Postcode/", DocTypeFont3, Brushes.Black, 25, 630)
'                MyGraphics.DrawString("Clustercode", DocTypeFont3, Brushes.Black, 25, 650)

'                'Dim myRect1 As New SolidBrush(Color.Black)
'                'Dim myPen1 As New Pen(myRect1, 2)
'                'MyGraphics.FillRectangle(myPen1, 200, 630, 50, 100)

'                Dim myBrush1 As New SolidBrush(Color.Black)
'                Dim myBrush2 As New SolidBrush(Color.White)
'                Dim myPen1 As New Pen(myBrush2, 2)
'                MyGraphics.FillRectangle(myBrush1, 200, 630, 188, 80)

'                MyGraphics.DrawString(strClusterCode, DocTypeFont8, myBrush2, 200, 630)

'                MyGraphics.DrawString("Dest", DocTypeFont3, Brushes.Black, 390, 650) 's
'                MyGraphics.DrawString("Depot", DocTypeFont3, Brushes.Black, 390, 670) 's
'                'MyGraphics.DrawString(DepotCode + "-" + dueDayOfMonth, DocTypeFont10, Brushes.Black, 470, 650) 'd  destinationDepot
'                MyGraphics.DrawString(destinationDepot, DocTypeFont10, Brushes.Black, 470, 650)
'                MyGraphics.DrawLine(Pens.Black, 1, 710, 800, 710) 'H LINE

'                Dim obj As Code128Code = Nothing

'                '/////BAR CODE IMAGE //////////////////
'                Dim imgPONO As New System.Drawing.Bitmap(1, 1)
'                imgPONO = DirectCast(Code128Rendering.MakeBarcodeImage(barcode(labelindex), 2, True), System.Drawing.Bitmap)

'                Dim b As New BarcodeLib.Barcode.Linear.Linear

'                b.Data = barcode(labelindex)
'                b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
'                b.BarWidth = 3
'                b.BarHeight = 200
'                b.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point)

'                Dim imgPONO1 As New System.Drawing.Bitmap(1, 1)
'                imgPONO1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcode(labelindex), 2, True), System.Drawing.Bitmap)
'                If wxml <> "" Then

'                    Dim b1 As New BarcodeLib.Barcode.Linear.Linear

'                    b1.Data = barcode(0)
'                    b1.BarWidth = 3
'                    b1.BarHeight = 200
'                    b1.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
'                    b1.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point)

'                    MyGraphics.DrawImage(b1.drawBarcode(), 80, 800)
'                    'MyGraphics.DrawImage(imgPONO1, 50, 730, imgPONO1.Width, imgPONO1.Height * 2)
'                    'MyGraphics.DrawString(barcode(labelindex), DocTypeFont11, Brushes.Black, 250, 740 + (imgPONO1.Height * 2)) 'd

'                Else
'                    MyGraphics.DrawImage(b.drawBarcode(), 80, 800)
'                    'MyGraphics.DrawImage(imgPONO, 20, 730, imgPONO.Width, imgPONO.Height * 2)
'                    'MyGraphics.DrawString(barcode(labelindex), DocTypeFont11, Brushes.Black, 250, 740 + (imgPONO1.Height * 2)) 'd

'                End If


'                '' addding doc tab

'                Try


'                    ' MyGraphics.DrawLine(Pens.Black, 1, 880, 800, 880)

'                    Dim cxml As New XmlDocument
'                    cxml.LoadXml(configxml)
'                    Dim barcodevalue As String = cxml.GetElementsByTagName("HU")(labelindex).InnerText
'                    Dim img1 As System.Drawing.Bitmap = Nothing
'                    Dim bvalue As String = barcodevalue.Replace("(", "")
'                    bvalue = bvalue.Replace(")", "")
'                    bvalue = bvalue.Replace(" ", "")
'                    Try
'                        labellength = cxml.GetElementsByTagName("LabelLength")(labelindex).InnerText
'                    Catch ex As Exception

'                    End Try
'                    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
'                    MyGraphics.DrawImage(img1, 200, 950, 400, 70)
'                    MyGraphics.DrawString(barcodevalue, barcodetextfomnt, New SolidBrush(Color.Black), 300, 1020)
'                    'labellength = labellength + 70

'                Catch ex As Exception

'                End Try
'                Try
'                    MyGraphics.DrawString(reference1, barcodetextfomnt, New SolidBrush(Color.Black), 30, 1060)
'                    MyGraphics.DrawString(reference2, barcodetextfomnt, New SolidBrush(Color.Black), 30, 1100)
'                Catch ex As Exception
'                End Try
'                Dim imgzip As System.Drawing.Bitmap = Nothing

'                Dim strExportFile As String = labelpath & consignmentNumber & "-" & labelindex + 1 & ".JPEG"

'                Try
'                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                    objWriter.WriteLine("Label Path is : " & strExportFile)
'                    objWriter.Close()
'                Catch ex As Exception

'                End Try
'                Try
'                    bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

'                    MyGraphics.Flush()
'                Catch ex As Exception
'                    Try
'                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                        objWriter.WriteLine("Label save exception  : " & ex.Message)
'                        objWriter.Close()
'                    Catch ex1 As Exception

'                    End Try
'                End Try
'                Try
'                    Try
'                        bmpImage.Dispose()
'                    Catch ex As Exception

'                    End Try

'                    printstr = strExportFile

'                    If Not sPrinterID Is Nothing Then

'                        carrier = "WACKERLTL"
'                        carrier = "TNTDOC"
'                        Try
'                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
'                            PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
'                            PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
'                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
'                            '   PrintDocument2.PrinterSettings.PrinterName = "ZDesigner LP 2844-Z"

'                            Try
'                                If globalprinter <> "" Then
'                                    PrintDocument2.PrinterSettings.PrinterName = globalprinter
'                                Else
'                                    PrintDocument2.PrinterSettings.PrinterName = sPrinterID
'                                End If
'                            Catch ex As Exception

'                            End Try


'                            Try
'                                If xcons_number <> "1234556" Then
'                                    PrintDocument2.Print()
'                                End If
'                            Catch ex As Exception

'                            End Try



'                            'If File.Exists(printstr) Then
'                            '    File.Delete(printstr)
'                            'End If
'                        Catch ex As Exception
'                            If xcons_number <> "1234556" Then
'                                PrintDocument2.Print()
'                            End If
'                        End Try
'                    End If


'                Catch ex As Exception
'                    If xcons_number <> "1234556" Then
'                        PrintDocument2.Print()
'                    End If
'                End Try


'            Next
'        Catch ex As Exception
'            Try
'                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                objWriter.WriteLine("Label properties read  exception  : " & ex.Message)
'                objWriter.Close()
'            Catch ex1 As Exception

'            End Try ''
'        End Try

'        Try
'            '  PrintIPLLabels()
'        Catch ex As Exception

'        End Try
'        Return ""
'    End Function



'    Public Function preparelabels(ByVal sxml As String)
'        Dim pieceCount As String = "1"

'        Try

'            ''  barcodeweight = weig
'            Myxmldoc.LoadXml(sxml)
'            Try
'                marketDisplay = Myxmldoc.GetElementsByTagName("marketDisplay")(0).InnerText ' & "/" & Myxmldoc.GetElementsByTagName("transportDisplay")(0).InnerText
'            Catch ex As Exception
'            End Try
'            Dim xnode As XmlNode
'            Try
'                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/marketDisplay")
'                marketrenderInstructions = xnode.Attributes("renderInstructions").Value
'            Catch ex As Exception

'            End Try

'            Try

'                transportDisplay = Myxmldoc.GetElementsByTagName("transportDisplay")(0).InnerText
'                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/transportDisplay")
'                transportrenderInstructions = xnode.Attributes("renderInstructions").Value
'            Catch ex As Exception
'            End Try

'            Try
'                freeCirculationDisplay = Myxmldoc.GetElementsByTagName("freeCirculationDisplay")(0).InnerText
'            Catch ex As Exception
'            End Try
'            Try
'                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/freeCirculationDisplay")
'                freerenderInstructions = xnode.Attributes("renderInstructions").Value
'            Catch ex As Exception
'            End Try
'            Try
'                sortSplitText = Myxmldoc.GetElementsByTagName("sortSplitText")(0).InnerText
'            Catch ex As Exception
'            End Try
'            Try
'                consignmentNumber = Myxmldoc.GetElementsByTagName("consignmentNumber")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                product = Myxmldoc.GetElementsByTagName("product")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                pieceNumber = Myxmldoc.GetElementsByTagName("pieceNumber")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                weight = Myxmldoc.GetElementsByTagName("weightDisplay")(0).InnerText
'            Catch ex As Exception
'            End Try
'            Try
'                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/pieceLabelData/weightDisplay")
'                weightDisplay = xnode.Attributes("renderInstructions").Value
'            Catch ex As Exception
'            End Try

'            Try
'                Options = Myxmldoc.GetElementsByTagName("option")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                pieceReference = Myxmldoc.GetElementsByTagName("pieceReference")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                AccoutnNumber = Myxmldoc.GetElementsByTagName("accountNumber")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                originDepotCode = Myxmldoc.GetElementsByTagName("depotCode")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                sortLocationCode = Myxmldoc.GetElementsByTagName("sortLocationCode")(0).InnerText
'            Catch ex As Exception

'            End Try

'            Try
'                collectionDate = Myxmldoc.GetElementsByTagName("collectionDate")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                ReDim Preserve barcode(Myxmldoc.GetElementsByTagName("barcode").Count - 1)

'                For bi As Integer = 0 To Myxmldoc.GetElementsByTagName("barcode").Count - 1
'                    barcode(bi) = Myxmldoc.GetElementsByTagName("barcode")(bi).InnerText
'                Next

'                '  barcode = Myxmldoc.GetElementsByTagName("barcode")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/sender")
'            Catch ex As Exception
'            End Try
'            Try
'                senderName = Myxmldoc.GetElementsByTagName("name")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                S_addrLine1 = Myxmldoc.GetElementsByTagName("addressLine1")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                S_addrLine2 = Myxmldoc.GetElementsByTagName("addressLine2")(0).InnerText
'            Catch ex As Exception
'            End Try
'            Try
'                S_town = Myxmldoc.GetElementsByTagName("town")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                s_province = Myxmldoc.GetElementsByTagName("province")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                s_postcode = Myxmldoc.GetElementsByTagName("postcode")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                s_country = Myxmldoc.GetElementsByTagName("country")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/delivery")
'            Catch ex As Exception
'            End Try

'            Try
'                DeliveryName = Myxmldoc.GetElementsByTagName("name")(1).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                D_addrLine1 = Myxmldoc.GetElementsByTagName("addressLine1")(1).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                d_addrLine2 = Myxmldoc.GetElementsByTagName("addressLine2")(1).InnerText
'            Catch ex As Exception
'            End Try
'            Try
'                d_town = Myxmldoc.GetElementsByTagName("town")(1).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                d_province = Myxmldoc.GetElementsByTagName("province")(1).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                d_postcode = Myxmldoc.GetElementsByTagName("postcode")(1).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                d_country = Myxmldoc.GetElementsByTagName("country")(1).InnerText
'            Catch ex As Exception
'            End Try
'            ' xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData")

'            Try
'                strClusterCode = Myxmldoc.GetElementsByTagName("clusterCode")(0).InnerText
'            Catch ex As Exception

'            End Try

'            Try
'                DepotCode = Myxmldoc.GetElementsByTagName("depotCode")(0).InnerText
'            Catch ex As Exception

'            End Try

'            Try

'                Dim p As String = "<A>" & Myxmldoc.GetElementsByTagName("actionDepot")(0).InnerXml & "</A>"
'                Dim pxml As New XmlDocument
'                pxml.LoadXml(p)

'                actionDepot = pxml.GetElementsByTagName("depotCode")(0).InnerXml & " - " & pxml.GetElementsByTagName("actionDayOfWeek")(0).InnerXml
'            Catch ex As Exception
'            End Try
'            Try


'                Dim Q As String = "<A>" & Myxmldoc.GetElementsByTagName("sortDepot")(0).InnerXml & "</A>"
'                Dim qxml As New XmlDocument
'                qxml.LoadXml(Q)

'                sortDepot = qxml.GetElementsByTagName("depotCode")(0).InnerXml & " - " & qxml.GetElementsByTagName("sortCellIndicator")(0).InnerXml
'            Catch ex As Exception
'            End Try
'            Try
'                transitDepot = Myxmldoc.GetElementsByTagName("transitDepot")(0).InnerText

'                Try

'                    ReDim Preserve transitdepotarray(Myxmldoc.GetElementsByTagName("transitDepot").Count - 1)


'                    For t As Integer = 0 To Myxmldoc.GetElementsByTagName("transitDepot").Count - 1
'                        transitdepotarray(t) = Myxmldoc.GetElementsByTagName("transitDepot")(t).InnerText
'                    Next
'                Catch ex As Exception

'                End Try
'            Catch ex As Exception
'            End Try


'            Try
'                Dim k As String = "<A>" & Myxmldoc.GetElementsByTagName("destinationDepot")(0).InnerXml & "</A>"
'                Dim kxml As New XmlDocument
'                kxml.LoadXml(k)


'                destinationDepot = kxml.GetElementsByTagName("depotCode")(0).InnerXml & " - " & kxml.GetElementsByTagName("dueDayOfMonth")(0).InnerXml
'            Catch ex As Exception

'            End Try
'            Try
'                dueDayOfMonth = Myxmldoc.GetElementsByTagName("dueDayOfMonth")(0).InnerText
'            Catch ex As Exception

'            End Try


'            '*****************'prepare label***************************************************

'            Try
'                totalnumberofpieces = Myxmldoc.GetElementsByTagName("pieceLabelData").Count
'            Catch ex As Exception

'            End Try

'        Catch ex As Exception
'            MsgBox(ex.Message)
'        End Try

'        Try
'            '  printLabels()

'        Catch ex As Exception
'        End Try
'        Return ""
'    End Function
'    Public Function PrintIPLLabels()

'        Try
'            For labelindex As Integer = 0 To totalnumberofpieces - 1


'                Try

'                    Dim myxmldoc As New XmlDocument
'                    myxmldoc.LoadXml(labelresponse)
'                    Try
'                        weight = myxmldoc.GetElementsByTagName("weightDisplay")(labelindex).InnerText
'                    Catch ex As Exception
'                    End Try
'                    Try
'                        Dim xnode As XmlNode
'                        xnode = myxmldoc.SelectSingleNode("/labelResponse/consignment/pieceLabelData/weightDisplay")
'                        weightDisplay = xnode.Attributes("renderInstructions").Value
'                    Catch ex As Exception
'                    End Try


'                    Try
'                        pieceNumber = myxmldoc.GetElementsByTagName("pieceNumber")(labelindex).InnerText
'                    Catch ex As Exception
'                    End Try
'                Catch ex As Exception

'                End Try


'                Dim iplstr As String = ""

'                iplstr = "<STX><ESC>C<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>P<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>E4;F4;<ETX>" & vbCrLf

'                iplstr = iplstr & "<STX>H0;o1225,30;f3;c25,-15;h46;w65;d0,3;<ETX>" & vbCrLf  ' Logo OOO
'                iplstr = iplstr & "<STX>H1;o1190,46;f3;c34,23;h1.5;w2;d0,3;<ETX>" & vbCrLf

'                iplstr = iplstr & "<STX>B4;o270,140;f0;h202;w3;f3;c6,0;r1;d0,28;<ETX>" & vbCrLf  ' BAR CODE

'                iplstr = iplstr & "<STX>H7;o1215,263;f3;h1;w0;c22;r0;b0;d0,7;<ETX> " & vbCrLf  ' Market Display (INT)
'                iplstr = iplstr & "<STX>H71;o1215,263;f3;h1;w0;c22;r0;b3;d0,7;<ETX> " & vbCrLf  ' Market Display Heighlite(INT)

'                iplstr = iplstr & "<STX>H72;o1215,360;f3;h1;w1;c22;r0;b0;d0,1;<ETX> " & vbCrLf  ' Mark \ Transport

'                iplstr = iplstr & "<STX>H70;o1215,383;f3;h1;w1;c22;r0;b0;d0,7;<ETX> " & vbCrLf  ' Transport Display (INT)
'                iplstr = iplstr & "<STX>H73;o1215,383;f3;h1;w1;c22;r0;b3;d0,7;<ETX> " & vbCrLf  ' Transport Heighlite (INT)


'                iplstr = iplstr & "<STX>H9;o50,183;f3;h3;w2;c0;r0;b0;d0,30;<ETX> " & vbCrLf

'                iplstr = iplstr & "<STX>L5;o1100,7;f3;l840;w3;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>L6;o1100,247;f0;l120;w3;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>L8;o1100,547;f0;l120;w3;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>L10;o350,7;f3;l840;w3;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>L11;o350,397;f0;l750;w3;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>L12;o930,7;f3;l840;w3;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>L13;o810,7;f3;l395;w3;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>L15;o830,395;f3;l395;w2;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>L16;o550,395;f3;l395;w2;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>L17;o470,395;f3;l395;w2;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>L18;o450,7;f3;l395;w2;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>L19;o450,7;f3;l395;w2;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX>L20;o630,7;f3;l395;w2;<ETX>" & vbCrLf



'                If freerenderInstructions = "yes" Then
'                    iplstr = iplstr & "<STX>H21;o1218,545;f3;h48;w40;c25;r0;b0;d3, " & freeCirculationDisplay & " ;<ETX>" & vbCrLf
'                ElseIf freerenderInstructions = "highlighted" Then
'                    iplstr = iplstr & "<STX>H21;o1218,545;f3;h48;w40;c25;r0;b3;d3, " & freeCirculationDisplay & " ;<ETX>" & vbCrLf
'                End If


'                '------------------------------Service And Options Data --------------------------------------
'                iplstr = iplstr & "<STX>H22;o1100,395;f3;h70;w250;c25;r0;b3;d3,  ;<ETX>" & vbCrLf  ' Black Box fro Service & Oprions
'                iplstr = iplstr & "<STX>H24;o1070,395;f3;h24;w20;c26;r0;b3;d3," & product & " ;<ETX>" & vbCrLf '' Service name  or Product
'                iplstr = iplstr & "<STX>H74;o990,395;f3;h24;w20;c26;r0;b3;d3," & Options & " ;<ETX>" & vbCrLf  '  Option instructions
'                iplstr = iplstr & "<STX>H23;o1100,395;f3;h12;w13;c26;r0;b3;d3,Service ;<ETX>" & vbCrLf  ' Service Label
'                iplstr = iplstr & "<STX>H25;o1020,395;f3;h12;w13;c26;r0;b3;d3,Options ;<ETX>" & vbCrLf  ' Option  Label
'                '---------------------------------------------------------------------------------------------

'                '-------------------------  Consignment , Piece, Weight Information --------------------------
'                iplstr = iplstr & "<STX>H26;o1100,30;f3;h12;w13;c26;b0;d0,7 ;<ETX>" & vbCrLf  '------------- consignmentNumber-----------------------------
'                iplstr = iplstr & "<STX>H27;o1070,30;f3;h24;w20;c26;b0;d0,14 ;<ETX>" & vbCrLf   ' consignmentNumber Value
'                iplstr = iplstr & "<STX>H28;o1020,30;f3;h12;w13;c26;b0;d0,7 ;<ETX>" & vbCrLf    'Piece Label
'                iplstr = iplstr & "<STX>H29;o1020,230;f3;h12;w13;c26;b0;d0,7 ;<ETX>" & vbCrLf   ' Weight Label
'                iplstr = iplstr & "<STX>H30;o980,30;f3;h20;w20;c26;b0;d0,6;<ETX>" & vbCrLf  ' Piece Information

'                'iplstr = iplstr & "<STX>H300;o980,240;f3;h20;w15;c26;b0;d0,8 ;<ETX>" & vbCrLf  ' Weight
'                'iplstr = iplstr & "<STX>H301;o980,240;f3;h20;w15;c26;b3;d0,8 ;<ETX>" & vbCrLf  ' Weight Highlighted

'                iplstr = iplstr & "<STX>H88;o980,240;f3;h20;w15;c26;b0;d0,8 ;<ETX>" & vbCrLf  ' Weight
'                iplstr = iplstr & "<STX>H99;o980,240;f3;h20;w15;c26;b3;d0,8 ;<ETX>" & vbCrLf  ' Weight Highlighted


'                iplstr = iplstr & "<STX>H31;o920,30;f3;h12;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf   'Customer Reference,Origin,Pickup date Labels
'                iplstr = iplstr & "<STX>H32;o895,30;f3;h12;w13;c26;b0;d0,37 ;<ETX>" & vbCrLf  ' CON NO value
'                '---------------------------------------------------------------------------------------------


'                iplstr = iplstr & "<STX>H33;o840,30;f3;h12;w13;c26;b0;d0,37 ;<ETX>" & vbCrLf    'S/R Account No and Value
'                iplstr = iplstr & "<STX>H34;o905,460;f3;h2;w3;c24,-18;b0;d0,4 ;<ETX>" & vbCrLf  ' originDepotCode 
'                iplstr = iplstr & "<STX>H35;o890,645;f3;h12;w13;c26;b0;d0,17 ;<ETX>" & vbCrLf   'collectionDate or Pickup Date


'                iplstr = iplstr & "<STX>H36;o810,30;f3;h12;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf  ' SENDER ADDRESS
'                'iplstr = iplstr & "<STX>H37;o780,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf  ' SENDER COMPANY
'                iplstr = iplstr & "<STX>H37;o780,40;f3;h12;w11;c26,-2;b0;d0,35 ;<ETX>" & vbCrLf  ' SENDER COMPANY
'                iplstr = iplstr & "<STX>H38;o750,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf ' SENDER ADDRESS 1
'                iplstr = iplstr & "<STX>H39;o720,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf ' SENDER Address 2
'                iplstr = iplstr & "<STX>H40;o690,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf ' SENDER Cuty State  ZipCode
'                iplstr = iplstr & "<STX>H41;o660,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf ' Sender Country

'                iplstr = iplstr & "<STX>H42;o630,30;f3;h12;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf   ' DELIVERY ADDRESS
'                'iplstr = iplstr & "<STX>H43;o600,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf  ' DELIVERY COMPANY
'                iplstr = iplstr & "<STX>H43;o600,30;f3;h12;w11;c26,-2;b0;d0,35 ;<ETX>" & vbCrLf  ' DELIVERY COMPANY
'                iplstr = iplstr & "<STX>H44;o570,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf  ' DELIVERY ADDRESS 1
'                iplstr = iplstr & "<STX>H45;o540,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf  ' DELIVERY ADDRESS 2
'                iplstr = iplstr & "<STX>H46;o510,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf  ' DELIVERY CITY STATE ZIP CODE
'                iplstr = iplstr & "<STX>H47;o480,40;f3;h12;w13;c26;b0;d0,35 ;<ETX>" & vbCrLf  ' DELIVERY Country




'                '-------------------------------ROUTING INFORMATION ----------------------------------------------------
'                iplstr = iplstr & "<STX>H48;o825,420;f3;h12;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf  ' Routing Label
'                iplstr = iplstr & "<STX>H49;o800,460;f3;h2;w3;c24,-18;b0;d0,67 ;<ETX>" & vbCrLf   ' transitDepot Value Right Middle 1
'                iplstr = iplstr & "<STX>H50;o745,460;f3;h2;w3;c24,-18;b0;d0,67 ;<ETX>" & vbCrLf    ' transitDepot Value Right Middle 2
'                iplstr = iplstr & "<STX>H51;o690,460;f3;h2;w3;c24,-18;b0;d0,67 ;<ETX>" & vbCrLf    ' transitDepot Value Right Middle 3
'                '-------------------------------------------------------------------------------------------------------



'                iplstr = iplstr & "<STX>H52;o450,30;f3;h15;w16;c26;b0;d0,67 ;<ETX>" & vbCrLf    ' Postal Code Label
'                iplstr = iplstr & "<STX>H53;o420,30;f3;h15;w14;c26;b0;d0,67 ;<ETX>" & vbCrLf    ' Cluster Code Label

'                iplstr = iplstr & "<STX>H54;o450,255;f3;h40;w60;c25,0;r0;b3;d3," & strClusterCode & ";<ETX>" & vbCrLf  ' Postal Code or Clustoer Code



'                iplstr = iplstr & "<STX>H55;o540,420;f3;h13;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf   ' Sort Label
'                iplstr = iplstr & "<STX>H56;o450,420;f3;h15;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf   ' DEST Label
'                iplstr = iplstr & "<STX>H57;o410,430;f3;h15;w13;c26;b0;d0,67 ;<ETX>" & vbCrLf   ' Depot Label
'                iplstr = iplstr & "<STX>H58;o460,510;f3;h4;w2;c20;b0;d0,67 ;<ETX>" & vbCrLf  ' DEST DEPOT CODE
'                iplstr = iplstr & "<STX>H76;o566,510;f3;h4;w3;c20;b0;d0,67 ;<ETX>" & vbCrLf  'SORT Description CODE

'                iplstr = iplstr & "<STX>H59;o1218,665;f3;h48;w40;c25;r0;b0;d3, " & sortSplitText & " ;<ETX>" & vbCrLf  ' Sort Split  Top Right Corner 1 or 2
'                iplstr = iplstr & "<STX>R;<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>E4<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><CAN><ETX>" & vbCrLf




'                iplstr = iplstr & "<STX><ESC>F0<LF>OOO<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F1<LF>TNT<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F4<LF>" & barcode(labelindex) & "<ETX>" & vbCrLf

'                ' MARK DISPLAY
'                If marketrenderInstructions = "yes" Then
'                    iplstr = iplstr & "<STX><ESC>F7<LF>" & marketDisplay & "<ETX>" & vbCrLf
'                ElseIf marketrenderInstructions = "highlighted" Then
'                    iplstr = iplstr & "<STX><ESC>F71<LF>" & marketDisplay & "<ETX>" & vbCrLf
'                End If

'                iplstr = iplstr & "<STX><ESC>F72<LF>/<ETX>" & vbCrLf

'                ' TRANSPORT DISPLAY
'                If transportrenderInstructions = "yes" Then
'                    iplstr = iplstr & "<STX><ESC>F70<LF>" & transportDisplay & "<ETX>" & vbCrLf
'                ElseIf transportrenderInstructions = "highlighted" Then
'                    iplstr = iplstr & "<STX><ESC>F73<LF>" & transportDisplay & "<ETX>" & vbCrLf
'                End If

'                iplstr = iplstr & "<STX><ESC>F9<LF>" & barcode(labelindex) & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F26<LF>Con No<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F27<LF>" & consignmentNumber & "<ETX>" & vbCrLf



'                iplstr = iplstr & "<STX><ESC>F28<LF>Piece<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F29<LF>Weight<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F30<LF>" & pieceNumber & "/" & totalnumberofpieces & "<ETX>" & vbCrLf

'                'Weight Diplay Logic
'                If weightDisplay = "yes" Then
'                    iplstr = iplstr & "<STX><ESC>F88<LF>" & weight & "<ETX>" & vbCrLf
'                ElseIf weightDisplay = "highlighted" Then
'                    iplstr = iplstr & "<STX><ESC>F99<LF>" & weight & "<ETX>" & vbCrLf
'                End If


'                '
'                iplstr = iplstr & "<STX><ESC>F31<LF>Customer Reference          Origin           Pickup date<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F32<LF>" & pieceReference & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F33<LF>S/R Account No " & AccoutnNumber & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F34<LF>" & originDepotCode & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F35<LF>" & collectionDate & "<ETX>" & vbCrLf

'                iplstr = iplstr & "<STX><ESC>F36<LF>Sender Address<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F37<LF>" & senderName & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F38<LF>" & S_addrLine1 & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F39<LF>" & S_addrLine2 & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F40<LF>" & S_town + " " + s_province + " " + s_postcode & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F41<LF>" & s_country & "<ETX>" & vbCrLf


'                iplstr = iplstr & "<STX><ESC>F42<LF>Delivery Address<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F43<LF>" & DeliveryName & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F44<LF>" & D_addrLine1 & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F45<LF>" & d_addrLine2 & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F46<LF>" & d_town + " " + d_province + " " + d_postcode & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F47<LF>" & d_country & "<ETX>" & vbCrLf

'                iplstr = iplstr & "<STX><ESC>F48<LF>Routing<ETX>" & vbCrLf

'                iplstr = iplstr & "<STX><ESC>F49<LF>" & transitDepot & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F50<LF>" & actionDepot & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F51<LF>" & sortDepot & "<ETX>" & vbCrLf

'                iplstr = iplstr & "<STX><ESC>F52<LF>Postcode\<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F53<LF>Cluster code<ETX>" & vbCrLf



'                iplstr = iplstr & "<STX><ESC>F55<LF>Sort<ETX>" & vbCrLf

'                iplstr = iplstr & "<STX><ESC>F56<LF> Dest<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F57<LF>Depot<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F76<LF>" & sortLocationCode & "<ETX>" & vbCrLf
'                'iplstr = iplstr & "<STX><ESC>F58<LF>" & DepotCode + "-" + dueDayOfMonth & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ESC>F58<LF>" & destinationDepot & "<ETX>" & vbCrLf
'                iplstr = iplstr & "<STX><ETB><FF><ETX>"
'                'iplstr = iplstr & "<STX><ETB><ETX>"


'                Try
'                    'Dim strExportFile As String = lookupfolder & "shipping\" & consignmentNumber & "-" & labelindex + 1 & ".JPEG"

'                    Dim printstr As String
'                    If labelindex = 0 Then
'                        printstr = labelpath & consignmentNumber & ".txt"
'                    Else
'                        printstr = labelpath & consignmentNumber & "_" & labelindex + 1 & ".txt"
'                    End If


'                    Dim oWrite As System.IO.StreamWriter
'                    oWrite = File.CreateText(printstr)
'                    oWrite.Write(iplstr)
'                    oWrite.Dispose()
'                    Dim printerid As String = sPrinterID

'                    Dim sIPAdd As String = GetIP_by_Printer(printerid)

'                    If Not sIPAdd Is Nothing Then
'                        printerid = "\\" & sIPAdd & "\" & printerid
'                    End If
'                    Try
'                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                        objWriter.WriteLine("Printer Name is : copy " & printstr & " " & printerid & "")
'                        objWriter.Close()
'                    Catch ex As Exception

'                    End Try

'                    Shell("cmd.exe /k copy " & printstr & " " & printerid & "", AppWinStyle.Hide, False, 1000)

'                Catch ex As Exception

'                End Try

'            Next
'        Catch ex As Exception

'        End Try

'        Return ""
'    End Function

'    Public Function preparelabels1(ByVal sxml As String)
'        Dim pieceCount As String = "1"
'        Try


'            Myxmldoc.LoadXml(sxml)
'            Try
'                marketDisplay = Myxmldoc.GetElementsByTagName("marketDisplay")(0).InnerText & " / " & Myxmldoc.GetElementsByTagName("transportDisplay")(0).InnerText
'            Catch ex As Exception
'            End Try
'            Dim xnode As XmlNode
'            Try
'                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/transportDisplay")
'                marketrenderInstructions = xnode.Attributes("renderInstructions").Value
'            Catch ex As Exception
'            End Try

'            Try
'                freeCirculationDisplay = Myxmldoc.GetElementsByTagName("freeCirculationDisplay")(0).InnerText
'            Catch ex As Exception
'            End Try
'            Try
'                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/freeCirculationDisplay")
'                freerenderInstructions = xnode.Attributes("renderInstructions").Value
'            Catch ex As Exception
'            End Try
'            Try
'                sortSplitText = Myxmldoc.GetElementsByTagName("sortSplitText")(0).InnerText
'            Catch ex As Exception
'            End Try
'            Try
'                consignmentNumber = Myxmldoc.GetElementsByTagName("consignmentNumber")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                product = Myxmldoc.GetElementsByTagName("product")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                pieceNumber = Myxmldoc.GetElementsByTagName("pieceNumber")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                weight = Myxmldoc.GetElementsByTagName("weightDisplay")(0).InnerText
'            Catch ex As Exception
'            End Try
'            Try
'                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/pieceLabelData/weightDisplay")
'                weightDisplay = xnode.Attributes("renderInstructions").Value
'            Catch ex As Exception
'            End Try

'            Try
'                Options = Myxmldoc.GetElementsByTagName("option")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                pieceReference = Myxmldoc.GetElementsByTagName("pieceReference")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                AccoutnNumber = Myxmldoc.GetElementsByTagName("accountNumber")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                originDepotCode = Myxmldoc.GetElementsByTagName("depotCode")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                collectionDate = Myxmldoc.GetElementsByTagName("collectionDate")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                '  barcode = Myxmldoc.GetElementsByTagName("barcode")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/sender")
'            Catch ex As Exception
'            End Try
'            Try
'                senderName = Myxmldoc.GetElementsByTagName("name")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                S_addrLine1 = Myxmldoc.GetElementsByTagName("addressLine1")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                S_addrLine2 = Myxmldoc.GetElementsByTagName("addressLine2")(0).InnerText
'            Catch ex As Exception
'            End Try
'            Try
'                S_town = Myxmldoc.GetElementsByTagName("town")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                s_province = Myxmldoc.GetElementsByTagName("province")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                s_postcode = Myxmldoc.GetElementsByTagName("postcode")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                s_country = Myxmldoc.GetElementsByTagName("country")(0).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData/delivery")
'            Catch ex As Exception
'            End Try

'            Try
'                DeliveryName = Myxmldoc.GetElementsByTagName("name")(1).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                D_addrLine1 = Myxmldoc.GetElementsByTagName("addressLine1")(1).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                d_addrLine2 = Myxmldoc.GetElementsByTagName("addressLine2")(1).InnerText
'            Catch ex As Exception
'            End Try
'            Try
'                d_town = Myxmldoc.GetElementsByTagName("town")(1).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                d_province = Myxmldoc.GetElementsByTagName("province")(1).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                d_postcode = Myxmldoc.GetElementsByTagName("postcode")(1).InnerText
'            Catch ex As Exception
'            End Try

'            Try
'                d_country = Myxmldoc.GetElementsByTagName("country")(1).InnerText
'            Catch ex As Exception
'            End Try
'            ' xnode = Myxmldoc.SelectSingleNode("/labelResponse/consignment/consignmentLabelData")

'            Try
'                strClusterCode = Myxmldoc.GetElementsByTagName("clusterCode")(0).InnerText
'            Catch ex As Exception

'            End Try

'            Try
'                DepotCode = Myxmldoc.GetElementsByTagName("depotCode")(0).InnerText
'            Catch ex As Exception

'            End Try

'            Try
'                transitDepot = Myxmldoc.GetElementsByTagName("transitDepot")(0).InnerText
'            Catch ex As Exception
'            End Try
'            Try
'                dueDayOfMonth = Myxmldoc.GetElementsByTagName("dueDayOfMonth")(0).InnerText
'            Catch ex As Exception

'            End Try


'            '*****************'prepare label***************************************************

'            Try
'                totalnumberofpieces = Myxmldoc.GetElementsByTagName("pieceLabelData").Count
'            Catch ex As Exception

'            End Try

'        Catch ex As Exception
'            MsgBox(ex.Message)
'        End Try




'        Return ""
'    End Function
'    Public Function sxmlTNTWebRequest(ByVal sURL As String, ByVal sXML As String, ByVal proxyurl As String, ByVal pno As Integer)
'        Try

'            Dim myRequest As HttpWebRequest = Nothing
'            myRequest = CType(HttpWebRequest.Create(sURL), HttpWebRequest)
'            Try
'                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                objWriter.WriteLine("URL Is: " & sURL)
'                objWriter.Close()
'            Catch ex As Exception
'            End Try

'            Try
'                If proxyurl <> "" And proxyurl.Length > 0 Then
'                    Dim pry As New System.Net.WebProxy(proxyurl, pno)
'                    pry.BypassProxyOnLocal = True
'                    pry.Credentials = CredentialCache.DefaultCredentials
'                    WebRequest.DefaultWebProxy = pry
'                    myRequest.Proxy = pry
'                    Try
'                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                        objWriter.WriteLine("PROXY WAS SET: " & proxyurl & "   /   " & pno)
'                        objWriter.Close()
'                    Catch ex As Exception
'                    End Try

'                End If
'            Catch ex As Exception
'                Try
'                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                    objWriter.WriteLine("NO PROXY")
'                    objWriter.Close()
'                Catch ex1 As Exception
'                End Try
'            End Try


'            Dim upid As String = user & ":" & password

'            Dim authBytes As Byte() = Encoding.UTF8.GetBytes(upid.ToCharArray())
'            myRequest.Headers("Authorization") = "Basic " & Convert.ToBase64String(authBytes)
'            ' MsgBox(upid)
'            myRequest.AllowAutoRedirect = False
'            myRequest.Method = "POST"
'            myRequest.Accept = "*/*"
'            myRequest.UserAgent = "ShipperGate_socket/1.0"
'            myRequest.ContentType = "application/x-www-form-urlencoded"
'            ' myRequest.ContentLength = (sXML.Length + 7)

'            Try
'                '  sXML = "xml_in=" & sXML
'                Dim RequestStream As Stream = myRequest.GetRequestStream()
'                Dim SomeBytes As [Byte]() = Encoding.UTF8.GetBytes(sXML)
'                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
'                RequestStream.Close()

'                'Try
'                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                '    objWriter.WriteLine("REQUEST IS  : " & sXML)
'                '    objWriter.Close()
'                'Catch ex1 As Exception
'                'End Try
'            Catch ex As Exception
'                MsgBox("XML EXCEPTION : " & ex.Message)
'            End Try


'            Dim myResponse As HttpWebResponse = DirectCast(myRequest.GetResponse(), HttpWebResponse)


'            If myResponse.StatusCode = HttpStatusCode.OK Then
'                'Get the stream.
'                Dim ReceiveStream As Stream = myResponse.GetResponseStream()
'                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
'                'send the stream to a reader.
'                Dim readStream As New StreamReader(ReceiveStream, encode)
'                'Read the result
'                Dim Result As [String] = readStream.ReadToEnd()
'                System.Threading.Thread.Sleep(500)
'                Try
'                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                    objWriter.WriteLine("RESPONSE IS : " & Result)
'                    objWriter.Close()
'                Catch ex As Exception
'                End Try
'                '  MsgBox(Result)
'                Try
'                    Result = Result.Replace("><", ">" & vbCrLf & "<")
'                Catch ex As Exception

'                End Try
'                'Try
'                '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                '    objWriter.WriteLine("*********************  LABEL RESPONSE*************************")
'                '    objWriter.WriteLine("Label Response  IS  : " & Result)
'                '    objWriter.Close()
'                'Catch ex1 As Exception
'                'End Try

'                Return (Result)
'            Else
'                ' MsgBox("Nodata")
'                Return ""
'            End If



'        Catch ex As Exception
'            Try
'                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
'                objWriter.WriteLine("*********************  LABEL EXCEPTION *************************")
'                objWriter.WriteLine("Label Response  IS  : " & ex.Message)
'                objWriter.Close()
'            Catch ex1 As Exception
'            End Try
'            'MsgBox(ex.Message)
'            Return ""
'        End Try
'        Return ""
'    End Function
'End Class
