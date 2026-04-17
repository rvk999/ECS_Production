Imports System.Xml
Imports System.IO
Imports System.Drawing
Imports System.Drawing.Printing
Imports BarcodeLib
Imports System.Globalization

Public Class DHLLabelQORVO

    Public twodbarcodedata As String = ""
    Public PrintDocument2 As New PrintDocument
    Public printstr As String = ""
    Public carrier As String = ""
    'Public PrinterName As String = ""
    Public labellength As Integer = 600
    Public archivelabel As Integer = 0
    Public strxmlreq As XmlDocument = New XmlDocument()
    Dim decimalseparator As String = CultureInfo.CurrentUICulture.NumberFormat.NumberDecimalSeparator

    Public Function GenerateBigDHLOld(ByVal strxml As String, ByVal printername As String) As String
        Try


            Try

                strxml = strxml.Replace("""", "'")
                strxml = strxml.Replace("<?xml version='1.0' encoding='UTF-8'?>", "<?xml version='1.0' encoding='iso-8859-1'?>")
            Catch ex As Exception

            End Try
            strxml = strxml.Replace("res:ShipmentValidateResponse", "ShipmentValidateResponse")
            Dim MyXML As XmlDocument = New XmlDocument()
            MyXML.LoadXml(strxml)
            carrier = "DHL"
            Dim Pieces_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Pieces/Piece")


            Try

                If Pieces_NodeList.Count = 0 Then
                    strxml = strxml.Replace("res:ShipmentResponse", "ShipmentResponse")
                    MyXML.LoadXml(strxml)
                    carrier = "DHL"
                    Pieces_NodeList = MyXML.SelectNodes("/ShipmentResponse/Pieces/Piece")
                End If
            Catch ex As Exception

            End Try
            Dim lblno As Integer = 0
            Dim LCount As Integer = 0
            For iCount As Integer = 0 To Pieces_NodeList.Count - 1
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                '// Create the Font object for the image text drawing.
                Dim My8SmallFontLine As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim My8SmallFont As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim My12SmallFont As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim My14SmallFont As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont_REF As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFont As New Font("Arial", 90, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics
                MyGraphics = Graphics.FromImage(bmpImage)
                'bmpImage = New Bitmap(bmpImage, New Size(6400, 11200))
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(1600, 3000))

                Try
                    If twodbarcodedata <> "" Then
                        bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(1600, 3200))
                    End If
                Catch ex As Exception

                End Try
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)
                Dim myBrush As New SolidBrush(Color.Black)
                Dim myPen As New Pen(myBrush, 4)
                MyGraphics.DrawRectangle(myPen, New Rectangle(0, 0, 1588, 2800))

                MyGraphics.DrawLine(myPen, 0, 140, 1600, 140)

                'MyGraphics.DrawString("****************************", My8SmallFontLine, Brushes.Black, 0, 140)
                ''XML PI v4.0
                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ProductShortName")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 50, 30)
                Catch ex As Exception
                End Try

                MyGraphics.DrawString("XML PI v4.5", My8SmallFont, New SolidBrush(Color.Black), 100, 90)
                MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(700, 0, 1000, 138))
                Try
                    MyGraphics.DrawString(MyXML.GetElementsByTagName("ProductContentCode")(0).InnerText, MyHeaderFont, New SolidBrush(Color.White), 702, 4)
                Catch ex As Exception
                End Try
                Dim imgDHL As System.Drawing.Bitmap
                Try
                    imgDHL = System.Drawing.Bitmap.FromFile("DHL Express.JPG") 'Purolator Logo
                    MyGraphics.DrawImage(imgDHL, 1002, 1, 596, 138)
                Catch ex As Exception
                End Try
                Dim Shipper_nodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Shipper")
                Try
                    If Shipper_nodelist.Count = 0 Then
                        Shipper_nodelist = MyXML.SelectNodes("/ShipmentResponse/Shipper")
                    End If
                Catch ex As Exception

                End Try
                MyGraphics.DrawString("From: ", MyMediumFont, New SolidBrush(Color.Black), 10, 144)
                'MyGraphics.DrawString(Shipper_nodelist(0).SelectSingleNode("CompanyName").InnerText, My14SmallFont, New SolidBrush(Color.Black), 150, 144) 'Shipper Company Name


                MyGraphics.DrawString("Origin", New Font("Arial", 36, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 1300, 144)
                MyGraphics.DrawString("Ph: " & Shipper_nodelist(0).SelectNodes("Contact")(0).SelectSingleNode("PhoneNumber").InnerText, New Font("Arial", 32, FontStyle.Regular, GraphicsUnit.Point), New SolidBrush(Color.Black), 900, 304) 'Shipper contact Name


                Dim addrpoint As Integer = 148
                MyGraphics.DrawString(Shipper_nodelist(0).SelectSingleNode("CompanyName").InnerText, My14SmallFont, New SolidBrush(Color.Black), 155, addrpoint)
                addrpoint = addrpoint + 50
                MyGraphics.DrawString(Shipper_nodelist(0).SelectNodes("Contact")(0).SelectSingleNode("PersonName").InnerText, My14SmallFont, New SolidBrush(Color.Black), 155, addrpoint) '150, 184) 'Shipper contact Name
                addrpoint = addrpoint + 50
                Dim Shipper_AddressNodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Shipper/AddressLine")
                Try
                    If Shipper_AddressNodelist.Count = 0 Then
                        Shipper_AddressNodelist = MyXML.SelectNodes("/ShipmentResponse/Shipper/AddressLine")
                    End If
                Catch ex As Exception

                End Try
                MyGraphics.DrawString(Shipper_AddressNodelist(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 155, addrpoint) '150, 224) 'Shipper Address Line1 
                addrpoint = addrpoint + 50
                If Shipper_AddressNodelist.Count > 1 Then
                    MyGraphics.DrawString(Shipper_AddressNodelist(1).InnerText, My14SmallFont, New SolidBrush(Color.Black), 155, addrpoint) '150, 264) 'Shipper Address Line2 
                    addrpoint = addrpoint + 50
                End If

                Try
                    MyGraphics.DrawString(Shipper_nodelist(0).SelectSingleNode("City").InnerText & " " & Shipper_nodelist(0).SelectSingleNode("DivisionCode").InnerText & " " & Shipper_nodelist(0).SelectSingleNode("PostalCode").InnerText, New Font("Arial", 28, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 155, addrpoint) '150, 344) 'Shipper City,Division code and Postal code
                    addrpoint = addrpoint + 50
                Catch ex As Exception
                    MyGraphics.DrawString(Shipper_nodelist(0).SelectSingleNode("City").InnerText & " " & Shipper_nodelist(0).SelectSingleNode("PostalCode").InnerText, New Font("Arial", 28, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 155, addrpoint) '150, 344) 'Shipper City and Postal code
                    addrpoint = addrpoint + 50
                End Try

                MyGraphics.DrawString(Shipper_nodelist(0).SelectSingleNode("CountryName").InnerText, New Font("Arial", 28, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 155, addrpoint) '150, 384) 'Shipper CountryName
                Try
                    MyGraphics.DrawString(MyXML.SelectSingleNode("/ShipmentValidateResponse/OriginServiceArea/ServiceAreaCode").InnerText, New Font("Arial", 36, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 1310, 200)
                Catch ex As Exception
                    Try
                        MyGraphics.DrawString(MyXML.SelectSingleNode("/ShipmentResponse/OriginServiceArea/ServiceAreaCode").InnerText, New Font("Arial", 36, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 1310, 200)
                    Catch ex1 As Exception

                    End Try
                End Try


                MyGraphics.DrawLine(myPen, 0, 440, 1600, 440)
                Dim Consignee_nodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Consignee")
                Try
                    If Consignee_nodelist.Count = 0 Then
                        Consignee_nodelist = MyXML.SelectNodes("/ShipmentResponse/Consignee")
                    End If
                Catch ex As Exception

                End Try
                Dim raddrponint As Integer = 444
                Dim xpont As Integer = raddrponint
                MyGraphics.DrawString("To: ", MyMediumFont, New SolidBrush(Color.Black), 10, 444)
                MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CompanyName").InnerText, MyMediumFont, New SolidBrush(Color.Black), 110, raddrponint) '100, 444) 'Consignee Company Name
                raddrponint = raddrponint + 70
                xpont = xpont + 52
                MyGraphics.DrawString("Ph: " & Consignee_nodelist(0).SelectNodes("Contact")(0).SelectSingleNode("PhoneNumber").InnerText, MyMediumFont, New SolidBrush(Color.Black), 1000, 444) 'Consignee Phone Number

                Try

                    If Consignee_nodelist(0).SelectNodes("Contact")(0).SelectSingleNode("PersonName").InnerText <> "." Then
                        MyGraphics.DrawString(Consignee_nodelist(0).SelectNodes("Contact")(0).SelectSingleNode("PersonName").InnerText, MyMediumFont, New SolidBrush(Color.Black), 110, xpont) '100, 484) 'Consignee Contact Name
                        raddrponint = raddrponint + 70
                        xpont = xpont + 52
                    End If

                Catch ex As Exception
                End Try


                Dim Consignee_AddressNodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Consignee/AddressLine")
                Try
                    If Consignee_AddressNodelist.Count = 0 Then
                        Consignee_AddressNodelist = MyXML.SelectNodes("/ShipmentResponse/Consignee/AddressLine")
                    End If
                Catch ex As Exception

                End Try
                MyGraphics.DrawString(Consignee_AddressNodelist(0).InnerText.TrimStart, MyMediumFont, New SolidBrush(Color.Black), 110, xpont) '100, 524) 'Consignee Address Line1 
                raddrponint = raddrponint + 70
                xpont = xpont + 52

                Try

                    If Consignee_AddressNodelist.Count > 1 Then
                        For x As Integer = 1 To Consignee_AddressNodelist.Count - 1
                            Try
                                If Consignee_AddressNodelist(x).InnerText.Trim <> "" Then
                                    MyGraphics.DrawString(Consignee_AddressNodelist(x).InnerText.TrimStart, MyMediumFont, New SolidBrush(Color.Black), 110, xpont) '150, 564) 'Consignee Address Line2 
                                    xpont = xpont + 52
                                    raddrponint = raddrponint + 70
                                End If
                            Catch ex As Exception
                            End Try
                        Next

                    End If
                Catch ex As Exception

                End Try
                'If Consignee_AddressNodelist.Count > 1 Then
                '    MyGraphics.DrawString(Consignee_AddressNodelist(1).InnerText.TrimStart, MyMediumFont, New SolidBrush(Color.Black), 110, raddrponint) '150, 564) 'Consignee Address Line2 
                '    raddrponint = raddrponint + 70
                'End If

                Try
                    MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("City").InnerText & " " & Consignee_nodelist(0).SelectSingleNode("DivisionCode").InnerText & " " & Consignee_nodelist(0).SelectSingleNode("PostalCode").InnerText, New Font("Arial", 36, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 110, xpont) '100, 724) 'Consignee City,Division code and Postal code
                    raddrponint = raddrponint + 70
                    xpont = xpont + 52
                Catch ex As Exception
                    MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("City").InnerText & " " & Consignee_nodelist(0).SelectSingleNode("PostalCode").InnerText, New Font("Arial", 36, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 110, xpont) '100, 724) 'Consignee City and Postal code
                    raddrponint = raddrponint + 70
                    xpont = xpont + 52
                End Try
                MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryName").InnerText.ToUpper, New Font("Arial", 36, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 110, xpont) 'Shipper CountryName

                MyGraphics.DrawLine(myPen, 0, 840, 1600, 840)
                Try
                    MyGraphics.DrawString(MyXML.SelectSingleNode("/ShipmentValidateResponse/OriginServiceArea/OutboundSortCode").InnerText, New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 10, 884) 'Consignee CountryCode and Destination Service area code
                Catch ex As Exception
                    Try
                        MyGraphics.DrawString(MyXML.SelectSingleNode("/ShipmentResponse/OriginServiceArea/OutboundSortCode").InnerText, New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 10, 884) 'Consignee CountryCode and Destination Service area code
                    Catch ex1 As Exception

                    End Try
                End Try


                Try
                    Try
                        If MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/FacilityCode").InnerText <> "" Then

                            MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/ServiceAreaCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/FacilityCode").InnerText, New Font("Arial", 80, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 400, 864)
                        Else
                            MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/ServiceAreaCode").InnerText, New Font("Arial", 80, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 600, 864) 'Consignee CountryCode and Destination Service area code
                        End If
                    Catch ex As Exception



                        Try

                            If MyXML.SelectSingleNode("/ShipmentResponse/DestinationServiceArea/FacilityCode").InnerText <> "" Then

                                MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentResponse/DestinationServiceArea/ServiceAreaCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentResponse/DestinationServiceArea/FacilityCode").InnerText, New Font("Arial", 80, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 400, 864)
                            Else
                                MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentResponse/DestinationServiceArea/ServiceAreaCode").InnerText, New Font("Arial", 80, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 600, 864) 'Consignee CountryCode and Destination Service area code
                            End If


                        Catch ex1 As Exception

                        End Try

                    End Try

                Catch ex As Exception
                    MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/ServiceAreaCode").InnerText, New Font("Arial", 80, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 600, 864) 'Consignee CountryCode and Destination Service area code
                End Try

                Try
                    MyGraphics.DrawString(MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/InboundSortCode").InnerText, New Font("Arial", 60, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 1300, 884) 'Consignee CountryCode and Destination Service area code
                Catch ex As Exception
                    Try
                        MyGraphics.DrawString(MyXML.SelectSingleNode("/ShipmentResponse/DestinationServiceArea/InboundSortCode").InnerText, New Font("Arial", 60, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 1300, 884) 'Consignee CountryCode and Destination Service area code
                    Catch ex1 As Exception

                    End Try

                End Try


                MyGraphics.DrawLine(myPen, 0, 1000, 1600, 1000)

                Dim InternalService_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/InternalServiceCode")
                Try
                    If InternalService_NodeList.Count = 0 Then
                        InternalService_NodeList = MyXML.SelectNodes("/ShipmentResponse/InternalServiceCode")
                    End If
                Catch ex As Exception

                End Try
                Dim strInternalSerice As String = ""
                If InternalService_NodeList.Count > 0 Then
                    For i As Integer = 0 To InternalService_NodeList.Count - 1
                        If i = 0 Then
                            strInternalSerice = strInternalSerice & InternalService_NodeList(i).InnerText
                        Else
                            strInternalSerice = InternalService_NodeList(i).InnerText & "-" & strInternalSerice
                            'strInternalSerice = strInternalSerice & "-" & InternalService_NodeList(i).InnerText
                        End If
                    Next
                    MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(0, 1000, strInternalSerice.Length * 100, 100))
                    MyGraphics.DrawString(strInternalSerice, MyHeaderFont, New SolidBrush(Color.White), 2, 988)

                End If
                MyGraphics.DrawString("Day", MyMediumFont, New SolidBrush(Color.Black), 1120, 1000)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("DeliveryDateCode")(0).InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 1120, 1039)
                MyGraphics.DrawString("Time", MyMediumFont, New SolidBrush(Color.Black), 1320, 1000)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("DeliveryTimeCode")(0).InnerText, New Font("Arial", 60, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 1420, 1039)
                MyGraphics.DrawLine(myPen, 0, 1100, 1600, 1100)

                'Try
                '    Dim Reference_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Reference")
                '    MyGraphics.DrawString("Ref: " & Reference_NodeList(0).SelectSingleNode("ReferenceID").InnerText, MyMediumFont, New SolidBrush(Color.Black), 4, 1110)


                '    MyGraphics.DrawString("Account No: " & MyXML.GetElementsByTagName("ShipperAccountNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 4, 1160)
                'Catch ex As Exception
                'End Try

                Try
                    Dim Reference_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Reference")
                    Try
                        If Reference_NodeList.Count = 0 Then
                            Reference_NodeList = MyXML.SelectNodes("/ShipmentResponse/Reference")
                        End If
                    Catch ex As Exception

                    End Try
                    Dim referencenumber As String = ""
                    Try
                        referencenumber = Reference_NodeList(0).SelectSingleNode("ReferenceID").InnerText
                        If referencenumber.Length > 25 Then
                            referencenumber.Insert(25, vbCrLf)
                        End If
                    Catch ex As Exception

                    End Try
                    MyGraphics.DrawString("Ref: " & referencenumber, MyMediumFont_REF, New SolidBrush(Color.Black), 4, 1160)


                    MyGraphics.DrawString("Account No: " & MyXML.GetElementsByTagName("ShipperAccountNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 4, 1110)
                Catch ex As Exception
                End Try


                Dim weightunits As String = ""
                If MyXML.GetElementsByTagName("WeightUnit")(0).InnerText = "K" Then
                    weightunits = "Kg"
                Else
                    weightunits = "LBS"
                End If
                MyGraphics.DrawString("Piece Weight: " & Pieces_NodeList(iCount).SelectSingleNode("Weight").InnerText & " " & weightunits, MyMediumFont, New SolidBrush(Color.Black), 600, 1110)
                Dim messagetime() As String = MyXML.GetElementsByTagName("MessageTime")(0).InnerText.Split("T")
                MyGraphics.DrawString("Ship Date: " & messagetime(0).ToString(), MyMediumFont, New SolidBrush(Color.Black), 600, 1190)

                MyGraphics.DrawString("Piece", MyMediumFont, New SolidBrush(Color.Black), 1300, 1110)
                Dim strPiece As String = (iCount + 1).ToString() & "/" & Pieces_NodeList.Count.ToString()
                MyGraphics.DrawString(strPiece, New Font("Arial", 70, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 1250, 1150)


                MyGraphics.DrawLine(myPen, 0, 1260, 1600, 1260)
                MyGraphics.DrawString("Content: " & MyXML.GetElementsByTagName("CourierMessage")(0).InnerText, My12SmallFont, New SolidBrush(Color.Black), 4, 1264)

                ' **************************************  FIRST BARCODE *********************

                Dim imgWayBill As System.Drawing.Image
                Dim bImage As Byte()
                bImage = Convert.FromBase64String(MyXML.GetElementsByTagName("AWBBarCode")(0).InnerText)
                imgWayBill = byteArrayToImage(bImage)
                'MyGraphics.DrawImage(imgWayBill, 90, 1350, 990, 400)  ' 990,390  is 90% ok  --- 810 80% ok

                MyGraphics.DrawImage(imgWayBill, 10, 1350, 990, 400)

                Dim strWayBill As String = MyXML.GetElementsByTagName("AirwayBillNumber")(0).InnerText
                MyGraphics.DrawString("WAYBILL" & strWayBill.Substring(0, 2) & " " & strWayBill.Substring(2, 4) & " " & strWayBill.Substring(6, 4), My14SmallFont, New SolidBrush(Color.Black), 400, 1780)

                ' *******************************  SECOND BARCODE ********************************

                Dim imgWayBill1 As System.Drawing.Image
                Dim bImage1 As Byte()
                bImage1 = Convert.FromBase64String(MyXML.GetElementsByTagName("DHLRoutingBarCode")(0).InnerText)
                imgWayBill1 = byteArrayToImage(bImage1)
                MyGraphics.DrawImage(imgWayBill1, 12, 1834, 960, 390) '---95% ok
                'MyGraphics.DrawImage(imgWayBill1, 18, 1834, 1462, 390) '---95% ok
                'MyGraphics.DrawImage(imgWayBill1, 110, 1834, 1388, 390) '
                Dim DHLRouting As String = MyXML.GetElementsByTagName("DHLRoutingCode")(0).InnerText
                MyGraphics.DrawString("(" & MyXML.GetElementsByTagName("DHLRoutingDataId")(0).InnerText & ") " & DHLRouting, My14SmallFont, New SolidBrush(Color.Black), 400, 2240)


                '*******************  THIRD BARCODE ************************

                Dim imgWayBill2 As System.Drawing.Image
                Dim bImage2 As Byte()
                Dim strImage As String = Pieces_NodeList(iCount).SelectSingleNode("LicensePlateBarCode").InnerText
                bImage2 = Convert.FromBase64String(Pieces_NodeList(iCount).SelectSingleNode("LicensePlateBarCode").InnerText)
                imgWayBill2 = byteArrayToImage(bImage2)
                MyGraphics.DrawImage(imgWayBill2, 90, 2300, 1200, 390)

                Dim DHLLicense As String = Pieces_NodeList(iCount).SelectSingleNode("LicensePlate").InnerText
                MyGraphics.DrawString("(" & Pieces_NodeList(iCount).SelectSingleNode("DataIdentifier").InnerText & ")" & DHLLicense.Substring(0, 4) & " " & DHLLicense.Substring(4, 4) & " " & DHLLicense.Substring(8, 4) & " " & DHLLicense.Substring(12, 4) & " " & DHLLicense.Substring(16, DHLLicense.Length - 16), My14SmallFont, New SolidBrush(Color.Black), 400, 2700)



                Try

                    If twodbarcodedata <> "" Then

                        Dim dxml As New XmlDocument
                        dxml.LoadXml(twodbarcodedata)
                        Dim img2data As Image = createThumbBarcodePDF(dxml.GetElementsByTagName("TWODDATA")(iCount).InnerText)
                        MyGraphics.CompositingQuality = Drawing2D.CompositingQuality.AssumeLinear
                        MyGraphics.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
                        MyGraphics.DrawImage(img2data, 65, 2820, img2data.Width * 2, 300)

                    End If
                Catch ex As Exception

                End Try

                Dim TrackingNo As String = MyXML.GetElementsByTagName("AirwayBillNumber")(0).InnerText
                Dim labelpath As String = "C:\shipping\"
                'printstr = labelpath & TrackingNo & "_" & LCount & ".gif"
                'If File.Exists(printstr) Then
                '    File.Delete(printstr)
                'End If
                'bmpImage.SetResolution(400, 600)
                'bmpImage.Save(printstr, Imaging.ImageFormat.Gif)

                'printstr = "C:\shipping\AWB.PNG"
                Dim sPrinterID As String = printername
                If sPrinterID = "" Then
                    sPrinterID = "ECSSHIP"
                End If


                'Try
                '    If Not sPrinterID Is Nothing Then
                '        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                '        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                '        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                '        PrintDocument2.DefaultPageSettings.Margins.Bottom = 20


                '        If globalprinter <> "" Then
                '            PrintDocument2.PrinterSettings.PrinterName = globalprinter 'printername
                '        Else
                '            PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                '        End If

                '        AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                '        PrintDocument2.Print()
                '    End If

                'Catch ex As Exception
                '    MsgBox("Printing Exception : " & ex.Message)
                'End Try
                LCount = LCount + 1
            Next


            generateShipmentDHL(strxml, LCount, printername)

        Catch ex As Exception

        End Try



        Return ""
    End Function

    Public Function GenerateBigDHL(ByVal strxml As String, ByVal printername As String) As String
        Try


            Try

                strxml = strxml.Replace("""", "'")
                strxml = strxml.Replace("<?xml version='1.0' encoding='UTF-8'?>", "<?xml version='1.0' encoding='iso-8859-1'?>")
            Catch ex As Exception

            End Try
            strxml = strxml.Replace("res:ShipmentValidateResponse", "ShipmentValidateResponse")
            Dim MyXML As XmlDocument = New XmlDocument()
            MyXML.LoadXml(strxml)
            carrier = "DHL"
            Dim Pieces_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Pieces/Piece")


            Try

                If Pieces_NodeList.Count = 0 Then
                    strxml = strxml.Replace("res:ShipmentResponse", "ShipmentResponse")
                    MyXML.LoadXml(strxml)
                    carrier = "DHL"
                    Pieces_NodeList = MyXML.SelectNodes("/ShipmentResponse/Pieces/Piece")
                End If
            Catch ex As Exception

            End Try
            Dim lblno As Integer = 0
            Dim LCount As Integer = 0
            For iCount As Integer = 0 To Pieces_NodeList.Count - 1

                LCount = LCount + 1
            Next


            generateShipmentDHL(strxml, LCount, printername)

        Catch ex As Exception

        End Try



        Return ""
    End Function

    Function createThumbBarcodePDF(ByVal twoddata As String) As System.Drawing.Bitmap


        Dim b As New BarcodeLib.Barcode.Linear.Linear
        b.Data = twoddata
        b.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Pixel
        b.BarWidth = 2
        'b.BarRatio = 0.3333333F
        b.LeftMargin = 0
        'b.RightMargin = 0
        b.TopMargin = 0
        'b.BottomMargin = 0
        b.ShowText = True
        b.TextFont = New Font("Thahoma", 20)
        'b.Rows = 7
        'b.Columns = 5

        '
        'b.ECL = BarcodeLib.Barcode.PDF417.ErrorCorrectionLevel.Level_2
        'b.Compact = False

        'b.ImageFormat = System.Drawing.Imaging.ImageFormat.Png
        Dim imn As String = lookupfolder & "shipping\" & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & Now.Millisecond & ".png"

        Try
            System.IO.File.Delete(imn)
        Catch ex As Exception

        End Try
        b.drawBarcode(imn)
        Dim im As Image = Image.FromFile(imn)
        Return im


        'Dim b As New BarcodeLib.Barcode.PDF417.PDF417
        'b.Data = twoddata
        'b.UOM = BarcodeLib.Barcode.Linear.UnitOfMeasure.Pixel
        'b.BarWidth = 2
        'b.BarRatio = 0.3333333F
        'b.LeftMargin = 0
        'b.RightMargin = 0
        'b.TopMargin = 0
        'b.BottomMargin = 0


        'b.Rows = 7
        'b.Columns = 5


        'b.ECL = BarcodeLib.Barcode.PDF417.ErrorCorrectionLevel.Level_2
        'b.Compact = False

        'b.ImageFormat = System.Drawing.Imaging.ImageFormat.Png
        'Dim imn As String = "C:\shipping\" & Now.Hour & Now.Minute & Now.Second & ".png"
        'b.drawBarcode(imn)
        'Dim im As Image = Image.FromFile(imn)
        'Return im
    End Function


    Public Function generateShipmentDHL(ByVal strXML As String, ByVal lblCount As Integer, ByVal printername As String) As String
        Dim MyXML As XmlDocument = New XmlDocument()
        MyXML.LoadXml(strXML)
        carrier = "DHL"
        Dim Pieces_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Pieces/Piece")
        Try
            If Pieces_NodeList.Count = 0 Then
                Pieces_NodeList = MyXML.SelectNodes("/ShipmentResponse/Pieces/Piece")
            End If
        Catch ex As Exception

        End Try
        Dim dblWeight As Double = 0 & decimalseparator & 0
        Dim actualDcp As String = ""
        Dim strWeight As String = ""
        For iWeight As Integer = 0 To Pieces_NodeList.Count - 1
            Try
                If Pieces_NodeList(iWeight).SelectSingleNode("Weight").InnerText.Contains(".") Then
                    actualDcp = "."
                Else
                    actualDcp = ","
                End If
                ' dblWeight = dblWeight + CDbl(Pieces_NodeList(iWeight).SelectSingleNode("Weight").InnerText.Replace(actualDcp, decimalseparator))
                dblWeight = dblWeight + CDbl(Pieces_NodeList(iWeight).SelectSingleNode("Weight").InnerText)
                Try
                    strWeight = dblWeight.ToString("#0" & actualDcp & "00")
                Catch ex As Exception

                End Try
            Catch ex As Exception
                dblWeight = dblWeight + 0 & decimalseparator & 0
            End Try

        Next
        Dim lblno As Integer = 0


        Dim bmpImage As New System.Drawing.Bitmap(1, 1)
        '// Create the Font object for the image text drawing.
        Dim My8SmallFont As New Font("Arial", 8, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim My12SmallFont As New Font("Arial", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim My14SmallFont As New Font("Arial", 19, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyMediumFont_REF As New Font("Arial", 19, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont As New Font("Arial", 45, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyHeaderFont1 As New Font("Arial", 60, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
        Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

        Dim MyGraphics As Graphics
        MyGraphics = Graphics.FromImage(bmpImage)
        bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(800, 1600))
        MyGraphics = Graphics.FromImage(bmpImage)
        MyGraphics.Clear(Color.White)


        Dim myBrush As New SolidBrush(Color.Black)
        Dim myPen As New Pen(myBrush, 4)

        ' MyGraphics.DrawRectangle(myPen, New Rectangle(0, 0, 799, 1159))

        MyGraphics.DrawLine(myPen, 0, 70, 800, 70)
        'XML PI v4.0
        MyGraphics.DrawString("*ARCHIVE DOC*", MyMediumFont, New SolidBrush(Color.Black), 55, 15)
        MyGraphics.DrawString("Do not attach to package!", New Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 53, 45)
        MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(350, 0, 500, 69))
        MyGraphics.DrawString(MyXML.GetElementsByTagName("ProductContentCode")(0).InnerText, MyHeaderFont, New SolidBrush(Color.White), 351, 2)
        Try
            Dim imgDHL As System.Drawing.Bitmap
            imgDHL = System.Drawing.Bitmap.FromFile("DHL Express.JPG") 'Purolator Logo
            MyGraphics.DrawImage(imgDHL, 501, 1, 298, 69)
        Catch ex As Exception
        End Try

        Dim addrpoint As Integer = 72
        Dim Shipper_nodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Shipper")
        Try
            If Shipper_nodelist.Count = 0 Then
                Shipper_nodelist = MyXML.SelectNodes("/ShipmentResponse/Shipper")
            End If
        Catch ex As Exception

        End Try
        MyGraphics.DrawString("From: ", MyMediumFont, New SolidBrush(Color.Black), 10, 72)
        MyGraphics.DrawString(Shipper_nodelist(0).SelectSingleNode("CompanyName").InnerText, My14SmallFont, New SolidBrush(Color.Black), 85, addrpoint) '75, 72) 'Shipper Company Name
        addrpoint = addrpoint + 25
        MyGraphics.DrawString("Origin", New Font("Arial", 22, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 650, 72)
        Try
            If Shipper_nodelist(0).SelectNodes("Contact")(0).SelectSingleNode("PersonName").InnerText <> "." Then
                MyGraphics.DrawString(Shipper_nodelist(0).SelectNodes("Contact")(0).SelectSingleNode("PersonName").InnerText, My14SmallFont, New SolidBrush(Color.Black), 85, addrpoint) '75, 92) 'Shipper contact Name
                addrpoint = addrpoint + 25
            End If

        Catch ex As Exception

        End Try

        Dim Shipper_AddressNodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Shipper/AddressLine1")

        Try
            If Shipper_AddressNodelist.Count = 0 Then
                Shipper_AddressNodelist = MyXML.SelectNodes("/ShipmentResponse/Shipper/AddressLine1")
            End If
        Catch ex As Exception

        End Try
        Dim Shipper_AddressNodelist2 As XmlNodeList = MyXML.SelectNodes("/ShipmentResponse/Shipper/AddressLine2")

        MyGraphics.DrawString(Shipper_AddressNodelist(0).InnerText.TrimStart, My14SmallFont, New SolidBrush(Color.Black), 85, addrpoint) '75, 112) 'Shipper Address Line1 
        addrpoint = addrpoint + 25
        If Shipper_AddressNodelist2.Count > 0 Then
            MyGraphics.DrawString(Shipper_AddressNodelist2(0).InnerText, My14SmallFont, New SolidBrush(Color.Black), 85, addrpoint) '75, 132) 'Shipper Address Line2 
            addrpoint = addrpoint + 25
        End If

        MyGraphics.DrawString("Ph: " & Shipper_nodelist(0).SelectNodes("Contact")(0).SelectSingleNode("PhoneNumber").InnerText, New Font("Arial", 22, FontStyle.Regular, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 400, 152) 'Shipper contact Name

        Try
            MyGraphics.DrawString(Shipper_nodelist(0).SelectSingleNode("City").InnerText & " " & Shipper_nodelist(0).SelectSingleNode("DivisionCode").InnerText & " " & Shipper_nodelist(0).SelectSingleNode("PostalCode").InnerText, New Font("Arial", 18, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 85, addrpoint) '75, 172) 'Shipper City,Division code and Postal code
            addrpoint = addrpoint + 25
        Catch ex As Exception
            MyGraphics.DrawString(Shipper_nodelist(0).SelectSingleNode("City").InnerText & " " & Shipper_nodelist(0).SelectSingleNode("PostalCode").InnerText, New Font("Arial", 18, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 85, addrpoint) '75, 172) 'Shipper City and Postal code
            addrpoint = addrpoint + 25
        End Try
        MyGraphics.DrawString(Shipper_nodelist(0).SelectSingleNode("CountryName").InnerText, New Font("Arial", 18, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 85, addrpoint) '75, 192) 'Shipper CountryName
        Try
            MyGraphics.DrawString(MyXML.SelectSingleNode("/ShipmentValidateResponse/OriginServiceArea/ServiceAreaCode").InnerText, New Font("Arial", 18, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 650, 100)
        Catch ex As Exception
            MyGraphics.DrawString(MyXML.SelectSingleNode("/ShipmentResponse/OriginServiceArea/ServiceAreaCode").InnerText, New Font("Arial", 18, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 650, 100)
        End Try



        Dim raddrpoint As Integer = 222
        Dim xpoint As Integer = raddrpoint
        MyGraphics.DrawLine(myPen, 0, 220, 800, 220)
        Dim Consignee_nodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Consignee")
        Try
            If Consignee_nodelist.Count = 0 Then
                Consignee_nodelist = MyXML.SelectNodes("/ShipmentResponse/Consignee")
            End If
        Catch ex As Exception

        End Try
        MyGraphics.DrawString("To: ", MyMediumFont, New SolidBrush(Color.Black), 10, 222)
        MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CompanyName").InnerText, MyMediumFont, New SolidBrush(Color.Black), 60, raddrpoint) '50, 222) 'Consignee Company Name
        raddrpoint = raddrpoint + 40
        xpoint = xpoint + 30
        MyGraphics.DrawString("Ph: " & Consignee_nodelist(0).SelectNodes("Contact")(0).SelectSingleNode("PhoneNumber").InnerText, MyMediumFont, New SolidBrush(Color.Black), 525, 252) 'Consignee Phone Number

        Try
            If Consignee_nodelist(0).SelectNodes("Contact")(0).SelectSingleNode("PersonName").InnerText.Trim <> "." Then
                MyGraphics.DrawString(Consignee_nodelist(0).SelectNodes("Contact")(0).SelectSingleNode("PersonName").InnerText, MyMediumFont, New SolidBrush(Color.Black), 60, xpoint) '242) 'Consignee Contact Name
                raddrpoint = raddrpoint + 40
                xpoint = xpoint + 30
            End If
        Catch ex As Exception
        End Try




        Dim Consignee_AddressNodelist As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Consignee/AddressLine1")
        Try
            If Consignee_AddressNodelist.Count = 0 Then
                Consignee_AddressNodelist = MyXML.SelectNodes("/ShipmentResponse/Consignee/AddressLine1")
            End If
        Catch ex As Exception

        End Try

        MyGraphics.DrawString(Consignee_AddressNodelist(0).InnerText.TrimStart, MyMediumFont, New SolidBrush(Color.Black), 60, xpoint) '50, 262) 'Consignee Address Line1 
        xpoint = xpoint + 30
        raddrpoint = raddrpoint + 40

        Dim Consignee_AddressNodelist2 As XmlNodeList = MyXML.SelectNodes("/ShipmentResponse/Consignee/AddressLine2")
        If Consignee_AddressNodelist2.Count > 0 Then
            Try
                If Consignee_AddressNodelist2.Count > 0 Then
                    MyGraphics.DrawString(Consignee_AddressNodelist2(0).InnerText.TrimStart, MyMediumFont, New SolidBrush(Color.Black), 60, xpoint) 'Consignee Address Line2 
                    xpoint = xpoint + 30
                    raddrpoint = raddrpoint + 40
                End If
            Catch ex As Exception

            End Try
        End If
        Dim Consignee_AddressNodelist3 As XmlNodeList = MyXML.SelectNodes("/ShipmentResponse/Consignee/AddressLine3")
        If Consignee_AddressNodelist3.Count > 0 Then
            Try
                If Consignee_AddressNodelist3.Count > 0 Then
                    MyGraphics.DrawString(Consignee_AddressNodelist3(0).InnerText.TrimStart, MyMediumFont, New SolidBrush(Color.Black), 60, xpoint) 'Consignee Address Line2 
                    xpoint = xpoint + 30
                    raddrpoint = raddrpoint + 40
                End If
            Catch ex As Exception

            End Try
        End If
        Try
            Try
                If Consignee_nodelist(0).SelectSingleNode("City").InnerText <> "" Then
                    MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("City").InnerText & " " & Consignee_nodelist(0).SelectSingleNode("DivisionCode").InnerText & " " & Consignee_nodelist(0).SelectSingleNode("PostalCode").InnerText, New Font("Arial", 22, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, xpoint) '50, 362) 'Consignee City,Division code and Postal code
                    raddrpoint = raddrpoint + 40
                    xpoint = xpoint + 30
                End If
            Catch ex As Exception
                Try
                    MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("City").InnerText & " " & Consignee_nodelist(0).SelectSingleNode("PostalCode").InnerText, New Font("Arial", 22, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, xpoint) '50, 362) 'Consignee City and Postal code
                    raddrpoint = raddrpoint + 40
                    xpoint = xpoint + 30
                Catch ex1 As Exception

                End Try
            End Try

        Catch ex As Exception
            Try
                MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("City").InnerText & " " & Consignee_nodelist(0).SelectSingleNode("PostalCode").InnerText, New Font("Arial", 22, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, xpoint) '50, 362) 'Consignee City and Postal code
                raddrpoint = raddrpoint + 40
                xpoint = xpoint + 30
            Catch ex1 As Exception
            End Try
        End Try
        MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryName").InnerText.ToUpper, New Font("Arial", 22, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 60, xpoint) '50, 382) 'Shipper CountryName

        MyGraphics.DrawLine(myPen, 0, 430, 800, 430)
        Try
            MyGraphics.DrawString(MyXML.SelectSingleNode("/ShipmentValidateResponse/OriginServiceArea/OutboundSortCode").InnerText, New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 5, 442) 'Consignee CountryCode and Destination Service area code
        Catch ex As Exception
            MyGraphics.DrawString(MyXML.SelectSingleNode("/ShipmentResponse/OriginServiceArea/OutboundSortCode").InnerText, New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 5, 442) 'Consignee CountryCode and Destination Service area code
        End Try





        Try
            Try
                If MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/FacilityCode").InnerText <> "" Then

                    'MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/ServiceAreaCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/FacilityCode").InnerText, New Font("Arial", 80, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 600, 864)
                    MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/ServiceAreaCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/FacilityCode").InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 432)
                Else
                    MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/ServiceAreaCode").InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 300, 432) 'Consignee CountryCode and Destination Service area code
                End If
            Catch ex As Exception

                Try



                    If MyXML.SelectSingleNode("/ShipmentResponse/DestinationServiceArea/FacilityCode").InnerText <> "" Then

                        'MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/ServiceAreaCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/FacilityCode").InnerText, New Font("Arial", 80, FontStyle.Bold, GraphicsUnit.Point), New SolidBrush(Color.Black), 600, 864)
                        MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentResponse/DestinationServiceArea/ServiceAreaCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentResponse/DestinationServiceArea/FacilityCode").InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 200, 432)
                    Else
                        MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentResponse/DestinationServiceArea/ServiceAreaCode").InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 300, 432) 'Consignee CountryCode and Destination Service area code
                    End If



                Catch ex1 As Exception

                End Try



            End Try
        Catch ex As Exception
            MyGraphics.DrawString(Consignee_nodelist(0).SelectSingleNode("CountryCode").InnerText & "-" & MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/ServiceAreaCode").InnerText, New Font("Arial", 40, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 300, 432) 'Consignee CountryCode and Destination Service area code
        End Try


        Try
            MyGraphics.DrawString(MyXML.SelectSingleNode("/ShipmentValidateResponse/DestinationServiceArea/InboundSortCode").InnerText, New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 650, 442) 'Consignee CountryCode and Destination Service area code
        Catch ex As Exception
            MyGraphics.DrawString(MyXML.SelectSingleNode("/ShipmentResponse/DestinationServiceArea/InboundSortCode").InnerText, New Font("Arial", 30, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 650, 442) 'Consignee CountryCode and Destination Service area code
        End Try
        MyGraphics.DrawLine(myPen, 0, 500, 800, 500)
        Dim InternalService_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/InternalServiceCode")
        Try
            If InternalService_NodeList.Count = 0 Then
                InternalService_NodeList = MyXML.SelectNodes("/ShipmentResponse/InternalServiceCode")
            End If
        Catch ex As Exception

        End Try
        Dim strInternalSerice As String = ""
        If InternalService_NodeList.Count > 0 Then
            For i As Integer = 0 To InternalService_NodeList.Count - 1
                If i = 0 Then
                    strInternalSerice = strInternalSerice & InternalService_NodeList(i).InnerText
                Else
                    strInternalSerice = InternalService_NodeList(i).InnerText & "-" & strInternalSerice
                    'strInternalSerice = strInternalSerice & "-" & InternalService_NodeList(i).InnerText
                End If
            Next
            Try
                'strInternalSerice = strInternalSerice + "-DTP"
                'Try
                '    If strInternalSerice.ToUpper.Contains("DTP") Then
                '    Else
                '        strInternalSerice = strInternalSerice + "-DTP"
                '    End If
                'Catch ex As Exception

                'End Try
                Try
                    If strxmlreq.GetElementsByTagName("DocImages").Count > 0 Then
                        'strInternalSerice = strInternalSerice + "-PLT"
                        Try
                            If strInternalSerice.ToUpper.Contains("PLT") Then
                            Else
                                strInternalSerice = strInternalSerice + "-PLT"
                            End If
                        Catch ex As Exception

                        End Try
                    End If
                Catch ex As Exception

                End Try
            Catch ex As Exception

            End Try
            MyGraphics.FillRectangle(New SolidBrush(Color.Black), New Rectangle(0, 500, strInternalSerice.Length * 100, 100))
            MyGraphics.DrawString(strInternalSerice, MyHeaderFont1, New SolidBrush(Color.White), 0, 494)

        End If
        MyGraphics.DrawString("Day", MyMediumFont, New SolidBrush(Color.Black), 550, 500)
        MyGraphics.DrawString(MyXML.GetElementsByTagName("DeliveryDateCode")(0).InnerText, New Font("Arial", 10, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 550, 525)
        MyGraphics.DrawString("Time", MyMediumFont, New SolidBrush(Color.Black), 650, 500)
        MyGraphics.DrawString(MyXML.GetElementsByTagName("DeliveryTimeCode")(0).InnerText, New Font("Arial", 10, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 650, 525)
        MyGraphics.DrawLine(myPen, 0, 600, 800, 600)

        Dim Billing_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Billing")
        Try
            If Billing_NodeList.Count = 0 Then
                Billing_NodeList = MyXML.SelectNodes("/ShipmentResponse/Billing")
            End If
        Catch ex As Exception

        End Try
        MyGraphics.DrawString("Account No: " & Billing_NodeList(0).SelectSingleNode("ShipperAccountNumber").InnerText, MyMediumFont, New SolidBrush(Color.Black), 15, 610)

        Try
            Dim Reference_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Reference")
            Try
                If Reference_NodeList.Count = 0 Then
                    Reference_NodeList = MyXML.SelectNodes("/ShipmentResponse/Reference")
                End If
            Catch ex As Exception

            End Try
            Dim refnumber As String = ""
            Try

                refnumber = Reference_NodeList(0).SelectSingleNode("ReferenceID").InnerText
                If refnumber.Length > 25 Then
                    refnumber.Insert(25, vbCrLf)
                End If
            Catch ex As Exception

            End Try
            MyGraphics.DrawString("Ref: " & refnumber, MyMediumFont_REF, New SolidBrush(Color.Black), 15, 650)
        Catch ex As Exception
        End Try

        Dim weightunits As String = ""
        If MyXML.GetElementsByTagName("WeightUnit")(0).InnerText = "K" Then
            weightunits = "Kg"
        Else
            weightunits = "LBS"
        End If
        Try
            'Pieces_NodeList(iWeight).SelectSingleNode("Weight").InnerText
            'For iWeight1 As Integer = 0 To Pieces_NodeList.Count - 1
            MyGraphics.DrawString("Piece Weight: " & strWeight & " " & weightunits, MyMediumFont, New SolidBrush(Color.Black), 360, 610)
            'Next
        Catch ex As Exception

        End Try
        'MyGraphics.DrawString("Piece Weight: " & dblWeight & " " & weightunits, MyMediumFont, New SolidBrush(Color.Black), 360, 610)
        Dim messagetime() As String = MyXML.GetElementsByTagName("MessageTime")(0).InnerText.Split("T")
        MyGraphics.DrawString("Ship Date: " & messagetime(0).ToString(), MyMediumFont, New SolidBrush(Color.Black), 360, 670)

        MyGraphics.DrawString("Piece", MyMediumFont, New SolidBrush(Color.Black), 650, 610)
        Dim strPiece As String = Pieces_NodeList.Count.ToString()
        MyGraphics.DrawString(strPiece, New Font("Arial", 35, FontStyle.Bold, GraphicsUnit.Pixel), New SolidBrush(Color.Black), 650, 650)

        MyGraphics.DrawLine(myPen, 0, 700, 800, 700)

        MyGraphics.DrawString("DHL standard Terms and Conditions apply.Warsaw convention may also apply.", My12SmallFont, New SolidBrush(Color.Black), 15, 720)
        MyGraphics.DrawString("Shipment may be carried via intermediate stopping places DHL deems appropriate.", My12SmallFont, New SolidBrush(Color.Black), 15, 740)
        MyGraphics.DrawString("Content: " & MyXML.GetElementsByTagName("CourierMessage")(0).InnerText, My12SmallFont, New SolidBrush(Color.Black), 15, 760)


        Dim imgWayBill As System.Drawing.Image
        Dim bImage As Byte()
        bImage = Convert.FromBase64String(MyXML.GetElementsByTagName("AWBBarCode")(0).InnerText)
        imgWayBill = byteArrayToImage(bImage)
        MyGraphics.DrawImage(imgWayBill, 80, 800, 495, 200)

        '10, 1350, 990, 400)


        Dim strWayBill As String = MyXML.GetElementsByTagName("AirwayBillNumber")(0).InnerText
        MyGraphics.DrawString("WAYBILL : " & strWayBill.Substring(0, 2) & " " & strWayBill.Substring(2, 4) & " " & strWayBill.Substring(6, 4), My14SmallFont, New SolidBrush(Color.Black), 270, 1025)


        MyGraphics.DrawLine(myPen, 0, 1050, 800, 1050)

        MyGraphics.DrawString("Product", MyMediumFont, New SolidBrush(Color.Black), 15, 1100)
        MyGraphics.DrawString(":", MyMediumFont, New SolidBrush(Color.Black), 200, 1100)
        MyGraphics.DrawString(MyXML.GetElementsByTagName("GlobalProductCode")(0).InnerText & " " & MyXML.GetElementsByTagName("ProductShortName")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 235, 1100)


        strInternalSerice = ""
        If InternalService_NodeList.Count > 0 Then
            For i As Integer = 0 To InternalService_NodeList.Count - 1
                If i = 0 Then
                    strInternalSerice = strInternalSerice & InternalService_NodeList(i).InnerText
                ElseIf i = 1 Then
                    ' strInternalSerice = InternalService_NodeList(i).InnerText & "-" & strInternalSerice
                    strInternalSerice = strInternalSerice
                End If
            Next

        End If


        'MyGraphics.DrawString("Service", MyMediumFont, New SolidBrush(Color.Black), 15, 1060)
        'MyGraphics.DrawString(": Duties & Taxes Paid(DD)", MyMediumFont, New SolidBrush(Color.Black), 200, 1060)
        Try
            '************************Duties & Taxes condition*****************
            If strInternalSerice.ToUpper().Contains("DTP") Then
                MyGraphics.DrawString("Service", MyMediumFont, New SolidBrush(Color.Black), 15, 1060)
                MyGraphics.DrawString(": Duties & Taxes Paid(DD)", MyMediumFont, New SolidBrush(Color.Black), 200, 1060)
            Else
                MyGraphics.DrawString("Service", MyMediumFont, New SolidBrush(Color.Black), 15, 1060)
                MyGraphics.DrawString(": ", MyMediumFont, New SolidBrush(Color.Black), 200, 1060)
            End If
        Catch ex As Exception
            MyGraphics.DrawString("Service", MyMediumFont, New SolidBrush(Color.Black), 15, 1060)
            MyGraphics.DrawString(": ", MyMediumFont, New SolidBrush(Color.Black), 200, 1060)
        End Try

        '........................01-Dec-17 : As per the customer request we have commented this line.............
        'Try

        '    If Shipper_nodelist(0).SelectSingleNode("CountryCode").InnerText <> "CN" Then
        '        MyGraphics.DrawString(strInternalSerice, MyMediumFont, New SolidBrush(Color.Black), 235, 1060)
        '    End If

        'Catch ex As Exception

        'End Try



        MyGraphics.DrawString("Billing Account ", MyMediumFont, New SolidBrush(Color.Black), 15, 1140)
        MyGraphics.DrawString(":", MyMediumFont, New SolidBrush(Color.Black), 200, 1140)
        Dim nodes As XmlNode
        'nodes = MyXML.SelectSingleNode("BillingAccountNumber")

        'If Not nodes Is Nothing Then

        Try
            MyGraphics.DrawString(MyXML.GetElementsByTagName("BillingAccountNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 235, 1140)
        Catch ex As Exception

        End Try
        '    MyGraphics.DrawString(MyXML.GetElementsByTagName("BillingAccountNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 215, 1140)
        'End If


        MyGraphics.DrawString("DTP Account", MyMediumFont, New SolidBrush(Color.Black), 15, 1180)
        MyGraphics.DrawString(":", MyMediumFont, New SolidBrush(Color.Black), 200, 1180)

        nodes = MyXML.SelectSingleNode("DutyAccountNumber")
        'If Not nodes Is Nothing Then
        Try
            MyGraphics.DrawString(MyXML.GetElementsByTagName("DutyAccountNumber")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 235, 1180)
        Catch ex As Exception

        End Try

        'End If

        MyGraphics.DrawString("Insurance Value", MyMediumFont, New SolidBrush(Color.Black), 15, 1220)
        MyGraphics.DrawString(":", MyMediumFont, New SolidBrush(Color.Black), 200, 955)

        Dim SplService_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/SpecialService")
        Try
            If SplService_NodeList.Count = 0 Then
                SplService_NodeList = MyXML.SelectNodes("/ShipmentResponse/SpecialService")
            End If
        Catch ex As Exception

        End Try
        Dim insValue As String = ""
        Dim insCurrency As String = ""

        If SplService_NodeList.Count > 0 Then
            For iSpl As Integer = 0 To SplService_NodeList.Count - 1
                If SplService_NodeList(iSpl).SelectSingleNode("SpecialServiceType").InnerText = "I" Then
                    insValue = SplService_NodeList(iSpl).SelectSingleNode("ChargeValue").InnerText
                    insCurrency = SplService_NodeList(iSpl).SelectSingleNode("CurrencyCode").InnerText
                End If
            Next

        End If
        If insValue <> "" Then
            MyGraphics.DrawString(insValue & "" & insCurrency, MyMediumFont, New SolidBrush(Color.Black), 215, 1220)
        End If

        MyGraphics.DrawString("Declared Value", MyMediumFont, New SolidBrush(Color.Black), 15, 1260)
        MyGraphics.DrawString(":", MyMediumFont, New SolidBrush(Color.Black), 200, 1260)
        Try

            If Shipper_nodelist(0).SelectSingleNode("CountryCode").InnerText <> "CN" Then
                Dim Duitable_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Dutiable")
                Try
                    If Duitable_NodeList.Count = 0 Then
                        Duitable_NodeList = MyXML.SelectNodes("/ShipmentResponse/Dutiable")
                    End If
                Catch ex As Exception

                End Try
                If Duitable_NodeList.Count > 0 Then
                    Try
                        If Val(Duitable_NodeList(0).SelectSingleNode("DeclaredValue").InnerText) > 0 Then
                            MyGraphics.DrawString(Duitable_NodeList(0).SelectSingleNode("DeclaredValue").InnerText & "" & Duitable_NodeList(0).SelectSingleNode("DeclaredCurrency").InnerText, MyMediumFont, New SolidBrush(Color.Black), 235, 1260)
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Else
                MyGraphics.DrawString("", MyMediumFont, New SolidBrush(Color.Black), 235, 1260)
            End If


        Catch ex As Exception
        End Try



        MyGraphics.DrawString("Terms of Trade", MyMediumFont, New SolidBrush(Color.Black), 15, 1300)
        MyGraphics.DrawString(":", MyMediumFont, New SolidBrush(Color.Black), 200, 1300)




        Try
            MyGraphics.DrawString(MyXML.GetElementsByTagName("TermsOfTrade")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 235, 1300)
        Catch ex As Exception
        End Try

        MyGraphics.DrawLine(myPen, 0, 1340, 800, 1340)
        MyGraphics.DrawString("License plates of Pieces in Shipment (continued):", My12SmallFont, New SolidBrush(Color.Black), 15, 1350)
        Dim left As Integer = 1380 '1050
        Dim horizontal As Integer = 15
        Dim pieceCount As Integer = 0

        For iPiece As Integer = 0 To Pieces_NodeList.Count - 1
            If iPiece <= 8 Then
                Dim DHLLicense As String = Pieces_NodeList(iPiece).SelectSingleNode("LicensePlate").InnerText
                MyGraphics.DrawString("- (" & Pieces_NodeList(iPiece).SelectSingleNode("DataIdentifier").InnerText & ")" & DHLLicense.Substring(0, 4) & " " & DHLLicense.Substring(4, 4) & " " & DHLLicense.Substring(8, 4) & " " & DHLLicense.Substring(12, 4) & " " & DHLLicense.Substring(16, DHLLicense.Length - 16), My12SmallFont, New SolidBrush(Color.Black), horizontal, left)
                left = left + 20
                pieceCount = pieceCount + 1
                If iPiece = 8 Then
                    left = 1380
                    horizontal = 275
                End If
            ElseIf iPiece <= 16 Then
                Dim DHLLicense As String = Pieces_NodeList(iPiece).SelectSingleNode("LicensePlate").InnerText
                MyGraphics.DrawString("- (" & Pieces_NodeList(iPiece).SelectSingleNode("DataIdentifier").InnerText & ")" & DHLLicense.Substring(0, 4) & " " & DHLLicense.Substring(4, 4) & " " & DHLLicense.Substring(8, 4) & " " & DHLLicense.Substring(12, 4) & " " & DHLLicense.Substring(16, DHLLicense.Length - 16), My12SmallFont, New SolidBrush(Color.Black), horizontal, left)
                left = left + 20
                pieceCount = pieceCount + 1
                If iPiece = 8 Then
                    left = 1380
                    horizontal = 535
                End If
            ElseIf iPiece <= 22 Then
                Dim DHLLicense As String = Pieces_NodeList(iPiece).SelectSingleNode("LicensePlate").InnerText
                MyGraphics.DrawString("- (" & Pieces_NodeList(iPiece).SelectSingleNode("DataIdentifier").InnerText & ")" & DHLLicense.Substring(0, 4) & " " & DHLLicense.Substring(4, 4) & " " & DHLLicense.Substring(8, 4) & " " & DHLLicense.Substring(12, 4) & " " & DHLLicense.Substring(16, DHLLicense.Length - 16), My12SmallFont, New SolidBrush(Color.Black), horizontal, left)
                left = left + 20
                pieceCount = pieceCount + 1
            End If


        Next



        MyGraphics.DrawLine(myPen, 0, 1580, 800, 1580)

        MyGraphics.DrawString("(Archive Page 1)", My12SmallFont, New SolidBrush(Color.Black), 600, 1560)
        Dim TrackingNo As String = MyXML.GetElementsByTagName("AirwayBillNumber")(0).InnerText
        ' Dim labelpath As String = "C:\shipping\"
        printstr = labelpath & TrackingNo & "_" & lblCount & ".gif"
        Try
            If File.Exists(printstr) Then
                File.Delete(printstr)
            End If
        Catch ex As Exception

        End Try

        bmpImage.Save(printstr, Imaging.ImageFormat.Gif)
        bmpImage.Dispose()

        Dim sPrinterID As String = printername
        If sPrinterID = "" Then
            sPrinterID = "ECSSHIP"
        End If

        'Try
        '    If Shipper_nodelist(0).SelectSingleNode("CountryCode").InnerText <> "CN" Then
        '        If sPrinterID = "" Then
        '            Dim ops As New PrinterSettings
        '            sPrinterID = ops.PrinterName

        '        End If
        '    Else

        '    End If
        'Catch ex As Exception
        'End Try

        Try
            If Not sPrinterID Is Nothing Then
                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                PrintDocument2.DefaultPageSettings.Margins.Left = 0
                PrintDocument2.DefaultPageSettings.Margins.Right = 0
                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                Try
                    PrintDocument2.PrinterSettings.Copies = archivelabel
                Catch ex As Exception

                End Try

                Try
                    If globalprinter <> "" Then
                        PrintDocument2.PrinterSettings.PrinterName = globalprinter 'printername
                    Else
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                    End If

                Catch ex As Exception

                End Try

                AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                PrintDocument2.Print()
            End If

        Catch ex As Exception
        End Try
        'If pieceCount < Pieces_NodeList.Count - 1 Then
        '    ' getShipmentLabel2(strXML, pieceCount, lblCount + 1)
        'End If

        Return ""
    End Function


    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Image
        im = Image.FromFile(printstr)

        carrier = carrier.ToUpper
        Select Case carrier
            Case "DHL"

                '  e.Graphics.DrawImage(im, New Rectangle(5, 5, 400, 700))

                e.Graphics.DrawImage(im, New Rectangle(5, 5, 400, labellength))

        End Select
        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub




    Public Function Test(ByVal strxml As String, ByVal printername As String) As String
        Try


            Try

                strxml = strxml.Replace("""", "'")
                strxml = strxml.Replace("<?xml version='1.0' encoding='UTF-8'?>", "<?xml version='1.0' encoding='iso-8859-1'?>")
            Catch ex As Exception

            End Try
            strxml = strxml.Replace("res:ShipmentValidateResponse", "ShipmentValidateResponse")
            Dim MyXML As XmlDocument = New XmlDocument()
            MyXML.LoadXml(strxml)
            carrier = "DHL"
            Dim Pieces_NodeList As XmlNodeList = MyXML.SelectNodes("/ShipmentValidateResponse/Pieces/Piece")
            Dim lblno As Integer = 0
            Dim LCount As Integer = 0
            For iCount As Integer = 0 To Pieces_NodeList.Count - 1
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                '// Create the Font object for the image text drawing.
                Dim My8SmallFontLine As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim My8SmallFont As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim My12SmallFont As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim My14SmallFont As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial", 36, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont_REF As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFont As New Font("Arial", 90, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFont As New Font("Tahoma", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics
                MyGraphics = Graphics.FromImage(bmpImage)
                'bmpImage = New Bitmap(bmpImage, New Size(6400, 11200))
                bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(1600, 2800))
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)
                Dim myBrush As New SolidBrush(Color.Black)
                Dim myPen As New Pen(myBrush, 4)
                MyGraphics.DrawRectangle(myPen, New Rectangle(0, 0, 1588, 2800))

                MyGraphics.DrawLine(myPen, 0, 140, 1600, 140)

                'MyGraphics.DrawString("****************************", My8SmallFontLine, Brushes.Black, 0, 140)
                ''XML PI v4.0

                ' **************************************  FIRST BARCODE *********************

                Dim imgWayBill As System.Drawing.Image
                Dim bImage As Byte()
                bImage = Convert.FromBase64String(MyXML.GetElementsByTagName("AWBBarCode")(0).InnerText)
                imgWayBill = byteArrayToImage(bImage)
                Image.FromStream(New MemoryStream(bImage))

                MyGraphics.DrawImage(Image.FromStream(New MemoryStream(bImage)), 5, 170, 1800, 420)




                Dim strWayBill As String = MyXML.GetElementsByTagName("AirwayBillNumber")(0).InnerText
                MyGraphics.DrawString("WAYBILL" & strWayBill.Substring(0, 2) & " " & strWayBill.Substring(2, 4) & " " & strWayBill.Substring(6, 4), My14SmallFont, New SolidBrush(Color.Black), 400, 1780)

                ' *******************************  SECOND BARCODE ********************************

                'Dim imgWayBill1 As System.Drawing.Image
                'Dim bImage1 As Byte()
                'bImage1 = Convert.FromBase64String(MyXML.GetElementsByTagName("DHLRoutingBarCode")(0).InnerText)
                'imgWayBill1 = byteArrayToImage(bImage1)
                'imgWayBill1.Save("C:\shipping\Route.Gif", Imaging.ImageFormat.Gif)
                ''MyGraphics.DrawImage(imgWayBill1, 5, 1834, 1400, 380)
                'MyGraphics.DrawImage(imgWayBill1, 5, 334, 1000, 160)

                'Dim DHLRouting As String = MyXML.GetElementsByTagName("DHLRoutingCode")(0).InnerText
                ''MyGraphics.DrawString("(" & MyXML.GetElementsByTagName("DHLRoutingDataId")(0).InnerText & ") " & DHLRouting, My14SmallFont, New SolidBrush(Color.Black), 200, 972)
                'MyGraphics.DrawString("(" & MyXML.GetElementsByTagName("DHLRoutingDataId")(0).InnerText & ") " & DHLRouting, My14SmallFont, New SolidBrush(Color.Black), 400, 2240)


                '*******************  THIRD BARCODE ************************

                'Dim imgWayBill2 As System.Drawing.Image
                'Dim bImage2 As Byte()
                'Dim strImage As String = Pieces_NodeList(iCount).SelectSingleNode("LicensePlateBarCode").InnerText
                'bImage2 = Convert.FromBase64String(Pieces_NodeList(iCount).SelectSingleNode("LicensePlateBarCode").InnerText)
                'imgWayBill2 = byteArrayToImage(bImage2)
                'imgWayBill2.Save("C:\shipping\LIC.jpeg")
                'MyGraphics.DrawImage(imgWayBill2, 90, 900, 600, 100)

                'Dim DHLLicense As String = Pieces_NodeList(iCount).SelectSingleNode("LicensePlate").InnerText
                'MyGraphics.DrawString("(" & Pieces_NodeList(iCount).SelectSingleNode("DataIdentifier").InnerText & ")" & DHLLicense.Substring(0, 4) & " " & DHLLicense.Substring(4, 4) & " " & DHLLicense.Substring(8, 4) & " " & DHLLicense.Substring(12, 4) & " " & DHLLicense.Substring(16, DHLLicense.Length - 16), My14SmallFont, New SolidBrush(Color.Black), 400, 2700)







                Dim TrackingNo As String = MyXML.GetElementsByTagName("AirwayBillNumber")(0).InnerText
                Dim labelpath As String = "C:\shipping\"
                printstr = labelpath & TrackingNo & "_" & LCount & ".GIF"
                If File.Exists(printstr) Then
                    File.Delete(printstr)
                End If
                bmpImage.SetResolution(400, 600)
                bmpImage.Save(printstr, Imaging.ImageFormat.Gif)

                '  printstr = "C:\shipping\Route.Gif"
                Dim sPrinterID As String = printername

                ' sPrinterID = "ECSSHIP"

                Try
                    If Not sPrinterID Is Nothing Then
                        PrintDocument2.DefaultPageSettings.Margins.Top = 0
                        PrintDocument2.DefaultPageSettings.Margins.Left = 0
                        PrintDocument2.DefaultPageSettings.Margins.Right = 0
                        PrintDocument2.DefaultPageSettings.Margins.Bottom = 20
                        PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                        PrintDocument2.PrinterSettings.Copies = 2
                        AddHandler PrintDocument2.PrintPage, AddressOf PrintDocument2_PrintPage
                        PrintDocument2.Print()
                    End If

                Catch ex As Exception
                    MsgBox("Printing Exception : " & ex.Message)
                End Try
                LCount = LCount + 1
            Next


            'generateShipmentDHL(strxml, LCount, printername)

        Catch ex As Exception

        End Try



        Return ""
    End Function


    Public Function byteArrayToImage(ByVal byteArrayIn As Byte()) As Image
        Dim ms As New MemoryStream(byteArrayIn)
        Dim returnImage As Image = Image.FromStream(ms)
        Return returnImage
    End Function

    Public Sub New()

    End Sub
End Class
