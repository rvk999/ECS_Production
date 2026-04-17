Imports System.Drawing
Imports System.io
Imports GenCode128
Imports System.Xml
Public Class DocLabel
    Public docxml As String
    Public packagenumber As Integer = 0
    Public delno As String
    Public imagepath As String
    Public imagename As String
    Public trackingnumber As String
    Public meterialnumber As String
    Public serialnumber As String
    Public shippingcost As String
    Public fullimagepath As String = ""
    Public packageoff As String = ""
    Public ListFreight As String
    Public mastertrackingnumber As String
    Public Freight As String
    Public Handling As String = ""
    Public Base As String = ""




    Public Function createjpegfile(track As String) As String
        Try

            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New Bitmap(1, 1)
            bmpOriginal = New Bitmap(bmpOriginal, New Size(800, 1200))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)

            grapicsNewPicture.DrawImage(imgOriginal, 10, 10, 780, 1180)
            imagename = imagename.ToUpper.Replace("GIF", "JPG")
            bmpOriginal.Save(imagepath & imagename, System.Drawing.Imaging.ImageFormat.Jpeg)

            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & imagename

        Catch ex As Exception

        End Try
    End Function
    Public Function generateUPSDOC_agilent(xmldata As String) As String
        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(xmldata)

            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New Bitmap(1, 1)
            bmpOriginal = New Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 400))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            grapicsNewPicture.DrawImage(imgOriginal, 3, 11)

            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)

            Dim mypen As New Pen(Color.Black, 2)
            grapicsNewPicture.DrawRectangle(mypen, 15, 1225, 775, 415)



            Dim sf As New StringFormat
            sf.Alignment = StringAlignment.Near

            MyMediumFont = New Font("Tahoma", 26, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("SalesOrder")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), New Rectangle(20, 1250, 760, 40), sf)  '20, 1250)
            sf.Alignment = StringAlignment.Far
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DeliveryNumber")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), New Rectangle(20, 1250, 760, 40), sf)  '500, 1250)

            MyMediumFont = New Font("Tahoma", 26, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            sf.Alignment = StringAlignment.Near
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("ReferenceField")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), New Rectangle(20, 1290, 760, 40), sf)

            Try
                Dim barcodevalue As String = mxml.GetElementsByTagName("HU")(0).InnerText
                If barcodevalue <> "" Then
                    Dim img1 As System.Drawing.Bitmap = Nothing
                    Dim bvalue As String = barcodevalue.Replace("(", "")
                    bvalue = bvalue.Replace(")", "")
                    bvalue = bvalue.Replace(" ", "")

                    img1 = DirectCast(GenCode128.Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                    grapicsNewPicture.DrawImage(img1, 100, 1350, 600, 100)
                    'grapicsNewPicture.DrawString("HU: " & barcodevalue, MyMediumFontdoc, New SolidBrush(Color.Black), 170, imgOriginal.Height + 150)
                    'labellength = labellength + 70
                End If
            Catch ex As Exception
            End Try


            MyMediumFont = New Font("Tahoma", 46, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            sf.Alignment = StringAlignment.Center
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("HU")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), New Rectangle(20, 1460, 760, 100), sf)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("CountryZip")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), New Rectangle(20, 1530, 760, 100), sf)




            bmpOriginal.Save(imagepath & "doc_" & imagename)

            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception

        End Try
    End Function
    Public Function generateFedEXDOC_with_ALFAFULLDoctab_CUSTOMERREF(ByVal xmldata As String, ByVal TotalNetCharge As String, ByVal DiscountFreight As String, ByVal TotalSurcharge As String) As String

        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(xmldata)

            Dim orgpath As String = imagepath & imagename
            Try
                orgpath = orglabel
            Catch ex As Exception
            End Try

            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 200))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 13, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 2, 4)

            Dim stPnt As Integer = 20
            ' grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height, imgOriginal.Width, imgOriginal.Height)


            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocInvoice")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, imgOriginal.Height + 20)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocCustomer")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, imgOriginal.Height + 45)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocDept")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, imgOriginal.Height + 70)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocPONumber")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, imgOriginal.Height + 95)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocNotes")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, imgOriginal.Height + 120)

            grapicsNewPicture.DrawString("TRCK:  " + trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 300, imgOriginal.Height + 20)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocShipDate")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 300, imgOriginal.Height + 45)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocWeight")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 300, imgOriginal.Height + 70)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocCod")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 300, imgOriginal.Height + 95)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocDV")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 300, imgOriginal.Height + 120)


            'grapicsNewPicture.DrawString("SHIPPING:      " + TotalNetCharge.Substring(3, TotalNetCharge.Length - 3), MyMediumFontdoc, New SolidBrush(Color.Black), 525, imgOriginal.Height + 45)
            'grapicsNewPicture.DrawString("SPECIAL:         " + TotalSurcharge, MyMediumFontdoc, New SolidBrush(Color.Black), 525, imgOriginal.Height + 70)
            'grapicsNewPicture.DrawString("HANDLING:      0.00", MyMediumFontdoc, New SolidBrush(Color.Black), 525, imgOriginal.Height + 95)
            'grapicsNewPicture.DrawString("TOTAL:             " + DiscountFreight.Substring(3, DiscountFreight.Length - 3), MyMediumFontdoc, New SolidBrush(Color.Black), 525, imgOriginal.Height + 120)
            Try
                grapicsNewPicture.DrawString("SHIPPING:      " + TotalNetCharge.Substring(3, TotalNetCharge.Length - 3), MyMediumFontdoc, New SolidBrush(Color.Black), 525, imgOriginal.Height + 45)
            Catch ex As Exception
                grapicsNewPicture.DrawString("SHIPPING:      0.00", MyMediumFontdoc, New SolidBrush(Color.Black), 525, imgOriginal.Height + 45)
            End Try
            Try
                grapicsNewPicture.DrawString("SPECIAL:         " + TotalSurcharge, MyMediumFontdoc, New SolidBrush(Color.Black), 525, imgOriginal.Height + 70)
            Catch ex As Exception
                grapicsNewPicture.DrawString("SPECIAL:         0.00", MyMediumFontdoc, New SolidBrush(Color.Black), 525, imgOriginal.Height + 70)
            End Try

            grapicsNewPicture.DrawString("HANDLING:      0.00", MyMediumFontdoc, New SolidBrush(Color.Black), 525, imgOriginal.Height + 95)
            Try
                Dim Totalcost As Double = 0
                Try
                    Totalcost = Double.Parse(TotalNetCharge.Substring(3, TotalNetCharge.Length - 3).ToString()) + Double.Parse(TotalSurcharge)
                Catch ex As Exception

                End Try
                grapicsNewPicture.DrawString("TOTAL:             " + Totalcost.ToString("#0.00"), MyMediumFontdoc, New SolidBrush(Color.Black), 525, imgOriginal.Height + 120)
            Catch ex As Exception
                grapicsNewPicture.DrawString("TOTAL:             0.00", MyMediumFontdoc, New SolidBrush(Color.Black), 525, imgOriginal.Height + 120)
            End Try
            Try
                System.IO.File.Delete(imagepath & "doc_" & imagename)
            Catch ex As Exception

            End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Png)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception
        End Try
        Return ""
    End Function


    Public Function genrateFedExFullCustomDocLabel(ByVal sxml As String) As String
        Dim myxml As New XmlDocument
        myxml.LoadXml(sxml)

        Dim total As Double = 0.0


        Try
            Dim x As Double = shippingcost
        Catch ex As Exception
            shippingcost = shippingcost.Remove(0, 3)
        End Try

        Try

            total = shippingcost + CDbl(myxml.GetElementsByTagName("DHandling")(0).InnerText) + CDbl(myxml.GetElementsByTagName("DSpecial")(0).InnerText)
            total = FormatNumber(total, 2)
        Catch ex As Exception
            total = shippingcost
        End Try
        Try
            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 220))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            Dim HideShippingCost As String = ""
            Try
                If myxml.GetElementsByTagName("HideShipCost")(0).InnerText.ToString().Trim().ToUpper() = "TRUE" Then
                    HideShippingCost = "TRUE"
                End If
            Catch ex As Exception

            End Try
            grapicsNewPicture.DrawString("Invoice :" & myxml.GetElementsByTagName("DInvoice")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, 1260)
            grapicsNewPicture.DrawString("Date :" & myxml.GetElementsByTagName("DDate")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 290, 1260)
            'grapicsNewPicture.DrawString("Shipping :" & shippingcost, MyMediumFontdoc, New SolidBrush(Color.Black), 590, 1260)
            If HideShippingCost.Trim() <> "" Then
                grapicsNewPicture.DrawString("Shipping :0.00", MyMediumFontdoc, New SolidBrush(Color.Black), 590, 1260)
            Else
                grapicsNewPicture.DrawString("Shipping :" & shippingcost, MyMediumFontdoc, New SolidBrush(Color.Black), 590, 1260)
            End If

            grapicsNewPicture.DrawString("Cust :" & myxml.GetElementsByTagName("DCust")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, 1290)
            grapicsNewPicture.DrawString("Weight :" & myxml.GetElementsByTagName("DWeight")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 350, 1290)
            grapicsNewPicture.DrawString("Special :" & myxml.GetElementsByTagName("DSpecial")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 590, 1290)


            grapicsNewPicture.DrawString("Phone :" & myxml.GetElementsByTagName("DPhone")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, 1320)
            grapicsNewPicture.DrawString("Cod :" & myxml.GetElementsByTagName("DCod")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 350, 1320)
            grapicsNewPicture.DrawString("Handling :" & myxml.GetElementsByTagName("DHandling")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 590, 1320)

            grapicsNewPicture.DrawString("Dept :" & myxml.GetElementsByTagName("DDept")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, 1350)
            grapicsNewPicture.DrawString("Dv :" & myxml.GetElementsByTagName("DDv")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 350, 1350)
            'grapicsNewPicture.DrawString("Total :" & total, MyMediumFontdoc, New SolidBrush(Color.Black), 590, 1350)
            If HideShippingCost.Trim() <> "" Then
                grapicsNewPicture.DrawString("Total :0.00", MyMediumFontdoc, New SolidBrush(Color.Black), 590, 1350)
            Else
                grapicsNewPicture.DrawString("Total :" & total, MyMediumFontdoc, New SolidBrush(Color.Black), 590, 1350)
            End If

            grapicsNewPicture.DrawString("Service :" & myxml.GetElementsByTagName("DService")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 20, 1380)



            Dim sf As New StringFormat(StringFormatFlags.DirectionRightToLeft)
            grapicsNewPicture.DrawString("Track :" & trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 770, 1380, sf)




            bmpOriginal.Save(imagepath & "doc_" & imagename)
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()
            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""

    End Function
    Public Function generateUPSDOC_with_Multibarcode_CUSTOMERREF(ByVal xmldata As String) As String

        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(xmldata)

            Dim orgpath As String = imagepath & imagename
            Try
                orgpath = orglabel
            Catch ex As Exception
            End Try

            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 200))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoclow As New Font("Tahoma", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 5, 10, imgOriginal.Width, imgOriginal.Height + 10)

            Dim stPnt As Integer = 20
            ' grapicsNewPicture.DrawLine(Pens.Black, 0, 1180, 800, 1180)

            Dim img1 As System.Drawing.Bitmap = Nothing
            'img1 = DirectCast(GenCode128.Code128Rendering.MakeBarcodeImage(mxml.GetElementsByTagName("HUID")(0).InnerText, 2, True), System.Drawing.Bitmap)
            img1 = createBarcode(mxml.GetElementsByTagName("HUID")(0).InnerText)
            grapicsNewPicture.DrawImage(img1, 60, imgOriginal.Height + 15, 400, 80)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("HUID")(0).InnerText, MyMediumFontdoclow, New SolidBrush(Color.Black), 500, imgOriginal.Height + 60)


            'img1 = DirectCast(GenCode128.Code128Rendering.MakeBarcodeImage(mxml.GetElementsByTagName("DELIVERYID")(0).InnerText, 2, True), System.Drawing.Bitmap)
            img1 = createBarcode(mxml.GetElementsByTagName("DELIVERYID")(0).InnerText)
            grapicsNewPicture.DrawImage(img1, 60, imgOriginal.Height + 110, 400, 80)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DELIVERYID")(0).InnerText, MyMediumFontdoclow, New SolidBrush(Color.Black), 500, imgOriginal.Height + 140)



            Try
                System.IO.File.Delete(imagepath & "doc_" & imagename)
            Catch ex As Exception

            End Try
            'Try
            '    bmpOriginal.RotateFlip(RotateFlipType.Rotate270FlipNone)
            'Catch ex As Exception

            'End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Png)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function generateUPSDOC_with_TOPHU(ByVal barcodevalue As String) As String

        Try
            Dim orgpath As String = imagepath & imagename
            Try
                orgpath = orglabel
            Catch ex As Exception

            End Try
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)


            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 400))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 35, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)



            Try
                If barcodevalue <> "" Then
                    Dim sf As New StringFormat
                    sf.Alignment = StringAlignment.Center


                    grapicsNewPicture.DrawString("HANDLING UNIT#", MyMediumFontdoc, New SolidBrush(Color.Black), New Rectangle(0, 80, 800, 200), sf)

                    grapicsNewPicture.DrawString(barcodevalue, MyMediumFontdoc, New SolidBrush(Color.Black), New Rectangle(0, 200, 800, 200), sf)

                    grapicsNewPicture.DrawImage(imgOriginal, 5, 410)

                    'Dim stPnt As Integer = 20
                    'grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)

                End If
            Catch ex As Exception
            End Try
            Try
                System.IO.File.Delete(imagepath & "doc_" & imagename)
            Catch ex As Exception

            End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Png)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception
        End Try
        Return ""
    End Function


    Public Function generateFedEXDOC_with_FULLDoctab_CUSTOMERREF(ByVal xmldata As String, ByVal PublishFreight As String, ByVal DiscountFreight As String) As String

        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(xmldata)

            Dim orgpath As String = imagepath & imagename
            Try
                orgpath = orglabel
            Catch ex As Exception
            End Try

            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 200))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Tahoma", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 5, 200)

            Dim stPnt As Integer = 20
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)


            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocPkg")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, 10)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocShipDate")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 270, 10)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("HFee")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 550, 10)

            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocCustomer")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, 30)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocWeight")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 270, 30)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocApplied")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 550, 30)


            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocDepartment")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, 50)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocCODAmount")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 270, 50)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocContract")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 550, 50)

            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocPO")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 10, 70)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocDV")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 270, 70)
            grapicsNewPicture.DrawString("TOTAL :  " + DiscountFreight, MyMediumFontdoc, New SolidBrush(Color.Black), 550, 70)

            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocService")(0).InnerText, MyFont, New SolidBrush(Color.Black), 150, 90)

            grapicsNewPicture.DrawString("TRK #:  " + trackingnumber, MyFont, New SolidBrush(Color.Black), 260, 110)



            'grapicsNewPicture.DrawString("List :  " + PublishFreight, MyMediumFontdoc, New SolidBrush(Color.Black), 10, imgOriginal.Height + 170)
            'grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocOrder")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 300, imgOriginal.Height + 20)
            'grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocBilling")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 300, imgOriginal.Height + 140)
            'grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DocCODAmount")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 540, imgOriginal.Height + 50)





            Try
                System.IO.File.Delete(imagepath & "doc_" & imagename)
            Catch ex As Exception

            End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Png)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception
        End Try
        Return ""
    End Function



    Public Function genrateDHLFULLDocLabel(ByVal sxml As String, ByVal packno As Integer) As String



        Dim billing As String = "Sender"
        Dim shipmentWeigth As String = "0.0"
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)


            Try
                Dim billingxml As New XmlDocument
                billingxml.LoadXml(myxml.GetElementsByTagName("Billing")(0).OuterXml)

                If billingxml.GetElementsByTagName("Code")(0).InnerText = "S" Then
                    billing = "Sender"
                ElseIf billingxml.GetElementsByTagName("Code")(0).InnerText = "S" Then
                    billing = "Recipient"
                Else
                    billing = "3rd Party"
                End If
            Catch ex As Exception

            End Try

            Try
                Dim piecexml As New XmlDocument
                piecexml.LoadXml(myxml.GetElementsByTagName("Piece")(packno).OuterXml)
                shipmentWeigth = piecexml.GetElementsByTagName("Weight")(0).InnerText & " lb"
            Catch ex As Exception

            End Try

            Dim orgpath As String = imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            imgOriginal.RotateFlip(RotateFlipType.Rotate270FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 120))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 10, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 810, 400, 810)


            Dim dindex As Integer = 640
            grapicsNewPicture.DrawString("Waybill: " & Me.trackingnumber & " -- Date: " & myxml.GetElementsByTagName("ShipDate")(0).InnerText & " -- Pieces: " & packno + 1 & " of " & myxml.GetElementsByTagName("Piece").Count, MyMediumFontdoc, New SolidBrush(Color.Black), 60, 640)
            dindex = dindex + 20 'ContentDesc
            Dim s1 As String = "Sender's Ref: " & myxml.GetElementsByTagName("ShipperReference")(0).InnerText & " -- Description: " & myxml.GetElementsByTagName("ContentDesc")(0).InnerText
            s1 = s1 & " -- PostCode: " & myxml.GetElementsByTagName("PostalCode")(1).InnerText & ", " & myxml.GetElementsByTagName("Country")(1).InnerText
            s1 = s1 & " -- Service: WPX -- Billing To: " & billing & " -- Customs: " & myxml.GetElementsByTagName("CustomsValue")(0).InnerText & " USD"
            s1 = s1 & " -- Shipment Weight: " & shipmentWeigth & " -- Discounted Total Charge: " & shippingcost
            Try
                s1 = s1.Insert(60, vbCrLf)
                s1 = s1.Insert(120, vbCrLf)
                s1 = s1.Insert(180, vbCrLf)
                s1 = s1.Insert(240, vbCrLf)
            Catch ex As Exception

            End Try


            grapicsNewPicture.DrawString(s1, MyMediumFontdoc, New SolidBrush(Color.Black), 60, dindex)



            bmpOriginal.Save(imagepath & "doc_" & Me.trackingnumber & "-" & packno + 1 & ".PNG")

            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & Me.trackingnumber & "-" & packno + 1 & ".PNG" 'imagepath & "doc_" & imagename

            'Return imagepath & "doc_" & Me.trackingnumber & "-" & packno + 1 & ".PNG" 'imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function


    Public Function genrateDHLDocLabel(ByVal packno As Integer) As String

        Try
            'Try
            '    Dim myxml As New XmlDocument
            '    myxml.LoadXml(docxml)
            '    Me.meterialnumber = myxml.GetElementsByTagName("ECSMaterialNumber")(packagenumber).InnerText
            '    Me.serialnumber = myxml.GetElementsByTagName("ECSSerialNumber")(packagenumber).InnerText
            'Catch ex As Exception
            'End Try

            Dim orgpath As String = imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            '' imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            imgOriginal.RotateFlip(RotateFlipType.Rotate270FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 120))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            ' Dim MyMediumFont As New Font("Arial", 82, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 310, imgOriginal.Width, 310)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 330, imgOriginal.Width, 330)
            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 810, 400, 810)

            ''   grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 115, 690)
            grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 115, 710)
            grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 115, 730)

            'grapicsNewPicture.DrawString(delno, MyFont, New SolidBrush(Color.Black), 180, 1230)

            'Dim img As system.Drawing.Bitmap
            'img = createBarcode(delno)
            'grapicsNewPicture.DrawImage(img, 200, 1300, 400, 140)

            'grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height, imgOriginal.Width, imgOriginal.Height)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height + 25, imgOriginal.Width, imgOriginal.Height + 25)
            'stPnt = imgOriginal.Height + 40


            'bmpOriginal.Save(imagepath & "doc_" & imagename)

            bmpOriginal.Save(imagepath & "doc_" & Me.trackingnumber & "-" & packno + 1 & ".PNG")

            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & Me.trackingnumber & "-" & packno + 1 & ".PNG" 'imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function



    Public Function generateFedEXDOC_with_HEADERDATA(ByVal DOCXML As String) As String
        Dim MXML As New XmlDocument
        MXML.LoadXml(DOCXML)
        Try
            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 200))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 120, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Tahoma", 15, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 5, 10)

            Dim MYPEN As New Pen(Color.Black, 3)

            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(MYPEN, 0, 1210, 800, 1210)


            grapicsNewPicture.DrawImage(imgOriginal, 5, 1230)

            grapicsNewPicture.DrawString("TRK# " & trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 480, 1300)
            'grapicsNewPicture.DrawString(MXML.GetElementsByTagName("FADDRESS1")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1260)
            'grapicsNewPicture.DrawString(MXML.GetElementsByTagName("FADDRESS2")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1290)
            'grapicsNewPicture.DrawString(MXML.GetElementsByTagName("FADDRESS3")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1320)
            'grapicsNewPicture.DrawString(MXML.GetElementsByTagName("FADDRESS4")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1350)
            'grapicsNewPicture.DrawString(MXML.GetElementsByTagName("FADDRESS5")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1380)

            'grapicsNewPicture.DrawLine(MYPEN, 450, 1210, 450, 1500)



            'grapicsNewPicture.DrawString(MXML.GetElementsByTagName("SHIPDATE")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 470, 1230)
            'grapicsNewPicture.DrawString(MXML.GetElementsByTagName("ACTWGT")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 470, 1260)
            'grapicsNewPicture.DrawString(MXML.GetElementsByTagName("CAD")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 470, 1290)
            'grapicsNewPicture.DrawString(MXML.GetElementsByTagName("DIMS")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 470, 1320)

            'grapicsNewPicture.DrawString(MXML.GetElementsByTagName("BILL")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 470, 1380)



            'Dim stPnt As Integer = 20
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)


            'Dim mypen As New Pen(Color.Black, 5)
            'grapicsNewPicture.DrawRectangle(mypen, 580, 930, 200, 200)

            'Dim stringFormat As New StringFormat()
            'stringFormat.Alignment = StringAlignment.Center
            'stringFormat.LineAlignment = StringAlignment.Center


            'grapicsNewPicture.DrawString(charvalue, MyFont, Brushes.Black, New Rectangle(580, 930, 200, 200), stringFormat)



            Try
                System.IO.File.Delete(imagepath & "doc_" & imagename)
            Catch ex As Exception

            End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception
        End Try
        Return ""
    End Function




    Public Function generateFedEXDOC_with_customCharacter(ByVal charvalue As String) As String

        Try
            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 200))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 120, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 5, 10)

            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)


            Dim mypen As New Pen(Color.Black, 5)
            grapicsNewPicture.DrawRectangle(mypen, 580, 930, 200, 200)

            Dim stringFormat As New StringFormat()
            stringFormat.Alignment = StringAlignment.Center
            stringFormat.LineAlignment = StringAlignment.Center


            grapicsNewPicture.DrawString(charvalue, MyFont, Brushes.Black, New Rectangle(580, 930, 200, 200), stringFormat)


            'Try
            '    If barcodevalue <> "" Then
            '        Dim img1 As System.Drawing.Bitmap = Nothing
            '        Dim bvalue As String = barcodevalue.Replace("(", "")
            '        bvalue = bvalue.Replace(")", "")
            '        bvalue = bvalue.Replace(" ", "")

            '        img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
            '        grapicsNewPicture.DrawImage(img1, 100, imgOriginal.Height + 40, 400, 110)
            '        grapicsNewPicture.DrawString(barcodevalue, MyMediumFontdoc, New SolidBrush(Color.Black), 170, imgOriginal.Height + 150)
            '        'labellength = labellength + 70
            '    End If
            'Catch ex As Exception
            'End Try
            Try
                System.IO.File.Delete(imagepath & "doc_" & imagename)
            Catch ex As Exception

            End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception
        End Try
        Return ""
    End Function



    Public Function generateFedEXDOC_with_JPW(ByVal sxml As String) As String

        Try

            Dim dxml As New XmlDocument
            dxml.LoadXml(sxml)
            Dim barcodevalue As String = dxml.GetElementsByTagName("BarCodeValue")(0).InnerText
            Dim orgpath As String = imagepath & imagename
            Try
                orgpath = orglabel
            Catch ex As Exception

            End Try
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 400))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim barcodetextfont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


            grapicsNewPicture.DrawImage(imgOriginal, 5, 10)

            Dim stPnt As Integer = 20
            ' grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)

            Dim stringFormat As New StringFormat()
            stringFormat.Alignment = StringAlignment.Center
            stringFormat.LineAlignment = StringAlignment.Center

            grapicsNewPicture.DrawString("MFG#: " & dxml.GetElementsByTagName("MFG")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), New Rectangle(0, 1240, 800, 100), stringFormat)
            grapicsNewPicture.DrawString("TO#:   " & dxml.GetElementsByTagName("TO")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), New Rectangle(0, 1280, 800, 100), stringFormat)

            Try
                If barcodevalue <> "" Then
                    Dim img1 As System.Drawing.Bitmap = Nothing
                    Dim bvalue As String = barcodevalue.Replace("(", "")
                    bvalue = bvalue.Replace(")", "")
                    bvalue = bvalue.Replace(" ", "")

                    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)

                    grapicsNewPicture.DrawImage(img1, 120, 1350, 550, 155)
                    grapicsNewPicture.DrawString(dxml.GetElementsByTagName("BarCode")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), New Rectangle(0, 1480, 800, 100), stringFormat)


                    'grapicsNewPicture.DrawImage(img1, 100, 1350, 550, 100)
                    'grapicsNewPicture.DrawString(dxml.GetElementsByTagName("BarCode")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), 170, 1460)
                    'labellength = labellength + 70
                End If
            Catch ex As Exception
            End Try

            Dim sf As New StringFormat
            sf.Alignment = StringAlignment.Center
            grapicsNewPicture.DrawString(dxml.GetElementsByTagName("HU")(0).InnerText, BigFornt, New SolidBrush(Color.Black), New Rectangle(0, 1550, 800, 60), sf)

            Try
                System.IO.File.Delete(imagepath & "doc_" & imagename)
            Catch ex As Exception

            End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception
        End Try
        Return ""
    End Function



    Public Function prepareA4Document_FedEx(ByVal sxml As String)

        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)

            Dim TrackingFont As New Font("Arial", 26, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim HeaderFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim ValueFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim ValueFont1 As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim HeaderFont_itl As New Font("Arial", 22, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point)

            Dim MyGraphics As Graphics = Nothing
            Dim bmpImage As System.Drawing.Bitmap
            bmpImage = New System.Drawing.Bitmap(1, 1)
            MyGraphics = Graphics.FromImage(bmpImage)
            bmpImage = New System.Drawing.Bitmap(bmpImage, New Size(1700, 2800))
            MyGraphics = Graphics.FromImage(bmpImage)
            MyGraphics.Clear(Color.White)

            Dim orgpath As String = imagepath & imagename
            Try
                orgpath = orglabel
            Catch ex As Exception

            End Try
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim x As Integer = 100
            Dim y As Integer = 100
            Try
                x = mxml.GetElementsByTagName("X")(0).InnerText
                y = mxml.GetElementsByTagName("Y")(0).InnerText
                HeaderFont = New Font("Arial", CInt(mxml.GetElementsByTagName("FontSize")(0).InnerText), System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Catch ex As Exception

            End Try

            For i As Integer = 0 To mxml.GetElementsByTagName("Address").Count - 1
                MyGraphics.DrawString(mxml.GetElementsByTagName("Address")(i).InnerText, HeaderFont, New SolidBrush(Color.Black), x, y)
                y = y + HeaderFont.Size + 9
            Next



            MyGraphics.DrawImage(imgOriginal, New Rectangle(90, 1600, 1300, 1000))
            bmpImage.Save(imagepath & "LASER_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)
            Return imagepath & "LASER_" & imagename
        Catch ex As Exception

        End Try



        Return ""
    End Function




    Public orglabel As String = ""
    Public Function generateFedEXDOC_with_customerrefbarcode(ByVal barcodevalue As String, Optional ByVal printcode As String = "") As String

        Try
            Dim orgpath As String = imagepath & imagename
            Try
                orgpath = orglabel
            Catch ex As Exception

            End Try
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 200))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim barcodetextfont As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


            grapicsNewPicture.DrawImage(imgOriginal, 5, 10)

            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)

            Try
                If barcodevalue <> "" Then
                    Dim img1 As System.Drawing.Bitmap = Nothing
                    Dim bvalue As String = barcodevalue.Replace("(", "")
                    bvalue = bvalue.Replace(")", "")
                    bvalue = bvalue.Replace(" ", "")

                    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                    '                    grapicsNewPicture.DrawImage(img1, 100, imgOriginal.Height + 40, 400, 110)
                    grapicsNewPicture.DrawImage(img1, 100, imgOriginal.Height + 60, 400, 70)
                    grapicsNewPicture.DrawString(barcodevalue, barcodetextfont, New SolidBrush(Color.Black), 170, imgOriginal.Height + 135)
                    'labellength = labellength + 70
                End If
            Catch ex As Exception
            End Try


            Try

                If printcode <> "" Then

                    Dim MyFontc As New Font("Tahoma", 120, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                    Dim stringFormat As New StringFormat()
                    stringFormat.Alignment = StringAlignment.Center
                    stringFormat.LineAlignment = StringAlignment.Center
                    grapicsNewPicture.DrawString(printcode, MyFontc, Brushes.Black, New Rectangle(580, 1210, 200, 200), stringFormat)


                    Dim mypen As New Pen(Color.Black, 5)
                    grapicsNewPicture.DrawRectangle(mypen, 590, 1220, 180, 180)

                End If
            Catch ex As Exception

            End Try
            Try
                System.IO.File.Delete(imagepath & "doc_" & imagename)
            Catch ex As Exception

            End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function generateUPSDOC_with_HEADERDATA(ByVal dxml As String) As String

        Try
            Dim mxml As New XmlDocument
            mxml.LoadXml(dxml)
            Dim orgpath As String = imagepath & imagename
            Try
                orgpath = orglabel
            Catch ex As Exception

            End Try
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 200))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 5, 10)
            Dim MYPEN As New Pen(Color.Black, 3)
            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(MYPEN, 0, 1210, 800, 1210)









            grapicsNewPicture.DrawLine(MYPEN, 0, 1210, 800, 1210)

            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("ORIGINID")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1230)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("FADDRESS1")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1260)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("FADDRESS2")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1290)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("FADDRESS3")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1320)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("FADDRESS4")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1350)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("FADDRESS5")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1380)

            grapicsNewPicture.DrawLine(MYPEN, 450, 1210, 450, 1500)



            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("SHIPDATE")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 470, 1230)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("ACTWGT")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 470, 1260)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("CAD")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 470, 1290)
            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("DIMS")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 470, 1320)

            grapicsNewPicture.DrawString(mxml.GetElementsByTagName("BILL")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 470, 1380)



            Try
                System.IO.File.Delete(imagepath & "doc_" & imagename)
            Catch ex As Exception

            End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function UPS_PW_ADDITIONALDATAONLABEL(ByVal req_sxml As String) As String

        Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

        Dim dataxml As New XmlDocument
        dataxml.LoadXml(req_sxml)


        Dim tagsize As Integer = 0
        Try
            tagsize = Val(dataxml.GetElementsByTagName("TAGLABELSIZE")(0).InnerText) * 200

        Catch ex As Exception

        End Try

        Try
            Dim orgpath As String = imagepath & imagename
            Try
                orgpath = orglabel
            Catch ex As Exception

            End Try



            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)

            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + tagsize))
            Dim MyGraphics As Graphics = Graphics.FromImage(bmpOriginal)
            MyGraphics.Clear(Color.White)
            MyGraphics.DrawImage(imgOriginal, 0, 0)


            Try


                For pwi As Integer = 0 To dataxml.GetElementsByTagName("TAG").Count - 1

                    Dim sxml As New XmlDocument
                    sxml.LoadXml("<TAG>" & dataxml.GetElementsByTagName("TAG")(pwi).InnerXml & "</TAG>")
                    If sxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then

                        If sxml.GetElementsByTagName("FONT").Count > 0 Then
                            If sxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                            ElseIf sxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                PWFont = New Font(sxml.GetElementsByTagName("NAME")(0).InnerText, sxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                            End If
                        End If

                        MyGraphics.DrawString(sxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(sxml.GetElementsByTagName("X")(0).InnerText), Val(sxml.GetElementsByTagName("Y")(0).InnerText))

                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                        Dim pwBrush As New SolidBrush(Color.Black)
                        Dim pwpen As New Pen(pwBrush, Val(sxml.GetElementsByTagName("SIZE")(0).InnerText))

                        Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                        Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)

                        Dim px1 As Integer = Val(sxml.GetElementsByTagName("X1")(0).InnerText)
                        Dim py1 As Integer = Val(sxml.GetElementsByTagName("Y1")(0).InnerText)

                        MyGraphics.DrawLine(pwpen, px, py, px1, py1)

                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then



                        Dim imgzip As System.Drawing.Bitmap = Nothing
                        imgzip = Code128Rendering.MakeBarcodeImage(sxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                        Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                        Dim py As Integer = Val(sxml.GetElementsByTagName("Y")(0).InnerText)
                        Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                        Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                        MyGraphics.DrawImage(imgzip, px, py, px1, py1)

                    ElseIf sxml.GetElementsByTagName("TYPE")(0).InnerText = "LOGO" Then
                        Dim py As Integer = 0
                        Dim LOGONAME As String = sxml.GetElementsByTagName("LOGONAME")(0).InnerText
                        Dim Arimglogo1 As New Bitmap(1, 1)
                        Arimglogo1 = DirectCast(System.Drawing.Image.FromFile(lookupfolder & "Shipping\ecs\Logo\" & LOGONAME), Bitmap)
                        Dim px As Integer = Val(sxml.GetElementsByTagName("X")(0).InnerText)
                        py = Val(sxml.GetElementsByTagName("Y")(0).InnerText)

                        Dim px1 As Integer = Val(sxml.GetElementsByTagName("WIDTH")(0).InnerText)
                        Dim py1 As Integer = Val(sxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                        MyGraphics.DrawImage(Arimglogo1, px, py, px1, py1)





                    End If







                Next



            Catch ex As Exception

            End Try




            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            MyGraphics.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function generateUPSDOC_with_JPWbarcode(ByVal sxml As String) As String

        Try
            Dim orgpath As String = imagepath & imagename
            Try
                orgpath = orglabel
            Catch ex As Exception

            End Try
            Dim dxml As New XmlDocument
            dxml.LoadXml(sxml)

            Dim barcodevalue As String = dxml.GetElementsByTagName("BarCodeValue")(0).InnerText
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 400))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)

            Dim l1p As New Pen(Color.Black, 3)
            Dim l1r As New Rectangle(5, 10, imgOriginal.Width - 20, imgOriginal.Height + 400 - 20)
            'grapicsNewPicture.DrawRectangle(l1p, l1r)



            'Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            'Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            'Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            'Dim MyMediumFontdoc As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            'Dim barcodetestfont As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            'grapicsNewPicture.DrawImage(imgOriginal, 5, 10)

            'Dim stPnt As Integer = 20
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)

            'Try
            '    If barcodevalue <> "" Then
            '        Dim img1 As System.Drawing.Bitmap = Nothing
            '        Dim bvalue As String = barcodevalue.Replace("(", "")
            '        bvalue = bvalue.Replace(")", "")
            '        bvalue = bvalue.Replace(" ", "")

            '        img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
            '        grapicsNewPicture.DrawImage(img1, 200, imgOriginal.Height + 20, 400, 80)
            '        grapicsNewPicture.DrawString(dxml.GetElementsByTagName("BarCode")(0).InnerText, barcodetestfont, New SolidBrush(Color.Black), 270, imgOriginal.Height + 120)
            '        'labellength = labellength + 70
            '    End If
            'Catch ex As Exception
            'End Try
            'Try
            '    System.IO.File.Delete(imagepath & "doc_" & imagename)
            'Catch ex As Exception

            'End Try



            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim hufont As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim barcodetextfont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


            grapicsNewPicture.DrawImage(imgOriginal, 5, 20)
            'grapicsNewPicture.DrawLine(l1p, 0, imgOriginal.Height, imgOriginal.Width, imgOriginal.Height)
            Dim stPnt As Integer = 20
            '  grapicsNewPicture.DrawLine(Pens.Black, 0, 1410, 800, 1410)

            Dim stringFormat As New StringFormat()
            stringFormat.Alignment = StringAlignment.Center
            stringFormat.LineAlignment = StringAlignment.Center

            'grapicsNewPicture.DrawString("MFG#: " & dxml.GetElementsByTagName("MFG")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), 250, 1460)
            'grapicsNewPicture.DrawString("TO#:   " & dxml.GetElementsByTagName("TO")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), 250, 1500)

            grapicsNewPicture.DrawString("MFG#: " & dxml.GetElementsByTagName("MFG")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), New Rectangle(0, 1420, 800, 100), stringFormat)
            grapicsNewPicture.DrawString("TO#:   " & dxml.GetElementsByTagName("TO")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), New Rectangle(0, 1460, 800, 100), stringFormat)



            Try
                If barcodevalue <> "" Then
                    Dim img1 As System.Drawing.Bitmap = Nothing
                    Dim bvalue As String = barcodevalue.Replace("(", "")
                    bvalue = bvalue.Replace(")", "")
                    bvalue = bvalue.Replace(" ", "")

                    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                    grapicsNewPicture.DrawImage(img1, 120, 1540, 550, 155)
                    grapicsNewPicture.DrawString(dxml.GetElementsByTagName("BarCode")(0).InnerText, barcodetextfont, New SolidBrush(Color.Black), New Rectangle(0, 1680, 800, 100), stringFormat)
                    'labellength = labellength + 70
                End If
            Catch ex As Exception
            End Try

            Dim sf As New StringFormat
            sf.Alignment = StringAlignment.Center
            grapicsNewPicture.DrawString(dxml.GetElementsByTagName("HU")(0).InnerText, hufont, New SolidBrush(Color.Black), New Rectangle(0, 1740, 800, 100), sf)


            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception
        End Try
        Return ""
    End Function


    Public Function generateUPSDOC_with_customerrefbarcode(ByVal barcodevalue As String) As String

        Try
            Dim orgpath As String = imagepath & imagename
            Try
                orgpath = orglabel
            Catch ex As Exception

            End Try
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 200))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim barcodetestfont As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 5, 10)

            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)

            Try
                If barcodevalue <> "" Then
                    Dim img1 As System.Drawing.Bitmap = Nothing
                    Dim bvalue As String = barcodevalue.Replace("(", "")
                    bvalue = bvalue.Replace(")", "")
                    bvalue = bvalue.Replace(" ", "")

                    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodevalue, 2, True), System.Drawing.Bitmap)
                    grapicsNewPicture.DrawImage(img1, 200, imgOriginal.Height + 20, 400, 80)
                    grapicsNewPicture.DrawString(barcodevalue, barcodetestfont, New SolidBrush(Color.Black), 270, imgOriginal.Height + 120)
                    'labellength = labellength + 70
                End If
            Catch ex As Exception
            End Try
            Try
                System.IO.File.Delete(imagepath & "doc_" & imagename)
            Catch ex As Exception

            End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename

        Catch ex As Exception
        End Try
        Return ""
    End Function


    Public Function genrateFEDEXbar_Vendor_StoreDocLabel(ByVal barcodeValue As String, ByVal po As String, ByVal vendor As String, ByVal store As String) As String

        Try

            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 400))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim BigFornt As New Font("Arial", 40, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)


            Dim MyMediumFontdoc_b As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            'grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 400)

            Dim stPnt As Integer = 20
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            grapicsNewPicture.DrawLine(Pens.Black, 0, 390, 800, 390)





            grapicsNewPicture.DrawString("PO#:", MyMediumFont, New SolidBrush(Color.Black), 20, 35)
            grapicsNewPicture.DrawString(po, BigFornt, New SolidBrush(Color.Black), 95, 25)

            grapicsNewPicture.DrawString("Vendor#:", MyMediumFont, New SolidBrush(Color.Black), 435, 35)
            grapicsNewPicture.DrawString(vendor, BigFornt, New SolidBrush(Color.Black), 525, 25)

            grapicsNewPicture.DrawString("Store#:", MyMediumFont, New SolidBrush(Color.Black), 240, 105)
            grapicsNewPicture.DrawString(store, BigFornt, New SolidBrush(Color.Black), 340, 95)

            Try
                If barcodeValue <> "" Then
                    Dim img1 As System.Drawing.Bitmap = Nothing
                    Dim bvalue As String = barcodeValue.Replace("(", "")
                    bvalue = bvalue.Replace(")", "")
                    bvalue = bvalue.Replace(" ", "")

                    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodeValue, 2, True), System.Drawing.Bitmap)
                    grapicsNewPicture.DrawImage(img1, 50, 160, 700, 160)

                    Dim sf As New StringFormat
                    sf.Alignment = StringAlignment.Center
                    grapicsNewPicture.DrawString(barcodeValue, MyMediumFontdoc_b, New SolidBrush(Color.Black), New Rectangle(0, 330, 800, 50), sf)


                End If
            Catch ex As Exception
            End Try




            'grapicsNewPicture.DrawString("PO#:", MyMediumFont, New SolidBrush(Color.Black), 20, 1235)
            'grapicsNewPicture.DrawString(po, BigFornt, New SolidBrush(Color.Black), 95, 1225)

            'grapicsNewPicture.DrawString("Vendor#:", MyMediumFont, New SolidBrush(Color.Black), 435, 1235)
            'grapicsNewPicture.DrawString(vendor, BigFornt, New SolidBrush(Color.Black), 525, 1225)

            'grapicsNewPicture.DrawString("Store#:", MyMediumFont, New SolidBrush(Color.Black), 240, 1305)
            'grapicsNewPicture.DrawString(store, BigFornt, New SolidBrush(Color.Black), 340, 1295)

            'Try
            '    If barcodeValue <> "" Then
            '        Dim img1 As System.Drawing.Bitmap = Nothing
            '        Dim bvalue As String = barcodeValue.Replace("(", "")
            '        bvalue = bvalue.Replace(")", "")
            '        bvalue = bvalue.Replace(" ", "")

            '        img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodeValue, 2, True), System.Drawing.Bitmap)
            '        grapicsNewPicture.DrawImage(img1, 100, imgOriginal.Height + 170, 400, 110)
            '        grapicsNewPicture.DrawString(barcodeValue, MyMediumFontdoc, New SolidBrush(Color.Black), 150, imgOriginal.Height + 290)


            '    End If
            'Catch ex As Exception
            'End Try
            Try
                System.IO.File.Delete(imagepath & "doc_" & imagename)
            Catch ex As Exception

            End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function genrateFEDEXHandlingBarcodeDocLabel(ByVal barcodeValue As String, Optional Option1 As String = "") As String

        Try

            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 170))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)

            Try
                If Option1 <> "" Then
                    grapicsNewPicture.DrawString(Option1, MyMediumFontdoc, New SolidBrush(Color.Black), 650, imgOriginal.Height + 10)
                End If
            Catch ex As Exception

            End Try
            Try
                If barcodeValue <> "" Then
                    Dim img1 As System.Drawing.Bitmap = Nothing
                    img1 = DirectCast(Code128Rendering.MakeBarcodeImage(barcodeValue, 2, True), System.Drawing.Bitmap)
                    grapicsNewPicture.DrawImage(img1, 100, imgOriginal.Height + 30, 400, 100)

                    grapicsNewPicture.DrawString(barcodeValue, MyMediumFontdoc, New SolidBrush(Color.Black), 150, imgOriginal.Height + 130)

                    labellength = labellength + 70
                End If
            Catch ex As Exception
            End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function



    Public Function genrateFEDEXWarningDocLabel(ByVal warningmsg As String) As String

        Try

            Try

                warningmsg = warningmsg.Insert(50, vbCrLf)
                warningmsg = warningmsg.Insert(102, vbCrLf)
            Catch ex As Exception

            End Try

            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 170))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            grapicsNewPicture.DrawString(warningmsg, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1230)

            bmpOriginal.Save(imagepath & "doc_" & imagename)

            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function createThumbBarcodePDF(ByVal twoddata As String) As System.Drawing.Bitmap
        'Dim b As New BarcodeLib.Barcode.PDF417.PDF417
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


        Try
            System.IO.File.Delete(imn)
        Catch ex As Exception

        End Try

        Return im
    End Function

    Public Function genrateUPS2DBarcodeDocLabel(ByVal warningdes As String, ByVal sf As String, ByVal st As String) As String

        Try

            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 120))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 310, imgOriginal.Width, 310)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 330, imgOriginal.Width, 330)
            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            '  grapicsNewPicture.DrawString(warningdes, MyMediumFontdoc, New SolidBrush(Color.Black), 10, 1230)


            Try
                If sf <> st Then

                    Dim img2data As Image = createThumbBarcodePDF(warningdes)
                    grapicsNewPicture.CompositingQuality = Drawing2D.CompositingQuality.AssumeLinear
                    grapicsNewPicture.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
                    grapicsNewPicture.DrawImage(img2data, 65, 1400, img2data.Width * 1, img2data.Height * 1)

                Else
                    Dim img2data As Image = createThumbBarcodePDF(warningdes)
                    grapicsNewPicture.CompositingQuality = Drawing2D.CompositingQuality.AssumeLinear
                    grapicsNewPicture.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
                    grapicsNewPicture.DrawImage(img2data, 65, 1220, img2data.Width * 1, img2data.Height * 1)

                End If


            Catch ex As Exception

            End Try


            'grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 140, 1270)
            'grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 140, 1310)


            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)

            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function



    Public Function genrateUPSRefernceDocLabel(ByVal sxml As String) As String

        Try

            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 120))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 310, imgOriginal.Width, 310)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 330, imgOriginal.Width, 330)
            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)

            Dim dxml As New XmlDocument
            dxml.LoadXml(sxml)
            Try
                grapicsNewPicture.DrawString(dxml.GetElementsByTagName("PWCDocRef5")(packagenumber).InnerText, MyFont, New SolidBrush(Color.Black), 10, 1390)
            Catch ex As Exception

            End Try
            grapicsNewPicture.DrawString(dxml.GetElementsByTagName("PWCDocRef3")(packagenumber).InnerText, MyFont, New SolidBrush(Color.Black), 10, 1430)
            grapicsNewPicture.DrawString(dxml.GetElementsByTagName("PWCDocRef4")(packagenumber).InnerText, MyFont, New SolidBrush(Color.Black), 10, 1470)


            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)

            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function


    Public Function generate_StandardDOCTob(ByVal xmldata As String, ByVal count As Integer, ByVal totalcount As Integer, Optional carrier As String = "") As String

        Dim configXML As New XmlDocument
        configXML.LoadXml(xmldata)

        Dim doctabheight As String = ""
        Dim Extradoctabheight As Integer = 0
        Dim XOrgposition As Integer = 1
        Dim YOrgposition As Integer = 1
        Dim YAxis As Integer = 0
        Dim ExtraTab As String = "NO"
        Dim DoctabPositionAT As String = "DOWN"
        Try
            DoctabPositionAT = configXML.GetElementsByTagName("DoctabPositionAT")(0).InnerText
        Catch ex As Exception
        End Try
        Try
            ExtraTab = configXML.GetElementsByTagName("ExtraTab")(0).InnerText
        Catch ex As Exception
        End Try
        If ExtraTab.ToUpper = "YES" Then
            Extradoctabheight = configXML.GetElementsByTagName("Extradoctabheight")(0).InnerText
            YOrgposition = YOrgposition + Extradoctabheight
        End If

        'Try
        '    XOrgposition = Convert.ToInt32(configXML.GetElementsByTagName("XORIGINAL")(0).InnerText)
        '    YOrgposition = Convert.ToInt32(configXML.GetElementsByTagName("YORIGINAL")(0).InnerText)
        'Catch ex As Exception
        'End Try
        Try
            doctabheight = configXML.GetElementsByTagName("DoctabHeight")(0).InnerText
        Catch ex As Exception

        End Try

        Try

            Dim orgpath As String = ""
            Try
                orgpath = orglabel
            Catch ex As Exception
            End Try
            orgpath = imagepath & imagename
            Try
                If carrier.ToUpper = "UPS" Then
                    Dim IM As Image = Image.FromFile(orgpath)
                    IM.RotateFlip(RotateFlipType.Rotate90FlipNone)
                    IM.Save(orgpath)
                End If
            Catch ex As Exception

            End Try

            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + doctabheight + +Extradoctabheight))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            If carrier = "USPS" Then
                grapicsNewPicture.DrawImage(imgOriginal, XOrgposition, YOrgposition, imgOriginal.Width, imgOriginal.Height - 50)
            Else
                grapicsNewPicture.DrawImage(imgOriginal, XOrgposition, YOrgposition)
            End If




            If DoctabPositionAT.ToUpper.Contains("UP") Then
                YAxis = YAxis
            Else
                YAxis = YAxis + imgOriginal.Height + Extradoctabheight
            End If


            Try
                If configXML.GetElementsByTagName("DocLayout").Count > 0 Then

                    Dim PWFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                    For di As Integer = 0 To configXML.GetElementsByTagName("DOCPWC").Count - 1
                        Dim cxml As New XmlDocument
                        cxml.LoadXml("<DOCPWC>" & configXML.GetElementsByTagName("DOCPWC")(di).InnerXml & "</DOCPWC>")
                        If cxml.GetElementsByTagName("TYPE")(0).InnerText = "STRING" Then
                            Try
                                If cxml.GetElementsByTagName("FONT").Count > 0 Then
                                    If cxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                                    ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                                    ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                                    ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                                    End If
                                End If
                            Catch ex As Exception

                            End Try

                            If cxml.GetElementsByTagName("VALUE")(0).InnerText.Contains("@") Then
                                Dim Dynamicvalue() As String = cxml.GetElementsByTagName("VALUE")(0).InnerText.Split("@")
                                If Dynamicvalue(1).Contains("MASTERTRACKING") Then
                                    grapicsNewPicture.DrawString(Dynamicvalue(0) & mastertrackingnumber, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), YAxis + Val(cxml.GetElementsByTagName("Y")(0).InnerText))
                                ElseIf Dynamicvalue(1).Contains("TRACKING") Then
                                    grapicsNewPicture.DrawString(Dynamicvalue(0) & trackingnumber, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), YAxis + Val(cxml.GetElementsByTagName("Y")(0).InnerText))
                                ElseIf Dynamicvalue(1).Contains("PUBLISHEDFREIGHT") Then
                                    grapicsNewPicture.DrawString(Dynamicvalue(0) & ListFreight, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), YAxis + Val(cxml.GetElementsByTagName("Y")(0).InnerText))
                                ElseIf Dynamicvalue(1).Contains("DISCOUNTEDFREIGHT") Then
                                    grapicsNewPicture.DrawString(Dynamicvalue(0) & Freight, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), YAxis + Val(cxml.GetElementsByTagName("Y")(0).InnerText))
                                ElseIf Dynamicvalue(1).Contains("HANDLING") Then
                                    grapicsNewPicture.DrawString(Dynamicvalue(0) & Handling, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), YAxis + Val(cxml.GetElementsByTagName("Y")(0).InnerText))
                                ElseIf Dynamicvalue(1).Contains("BASE") Then
                                    grapicsNewPicture.DrawString(Dynamicvalue(0) & Base, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), YAxis + Val(cxml.GetElementsByTagName("Y")(0).InnerText))

                                End If
                            Else
                                grapicsNewPicture.DrawString(cxml.GetElementsByTagName("VALUE")(0).InnerText, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), YAxis + Val(cxml.GetElementsByTagName("Y")(0).InnerText))
                            End If

                        ElseIf cxml.GetElementsByTagName("TYPE")(0).InnerText = "LINE" Then
                            Dim pwBrush As New SolidBrush(Color.Black)
                            Dim pwpen As New Pen(pwBrush, Val(cxml.GetElementsByTagName("SIZE")(0).InnerText))

                            Dim px As Integer = Val(cxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = YAxis + Val(cxml.GetElementsByTagName("Y")(0).InnerText)

                            Dim px1 As Integer = Val(cxml.GetElementsByTagName("X1")(0).InnerText)
                            Dim py1 As Integer = YAxis + Val(cxml.GetElementsByTagName("Y1")(0).InnerText)

                            grapicsNewPicture.DrawLine(pwpen, px, py, px1, py1)

                        ElseIf cxml.GetElementsByTagName("TYPE")(0).InnerText = "BARCODE" Then

                            Dim imgzip As System.Drawing.Bitmap = Nothing
                            imgzip = GenCode128.Code128Rendering.MakeBarcodeImage(cxml.GetElementsByTagName("VALUE")(0).InnerText, 2, True)
                            Dim px As Integer = Val(cxml.GetElementsByTagName("X")(0).InnerText)
                            Dim py As Integer = YAxis + Val(cxml.GetElementsByTagName("Y")(0).InnerText)
                            Dim px1 As Integer = Val(cxml.GetElementsByTagName("WIDTH")(0).InnerText)
                            Dim py1 As Integer = Val(cxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                            grapicsNewPicture.DrawImage(imgzip, px, py, px1, py1)

                        ElseIf cxml.GetElementsByTagName("TYPE")(0).InnerText = "LOGO" Then
                            Dim py As Integer = 0
                            Dim LOGONAME As String = cxml.GetElementsByTagName("LOGONAME")(0).InnerText
                            Dim Arimglogo1 As New Bitmap(1, 1)
                            Arimglogo1 = DirectCast(System.Drawing.Image.FromFile(lookupfolder & "Shipping\ecs\Logo\" & LOGONAME), Bitmap)
                            Dim px As Integer = Val(cxml.GetElementsByTagName("X")(0).InnerText)
                            If ExtraTab.ToUpper.Contains("YES") Then
                                py = Val(cxml.GetElementsByTagName("Y")(0).InnerText)
                            Else
                                py = YAxis + Val(cxml.GetElementsByTagName("Y")(0).InnerText)
                            End If

                            Dim px1 As Integer = Val(cxml.GetElementsByTagName("WIDTH")(0).InnerText)
                            Dim py1 As Integer = Val(cxml.GetElementsByTagName("HEIGHT")(0).InnerText)
                            grapicsNewPicture.DrawImage(Arimglogo1, px, py, px1, py1)

                        ElseIf cxml.GetElementsByTagName("TYPE")(0).InnerText = "PAGING" Then
                            Try
                                If cxml.GetElementsByTagName("FONT").Count > 0 Then
                                    If cxml.GetElementsByTagName("STYLE")(0).InnerText = "BOLD" Then
                                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Bold, GraphicsUnit.Point)
                                    ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "ITALIC" Then
                                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Italic, GraphicsUnit.Point)
                                    ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "REGULAR" Then
                                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Regular, GraphicsUnit.Point)
                                    ElseIf cxml.GetElementsByTagName("STYLE")(0).InnerText = "UNDERLINE" Then
                                        PWFont = New Font(cxml.GetElementsByTagName("NAME")(0).InnerText, cxml.GetElementsByTagName("SIZE")(0).InnerText, FontStyle.Underline, GraphicsUnit.Point)
                                    End If
                                End If
                            Catch ex As Exception

                            End Try
                            grapicsNewPicture.DrawString(count + 1 & " of " & totalcount, PWFont, Brushes.Black, Val(cxml.GetElementsByTagName("X")(0).InnerText), YAxis + Val(cxml.GetElementsByTagName("Y")(0).InnerText))
                        End If
                    Next

                End If
            Catch ex As Exception
            End Try
            Try
                System.IO.File.Delete(imagepath & "doc_" & imagename)
            Catch ex As Exception

            End Try
            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)
            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            ' Return imagepath & "doc_" & docimagename
            Return imagepath & "doc_" & imagename

        Catch ex As Exception

        End Try
        Return ""
    End Function
    Public Function genrateUPSWarningDocLabel(ByVal warningdes As String) As String

        Try

            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 120))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 310, imgOriginal.Width, 310)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 330, imgOriginal.Width, 330)
            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            grapicsNewPicture.DrawString(warningdes, MyMediumFontdoc, New SolidBrush(Color.Black), 10, 1230)
            grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 140, 1270)
            grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 140, 1310)


            bmpOriginal.Save(imagepath & "doc_" & imagename)

            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function genrateUPSDocLabel() As String
        Dim chngFont As String = "NO"
        Try
            chngFont = System.Configuration.ConfigurationManager.AppSettings("CHANGEFONT")
        Catch ex As Exception
            chngFont = "NO"
        End Try

        Dim strSpace As Integer = 0

        Try
            Try
                Dim myxml As New XmlDocument
                myxml.LoadXml(docxml)
                Me.meterialnumber = myxml.GetElementsByTagName("ECSMaterialNumber")(packagenumber).InnerText
                Me.serialnumber = myxml.GetElementsByTagName("ECSSerialNumber")(packagenumber).InnerText
                Try
                    strSpace = Convert.ToInt32(myxml.GetElementsByTagName("SPACE")(packagenumber).InnerText)
                Catch ex As Exception
                    strSpace = 0
                End Try
            Catch ex As Exception
            End Try

            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 120))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)

            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 310, imgOriginal.Width, 310)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 330, imgOriginal.Width, 330)
            Dim stPnt As Integer = 20


            '--------------------------- OLD LABEL --------------------------------------
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            'grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 130, 1230)
            'grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 140, 1270)
            'grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 140, 1310)
            '---------------------------------------------------------------





            grapicsNewPicture.DrawLine(Pens.Black, 0, 1230, 800, 1230)

            Dim yval As Integer = 1250
            yval = yval + strSpace

            grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 30, yval)
            grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 40, yval + 40)
            grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 40, yval + 80)

            'grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1250)
            'grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 40, 1290)
            'grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 40, 1330)

            'If chngFont.ToUpper() = "NO" Then
            '    Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            '    Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            '    Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            '    grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1250)
            '    grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 40, 1290)
            '    grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 40, 1330)
            'Else
            '    Dim MyFont As New Font("Tahoma", 31, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            '    Dim MyMediumFont As New Font("Arial", 33, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            '    Dim MyMediumFontdoc As New Font("Arial", 31, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            '    grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 50, 1250)
            '    grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 60, 1290)
            '    grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 60, 1330)
            'End If


            'grapicsNewPicture.DrawString(delno, MyFont, New SolidBrush(Color.Black), 180, 1230)

            'Dim img As system.Drawing.Bitmap
            'img = createBarcode(delno)
            'grapicsNewPicture.DrawImage(img, 200, 1300, 400, 140)

            'grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height, imgOriginal.Width, imgOriginal.Height)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height + 25, imgOriginal.Width, imgOriginal.Height + 25)
            'stPnt = imgOriginal.Height + 40


            bmpOriginal.Save(imagepath & "doc_" & imagename)

            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function

    'Public Function genrateGLSUSADocLabel() As String
    '    Dim chngFont As String = "NO"
    '    Try
    '        chngFont = System.Configuration.ConfigurationManager.AppSettings("CHANGEFONT")
    '    Catch ex As Exception
    '        chngFont = "NO"
    '    End Try

    '    Dim strSpace As Integer = 0

    '    Try
    '        Try
    '            Dim myxml As New XmlDocument
    '            myxml.LoadXml(docxml)
    '            Me.meterialnumber = myxml.GetElementsByTagName("ECSMaterialNumber")(packagenumber).InnerText
    '            Me.serialnumber = myxml.GetElementsByTagName("ECSSerialNumber")(packagenumber).InnerText
    '            Try
    '                strSpace = Convert.ToInt32(myxml.GetElementsByTagName("SPACE")(packagenumber).InnerText)
    '            Catch ex As Exception
    '                strSpace = 0
    '            End Try
    '        Catch ex As Exception
    '        End Try

    '        Dim orgpath As String = imagepath & imagename
    '        Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
    '        'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
    '        Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
    '        bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width + 200, imgOriginal.Height + 400))
    '        Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
    '        grapicsNewPicture.Clear(Color.White)

    '        Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '        Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    '        Dim MyMediumFontdoc As New Font("Arial", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

    '        grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
    '        'Dim stPnt As Integer = 20
    '        grapicsNewPicture.DrawLine(Pens.Black, 0, 725, 650, 725)
    '        'grapicsNewPicture.DrawLine(Pens.Black, 0, 1230, 800, 1230)

    '        Dim yval As Integer = 1250
    '        yval = yval + strSpace

    '        grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 15, 740)
    '        grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 15, 780)
    '        grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 15, 820)
    '        'bmpOriginal.SetResolution(96, 96)
    '        bmpOriginal.Save(imagepath & "doc_" & imagename)
    '        imgOriginal.Dispose()
    '        bmpOriginal.Dispose()
    '        grapicsNewPicture.Dispose()

    '        Return imagepath & "doc_" & imagename
    '    Catch ex As Exception
    '    End Try
    '    Return ""
    'End Function

    Public Function genrateGLSUSADocLabel() As String
        Dim chngFont As String = "NO"
        Try
            chngFont = System.Configuration.ConfigurationManager.AppSettings("CHANGEFONT")
        Catch ex As Exception
            chngFont = "NO"
        End Try

        Dim strSpace As Integer = 0

        Try
            Try
                Dim myxml As New XmlDocument
                myxml.LoadXml(docxml)
                Me.meterialnumber = myxml.GetElementsByTagName("ECSMaterialNumber")(packagenumber).InnerText
                Me.serialnumber = myxml.GetElementsByTagName("ECSSerialNumber")(packagenumber).InnerText
                Try
                    strSpace = Convert.ToInt32(myxml.GetElementsByTagName("SPACE")(packagenumber).InnerText)
                Catch ex As Exception
                    strSpace = 0
                End Try
            Catch ex As Exception
            End Try

            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 120))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)

            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 310, imgOriginal.Width, 310)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 330, imgOriginal.Width, 330)
            Dim stPnt As Integer = 20


            '--------------------------- OLD LABEL --------------------------------------
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            'grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 130, 1230)
            'grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 140, 1270)
            'grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 140, 1310)
            '---------------------------------------------------------------





            grapicsNewPicture.DrawLine(Pens.Black, 0, 490, 450, 490)

            Dim yval As Integer = 1250
            yval = yval + strSpace

            grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 500)
            grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 530)
            grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 560)

            'grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1250)
            'grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 40, 1290)
            'grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 40, 1330)

            'If chngFont.ToUpper() = "NO" Then
            '    Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            '    Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            '    Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            '    grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1250)
            '    grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 40, 1290)
            '    grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 40, 1330)
            'Else
            '    Dim MyFont As New Font("Tahoma", 31, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            '    Dim MyMediumFont As New Font("Arial", 33, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            '    Dim MyMediumFontdoc As New Font("Arial", 31, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            '    grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 50, 1250)
            '    grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 60, 1290)
            '    grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 60, 1330)
            'End If


            'grapicsNewPicture.DrawString(delno, MyFont, New SolidBrush(Color.Black), 180, 1230)

            'Dim img As system.Drawing.Bitmap
            'img = createBarcode(delno)
            'grapicsNewPicture.DrawImage(img, 200, 1300, 400, 140)

            'grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height, imgOriginal.Width, imgOriginal.Height)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height + 25, imgOriginal.Width, imgOriginal.Height + 25)
            'stPnt = imgOriginal.Height + 40


            bmpOriginal.Save(imagepath & "doc_" & imagename)

            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function

    'Public Function createBarcode(ByVal TrackingNo As String) As system.Drawing.Bitmap
    '    Dim b As New BarcodeLib.Barcode()

    '    ' Dim sBarcodeNo As str
    '    Dim temp As New system.Drawing.Bitmap(1, 1)
    '    temp.SetPixel(0, 0, Color.White)
    '    Dim barcode As system.Drawing.Bitmap
    '    barcode = DirectCast(temp, Image)

    '    b.RawData = TrackingNo

    '    Dim type As BarcodeLib.TYPE = BarcodeLib.TYPE.UNSPECIFIED

    '    type = BarcodeLib.TYPE.CODE39

    '    Try
    '        If type <> BarcodeLib.TYPE.UNSPECIFIED Then
    '            barcode = b.Encode(type, TrackingNo, Color.Black, Color.White)
    '        End If
    '        'generate the label with the data below the image
    '        'barcode = b.Generate_Labels(barcode)
    '        'b.SaveImage(spath, BarcodeLib.SaveTypes.JPG)
    '    Catch ex As Exception
    '    End Try

    '    Return barcode
    'End Function

    Private Function PrepareZplDocTabRef(ByVal strReference() As String) As String

        Dim ref1 As String = strReference(0).ToString
        Dim ref2 As String = strReference(1).ToString



    End Function
    Public Function genrateFedExDocLabel() As String

        Dim docStringData As String = ""
        Dim strReference() As String = Nothing


        strReference(0) = Me.trackingnumber
        strReference(1) = Me.meterialnumber
        strReference(2) = Me.serialnumber


        Dim zplDocTabString = ""
        zplDocTabString += If(String.IsNullOrEmpty(strReference(0).ToString), "", "^FO" & "," & "^AbN,17,15^FWN^FH^FD" + strReference(0).ToString + "^FS") + vbCrLf


        zplDocTabString += "^XZ"

        Return zplDocTabString
       ' docStringData = PrepareZplDocTabRef(strReference)


        Try
            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 170))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

            Dim stPnt As Integer = 20

            '-----------------------------------------  OLD  ----------------------------

            'grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)



            'grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 130, 1230)
            'grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 140, 1270)
            'grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 140, 1310)
            '---------------------------------------------------------------------------------------------------



            grapicsNewPicture.DrawLine(Pens.Black, 0, 1220, 800, 1220)



            grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 30, 1240)
            grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 40, 1280)
            grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 40, 1320)





            'Dim img As system.Drawing.Bitmap
            'img = createBarcode(delno)
            'grapicsNewPicture.DrawImage(img, 200, 1300, 400, 140)

            'grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height, imgOriginal.Width, imgOriginal.Height)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height + 25, imgOriginal.Width, imgOriginal.Height + 25)
            'stPnt = imgOriginal.Height + 40


            bmpOriginal.Save(imagepath & "doc_" & imagename)
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()
            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function



    Public Function genrateFedEx2DBarcodeDocLabel(ByVal sxml As String) As String

        Try
            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 170))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            Dim docpoint As Integer = 1230


            Try

                Dim img2data As Image = createThumbBarcodePDF(sxml)
                grapicsNewPicture.CompositingQuality = Drawing2D.CompositingQuality.AssumeLinear
                grapicsNewPicture.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
                grapicsNewPicture.DrawImage(img2data, 65, 1220, img2data.Width * 1, img2data.Height * 1)


            Catch ex As Exception

            End Try



            'Dim img As system.Drawing.Bitmap
            'img = createBarcode(delno)
            'grapicsNewPicture.DrawImage(img, 200, 1300, 400, 140)

            'grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height, imgOriginal.Width, imgOriginal.Height)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height + 25, imgOriginal.Width, imgOriginal.Height + 25)
            'stPnt = imgOriginal.Height + 40


            bmpOriginal.Save(imagepath & "doc_" & imagename, System.Drawing.Imaging.ImageFormat.Gif)
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()
            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function genrateFedExReturnDoc(ByVal sxml As String) As String
        Dim myxml As New XmlDocument
        myxml.LoadXml(sxml)
        Try
            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            Dim docpoint As Integer = 1150
            Try

                MyMediumFontdoc = New Font("Arial", 29, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                For i As Integer = 0 To myxml.GetElementsByTagName("ReturnDoc").Count - 1
                    grapicsNewPicture.DrawString(myxml.GetElementsByTagName("ReturnDoc")(i).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 130, docpoint)
                    docpoint = docpoint + 30
                Next
            Catch ex As Exception
            End Try




            'Dim img As system.Drawing.Bitmap
            'img = createBarcode(delno)
            'grapicsNewPicture.DrawImage(img, 200, 1300, 400, 140)

            'grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height, imgOriginal.Width, imgOriginal.Height)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height + 25, imgOriginal.Width, imgOriginal.Height + 25)
            'stPnt = imgOriginal.Height + 40


            bmpOriginal.Save(imagepath & "doc_" & imagename)
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()
            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function


    Public Function genrateFedExLineDocLabel(ByVal sxml As String) As String
        Dim myxml As New XmlDocument
        myxml.LoadXml(sxml)
        Try
            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 170))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            Dim docpoint As Integer = 1230
            For i As Integer = 0 To myxml.GetElementsByTagName("Docline").Count - 1
                grapicsNewPicture.DrawString(myxml.GetElementsByTagName("Docline")(i).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, docpoint)
                docpoint = docpoint + 30
            Next





            'Dim img As system.Drawing.Bitmap
            'img = createBarcode(delno)
            'grapicsNewPicture.DrawImage(img, 200, 1300, 400, 140)

            'grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height, imgOriginal.Width, imgOriginal.Height)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height + 25, imgOriginal.Width, imgOriginal.Height + 25)
            'stPnt = imgOriginal.Height + 40


            bmpOriginal.Save(imagepath & "doc_" & imagename)
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()
            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function genrateUSPSDocLabel() As String

        Try
            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 170))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontdoc As New Font("Arial", 25, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

            Dim stPnt As Integer = 20
            grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            grapicsNewPicture.DrawString("TRCK: " & Me.trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 350, 1850)
            grapicsNewPicture.DrawString(Me.meterialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 370, 1890)
            grapicsNewPicture.DrawString(Me.serialnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 370, 1930)





            'Dim img As system.Drawing.Bitmap
            'img = createBarcode(delno)
            'grapicsNewPicture.DrawImage(img, 200, 1300, 400, 140)

            'grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height, imgOriginal.Width, imgOriginal.Height)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, imgOriginal.Height + 25, imgOriginal.Width, imgOriginal.Height + 25)
            'stPnt = imgOriginal.Height + 40


            bmpOriginal.Save(imagepath & "doc_" & imagename)
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()
            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function genrateFedExCustomDocLabel(ByVal sxml As String) As String
        Dim myxml As New XmlDocument
        myxml.LoadXml(sxml)
        Try
            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 220))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 22, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

            'Dim stPnt As Integer = 20
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            'Dim docpoint As Integer = 1230
            'For i As Integer = 0 To myxml.GetElementsByTagName("Docline").Count - 1
            '    grapicsNewPicture.DrawString(myxml.GetElementsByTagName("Docline")(i).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, docpoint)
            '    docpoint = docpoint + 30
            'Next


            grapicsNewPicture.DrawString("Ref  : " & myxml.GetElementsByTagName("DocRef")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 20, 1260)
            grapicsNewPicture.DrawString("SHIPPER INFO : " & myxml.GetElementsByTagName("DocShipperInfo")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 260, 1260)
            grapicsNewPicture.DrawString(" Date : " & myxml.GetElementsByTagName("DocDate")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 560, 1260)

            grapicsNewPicture.DrawString("CUSTOMER  : " & myxml.GetElementsByTagName("DocCustomer")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 20, 1300)


            grapicsNewPicture.DrawString("SHIPMENT OPTION  : " & myxml.GetElementsByTagName("DocShipmentOption")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 20, 1340)
            grapicsNewPicture.DrawString("Wgt   :  " & myxml.GetElementsByTagName("DocWeight")(0).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 560, 1340)

            grapicsNewPicture.DrawString("TrackingNo  :" & trackingnumber, MyMediumFontdoc, New SolidBrush(Color.Black), 20, 1380)






            bmpOriginal.Save(imagepath & "doc_" & imagename)
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()
            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function


    Public Function genrateFedExrefDocLabel(ByVal ref3 As String, ByVal ref4 As String) As String

        Try
            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New System.Drawing.Bitmap(1, 1)
            bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 400))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFont As New Font("Arial", 25, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            Dim MyMediumFontdoc As New Font("Arial", 23, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyMediumFontbold As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

            'Dim stPnt As Integer = 20
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            'Dim docpoint As Integer = 1230
            'For i As Integer = 0 To myxml.GetElementsByTagName("Docline").Count - 1
            '    grapicsNewPicture.DrawString(myxml.GetElementsByTagName("Docline")(i).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, docpoint)
            '    docpoint = docpoint + 30
            'Next


            grapicsNewPicture.DrawString(ref3, MyMediumFont, New SolidBrush(Color.Black), 20, 1260)


            grapicsNewPicture.DrawString(ref4, MyMediumFont, New SolidBrush(Color.Black), 20, 1320)





            bmpOriginal.Save(imagepath & "doc_" & imagename)
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()
            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function



    Public Function genrateFedExCustomSOPODocLabel(ByVal sxml As String) As String
        Dim myxml As New XmlDocument
        myxml.LoadXml(sxml)
        Try
            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)

            'imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New system.Drawing.Bitmap(1, 1)
            bmpOriginal = New system.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 420))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)
            'Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            'Dim MyMediumFont As New Font("Arial", 25, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            'Dim MyMediumFontdoc As New Font("Arial", 23, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            'Dim MyMediumFontbold As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            'Dim MyMediumFontbold1 As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            Dim MyMediumFont As New Font("Arial", 32, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            Dim MyMediumFontdoc As New Font("Arial", 23, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

            Dim MyMediumFontbold As New Font("Arial", 37, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim MyMediumFontbold1 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)

            'Dim stPnt As Integer = 20
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 1210, 800, 1210)
            'Dim docpoint As Integer = 1230
            'For i As Integer = 0 To myxml.GetElementsByTagName("Docline").Count - 1
            '    grapicsNewPicture.DrawString(myxml.GetElementsByTagName("Docline")(i).InnerText, MyMediumFontdoc, New SolidBrush(Color.Black), 30, docpoint)
            '    docpoint = docpoint + 30
            'Next


            grapicsNewPicture.DrawString("Delivery Number #:", MyMediumFont, New SolidBrush(Color.Black), 20, 1260)
            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocDelivery")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 360, 1260)


            grapicsNewPicture.DrawString("Sales Order #:", MyMediumFont, New SolidBrush(Color.Black), 20, 1310) '1260
            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocSO")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 360, 1310) '1260


            grapicsNewPicture.DrawString("PO#:", MyMediumFont, New SolidBrush(Color.Black), 20, 1390) ' 1320
            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocPO")(0).InnerText, MyMediumFontbold1, New SolidBrush(Color.Black), 95, 1390) ' 1320

            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocLOC")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 20, 1440) '1410
            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocQTY")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 360, 1440) '1410

            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocPN")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 20, 1490) '1460
            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocCUSTPN")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 20, 1540) '1510

            Dim sr As New StringFormat
            sr.Alignment = StringAlignment.Far

            grapicsNewPicture.DrawString("PACKING SLIP", MyMediumFontbold, New SolidBrush(Color.Black), New Rectangle(20, 1560, 790, 100), sr) '1510






            bmpOriginal.Save(imagepath & "doc_" & imagename)
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()
            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function genrateUPSCustomSOPODocLabel(ByVal docxml) As String

        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(docxml)
            Try

                Me.meterialnumber = myxml.GetElementsByTagName("ECSMaterialNumber")(packagenumber).InnerText
                Me.serialnumber = myxml.GetElementsByTagName("ECSSerialNumber")(packagenumber).InnerText
            Catch ex As Exception
            End Try

            Dim orgpath As String = imagepath & imagename
            Dim imgOriginal As System.Drawing.Image = System.Drawing.Image.FromFile(orgpath)
            imgOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
            Dim bmpOriginal As New system.Drawing.Bitmap(1, 1)
            bmpOriginal = New system.Drawing.Bitmap(bmpOriginal, New Size(imgOriginal.Width, imgOriginal.Height + 420))
            Dim grapicsNewPicture As Graphics = Graphics.FromImage(bmpOriginal)
            grapicsNewPicture.Clear(Color.White)



            'Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            'Dim MyMediumFont As New Font("Arial", 25, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
            'Dim MyMediumFontdoc As New Font("Arial", 23, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

            'Dim MyMediumFontbold As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            Dim MyMediumFont As New Font("Arial", 30, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel)
            Dim MyMediumFontdoc As New Font("Arial", 23, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

            Dim MyMediumFontbold As New Font("Arial", 37, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)
            Dim MyMediumFontbold1 As New Font("Arial", 28, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Pixel)

            grapicsNewPicture.DrawImage(imgOriginal, 0, 0)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 310, imgOriginal.Width, 310)
            'grapicsNewPicture.DrawLine(Pens.Black, 0, 330, imgOriginal.Width, 330)
            Dim stPnt As Integer = 20



            grapicsNewPicture.DrawString("Delivery Number #:", MyMediumFont, New SolidBrush(Color.Black), 20, 1460)
            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocDelivery")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 360, 1460)


            grapicsNewPicture.DrawString("Sales Order #:", MyMediumFont, New SolidBrush(Color.Black), 20, 1500) '1260
            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocSO")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 360, 1500) '1260


            grapicsNewPicture.DrawString("PO#:", MyMediumFont, New SolidBrush(Color.Black), 20, 1580) '1310
            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocPO")(0).InnerText, MyMediumFontbold1, New SolidBrush(Color.Black), 95, 1580) '1310


            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocLOC")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 20, 1620) '1410
            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocQTY")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 360, 1620) '1410

            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocPN")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 20, 1660) '1460
            grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocCUSTPN")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 20, 1710) '1510

            Dim sr As New StringFormat
            sr.Alignment = StringAlignment.Far
            grapicsNewPicture.DrawString("PACKING SLIP", MyMediumFontbold, New SolidBrush(Color.Black), New Rectangle(20, 1730, 780, 100), sr)




            'grapicsNewPicture.DrawString("Delivery Number #:", MyMediumFont, New SolidBrush(Color.Black), 20, 1260)
            'grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocDelivery")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 360, 1260)


            'grapicsNewPicture.DrawString("Sales Order #:", MyMediumFont, New SolidBrush(Color.Black), 20, 1300) '1260
            'grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocSO")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 360, 1300) '1260


            'grapicsNewPicture.DrawString("PO#:", MyMediumFont, New SolidBrush(Color.Black), 20, 1380) '1310
            'grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocPO")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 360, 1380) '1310


            'grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocLOC")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 20, 1420) '1410
            'grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocQTY")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 360, 1420) '1410

            'grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocPN")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 20, 1460) '1460
            'grapicsNewPicture.DrawString(myxml.GetElementsByTagName("DocCUSTPN")(0).InnerText, MyMediumFontbold, New SolidBrush(Color.Black), 20, 1510) '1510

            'Dim sr As New StringFormat
            'sr.Alignment = StringAlignment.Far
            'grapicsNewPicture.DrawString("PACKING SLIP", MyMediumFontbold, New SolidBrush(Color.Black), New Rectangle(20, 1530, 780, 100), sr)


            bmpOriginal.Save(imagepath & "doc_" & imagename)

            imgOriginal.Dispose()
            bmpOriginal.Dispose()
            grapicsNewPicture.Dispose()

            Return imagepath & "doc_" & imagename
        Catch ex As Exception
        End Try
        Return ""
    End Function





End Class
