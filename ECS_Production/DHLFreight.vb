'//File: DHLFreight.cs
'//
'//Description:
'//Implements the DHL EURO Shipment  Process.
'//This class inclues the DHLConnectLabelGenerate, DHLEUROPLusLabelGenerate, ManifestGenerate and TWODBarcodeString methods which are used for Shipment and Manifest generation process.
'//
'//History:
'//Created: 02-11-2011 by K.Tulasi Rao 
'
'//22-11-2011: Tulasi added Get2DBarcodestring()function for set the content of the twod barcode
'//23-11-2011: Tulasi added direct print option for labels both euro connect and euro plus
'//29-11-2011: Tulasi added Customs  and Material No fileds added on the lables
'//2-12-2011: Tulasi updated the EURO Connection function in shipment level function 

'//Copyright (C) 2011 by ProcessWeaver Inc.. All Rights Reserved
'//
'//------------------------------------------------------------------
Imports System.Data
Imports System.Configuration
Imports System.Data.OleDb
Imports System.Drawing
Imports GenCode128
Imports System.IO
Imports System.Net
Imports System.Net.Sockets
Imports System.Xml
Imports System.Windows.Forms
Imports System.Drawing.Imaging


Public Class DHLFreight
    Dim MyXML As New XmlDocument
    Dim TwoDMyXML As New XmlDocument
    Dim strExportFile As String = ""
    Dim labelpath As String = lookupfolder & "shipping\"
    Dim packcount As Integer = 0
    Dim URL As String
    Dim ftpid As String
    Dim ftppassword As String
    ' <summary>
    ' DHLConnectLableGeneration function performs the generate the EURO Connect lable and send to direct print
    ' </summary>
    ' <param name="strxml">Request XML string</param>
    ' <param name="tar">Target file name</param>
    ' <returns>Response xml string</returns>
    ' <remarks>returns if any error occur</remarks>
    Public Function DHLConnectLabelGenerate(ByVal strxml As String, ByVal tar As String)
        Try

            'MyXML.Load(lookupfolder & "shipping\DFS_Shipment_Euro.xml")
            MyXML.LoadXml(strxml)
            packcount = CInt(MyXML.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText)

            For i As Integer = 0 To packcount - 1


                Dim MyNormalFontBold As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyNormalFont As New Font("Arial", 16, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MySmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim SmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MYBigFont As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim BBigFont As New Font("Arial", 70, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MBigFont As New Font("Arial", 35, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MBBigFont As New Font("Arial", 35, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim VerFont As New Font("Arial", 8, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyMeadiumFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyNormalFont1 As New Font("Arial", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeMeadiumFont As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                ' Dim MyNormalFontBold As New Font("Arial", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim spath As String = Nothing
                'spath = "{0}\GLS"
                'spath = [String].Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"))
                strExportFile = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
                'strExportFile = lookupfolder & "shipping\Test.GIF"
                Dim strDestPath As String = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
                'strDestPath = lookupfolder & "shipping\Test.GIF"
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                Dim Mygraphics As Graphics = Nothing
                Mygraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, 800, 1150)

                Mygraphics = Graphics.FromImage(bmpImage)
                Mygraphics.Clear(Color.White)
                Mygraphics.DrawRectangle(Pens.Black, 10, 10, 780, 1130)

                Mygraphics.DrawString("EUROCONNECT", MyMeadiumFont, New SolidBrush(Color.Black), 20, 20)

                Mygraphics.DrawString("CMR", MyLargeMeadiumFont, New SolidBrush(Color.Black), 280, 20)

                Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\DHL_Logo.jpg"), System.Drawing.Bitmap), 580, 40, 200, 40)

                Mygraphics.DrawString("Realtime WMS V4.3.0", VerFont, New SolidBrush(Color.Black), 80, 60)
                '*******************************************************************
                'Try


                'Dim args As String()
                'Dim TransportOrder As String = "PW123456789"
                '    args = {lookupfolder & "Mythili\test.ps", TransportOrder}

                'Dim pd As New Pdf417lib()
                'pd.setText(args(1))
                'pd.Options = Pdf417lib.PDF417_INVERT_system.Drawing.Bitmap
                'pd.paintCode()
                'pd.DrawBarcodeImage(pd, 1, 1).Save(lookupfolder & "shipping\Test5.Jpeg", ImageFormat.Jpeg)
                'Catch ex As Exception

                'End Try
                '******************************************************************
                'SERVICEDESCRIPTION
                Mygraphics.FillRectangle(Brushes.Black, 420, 10, 130, 80)
                Dim strServiceDesc As String = MyXML.GetElementsByTagName("SERVICEDESCRIPTION")(0).InnerText '"ECE"
                Mygraphics.DrawString(strServiceDesc, MBBigFont, New SolidBrush(Color.White), 420, 20)
                ' Mygraphics.DrawString(MyXML.GetElementsByTagName("SERVICEDESCRIPTION")(0).InnerText, MBigFont, New SolidBrush(Color.Black), 260, 20)

                Mygraphics.DrawLine(Pens.Black, 10, 90, 790, 90)

                Mygraphics.DrawString("From", MyNormalFont, New SolidBrush(Color.Black), 40, 100)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 100)
                'Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText,MyNormalFont, New SolidBrush(Color.Black), 120, 120)
                Mygraphics.DrawString("Origin:", MySmallFont, New SolidBrush(Color.Black), 550, 100)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 550, 120)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 140)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 160)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 180)

                Mygraphics.DrawLine(Pens.Black, 10, 205, 790, 205)

                Mygraphics.DrawString("To", MyNormalFont, New SolidBrush(Color.Black), 40, 210)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 210)
                'Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 235)
                Mygraphics.DrawString("Contact:", MySmallFont, New SolidBrush(Color.Black), 550, 215)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 550, 235)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 260)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText, MyNormalFontBold, New SolidBrush(Color.Black), 120, 285)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyNormalFontBold, New SolidBrush(Color.Black), 120, 310)


                Mygraphics.DrawLine(Pens.Black, 10, 335, 790, 335)

                'Added By Tulasi : 29-11-2011 Set the SORTCODE instead of Special Service Tag

                'Dim strService As String = MyXML.GetElementsByTagName("SPECIALSERVICES")(0).InnerText '"CH-ZRH-REGENDORF"

                Dim strService As String = MyXML.GetElementsByTagName("SORTCODE")(0).InnerText '"CH-ZRH-REGENDORF"

                Mygraphics.DrawString(strService, MBBigFont, New SolidBrush(Color.Black), 40, 335)

                Mygraphics.DrawLine(Pens.Black, 10, 395, 790, 395)
                Mygraphics.FillRectangle(Brushes.Black, 10, 395, 120, 55)
                Dim strShipTo As String = Convert.ToString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText)
                strService = String.Empty

                'If strShipTo = "FRANCE" Or strShipTo = "SPAIN" Then
                '    strService = ""
                'Else

                '    strService = "C"
                'End If
                '****************************************************************
                'Added By Tulasi : 29-11-2011 Set the Customs Code to Lable display field
                Dim strCustom As String = String.Empty
                Try
                    strCustom = MyXML.GetElementsByTagName("CUSTOMS")(0).InnerText
                Catch ex As Exception

                End Try

                Mygraphics.DrawString(strCustom, MBBigFont, New SolidBrush(Color.White), 30, 395)

                '****************************************************************

                'Mygraphics.DrawString(strService, MBBigFont, New SolidBrush(Color.White), 30, 395)

                Mygraphics.DrawString("Day      Time", MyNormalFont, New SolidBrush(Color.Black), 620, 395)


                Mygraphics.DrawLine(Pens.Black, 10, 450, 790, 450)

                Mygraphics.DrawString("Shipment No", MyNormalFont, New SolidBrush(Color.Black), 40, 455)
                Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 195, 455)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 455) '

                Mygraphics.DrawString("Ref code", MyNormalFont, New SolidBrush(Color.Black), 40, 480)
                Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 195, 480)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("REFERENCE1")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 480) '

                '****************************************************************
                'Added By Tulasi : 29-11-2011 Set the Material Number  to Lable display field
                Mygraphics.DrawString("Material No", MyNormalFont, New SolidBrush(Color.Black), 40, 505)
                Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 195, 505)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("MATERIALNO")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 505) '



                'Mygraphics.DrawString("Sender's", MyNormalFont, New SolidBrush(Color.Black), 40, 500)
                'Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 200, 500)
                'Mygraphics.DrawString(MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 500) '



                Mygraphics.DrawString("Date:", MyNormalFont, New SolidBrush(Color.Black), 360, 455)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 360, 480) '

                Mygraphics.DrawString("Weight:", MyNormalFont, New SolidBrush(Color.Black), 520, 455)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("WEIGHT")(i).InnerText + " " + MyXML.GetElementsByTagName("WEIGHTUNITS")(i).InnerText, MyMeadiumFont, New SolidBrush(Color.Black), 520, 480)
                'Mygraphics.DrawString(MyXML.GetElementsByTagName("WEIGHT")(i).InnerText, MyMeadiumFont, New SolidBrush(Color.Black), 520, 480) '
                'Mygraphics.DrawString(MyXML.GetElementsByTagName("WEIGHTUNITS")(i).InnerText, MyMeadiumFont, New SolidBrush(Color.Black), 550, 480) '

                'Mygraphics.DrawString("Piece", MyNormalFont, New SolidBrush(Color.Black), 680, 455)
                Mygraphics.DrawString("Piece", MyNormalFont, New SolidBrush(Color.Black), 690, 455)
                ' Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 460, 585) '

                'Package Count
                Dim strCurrentPack As String = ""

                strCurrentPack = (i + 1).ToString & "/" & packcount.ToString

                Mygraphics.DrawString(strCurrentPack, MyMeadiumFont, New SolidBrush(Color.Black), 690, 480) '

                Mygraphics.DrawLine(Pens.Black, 10, 540, 790, 540)

                'Dim TWODImg1 As system.Drawing.Bitmap = Nothing
                'Dim strTWOD As String = ""
                ''strTWOD = MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText
                ''TWODImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strTWOD, 2, True), system.Drawing.Bitmap)

                'Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\TwoDbarcode.jpg"), system.Drawing.Bitmap), 100, 480, 600, 175)
                'Mygraphics.DrawImage(TWODImg1, 100, 480, 600, 175)
                '   Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 250, 660)

                Mygraphics.DrawString("Shipment No: ", MyNormalFont1, New SolidBrush(Color.Black), 50, 600)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText, MyLargeMeadiumFont, New SolidBrush(Color.Black), 240, 590)


                Mygraphics.DrawLine(Pens.Black, 10, 680, 790, 680)


                Dim barcodeImg1 As System.Drawing.Bitmap = Nothing
                Dim strRouting As String = ""
                strRouting = MyXML.GetElementsByTagName("ROUTINGBARCODE")(i).InnerText
                barcodeImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strRouting, 2, True), System.Drawing.Bitmap)
                Mygraphics.DrawImage(barcodeImg1, 150, 700, 500, 175)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("ROUTINGBARCODE_TEXT")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 250, 880)

                Mygraphics.DrawLine(Pens.Black, 10, 910, 790, 910)


                Dim barcodeImg2 As System.Drawing.Bitmap = Nothing
                Dim strUID As String = ""
                strUID = MyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(i).InnerText
                barcodeImg2 = DirectCast(Code128Rendering.MakeBarcodeImage(strUID, 2, True), System.Drawing.Bitmap)
                Mygraphics.DrawImage(barcodeImg2, 150, 930, 500, 175)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("LICENSEPLATEBARCODE_TEXT")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 250, 1110)


                Mygraphics.Flush()

                bmpImage.Save(strDestPath, System.Drawing.Imaging.ImageFormat.Gif)

                Try
                    printstr = strDestPath
                    Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                    If Not sPrinterID Is Nothing Then


                        carrier = "DHLEURO"
                        Try
                            PrintDocument2.DefaultPageSettings.Margins.Top = 0
                            PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                            PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                            PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                            PrintDocument2.Print()
                            'If File.Exists(printstr) Then
                            '    File.Delete(printstr)
                            'End If
                        Catch ex As Exception
                        End Try
                    End If
                Catch ex As Exception

                End Try

            Next

            Try
                Dim resmsg As String = "<DHLFreightResponse>" & vbCrLf
                resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
                For j As Integer = 0 To packcount - 1
                    resmsg = resmsg & "<ShipmentNumber>" & MyXML.GetElementsByTagName("SHIPTRACK")(j).InnerText & "</ShipmentNumber>" & vbCrLf
                Next

                resmsg = resmsg & "</DHLFreightResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception

            End Try

        Catch ex As Exception
            Try
                Dim resmsg As String = "<DHLFreightResponse>" & vbCrLf
                resmsg = resmsg & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
                resmsg = resmsg & "</DHLFreightResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex1 As Exception

            End Try
        End Try
        Return ""
    End Function
    ' <summary>
    ' Get2DBarcodeString function returns the content of the 2D Barcode string
    ' </summary>
    ' <param name="strxml"></param>
    ' <returns></returns>
    ' <remarks></remarks>
    Public Function Get2DBarcodeString(ByVal strxml, ByVal packcount)
        Dim str2DBarcode As String = ""
        Try
            TwoDMyXML.LoadXml(strxml)

            'Added by Tulasi : 06-12-2011 added segements data for 2D barcode

            str2DBarcode = "UNH+1733+IFTMIN:D:96B:UN+DHL3.1.1/ECS5.12'" '& vbCrLf
            str2DBarcode = str2DBarcode & "BGM+787+" & TwoDMyXML.GetElementsByTagName("DELDOCNO")(0).InnerText() & "+9'" '& vbCrLf
            str2DBarcode = str2DBarcode & "DTM+186:" & TwoDMyXML.GetElementsByTagName("SHIPDATE")(0).InnerText.ToString.Replace("-", "") & ":102'" '& vbCrLf

            Dim _strProdfeature As String = ""
            Dim _strCountryCode As String = TwoDMyXML.GetElementsByTagName("SHIPTOCOUNTRYCODE")(0).InnerText()

            If (_strCountryCode = "NL" Or _strCountryCode = "LU" Or _strCountryCode = "BE") Then

                _strProdfeature = "01"
            Else
                _strProdfeature = "02"
            End If


            If (TwoDMyXML.GetElementsByTagName("SPECIALSERVICES")(0).InnerText().Contains("COD")) Then
                str2DBarcode = str2DBarcode & "TSR+ZCD:153+Z01+" & _strProdfeature & "'" '& vbCrLf
            Else
                str2DBarcode = str2DBarcode & "TSR+++" & _strProdfeature & "'" '& vbCrLf
            End If

            str2DBarcode = str2DBarcode & "TOD+Z02++CPT:::39'" '& vbCrLf
            str2DBarcode = str2DBarcode & "NAD+OS+" & TwoDMyXML.GetElementsByTagName("ACCOUNTNUMBER")(0).InnerText() & "'" '& vbCrLf
            str2DBarcode = str2DBarcode & "NAD+CN+++" & TwoDMyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText() & "+" & TwoDMyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText() & "+" & TwoDMyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText() & "+" & TwoDMyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText() & "+" & TwoDMyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText() & "+" & TwoDMyXML.GetElementsByTagName("SHIPTOCOUNTRYCODE")(0).InnerText() & "'" '& vbCrLf
            str2DBarcode = str2DBarcode & "GID+0+1'" '& vbCrLf
            str2DBarcode = str2DBarcode & "MEA+WT++" & TwoDMyXML.GetElementsByTagName("WEIGHTUNITS")(packcount).InnerText() & ":" & TwoDMyXML.GetElementsByTagName("WEIGHT")(packcount).InnerText() & "'" '& 'vbCrLf
            str2DBarcode = str2DBarcode & "PCI+ZZ1+" & TwoDMyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(packcount).InnerText() & "'" '& 'vbCrLf
            str2DBarcode = str2DBarcode & "UNT+11+1733'" '& vbCrLf

            'str2DBarcode = TwoDMyXML.GetElementsByTagName("DELDOCNO")(0).InnerText & vbCrLf
            'str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText & vbCrLf
            'str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText & vbCrLf
            'str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText & vbCrLf
            'str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText & vbCrLf
            'str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText & " " & TwoDMyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " " + TwoDMyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText & vbCrLf
            'str2DBarcode = str2DBarcode & "" & vbCrLf
            'str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText & vbCrLf
            'str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText & vbCrLf
            'str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText & vbCrLf
            'str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText & vbCrLf
            'str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText + " " + TwoDMyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText + " " + TwoDMyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText & vbCrLf
            'str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("SHIPDATE")(0).InnerText & vbCrLf
            'Dim iRowcount As Integer
            'iRowcount = CInt(TwoDMyXML.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText)

            'For i As Integer = 0 To iRowcount - 1
            '    str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText()
            '    str2DBarcode = str2DBarcode & " " & TwoDMyXML.GetElementsByTagName("ROUTINGBARCODE")(i).InnerText() & vbCrLf
            '    str2DBarcode = str2DBarcode & TwoDMyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(i).InnerText() & vbCrLf
            'Next

            Return str2DBarcode

        Catch ex As Exception
            Return str2DBarcode
        End Try
        Return ""

    End Function

    ' <summary>
    ' This function generates the EURO Plus and Connect labels 
    ' </summary>
    ' <param name="strxml"></param>
    ' <param name="tar"></param>
    ' <returns></returns>
    ' <remarks></remarks>
    Public Function DHL_EUROPLUSE_LabelGenerate(ByVal strxml As String, ByVal tar As String)
        Try
            'MyXML.Load(lookupfolder & "shipping\DHLFREIGHT_SHIPMENT.xml")
            MyXML.LoadXml(strxml)
            packcount = CInt(MyXML.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText)

            If MyXML.GetElementsByTagName("SERVICE")(0).InnerText.ToString.Contains("EUROCONNECT") Then
                '' If the service is DHL EURO Connect 
                DHLConnectLabelGenerate(strxml, tar)
            Else


                For i As Integer = 0 To packcount - 1
                    Dim MyNormalFontBold As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MyNormalFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MySmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim SmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MYBigFont As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim BBigFont As New Font("Arial", 70, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MBigFont As New Font("Arial", 35, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MBBigFont As New Font("Arial", 35, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim VerFont As New Font("Arial", 8, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                    Dim spath As String = Nothing
                    'spath = "{0}\GLS"
                    'spath = [String].Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"))
                    'strExportFile = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
                    strExportFile = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".JPEG"
                    'strExportFile = lookupfolder & "shipping\Test.GIF"
                    'Dim strDestPath As String = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
                    Dim strDestPath As String = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".JPEG"
                    'strDestPath = lookupfolder & "shipping\Test.GIF"
                    Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                    Dim Mygraphics As Graphics = Nothing
                    Mygraphics = Graphics.FromImage(bmpImage)
                    bmpImage = New System.Drawing.Bitmap(bmpImage, 800, 1150)

                    Mygraphics = Graphics.FromImage(bmpImage)
                    Mygraphics.Clear(Color.White)
                    Mygraphics.DrawRectangle(Pens.Black, 10, 10, 780, 1130)

                    If MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText.ToUpper <> MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText.ToUpper Then
                        'for International Shipments display the CMR logo
                        Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\CMR.jpg"), System.Drawing.Bitmap), 20, 20, 100, 70)
                    Else
                        Mygraphics.DrawString("AVC", MBigFont, New SolidBrush(Color.Black), 20, 20)
                    End If

                    'Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\CMR.jpg"), system.Drawing.Bitmap), 20, 20, 100, 70)


                    Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\DHL_Logo.jpg"), System.Drawing.Bitmap), 580, 40, 200, 40)

                    Mygraphics.DrawString("V3.1.1", VerFont, New SolidBrush(Color.Black), 150, 40)
                    'SERVICEDESCRIPTION
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SERVICEDESCRIPTION")(0).InnerText, MBigFont, New SolidBrush(Color.Black), 260, 20)

                    Mygraphics.DrawLine(Pens.Black, 10, 90, 790, 90)

                    Mygraphics.DrawString("From", MyNormalFont, New SolidBrush(Color.Black), 40, 100)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 100)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 120)
                    'Mygraphics.DrawString("Phone: " & MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 540, 120)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 140)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 160)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 180)
                    Mygraphics.DrawString("Email : " & MyXML.GetElementsByTagName("SHIPFROMEMAIL")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 350, 180)

                    Mygraphics.DrawLine(Pens.Black, 10, 205, 790, 205)

                    Mygraphics.DrawString("To", MyNormalFont, New SolidBrush(Color.Black), 40, 210)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 210)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 235)
                    Mygraphics.DrawString("Phone: " & MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 540, 235)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 260)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyNormalFontBold, New SolidBrush(Color.Black), 120, 285)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyNormalFontBold, New SolidBrush(Color.Black), 120, 310)

                    Mygraphics.DrawLine(Pens.Black, 10, 335, 790, 335)


                    Mygraphics.FillRectangle(Brushes.Black, 40, 335, 500, 60)

                    Dim strService As String = MyXML.GetElementsByTagName("SPECIALSERVICES")(0).InnerText '"C.O.D.-ExW-C"

                    Mygraphics.DrawString(strService, MBBigFont, New SolidBrush(Color.White), 40, 340)

                    Mygraphics.DrawString("Day   Time", MyNormalFont, New SolidBrush(Color.Black), 650, 340)


                    Mygraphics.DrawLine(Pens.Black, 10, 395, 790, 395)

                    Mygraphics.DrawString("Shipment No.:", MyNormalFont, New SolidBrush(Color.Black), 40, 400)
                    Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 200, 400)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 400) '

                    Mygraphics.DrawString("Customer", MyNormalFont, New SolidBrush(Color.Black), 40, 420)
                    Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 200, 420)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 420) '

                    Mygraphics.DrawString("Material No", MyNormalFont, New SolidBrush(Color.Black), 40, 440)
                    Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 200, 440)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("MATERIALNO")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 440) '



                    Mygraphics.DrawString("Date", MyNormalFont, New SolidBrush(Color.Black), 500, 400)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 500, 420) '

                    'Package Count
                    Dim strCurrentPack As String = ""

                    strCurrentPack = (i + 1).ToString & "/" & packcount.ToString

                    Mygraphics.DrawString(strCurrentPack, MBBigFont, New SolidBrush(Color.Black), 660, 405) '

                    Mygraphics.DrawLine(Pens.Black, 10, 463, 790, 463)

                    Dim TWODImg1 As System.Drawing.Bitmap = Nothing
                    Dim strTWOD As String = ""
                    'strTWOD = MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText
                    'TWODImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strTWOD, 2, True), system.Drawing.Bitmap)
                    '*******************************************************************
                    Dim TwoDbarcodeImg1 As System.Drawing.Bitmap = Nothing
                    Try


                        Dim args(1) As String
                        'Dim myFile As New StreamReader(lookupfolder & "mythili\test.txt")
                        Dim myString As String = MyXML.GetElementsByTagName("TWODBARCODE")(0).InnerText 'myFile.ReadToEnd()
                        myString = Get2DBarcodeString(strxml, i)
                        'Dim TransportOrder As String = myString '"PW123456789"
                        args(0) = Application.StartupPath & "test.ps"
                        args(1) = myString
                        'args = {lookupfolder & "mythili\test.ps", myString}
                        'args = {lookupfolder & "mythili\test.ps", myString}

                        Dim pd As New Pdf417lib()
                        pd.setText(args(1))
                        pd.Options = Pdf417lib.PDF417_INVERT_BITMAP
                        pd.paintCode()
                        'pd.DrawBarcodeImage(pd, 1, 1).Save(Application.StartupPath & "\TwoDbarcode" & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".Jpeg", ImageFormat.Jpeg)
                        TwoDbarcodeImg1 = pd.DrawBarcodeImage(pd, 1, 1)

                    Catch ex As Exception

                    End Try
                    '******************************************************************
                    'Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\TwoDbarcode5.Jpeg"), system.Drawing.Bitmap), 100, 480, 600, 175)
                    Try
                        'Mygraphics.DrawImage(TwoDbarcodeImg1, 100, 480, 600, 175)
                        Mygraphics.DrawImage(TwoDbarcodeImg1, 150, 480, 500, 190)
                    Catch ex As Exception

                    End Try
                    'Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\TwoDbarcode5.Jpeg"), system.Drawing.Bitmap), 100, 480, 600, 175)

                    'Mygraphics.DrawImage(TWODImg1, 100, 480, 600, 175)
                    'To remove the number from the first barcode
                    'Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 250, 660)


                    Mygraphics.DrawLine(Pens.Black, 10, 690, 790, 690)


                    Dim barcodeImg1 As System.Drawing.Bitmap = Nothing
                    Dim strRouting As String = ""
                    strRouting = MyXML.GetElementsByTagName("ROUTINGBARCODE")(i).InnerText
                    'barcodeImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strRouting, 2, True), system.Drawing.Bitmap)
                    barcodeImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strRouting, 1, False), System.Drawing.Bitmap)
                    'Mygraphics.DrawImage(barcodeImg1, 150, 700, 500, 175)
                    Mygraphics.DrawImage(barcodeImg1, 175, 700, 450, 180)
                    'Mygraphics.DrawString(MyXML.GetElementsByTagName("ROUTINGBARCODE")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 250, 880)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("ROUTINGBARCODE")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 300, 880)

                    Mygraphics.DrawLine(Pens.Black, 10, 910, 790, 910)


                    Dim barcodeImg2 As System.Drawing.Bitmap = Nothing
                    Dim strUID As String = ""
                    strUID = MyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(i).InnerText
                    'barcodeImg2 = DirectCast(Code128Rendering.MakeBarcodeImage(strUID, 2, True), system.Drawing.Bitmap)
                    barcodeImg2 = DirectCast(Code128Rendering.MakeBarcodeImage(strUID, 1, False), System.Drawing.Bitmap)
                    'Mygraphics.DrawImage(barcodeImg2, 150, 930, 500, 175)
                    Mygraphics.DrawImage(barcodeImg2, 175, 930, 450, 180)
                    'Mygraphics.DrawString(MyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 250, 1110)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 300, 1110)



                    Mygraphics.Flush()

                    'bmpImage.Save(strDestPath, System.Drawing.Imaging.ImageFormat.Gif)
                    'bmpImage.Save(strDestPath, System.Drawing.Imaging.ImageFormat.Jpeg)
                    'Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(800, 1250, Nothing, System.IntPtr.Zero)
                    Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(800, 1225, Nothing, System.IntPtr.Zero)
                    thimg.Save(strExportFile, ImageFormat.Jpeg)


                    Try
                        printstr = strDestPath
                        Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                        If Not sPrinterID Is Nothing Then


                            carrier = "DHLEURO"
                            Try
                                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                PrintDocument2.Print()
                                'If File.Exists(printstr) Then
                                '    File.Delete(printstr)
                                'End If
                            Catch ex As Exception
                            End Try
                        End If
                    Catch ex As Exception

                    End Try

                Next

            End If
            Try
                Dim resmsg As String = "<DHLFreightResponse>" & vbCrLf
                resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
                For j As Integer = 0 To packcount - 1
                    resmsg = resmsg & "<ShipmentNumber>" & MyXML.GetElementsByTagName("SHIPTRACK")(j).InnerText & "</ShipmentNumber>" & vbCrLf
                Next

                resmsg = resmsg & "</DHLFreightResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception

            End Try

            'Return ""

        Catch ex As Exception
            Try
                Dim resmsg As String = "<DHLFreightResponse>" & vbCrLf
                resmsg = resmsg & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
                resmsg = resmsg & "</DHLFreightResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex1 As Exception

            End Try
        End Try

        'For i As Integer = 0 To packcount - 1
        '    Try
        '        printstr = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
        '        Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
        '        If Not sPrinterID Is Nothing Then


        '            carrier = "GLS"
        '            Try
        '                PrintDocument2.DefaultPageSettings.Margins.Top = 0
        '                PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
        '                PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
        '                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
        '                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
        '                PrintDocument2.Print()
        '                'If File.Exists(printstr) Then
        '                '    File.Delete(printstr)
        '                'End If
        '            Catch ex As Exception
        '            End Try
        '        End If
        '    Catch ex As Exception

        '    End Try
        'Next


        Return ""
    End Function



    Public Function DHL_EUROPLUSE_LabelGenerate_Zpl_Label_New(ByVal strxml As String, ByVal tar As String)
        Dim tar1 As String = "response.xml"

        Try

            'MyXML.Load(lookupfolder & "shipping\DFS_Shipment_be.xml")
            MyXML.LoadXml(strxml)
            packcount = CInt(MyXML.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText)
            Dim sIPAdd As String = GetIP_by_Printer(MyXML.GetElementsByTagName("PRINTERID")(0).InnerText) ' Printer id
            Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
            Try
                If Not sIPAdd Is Nothing Then
                    sPrinterID = "\\" & sIPAdd & "\" & sPrinterID
                Else
                    sPrinterID = "\\127.0.0.1\" & sPrinterID
                End If
            Catch ex As Exception
                sPrinterID = "\\127.0.0.1\" & sPrinterID
            End Try





            If MyXML.GetElementsByTagName("SERVICE")(0).InnerText.ToString.Contains("EUROCONNECT") Then
                '' If the service is DHL EURO Connect 
                DHLConnectLabelGenerate(strxml, tar)
            Else
                For i As Integer = 0 To packcount - 1
                    Try


                        Dim zpllabelstring As String = ""

                        zpllabelstring = zpllabelstring & "~DGR:DHLLOGO,02108,034,R0RFCM07KF8H07KF807LFgJ0SFCL07KF8H07KF807LFgJ0SFCL07KF8H07KF807LFgI01TF8K07KF8H0LF807LFgI01UFK0LFI0LF01LFCgI01UFK0LFI0LF01LFCgI07UFCJ0LFH03LF01LFCgI07UFCI03KFCH03KFC03LF8gI07UFCI03KFCH03KFC03LF8gI0VFCI03KFCH07KFC03LF8gI0VFEI07KF8H07KF80LFEgJ0VFEI07KF8H07KF80LFEgI03VFEI07KF801LF80LFEgI03VFEH01KFEH01KFE01LFCgI03VFEH01KFEH01KFE01LFCgI07VFEH01KFEH03KFE01LFCgI07VFEH03KFCH03KFC07LFgJ07VFEH03KFCH03KFC07LFgU03KFEH03KFCH0LFC07LFgV07JFEH0UFH0LFEgV07JFEH0UFH0LFEgV07JFEH0UFH0LFEgM07JFCH01KFC01TFE03LF8gM07JFCH01KFC01TFE03LF8gM07KF801KFC01TFE03LF8gM07KF803KFH07TF807LFgN07KF803KFH07TF807LFgM01KFEH03KFH07TF807LFgM01KFEH0KFEH0UF01LFCgM01KFEH0KFEH0UF01LFCgM03KFEH0KFEH0UF01LFCgM03KFC01KF803TFC03LF8gM03KFC01KF803TFC03LF8gM0LFC01KF803TFC03LF8gM0LFCiG0LFCiG0LFiG01KFEiG01KFEiG01KFEhP0PF87SFC03KFEH03KFC01SFC1MFCPF87SFC03KFEH03KFC01SFC1MFCPF87SFC03KFEH03KFC01SFC1MFCQ0TF803KFCH03KFC07SFCg0TF803KFCH03KFC07SFCg0SFEH0LFCH0LFH0TF8Y03SFEH0LFI0LFH0TF8Y03SFEH0LFI0LFH0TF8O0OF03SFC01LFH01KFEH0SFE0NFCOF03SFC01KFEH01KFEH0SFE0NFCOF03SFC01KFEH01KFEH0SFE0NFCOF07SFH07KFEH07KF803SFC0NFCP07RFEH07KF8H07KF8H0SFCg07RFEH07KF8H07KF8H0SFCY01SF8H0LF8H0LFI0SFQ0NF81RFCI0LFI0LFI0SF1OFCNF81RFCI0LFI0LFI0SF1OFCNF83QFEI03LFH03KFCI07QFE1OFCNF83PFEJ03KFCH03KFCI01QFE1OFCNF83PFEJ03KFCH03KFCI01QFE1OFClV0" & vbCrLf


                        zpllabelstring = zpllabelstring & " ^XA" & vbCrLf

                        zpllabelstring = zpllabelstring & "^CWX,E:TT0003M_.FNT^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^DFDHL_FI-1^FS" & vbCrLf
                        zpllabelstring = zpllabelstring & "^PR4 " & vbCrLf
                        zpllabelstring = zpllabelstring & "^MTD^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^LH0,0^FS" & vbCrLf
                        zpllabelstring = zpllabelstring & "^LL1218" & vbCrLf
                        zpllabelstring = zpllabelstring & "^MD0" & vbCrLf
                        zpllabelstring = zpllabelstring & "^MNY" & vbCrLf
                        zpllabelstring = zpllabelstring & "^LH0,0^FS" & vbCrLf
                        ' zpllabelstring = zpllabelstring & "^FS^CWI,U10N04UX.FNT= ^FS" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FO24,13^AUN,45,0^CI0^FR" & vbCrLf



                        'If MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText.ToUpper <> MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText.ToUpper Then
                        '    zpllabelstring = zpllabelstring & "^FDCMR^FS" & vbCrLf
                        'Else
                        '    zpllabelstring = zpllabelstring & "^FDAVC^FS" & vbCrLf
                        'End If





                        Try
                            If MyXML.GetElementsByTagName("PRODUCTNAMEANDCODE").Count = 0 Then
                                zpllabelstring = zpllabelstring & "^FO53,9^AUN,25,0^CI0^FR" & vbCrLf
                                zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("SERVICEDESCRIPTION")(0).InnerText & "^FS" & vbCrLf
                            Else
                                Try
                                    zpllabelstring = zpllabelstring & "^FO23,9^AUN,25,0^CI0^FR" & vbCrLf
                                    zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("LOGO")(0).InnerText & "^FS" & vbCrLf
                                Catch ex As Exception
                                End Try
                                zpllabelstring = zpllabelstring & "^FO203,9^AUN,25,0^CI0^FR" & vbCrLf
                                zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("PRODUCTNAMEANDCODE")(0).InnerText & "^FS" & vbCrLf
                            End If
                        Catch ex As Exception
                            zpllabelstring = zpllabelstring & "^FO53,9^AUN,25,0^CI0^FR" & vbCrLf
                            zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("SERVICEDESCRIPTION")(0).InnerText & "^FS" & vbCrLf
                        End Try


                        zpllabelstring = zpllabelstring & "^FO536,0012^XGDHLLOGO,1,1^FS" & vbCrLf


                        Try
                            If MyXML.GetElementsByTagName("PRODUCTNAMEANDCODE").Count = 0 Then
                                zpllabelstring = zpllabelstring & "^FO242,58^ABN,20,1^CI0^FR" & vbCrLf
                                zpllabelstring = zpllabelstring & "^FDv4.1.0^FS" & vbCrLf
                            Else






                                zpllabelstring = zpllabelstring & "^FO122,58^ABN,20,1^CI0^FR" & vbCrLf
                                zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("VERSION")(0).InnerText & "^FS" & vbCrLf



                                zpllabelstring = zpllabelstring & "^FO122,30^ABN,20,1^CI0^FR" & vbCrLf
                                zpllabelstring = zpllabelstring & "^FDLABEL^FS" & vbCrLf






                            End If
                        Catch ex As Exception
                            zpllabelstring = zpllabelstring & "^FO242,58^ABN,20,1^CI0^FR" & vbCrLf
                            zpllabelstring = zpllabelstring & "^FDv4.1.0^FS" & vbCrLf
                        End Try


                        Try
                            If MyXML.GetElementsByTagName("PRODUCTNAMEANDCODE").Count = 0 Then
                                zpllabelstring = zpllabelstring & " ^FO370,8^FR^GB116,0,74^FS" & vbCrLf

                                zpllabelstring = zpllabelstring & "^FO375,11^AVN,80,0^CI0^FR" & vbCrLf
                                zpllabelstring = zpllabelstring & "^FDFRT^FS" & vbCrLf
                            End If
                        Catch ex As Exception
                            zpllabelstring = zpllabelstring & " ^FO370,8^FR^GB116,0,74^FS" & vbCrLf

                            zpllabelstring = zpllabelstring & "^FO375,11^AVN,80,0^CI0^FR" & vbCrLf
                            zpllabelstring = zpllabelstring & "^FDFRT^FS" & vbCrLf
                        End Try





                        zpllabelstring = zpllabelstring & "^FO22,85^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FDFrom:^FS" & vbCrLf







                        'FROM ADDRESS
                        zpllabelstring = zpllabelstring & "^FO81,85^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText & "^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO81,107^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText & "^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & " ^FO81,130^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText & "^FS" & vbCrLf


                        zpllabelstring = zpllabelstring & "^FO81,152^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & " ^FD" & MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText & "^FS" & vbCrLf

                        Try
                            zpllabelstring = zpllabelstring & " ^FO500,100^ACN,20,0^CI0^FR" & vbCrLf
                            zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("REFERENCE1")(0).InnerText & "^FS" & vbCrLf

                            'zpllabelstring = zpllabelstring & " ^FO500,120^ACN,20,0^CI0^FR" & vbCrLf
                            'zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("REFERENCE2")(0).InnerText & "^FS" & vbCrLf
                        Catch ex As Exception

                        End Try

                        Try

                            Dim LongString As String = MyXML.GetElementsByTagName("SHIPFROMEMAIL")(0).InnerText

                            Dim LongArray((LongString.Length + 29) \ 30 - 1) As String

                            For iL As Integer = 0 To LongString.Length - 1 Step 30
                                If iL + 30 < LongString.Length Then
                                    LongArray(iL \ 30) = LongString.Substring(iL, 30)
                                Else
                                    LongArray(iL \ 30) = LongString.Substring(iL, LongString.Length - iL)
                                End If
                            Next

                            For j As Integer = 0 To Convert.ToInt32(LongArray.Length) - 1
                                If j = 0 Then
                                    zpllabelstring = zpllabelstring & "^FO371,109^ACN,20,0^CI0^FR" & vbCrLf
                                    zpllabelstring = zpllabelstring & "^FDEmail:" & LongArray(0) & "^FS" & vbCrLf
                                ElseIf j = 1 Then
                                    zpllabelstring = zpllabelstring & "^FO371,129^ACN,20,0^CI0^FR" & vbCrLf
                                    zpllabelstring = zpllabelstring & "^FD" & LongArray(1) & "^FS" & vbCrLf

                                ElseIf j = 2 Then
                                    zpllabelstring = zpllabelstring & "^FO371,149^ACN,20,0^CI0^FR" & vbCrLf
                                    zpllabelstring = zpllabelstring & "^FD" & LongArray(2) & "^FS" & vbCrLf
                                End If
                            Next
                        Catch ex As Exception
                        End Try








                        'TO ADDRESS
                        zpllabelstring = zpllabelstring & "^FO29,185^AX,27,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FDTo:^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO79,187^AX,27,0^CI28^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & " ^FD" & MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText & "^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO78,219^AX,27,0^CI28^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText & "^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO77,249^AX,27,0^CI28^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText & "^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO77,278^AX,27,0^CI28^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & "^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO78,310^AX,34,0^CI28^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText & "^FS" & vbCrLf




                        zpllabelstring = zpllabelstring & "^FO200,353^AUN,39,0^CI0^FR" & vbCrLf '^FO254,353^APN,60,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("DESTFACILITYCODE")(0).InnerText & "^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO28,357^ASN,34,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & "" & "^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO693,356^ASN,34,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & "" & "^FS" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FO11,406^FR^GB307,0,61^FS" & vbCrLf
                        Try
                            zpllabelstring = zpllabelstring & "^FO30,412^ATN,43,0^CI0^FR" & vbCrLf
                            zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("SPECIALSERVICES")(0).InnerText & "^FS" & vbCrLf
                        Catch ex As Exception
                        End Try

                        zpllabelstring = zpllabelstring & "^FO609,410^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FDDay^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO697,409^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & " ^FDTime^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & " ^FO25,474^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FDShipment No.^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO24,494^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FDCustomer^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO24,513^ACN,20,0^CI0^FR" & vbCrLf
                        If MyXML.GetElementsByTagName("MATERIALNO")(0).InnerText <> "" Then
                            zpllabelstring = zpllabelstring & "^FDMaterial No.^FS" & vbCrLf
                        End If


                        Try
                            zpllabelstring = zpllabelstring & "^FO179,475^ACN,20,0^CI0^FR" & vbCrLf
                            zpllabelstring = zpllabelstring & "^FD:" & MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText & "^FS" & vbCrLf
                        Catch ex As Exception
                        End Try


                        Try
                            zpllabelstring = zpllabelstring & "^FO178,494^ACN,20,0^CI0^FR" & vbCrLf
                            zpllabelstring = zpllabelstring & "^FD:" & MyXML.GetElementsByTagName("CUSTOMS")(0).InnerText & "^FS" & vbCrLf
                        Catch ex As Exception
                        End Try

                        Try

                            If MyXML.GetElementsByTagName("MATERIALNO")(0).InnerText = "" Then
                                zpllabelstring = zpllabelstring & "^FO24,512^ACN,20,0^CI0^FR" & vbCrLf
                                zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("REFERENCE2")(0).InnerText & "^FS" & vbCrLf  'REFERENCE2
                            Else
                                zpllabelstring = zpllabelstring & "^FO178,512^ACN,20,0^CI0^FR" & vbCrLf
                                zpllabelstring = zpllabelstring & "^FD:" & MyXML.GetElementsByTagName("MATERIALNO")(0).InnerText & "^FS" & vbCrLf
                            End If

                        Catch ex As Exception
                        End Try



                        zpllabelstring = zpllabelstring & "^FO443,470^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FDDate:^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO571,470^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FDWeight^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO713,472^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FDPiece^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO416,493^ACN,20,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText & "^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO566,491^ASN,34,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("WEIGHT")(i).InnerText & "^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO715,490^ASN,34,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & (i + 1).ToString & "/" & packcount.ToString & "^FS" & vbCrLf


                        zpllabelstring = zpllabelstring & "^FO60,760^BY3^BCN,200,N,N,NR" & vbCrLf
                        'zpllabelstring = zpllabelstring & "^FO30,760^BY3^BCN,200,N,N,NR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("ROUTINGBARCODE")(i).InnerText & "^FS" & vbCrLf


                        zpllabelstring = zpllabelstring & "^FO270,960^AQN,15,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("ROUTINGBARCODE_TEXT")(i).InnerText & "^FS" & vbCrLf

                        zpllabelstring = zpllabelstring & "^FO45,985^BY3^BCN,200,N,N,N" & vbCrLf
                        'zpllabelstring = zpllabelstring & "^FO20,985^BY3^BCN,200,N,N,N" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(i).InnerText & "^FS" & vbCrLf



                        zpllabelstring = zpllabelstring & "^FO256,1183^AQN,15,0^CI0^FR" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FD" & MyXML.GetElementsByTagName("LICENSEPLATEBARCODE_TEXT")(i).InnerText & "^FS" & vbCrLf


                        Try

                            Dim pxml As New XmlDocument
                            pxml.LoadXml(MyXML.GetElementsByTagName("PACKAGE")(i).OuterXml)

                            If pxml.GetElementsByTagName("TWODBARCODE").Count > 0 Then
                                Dim bar2d As String = pxml.GetElementsByTagName("TWODBARCODE")(0).InnerText

                                zpllabelstring = zpllabelstring & "^FO0100,0540^BY2^B7N,6,5,,33,N^FD" & bar2d & "^FS" & vbCrLf
                                zpllabelstring = zpllabelstring & "^FO0124,0878^A0N,28,28^CI0^FD^FS" & vbCrLf

                            Else
                                Dim bar2d As String = pxml.GetElementsByTagName("TWODBARCODE")(0).InnerText

                                zpllabelstring = zpllabelstring & "^FO0100,0540^BY2^B7N,6,5,,33,N^FD" & Get2DBarcodeString(strxml, i) & "^FS" & vbCrLf
                                zpllabelstring = zpllabelstring & "^FO0124,0878^A0N,28,28^CI0^FD^FS" & vbCrLf

                            End If


                        Catch ex As Exception

                            zpllabelstring = zpllabelstring & "^FO0100,0540^BY2^B7N,6,5,,33,N^FD" & Get2DBarcodeString(strxml, i) & "^FS" & vbCrLf
                            zpllabelstring = zpllabelstring & "^FO0124,0878^A0N,28,28^CI0^FD^FS" & vbCrLf
                        End Try




                        ''zpllabelstring = zpllabelstring & "^FO11,7^GB790,1196,1^FS" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FO15,81^GB791,0,1^FS" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FO14,181^GB787,0,1^FS" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FO13,344^GB788,0,1^FS" & vbCrLf
                        zpllabelstring = zpllabelstring & " ^FO13,406^GB787,0,1^FS" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FO13,465^GB789,0,1^FS" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FO11,530^GB789,0,1^FS" & vbCrLf



                        zpllabelstring = zpllabelstring & "^XZ" & vbCrLf

                        zpllabelstring = zpllabelstring & ":NEW-PAGE" & vbCrLf
                        zpllabelstring = zpllabelstring & "^XA" & vbCrLf
                        zpllabelstring = zpllabelstring & "^XFDHL_FI-1.ZPL" & vbCrLf
                        zpllabelstring = zpllabelstring & "^PQ1,0,1,N" & vbCrLf
                        zpllabelstring = zpllabelstring & "^XZ" & vbCrLf
                        zpllabelstring = zpllabelstring & "^FX End of job" & vbCrLf




                        Dim labelfile As String = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".txt"

                        writelog("File Creating: " & labelfile)

                        Dim fsr As New FileStream(labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".txt", FileMode.Create, FileAccess.Write)
                        Dim strmr As New StreamWriter(fsr)
                        strmr.WriteLine(zpllabelstring)
                        strmr.Close()

                        writelog(labelfile & " -- Created.")
                        Try
                            writelog("Checking Global Printer: " & globalprinter)
                            If globalprinter <> "" Then

                                writelog("Global Printer is : " & globalprinter)
                                RawPrinterHelper.SendFileToPrinter(globalprinter, labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".txt")
                                writelog("Label sent to  : " & globalprinter)
                            Else
                                RawPrinterHelper.SendFileToPrinter(sPrinterID, labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".txt")
                            End If

                        Catch ex As Exception
                            writelog("Got Exception @ printing : " & ex.Message)
                            RawPrinterHelper.SendFileToPrinter(globalprinter, labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".txt")
                        End Try
                        'Try
                        '    Shell("cmd.exe /k copy " & labelfile & " " & sPrinterID & "", AppWinStyle.Hide, True, 1000)
                        'Catch ex As Exception
                        'End Try











                    Catch ex As Exception

                    End Try

                Next


            End If




            Try
                Dim resmsg As String = "<DHLFreightResponse>" & vbCrLf
                resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
                For j As Integer = 0 To packcount - 1
                    resmsg = resmsg & "<ShipmentNumber>" & MyXML.GetElementsByTagName("SHIPTRACK")(j).InnerText & "</ShipmentNumber>" & vbCrLf
                Next

                resmsg = resmsg & "</DHLFreightResponse>"



                Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim strmr As New StreamWriter(fsr)
                strmr.WriteLine(resmsg)
                strmr.Close()



            Catch ex As Exception

            End Try

            'Return ""

        Catch ex As Exception
            Try
                Dim resmsg As String = "<DHLFreightResponse>" & vbCrLf
                resmsg = resmsg & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
                resmsg = resmsg & "</DHLFreightResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex1 As Exception

            End Try
        End Try
        Return ""
    End Function





    ' <summary>
    ' This function generates ZPL labels for Version 4.1.0
    ' </summary>
    ' <param name="strxml"></param>
    ' <param name="tar1"></param>
    ' <returns></returns>
    ' <remarks></remarks>
    ' 
    ' 
    ' 
    ' 
    ' 
    ' 
    Public Function DHL_EUROPLUSE_LabelGenerate_Zpl_Label(ByVal strxml As String, ByVal tar As String)
        Dim tar1 As String = "response.xml"

        Try

            'MyXML.Load(lookupfolder & "shipping\DFS_Shipment_be.xml")
            MyXML.LoadXml(strxml)
            packcount = CInt(MyXML.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText)

            If MyXML.GetElementsByTagName("SERVICE")(0).InnerText.ToString.Contains("EUROCONNECT") Then
                '' If the service is DHL EURO Connect 
                'DHLConnectLabelGenerate(strxml, tar)
            Else
                For i As Integer = 0 To packcount - 1
                    Try
                        Dim fso, inputFile, outputFile
                        Dim strSource As String

                        fso = CreateObject("Scripting.FileSystemObject")

                        '1 means for reading

                        'inputFile = fso.OpenTextFile(lookupfolder & "Users\tulasi.k\Downloads\DHL.txt", 1) 'dhl original file path' Application. startuppath
                        inputFile = fso.OpenTextFile(Application.StartupPath & "\" & "DHL_Master.txt", 1)
                        strSource = inputFile.ReadAll

                        'DHL Logo file path

                        Try
                            strSource = Replace(strSource, "[filepath]", Application.StartupPath & "\" & "DHL_Logo.JPG")
                        Catch ex As Exception

                        End Try
                        'modify this string, replace required characters

                        If MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText.ToUpper <> MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText.ToUpper Then
                            'for International Shipments display the CMR logo
                            strSource = Replace(strSource, "[CMR]", "CMR")
                        Else
                            strSource = Replace(strSource, "[CMR]", "AVC")
                        End If

                        'Service Description
                        strSource = Replace(strSource, "[lblservice]", MyXML.GetElementsByTagName("SERVICEDESCRIPTION")(0).InnerText)

                        'Service contest code 'FRT
                        strSource = Replace(strSource, "[FRT]", "FRT")

                        ''From Address
                        strSource = Replace(strSource, "[lblscomp]", MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText)
                        strSource = Replace(strSource, "[lblsphone]", MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText)
                        strSource = Replace(strSource, "[lblsadd1]", MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText)
                        'City State zip code
                        strSource = Replace(strSource, "[lblszip]", MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText)

                        Try

                            Dim LongString As String = MyXML.GetElementsByTagName("SHIPFROMEMAIL")(0).InnerText

                            Dim LongArray((LongString.Length + 29) \ 30 - 1) As String

                            For iL As Integer = 0 To LongString.Length - 1 Step 30
                                If iL + 30 < LongString.Length Then

                                    LongArray(iL \ 30) = LongString.Substring(iL, 30)

                                Else
                                    LongArray(iL \ 30) = LongString.Substring(iL, LongString.Length - iL)

                                End If

                            Next

                            For j As Integer = 0 To Convert.ToInt32(LongArray.Length) - 1
                                If j = 0 Then
                                    strSource = Replace(strSource, "[lblsemail]", " Email : " & LongArray(0))


                                ElseIf j = 1 Then
                                    strSource = Replace(strSource, "[lblsemail1]", LongArray(1))

                                ElseIf j = 2 Then
                                    strSource = Replace(strSource, "[lblsemail2]", LongArray(2))

                                End If

                            Next


                        Catch ex As Exception

                        End Try





                        'strSource = Replace(strSource, "[lblsemail]", "Email : " & MyXML.GetElementsByTagName("SHIPFROMEMAIL")(0).InnerText)
                        '2nd Line email
                        'strSource = Replace(strSource, "[lblsemail2]", MyXML.GetElementsByTagName("SHIPFROMEMAIL")(0).InnerText)


                        'Ship To Address
                        strSource = Replace(strSource, "[lblccomp]", MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText)
                        strSource = Replace(strSource, "[lblccontact]", MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText)
                        strSource = Replace(strSource, "[lblcadd1]", MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText)
                        strSource = Replace(strSource, "[lblccity]", MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText)
                        'Zip code State country
                        strSource = Replace(strSource, "[lblczip]", MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText)


                        Try
                            'Route Code A101 017
                            strSource = Replace(strSource, "[lblroutecode]", MyXML.GetElementsByTagName("DESTFACILITYCODE")(0).InnerText)
                            strSource = Replace(strSource, "[rcode1]", "")
                            strSource = Replace(strSource, "[rcode2]", "")
                        Catch ex As Exception
                            strSource = Replace(strSource, "[lblroutecode]", "")
                        End Try

                        Try
                            'Special Service ' COD 
                            strSource = Replace(strSource, "[lblsplservice]", MyXML.GetElementsByTagName("SPECIALSERVICES")(0).InnerText)
                        Catch ex As Exception
                            strSource = Replace(strSource, "[lblsplservice]", "")
                        End Try


                        'shipment no
                        strSource = Replace(strSource, "[lblshipno]", MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText)
                        'Customer Number
                        strSource = Replace(strSource, "[lblcustno]", MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText)
                        Try
                            'Material No
                            strSource = Replace(strSource, "[lblmatno]", MyXML.GetElementsByTagName("MATERIALNO")(0).InnerText)
                        Catch ex As Exception

                        End Try

                        'Date 
                        strSource = Replace(strSource, "[lbldate]", MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText)
                        'Weight
                        strSource = Replace(strSource, "[lblwgt]", MyXML.GetElementsByTagName("WEIGHT")(i).InnerText & " " & MyXML.GetElementsByTagName("WEIGHTUNITS")(i).InnerText)

                        'Piece Count
                        Dim strCurrentPack As String = ""

                        strCurrentPack = (i + 1).ToString & "/" & packcount.ToString
                        strSource = Replace(strSource, "[lblpiece]", strCurrentPack)

                        'Barcode 1
                        strSource = Replace(strSource, "[lblbar1]", MyXML.GetElementsByTagName("ROUTINGBARCODE")(0).InnerText)
                        strSource = Replace(strSource, "[lbllicenseplat]", MyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(0).InnerText)
                        strSource = Replace(strSource, "[lbltrack]", MyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(0).InnerText)

                        'Barcode 2
                        strSource = Replace(strSource, "[lblbar2]", MyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(0).InnerText)

                        'PDF 417

                        strSource = Replace(strSource, "[lblpdf417]", Get2DBarcodeString(MyXML.InnerText, i))


                        'write back
                        'Output file path
                        'outputFile = fso.CreateTextFile(lookupfolder & "tulasi\testfile.txt", True)
                        outputFile = fso.createTextFile(labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".txt", True)
                        outputFile.Write(strSource)

                    Catch ex As Exception

                    End Try

                Next


            End If
            Try
                Dim sIPAdd As String = GetIP_by_Printer(MyXML.GetElementsByTagName("PRINTERID")(0).InnerText) ' Printer id
                Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                If Not sIPAdd Is Nothing Then
                    sPrinterID = "\\" & sIPAdd & "\" & sPrinterID
                End If
                For rc As Integer = 0 To packcount - 1
                    Dim fso, inputFile
                    Dim strSource As String

                    fso = CreateObject("Scripting.FileSystemObject")

                    '1 means for reading

                    'inputFile = fso.OpenTextFile(lookupfolder & "Users\tulasi.k\Downloads\DHL.txt", 1) 'dhl original file path' Application. startuppath
                    inputFile = fso.OpenTextFile(labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(rc).InnerText & ".txt", 1)
                    strSource = inputFile.ReadAll
                    printstr = strSource
                    'Printing ZPL codes to printer via DOS command
                    Shell("cmd.exe /k copy " & printstr & " " & MyXML.GetElementsByTagName("PRINTERID")(0).InnerText & "", AppWinStyle.Hide, True, 1000)
                Next


            Catch ex As Exception
            End Try

            Try
                Dim MatchingNames As System.Diagnostics.Process()
                Dim TargetName As String
                TargetName = "cmd"
                MatchingNames = System.Diagnostics.Process.GetProcessesByName(TargetName)
                If MatchingNames.Length >= 1 Then
                    MatchingNames(0).Kill()
                End If
            Catch ex As Exception
            End Try


            Try
                Dim resmsg As String = "<DHLFreightResponse>" & vbCrLf
                resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
                For j As Integer = 0 To packcount - 1
                    resmsg = resmsg & "<ShipmentNumber>" & MyXML.GetElementsByTagName("SHIPTRACK")(j).InnerText & "</ShipmentNumber>" & vbCrLf
                Next

                resmsg = resmsg & "</DHLFreightResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar1, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception

            End Try

            'Return ""

        Catch ex As Exception
            Try
                Dim resmsg As String = "<DHLFreightResponse>" & vbCrLf
                resmsg = resmsg & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
                resmsg = resmsg & "</DHLFreightResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar1, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex1 As Exception

            End Try
        End Try
        Return ""
    End Function


    ' <summary>
    ' This function generates the EURO Plus and Connect labels for Version 4.1.0
    ' </summary>
    ' <param name="strxml"></param>
    ' <param name="tar"></param>
    ' <returns></returns>
    ' <remarks></remarks>
    Public Function DHL_EUROPLUSE_LabelGenerate_V41(ByVal strxml As String, ByVal tar As String)
        Try
            'MyXML.Load(lookupfolder & "shipping\DHLFREIGHT_SHIPMENT.xml")
            MyXML.LoadXml(strxml)
            packcount = CInt(MyXML.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText)

            If MyXML.GetElementsByTagName("SERVICE")(0).InnerText.ToString.Contains("EUROCONNECT") Then
                '' If the service is DHL EURO Connect 
                DHLConnectLabelGenerate(strxml, tar)
            Else


                For i As Integer = 0 To packcount - 1
                    Dim MyNormalFontBold As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MyNormalFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MySmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim SmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MYBigFont As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    'for Weight
                    Dim MYBBigFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                    Dim BBigFont As New Font("Arial", 70, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim MBigFont As New Font("Arial", 35, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                    Dim MBBigFont As New Font("Arial", 35, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                    Dim VerFont As New Font("Arial", 8, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                    Dim spath As String = Nothing
                    'spath = "{0}\GLS"
                    'spath = [String].Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"))
                    'strExportFile = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
                    strExportFile = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".JPEG"
                    'strExportFile = lookupfolder & "shipping\Test.GIF"
                    'Dim strDestPath As String = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
                    Dim strDestPath As String = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".JPEG"
                    'strDestPath = lookupfolder & "shipping\Test.GIF"
                    Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                    Dim Mygraphics As Graphics = Nothing
                    Mygraphics = Graphics.FromImage(bmpImage)
                    bmpImage = New System.Drawing.Bitmap(bmpImage, 800, 1150)

                    Mygraphics = Graphics.FromImage(bmpImage)
                    Mygraphics.Clear(Color.White)
                    Mygraphics.DrawRectangle(Pens.Black, 10, 10, 780, 1130)

                    If MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText.ToUpper <> MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText.ToUpper Then
                        'for International Shipments display the CMR logo
                        Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\CMR.jpg"), System.Drawing.Bitmap), 20, 20, 100, 70)
                    Else
                        Mygraphics.DrawString("AVC", MBigFont, New SolidBrush(Color.Black), 20, 20)
                    End If

                    'Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\CMR.jpg"), system.Drawing.Bitmap), 20, 20, 100, 70)
                    Try
                        Mygraphics.FillRectangle(Brushes.Black, 450, 10, 110, 80)

                        Dim strProductCode As String = MyXML.GetElementsByTagName("PRODUCTCODE")(0).InnerText '"C.O.D.-ExW-C"

                        Mygraphics.DrawString(strProductCode, MBBigFont, New SolidBrush(Color.White), 452, 20)

                    Catch ex As Exception

                    End Try


                    Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\DHL_Logo.jpg"), System.Drawing.Bitmap), 580, 40, 200, 40)

                    Mygraphics.DrawString("V4.1.0", VerFont, New SolidBrush(Color.Black), 220, 70) '150,40

                    'Service Description
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SERVICEDESCRIPTION")(0).InnerText, MBigFont, New SolidBrush(Color.Black), 140, 20) '260


                    Mygraphics.DrawLine(Pens.Black, 10, 90, 790, 90)

                    Mygraphics.DrawString("From", MyNormalFont, New SolidBrush(Color.Black), 40, 100)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 100)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 120)
                    'Mygraphics.DrawString("Phone: " & MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 540, 120)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 140)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 160)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 180)
                    'Mygraphics.DrawString("Email : " & MyXML.GetElementsByTagName("SHIPFROMEMAIL")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 350, 180)
                    Try
                        'Email String Drawing
                        Mygraphics.DrawString("Email : ", MyNormalFont, New SolidBrush(Color.Black), 350, 140)
                        Dim LongString As String = MyXML.GetElementsByTagName("SHIPFROMEMAIL")(0).InnerText

                        Dim LongArray((LongString.Length + 29) \ 30 - 1) As String

                        For iL As Integer = 0 To LongString.Length - 1 Step 30
                            If iL + 30 < LongString.Length Then
                                LongArray(iL \ 30) = LongString.Substring(iL, 30)
                            Else
                                LongArray(iL \ 30) = LongString.Substring(iL, LongString.Length - iL)
                            End If
                            'LongArray(iL \ 30) = If(iL + 30 < LongString.Length, LongString.Substring(iL, 30), LongString.Substring(iL, LongString.Length - iL))
                        Next

                        For j As Integer = 0 To Convert.ToInt32(LongArray.Length) - 1
                            Dim iY As Integer = (140) + j * 20
                            Mygraphics.DrawString(LongArray(j), MyNormalFont, New SolidBrush(Color.Black), 415, iY)
                        Next


                    Catch ex As Exception

                    End Try

                    Mygraphics.DrawLine(Pens.Black, 10, 205, 790, 205)

                    Mygraphics.DrawString("To", MyNormalFont, New SolidBrush(Color.Black), 40, 210)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 210)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 235)
                    Mygraphics.DrawString("Phone: " & MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 540, 235)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 260)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyNormalFontBold, New SolidBrush(Color.Black), 120, 285)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyNormalFontBold, New SolidBrush(Color.Black), 120, 310)

                    Mygraphics.DrawLine(Pens.Black, 10, 335, 790, 335)


                    'Mygraphics.FillRectangle(Brushes.Black, 40, 335, 500, 60)
                    Mygraphics.FillRectangle(Brushes.Black, 20, 335, 150, 60)

                    Dim strService As String = MyXML.GetElementsByTagName("SPECIALSERVICES")(0).InnerText '"C.O.D.-ExW-C"

                    Mygraphics.DrawString(strService, MBBigFont, New SolidBrush(Color.White), 40, 340)



                    Try
                        'Destination Facility code
                        Mygraphics.DrawString(MyXML.GetElementsByTagName("DESTFACILITYCODE")(0).InnerText, MBBigFont, New SolidBrush(Color.Black), 220, 340)
                    Catch ex As Exception

                    End Try



                    Mygraphics.DrawString("Day   Time", MyNormalFont, New SolidBrush(Color.Black), 650, 340)


                    Mygraphics.DrawLine(Pens.Black, 10, 395, 790, 395)

                    Mygraphics.DrawString("Shipment No.:", MyNormalFont, New SolidBrush(Color.Black), 40, 400)
                    Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 200, 400)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 400) '

                    Mygraphics.DrawString("Customer", MyNormalFont, New SolidBrush(Color.Black), 40, 420)
                    Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 200, 420)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 420) '

                    Mygraphics.DrawString("Material No", MyNormalFont, New SolidBrush(Color.Black), 40, 440)
                    Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 200, 440)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("MATERIALNO")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 440) '



                    Mygraphics.DrawString("Date", MyNormalFont, New SolidBrush(Color.Black), 360, 400)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 360, 420) '

                    'Weight Value
                    Mygraphics.DrawString("Weight", MyNormalFont, New SolidBrush(Color.Black), 490, 400)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("WEIGHT")(i).InnerText & " " & MyXML.GetElementsByTagName("WEIGHTUNITS")(i).InnerText, MYBBigFont, New SolidBrush(Color.Black), 490, 425) '


                    'Package Count

                    Mygraphics.DrawString("Piece", MyNormalFont, New SolidBrush(Color.Black), 680, 400)


                    'Package Count
                    Dim strCurrentPack As String = ""

                    strCurrentPack = (i + 1).ToString & "/" & packcount.ToString

                    Mygraphics.DrawString(strCurrentPack, MYBBigFont, New SolidBrush(Color.Black), 680, 425) '

                    Mygraphics.DrawLine(Pens.Black, 10, 463, 790, 463)

                    Dim TWODImg1 As System.Drawing.Bitmap = Nothing
                    Dim strTWOD As String = ""
                    'strTWOD = MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText
                    'TWODImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strTWOD, 2, True), system.Drawing.Bitmap)
                    '*******************************************************************
                    Dim TwoDbarcodeImg1 As System.Drawing.Bitmap = Nothing
                    Try


                        Dim args(1) As String
                        'Dim myFile As New StreamReader(lookupfolder & "mythili\test.txt")
                        Dim myString As String = MyXML.GetElementsByTagName("TWODBARCODE")(0).InnerText 'myFile.ReadToEnd()
                        myString = Get2DBarcodeString(strxml, i)
                        'Dim TransportOrder As String = myString '"PW123456789"
                        args(0) = Application.StartupPath & "test.ps"
                        args(1) = myString
                        'args = {lookupfolder & "mythili\test.ps", myString}
                        'args = {lookupfolder & "mythili\test.ps", myString}

                        Dim pd As New Pdf417lib()
                        pd.setText(args(1))
                        pd.Options = Pdf417lib.PDF417_INVERT_BITMAP
                        pd.paintCode()
                        'pd.DrawBarcodeImage(pd, 1, 1).Save(Application.StartupPath & "\TwoDbarcode" & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".Jpeg", ImageFormat.Jpeg)
                        TwoDbarcodeImg1 = pd.DrawBarcodeImage(pd, 1, 1)

                    Catch ex As Exception

                    End Try
                    '******************************************************************
                    'Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\TwoDbarcode5.Jpeg"), system.Drawing.Bitmap), 100, 480, 600, 175)
                    Try
                        'Mygraphics.DrawImage(TwoDbarcodeImg1, 100, 480, 600, 175)
                        Mygraphics.DrawImage(TwoDbarcodeImg1, 150, 480, 500, 190)
                    Catch ex As Exception

                    End Try
                    'Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\TwoDbarcode5.Jpeg"), system.Drawing.Bitmap), 100, 480, 600, 175)

                    'Mygraphics.DrawImage(TWODImg1, 100, 480, 600, 175)
                    'To remove the number from the first barcode
                    'Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 250, 660)


                    Mygraphics.DrawLine(Pens.Black, 10, 690, 790, 690)


                    Dim barcodeImg1 As System.Drawing.Bitmap = Nothing
                    Dim strRouting As String = ""
                    strRouting = MyXML.GetElementsByTagName("ROUTINGBARCODE")(i).InnerText
                    'barcodeImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strRouting, 2, True), system.Drawing.Bitmap)
                    barcodeImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strRouting, 1, False), System.Drawing.Bitmap)
                    'Mygraphics.DrawImage(barcodeImg1, 150, 700, 500, 175)
                    Mygraphics.DrawImage(barcodeImg1, 175, 700, 450, 180)
                    'Mygraphics.DrawString(MyXML.GetElementsByTagName("ROUTINGBARCODE")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 250, 880)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("ROUTINGBARCODE")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 300, 880)

                    Mygraphics.DrawLine(Pens.Black, 10, 910, 790, 910)


                    Dim barcodeImg2 As System.Drawing.Bitmap = Nothing
                    Dim strUID As String = ""
                    strUID = MyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(i).InnerText
                    'barcodeImg2 = DirectCast(Code128Rendering.MakeBarcodeImage(strUID, 2, True), system.Drawing.Bitmap)
                    barcodeImg2 = DirectCast(Code128Rendering.MakeBarcodeImage(strUID, 1, False), System.Drawing.Bitmap)
                    'Mygraphics.DrawImage(barcodeImg2, 150, 930, 500, 175)
                    Mygraphics.DrawImage(barcodeImg2, 175, 930, 450, 180)
                    'Mygraphics.DrawString(MyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 250, 1110)
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("LICENSEPLATEBARCODE")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 300, 1110)



                    Mygraphics.Flush()

                    'bmpImage.Save(strDestPath, System.Drawing.Imaging.ImageFormat.Gif)
                    'bmpImage.Save(strDestPath, System.Drawing.Imaging.ImageFormat.Jpeg)
                    'Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(800, 1250, Nothing, System.IntPtr.Zero)
                    Dim thimg As System.Drawing.Image = bmpImage.GetThumbnailImage(800, 1225, Nothing, System.IntPtr.Zero)
                    thimg.Save(strExportFile, ImageFormat.Jpeg)


                    Try
                        printstr = strDestPath
                        Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                        If Not sPrinterID Is Nothing Then


                            carrier = "DHLEURO"
                            Try
                                PrintDocument2.DefaultPageSettings.Margins.Top = 0
                                PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
                                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                                PrintDocument2.Print()
                                'If File.Exists(printstr) Then
                                '    File.Delete(printstr)
                                'End If
                            Catch ex As Exception
                            End Try
                        End If
                    Catch ex As Exception

                    End Try

                Next

            End If
            Try
                Dim resmsg As String = "<DHLFreightResponse>" & vbCrLf
                resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
                For j As Integer = 0 To packcount - 1
                    resmsg = resmsg & "<ShipmentNumber>" & MyXML.GetElementsByTagName("SHIPTRACK")(j).InnerText & "</ShipmentNumber>" & vbCrLf
                Next

                resmsg = resmsg & "</DHLFreightResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception

            End Try

            'Return ""

        Catch ex As Exception
            Try
                Dim resmsg As String = "<DHLFreightResponse>" & vbCrLf
                resmsg = resmsg & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
                resmsg = resmsg & "</DHLFreightResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex1 As Exception

            End Try
        End Try

        'For i As Integer = 0 To packcount - 1
        '    Try
        '        printstr = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
        '        Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
        '        If Not sPrinterID Is Nothing Then


        '            carrier = "GLS"
        '            Try
        '                PrintDocument2.DefaultPageSettings.Margins.Top = 0
        '                PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
        '                PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
        '                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
        '                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
        '                PrintDocument2.Print()
        '                'If File.Exists(printstr) Then
        '                '    File.Delete(printstr)
        '                'End If
        '            Catch ex As Exception
        '            End Try
        '        End If
        '    Catch ex As Exception

        '    End Try
        'Next


        Return ""
    End Function


    Public Sub GLSBarcode(ByVal number As String)
        Try
            Dim MySmallFont As New Font("Arial", 11, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim barcodepath As String = Nothing
            barcodepath = labelpath
            Dim strExportfile As String = barcodepath & "BC_" & number & ".gif"
            Dim bmpBarcodeImage As New System.Drawing.Bitmap(1, 1)
            Dim Mygraphics As Graphics = Nothing

            Mygraphics = Graphics.FromImage(bmpBarcodeImage)
            bmpBarcodeImage = New System.Drawing.Bitmap(bmpBarcodeImage, 200, 50)

            Mygraphics = Graphics.FromImage(bmpBarcodeImage)
            Mygraphics.Clear(Color.White)
            Dim barcodeImg As System.Drawing.Bitmap = Nothing
            barcodeImg = DirectCast(Code128Rendering.MakeBarcodeImage(number, 2, True), System.Drawing.Bitmap)
            Mygraphics.DrawImage(barcodeImg, 0, 0, 200, 50)

            'Mygraphics.DrawString("P0019876543", MySmallFont, new SolidBrush(Color.Black), 40, 73);

            Mygraphics.Flush()

            bmpBarcodeImage.Save(strExportfile, System.Drawing.Imaging.ImageFormat.Gif)
        Catch ex As Exception
        End Try
    End Sub

    Public Function GLSLabelGenerate(ByVal strxml As String, ByVal tar As String)
        Try
            MyXML.Load(lookupfolder & "shipping\DHLFREIGHT_SHIPMENT.xml")
            'MyXML.LoadXml(strxml)
            packcount = CInt(MyXML.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText)
            For i As Integer = 0 To packcount - 1


                Dim MyNormalFontBold As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyNormalFont As New Font("Arial", 16, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MySmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim SmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MYBigFont As New Font("Arial", 24, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim BBigFont As New Font("Arial", 70, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MBigFont As New Font("Arial", 35, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MBBigFont As New Font("Arial", 35, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim VerFont As New Font("Arial", 8, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim spath As String = Nothing
                'spath = "{0}\GLS"
                'spath = [String].Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"))
                'strExportFile = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
                strExportFile = lookupfolder & "shipping\Test.GIF"
                Dim strDestPath As String = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
                strDestPath = lookupfolder & "shipping\Test.GIF"
                Dim bmpImage As New System.Drawing.Bitmap(1, 1)
                Dim Mygraphics As Graphics = Nothing
                Mygraphics = Graphics.FromImage(bmpImage)
                bmpImage = New System.Drawing.Bitmap(bmpImage, 800, 1150)

                Mygraphics = Graphics.FromImage(bmpImage)
                Mygraphics.Clear(Color.White)
                Mygraphics.DrawRectangle(Pens.Black, 10, 10, 780, 1130)

                Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\CMR.jpg"), System.Drawing.Bitmap), 20, 20, 100, 70)

                Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\DHL_Logo.jpg"), System.Drawing.Bitmap), 580, 40, 200, 40)

                Mygraphics.DrawString("V3.1.1", VerFont, New SolidBrush(Color.Black), 150, 40)
                'SERVICEDESCRIPTION
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SERVICEDESCRIPTION")(0).InnerText, MBigFont, New SolidBrush(Color.Black), 260, 20)

                Mygraphics.DrawLine(Pens.Black, 10, 90, 790, 90)

                Mygraphics.DrawString("From", MyNormalFont, New SolidBrush(Color.Black), 40, 100)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 100)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCONTACT")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 120)
                Mygraphics.DrawString("Phone: " & MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 550, 120)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 140)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 160)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOUNTRY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 180)

                Mygraphics.DrawLine(Pens.Black, 10, 205, 790, 205)

                Mygraphics.DrawString("To", MyNormalFont, New SolidBrush(Color.Black), 40, 210)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 210)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 235)
                Mygraphics.DrawString("Phone: " & MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 550, 235)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 120, 260)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText + " " + MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyNormalFontBold, New SolidBrush(Color.Black), 120, 285)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText, MyNormalFontBold, New SolidBrush(Color.Black), 120, 310)

                Mygraphics.DrawLine(Pens.Black, 10, 335, 790, 335)


                Mygraphics.FillRectangle(Brushes.Black, 40, 335, 500, 60)

                Dim strService As String = MyXML.GetElementsByTagName("SPECIALSERVICES")(0).InnerText '"C.O.D.-ExW-C"

                Mygraphics.DrawString(strService, MBBigFont, New SolidBrush(Color.White), 40, 340)

                Mygraphics.DrawString("Day      Time", MyNormalFont, New SolidBrush(Color.Black), 650, 340)


                Mygraphics.DrawLine(Pens.Black, 10, 395, 790, 395)

                Mygraphics.DrawString("Shipment No.:", MyNormalFont, New SolidBrush(Color.Black), 40, 400)
                Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 200, 400)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 400) '

                Mygraphics.DrawString("Customer", MyNormalFont, New SolidBrush(Color.Black), 40, 420)
                Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 200, 420)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 420) '

                Mygraphics.DrawString("Sender's", MyNormalFont, New SolidBrush(Color.Black), 40, 440)
                Mygraphics.DrawString(":", MyNormalFont, New SolidBrush(Color.Black), 200, 440)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("DELDOCNO")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 210, 440) '



                Mygraphics.DrawString("Date", MyNormalFont, New SolidBrush(Color.Black), 500, 400)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText, MyNormalFont, New SolidBrush(Color.Black), 500, 420) '

                'Package Count
                Dim strCurrentPack As String = ""

                strCurrentPack = (i + 1).ToString & "/" & packcount.ToString

                Mygraphics.DrawString(strCurrentPack, MBBigFont, New SolidBrush(Color.Black), 660, 405) '

                Mygraphics.DrawLine(Pens.Black, 10, 463, 790, 463)

                Dim TWODImg1 As System.Drawing.Bitmap = Nothing
                Dim strTWOD As String = ""
                'strTWOD = MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText
                'TWODImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strTWOD, 2, True), system.Drawing.Bitmap)

                Mygraphics.DrawImage(DirectCast(System.Drawing.Image.FromFile(Application.StartupPath & "\TwoDbarcode.jpg"), System.Drawing.Bitmap), 100, 480, 600, 175)
                'Mygraphics.DrawImage(TWODImg1, 100, 480, 600, 175)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 250, 660)


                Mygraphics.DrawLine(Pens.Black, 10, 690, 790, 690)


                Dim barcodeImg1 As System.Drawing.Bitmap = Nothing
                Dim strRouting As String = ""
                strRouting = MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText
                barcodeImg1 = DirectCast(Code128Rendering.MakeBarcodeImage(strRouting, 2, True), System.Drawing.Bitmap)
                Mygraphics.DrawImage(barcodeImg1, 150, 700, 500, 175)
                Mygraphics.DrawString("(2L)CH" & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 250, 880)

                Mygraphics.DrawLine(Pens.Black, 10, 910, 790, 910)


                Dim barcodeImg2 As System.Drawing.Bitmap = Nothing
                Dim strUID As String = ""
                strUID = MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText
                barcodeImg2 = DirectCast(Code128Rendering.MakeBarcodeImage(strUID, 2, True), System.Drawing.Bitmap)
                Mygraphics.DrawImage(barcodeImg2, 150, 930, 500, 175)
                Mygraphics.DrawString("(J)VGL" & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText, MyNormalFont, New SolidBrush(Color.Black), 250, 1110)





                'Try
                '    Mygraphics.DrawString((DateTime.Parse(MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText)).ToString("MM/dd"), MYBigFont, New SolidBrush(Color.Black), -700, 0)
                'Catch ex As Exception

                'End Try

                Mygraphics.Flush()

                bmpImage.Save(strDestPath, System.Drawing.Imaging.ImageFormat.Gif)



            Next
            Return ""

            Try
                Dim resmsg As String = "<GLSResponse>" & vbCrLf
                resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
                resmsg = resmsg & "<ShipmentNumber>" & MyXML.GetElementsByTagName("SHIPTRACK")(0).InnerText & "</ShipmentNumber>" & vbCrLf
                resmsg = resmsg & "</GLSResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception

            End Try

            'Return ""

        Catch ex As Exception
            Try
                Dim resmsg As String = "<GLSResponse>" & vbCrLf
                resmsg = resmsg & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
                resmsg = resmsg & "</GLSResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex1 As Exception

            End Try
        End Try

        'For i As Integer = 0 To packcount - 1
        '    Try
        '        printstr = labelpath & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText & ".GIF"
        '        Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
        '        If Not sPrinterID Is Nothing Then


        '            carrier = "GLS"
        '            Try
        '                PrintDocument2.DefaultPageSettings.Margins.Top = 0
        '                PrintDocument2.DefaultPageSettings.Margins.Left = 0.3
        '                PrintDocument2.DefaultPageSettings.Margins.Right = 0.3
        '                PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
        '                PrintDocument2.PrinterSettings.PrinterName = sPrinterID
        '                PrintDocument2.Print()
        '                'If File.Exists(printstr) Then
        '                '    File.Delete(printstr)
        '                'End If
        '            Catch ex As Exception
        '            End Try
        '        End If
        '    Catch ex As Exception

        '    End Try
        'Next


        Return ""
    End Function


    Public Sub GenBarcode(ByVal number As String)
        Try
            Dim MySmallFont As New Font("Arial", 11, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
            Dim barcodepath As String = Nothing
            barcodepath = labelpath
            Dim strExportfile As String = barcodepath & "BC_" & number & ".gif"
            Dim bmpBarcodeImage As New System.Drawing.Bitmap(1, 1)
            Dim Mygraphics As Graphics = Nothing

            Mygraphics = Graphics.FromImage(bmpBarcodeImage)
            bmpBarcodeImage = New System.Drawing.Bitmap(bmpBarcodeImage, 200, 50)

            Mygraphics = Graphics.FromImage(bmpBarcodeImage)
            Mygraphics.Clear(Color.White)
            Dim barcodeImg As System.Drawing.Bitmap = Nothing
            barcodeImg = DirectCast(Code128Rendering.MakeBarcodeImage(number, 2, True), System.Drawing.Bitmap)
            Mygraphics.DrawImage(barcodeImg, 0, 0, 200, 50)

            'Mygraphics.DrawString("P0019876543", MySmallFont, new SolidBrush(Color.Black), 40, 73);

            Mygraphics.Flush()

            bmpBarcodeImage.Save(strExportfile, System.Drawing.Imaging.ImageFormat.Gif)
        Catch ex As Exception
        End Try
    End Sub
    ' <summary>
    ' DHLEURO_connectManifest this function generate the EURO connect Manifest file and uploaded into the cftp site
    ' </summary>
    ' <param name="sxml"></param>
    ' <param name="tar"></param>
    ' <remarks></remarks>
    Public Sub DHLEURO_connectManifest(ByVal sxml As String, ByVal tar As String)
        'Dim tar As String = "EuroConnectRes.xml"
        Try
            'Dim sxml As String = lookupfolder & "DHL\DHLFreightEDI\EuroConnectReq.xml"

            Dim printstr As String
            'printstr = lookupfolder & "shipping\PuroTest" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".GIF"
            'printstr = lookupfolder & "shipping\" & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".txt"
            'Change the File extension as EDI instead of TXT
            printstr = labelpath & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".EDI"
            Dim strExportFile As String = printstr
            'Dim destFile As String = lookupfolder & "shipping\" & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".txt"
            'Change the File extension as EDI instead of TXT
            Dim destFile As String = labelpath & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".EDI"
            Dim strXml As XmlDocument = New XmlDocument
            strXml.LoadXml(sxml)
            Dim strReturnString As String

            Dim nodelistMEA As XmlNodeList
            nodelistMEA = strXml.SelectNodes("/EuroConnect/MEA")
            Try
                URL = strXml.GetElementsByTagName("FTPURL")(0).InnerText
                ftpid = strXml.GetElementsByTagName("FTPID")(0).InnerText
                ftppassword = strXml.GetElementsByTagName("FTPPassword")(0).InnerText
            Catch ex As Exception

            End Try
            'UNB
            strReturnString = strXml.SelectSingleNode("EuroConnect/UNB/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("UNBCode")(0).InnerText + ":" + strXml.GetElementsByTagName("UNBQualifier")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("AGENCY")(0).InnerText + "+" + strXml.GetElementsByTagName("AGENCYCODE")(0).InnerText + "+" + strXml.GetElementsByTagName("DATE")(0).InnerText + ":" + strXml.GetElementsByTagName("TIME")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("ACCOUNT")(0).InnerText + "'" & vbCrLf
            'UNH
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/UNH/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("MESSAGEREFERENCENUMBER")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("Messagetypeidentifier")(0).InnerText + ":" + strXml.GetElementsByTagName("Messagetypeversionnumber")(0).InnerText + ":" + strXml.GetElementsByTagName("Messagetypereleasenumber")(0).InnerText + ":" + strXml.GetElementsByTagName("Controllingagency")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("COMMONACCESREFERENCE")(0).InnerText + "'" & vbCrLf
            'BGM
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/BGM/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("Documentmessagenamecoded")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("DOCUMENTMESSAGENUMBER")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("MESSAGEFUNCTIONCODED")(0).InnerText + "'" & vbCrLf
            'DTM
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/DTM/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("Datetimeperiodqualifier")(0).InnerText + ":" + strXml.GetElementsByTagName("Datetimeperiod")(0).InnerText + ":" + strXml.GetElementsByTagName("Datetimeperiodformatqualifier")(0).InnerText + "'" & vbCrLf
            'DTM
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/DTM/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("Datetimeperiodqualifier")(1).InnerText + "+" + strXml.GetElementsByTagName("Datetimeperiod")(1).InnerText + "+" + strXml.GetElementsByTagName("Datetimeperiodformatqualifier")(1).InnerText + "'" & vbCrLf

            'CNT
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/CNT/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("CNTDatetimeperiodqualifier")(0).InnerText + ":" + strXml.GetElementsByTagName("CNTDatetimeperiod")(0).InnerText + ":" + strXml.GetElementsByTagName("CNTDatetimeperiodformatqualifier")(0).InnerText + "'" & vbCrLf
            'NAD
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/NAD/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("PARTYQUALIFIER")(0).InnerText + "+" + strXml.GetElementsByTagName("POSTCODE")(0).InnerText + "'" & vbCrLf
            'CNI
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/CNI/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("IDENTITYQUALIFIER")(0).InnerText + "+" + strXml.GetElementsByTagName("IDENTITYNUMBER")(0).InnerText + ":" + strXml.GetElementsByTagName("IDENTITYNUMBEREXT")(0).InnerText + "'" & vbCrLf
            'TSR
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/TSR/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("CONTRACTANDCARRIAGECONDITION")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("SERVICE")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("Transportproduct")(0).InnerText + ":" + strXml.GetElementsByTagName("coded1")(0).InnerText + ":" + strXml.GetElementsByTagName("coded2")(0).InnerText + "'" & vbCrLf
            'FTX
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/FTX/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTSUBJECTQUALIFIER")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTFUNCTIONCODED")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTREFERENTIE")(0).InnerText + "+" + strXml.GetElementsByTagName("Freetext")(0).InnerText + "'" & vbCrLf
            'FTXICN
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/FTXICN/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTSUBJECTQUALIFIER")(1).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTFUNCTIONCODED")(1).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTREFERENTIE")(1).InnerText + "+" + strXml.GetElementsByTagName("Freetext")(1).InnerText + "'" & vbCrLf

            'TOD
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/TOD/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("TERMSOFDELIVERYCODED")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("TRANSPORTCHARGESMETHODOFPAYMENTCODED")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("TERMSOFDELIVERY")(0).InnerText + "'" & vbCrLf
            'NAD
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/NAD/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("PARTYQUALIFIER")(1).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("Partyidentification")(0).InnerText + "+" + strXml.GetElementsByTagName("NAMEANDADDRESS")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("PARTYNAME")(0).InnerText + "+" + strXml.GetElementsByTagName("STREETNAME")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("CITYNAME")(0).InnerText + "+" + strXml.GetElementsByTagName("COUNTRY")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("POSTCODE")(1).InnerText + "+" + strXml.GetElementsByTagName("COUNTRYCODE")(0).InnerText + "'" & vbCrLf
            'GID
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/GID/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("GOODSPIECENUMBER")(0).InnerText + "+" + strXml.GetElementsByTagName("Numberofpackages")(0).InnerText + ":" + strXml.GetElementsByTagName("PackageCode")(0).InnerText & vbCrLf
            'MEA
            For i As Integer = 0 To nodelistMEA.Count - 1

                strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/MEA/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("MEASUREMENTAPPLICATIONQUALIFIER")(i).InnerText + "+" + strXml.GetElementsByTagName("MEASUREMENTDETAILS")(i).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("Measureunitqualifier")(i).InnerText + ":" + strXml.GetElementsByTagName("Measurementvalue")(i).InnerText + "'" & vbCrLf
            Next

            'PCI
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/PCI/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("MARKINGINSTRUCTIONSCODED")(0).InnerText + "+" + strXml.GetElementsByTagName("Uniquenumber")(0).InnerText + "'" & vbCrLf
            'GIN
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/GIN/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("GINCODE")(0).InnerText + "+" + strXml.GetElementsByTagName("GINQUALIFIER")(0).InnerText + ":" + strXml.GetElementsByTagName("GINNUMBER")(0).InnerText + "'" & vbCrLf
            'UNT
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/UNT/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("NUMBEROFSEGMENTSINAMESSAGE")(0).InnerText + "+" + strXml.GetElementsByTagName("MESSAGEREFERENCENUMBER")(0).InnerText + "'" & vbCrLf
            'UNZ
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/UNZ/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("NO_FUN_INTERCHANGE")(0).InnerText + "+" + strXml.GetElementsByTagName("INTERCHANGE_CONTROL_REF")(0).InnerText + "'" & vbCrLf

            'Dim destFile As String = ""
            'destFile = lookupfolder & "Aramex\EDI856.txt"
            'destFile = lookupfolder & "Mythili\DHL\EuroConnectRes.txt"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(destFile, True)
            outputFile.Write(strReturnString)
            outputFile.close()
            Upload(destFile)
        Catch ex As Exception

        End Try
        Try
            Dim resmsg As String = "<ATSManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</ATSManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        Catch ex As Exception
            Dim resmsg As String = "<ATSManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</ATSManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try

    End Sub
    ' <summary>
    ' Generate_DEP_Manifest this function generate the EURO Plus manifest file and uploaded into ftp site
    ' </summary>
    ' <param name="sxml"></param>
    ' <param name="tar"></param>
    ' <remarks></remarks>
    Public Sub Generate_DEP_Manifest(ByVal sxml As String, ByVal tar As String)
        'Dim tar As String = "EuroConnectRes.xml"
        Try
            'Dim sxml As String = lookupfolder & "DHL\DHLFreightEDI\EuroConnectReq.xml"

            Dim printstr As String
            'printstr = lookupfolder & "shipping\PuroTest" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".GIF"
            'printstr = lookupfolder & "shipping\" & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".txt"
            'Change the File extension as EDI instead of TXT
            printstr = labelpath & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".EDI"
            Dim strExportFile As String = printstr
            'Dim destFile As String = lookupfolder & "shipping\" & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".txt"
            'Change the File extension as EDI instead of TXT
            Dim destFile As String = labelpath & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".EDI"
            Dim strXml As XmlDocument = New XmlDocument
            strXml.LoadXml(sxml)
            Dim strReturnString As String = ""

            Dim nodelistMEA As XmlNodeList
            Try
                URL = strXml.GetElementsByTagName("FTPURL")(0).InnerText
                ftpid = strXml.GetElementsByTagName("FTPID")(0).InnerText
                ftppassword = strXml.GetElementsByTagName("FTPPassword")(0).InnerText
            Catch ex As Exception

            End Try
            nodelistMEA = strXml.SelectNodes("/DHLFREIGHTEDI/MEA")
            For i As Integer = 0 To nodelistMEA.Count - 1
                'UNH
                strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/UNH/TAGNAME").InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("MESSAGEREFERENCENUMBER")(0).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("Messagetypeidentifier")(0).InnerText + ":" + strXml.GetElementsByTagName("Messagetypeversionnumber")(0).InnerText + ":" + strXml.GetElementsByTagName("Messagetypereleasenumber")(0).InnerText + ":" + strXml.GetElementsByTagName("Controllingagency")(0).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("COMMONACCESREFERENCE")(0).InnerText + "'" & vbCrLf
                'BGM
                strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/BGM/TAGNAME").InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("Documentmessagenamecoded")(0).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("DOCUMENTMESSAGENUMBER")(0).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("MESSAGEFUNCTIONCODED")(0).InnerText + "'" & vbCrLf
                'DTM
                strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/DTM/TAGNAME").InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("Datetimeperiodqualifier")(0).InnerText + ":" + strXml.GetElementsByTagName("Datetimeperiod")(0).InnerText + ":" + strXml.GetElementsByTagName("Datetimeperiodformatqualifier")(0).InnerText + "'" & vbCrLf
                'TSR
                strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/TSR/TAGNAME").InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("CONTRACTANDCARRIAGECONDITION")(0).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("SERVICE")(0).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TRANSPORTPRODUCT")(0).InnerText + "'" & vbCrLf
                'MOA
                Try
                    Dim nodelistMOA As XmlNodeList
                    nodelistMOA = strXml.SelectNodes("/DHLFREIGHTEDI/MOA")
                    If (nodelistMOA.Count >= 1) Then
                        strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/MOA/TAGNAME").InnerText + "+" 'strXml.GetElementsByTagName("TAGNAME")(4).InnerText + "+"
                        strReturnString = strReturnString + strXml.GetElementsByTagName("Monetaryamounttypequalifier")(0).InnerText + ":" + strXml.GetElementsByTagName("Monetaryamount")(0).InnerText + ","
                        strReturnString = strReturnString + strXml.GetElementsByTagName("Currency")(0).InnerText + ":"
                        strReturnString = strReturnString + strXml.GetElementsByTagName("coded")(0).InnerText + "'" & vbCrLf
                    End If
                Catch ex As Exception

                End Try


                'TOD
                strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/TOD/TAGNAME").InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TERMSOFDELIVERYCODED")(0).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TRANSPORTCHARGESMETHODOFPAYMENTCODED")(0).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TERMSOFDELIVERY")(0).InnerText + "'" & vbCrLf
                'NAD
                strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/NAD/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("PARTYQUALIFIER")(0).InnerText + "+" + strXml.GetElementsByTagName("POSTCODE")(0).InnerText + "'" & vbCrLf
                'NAD
                strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/NAD/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("PARTYQUALIFIER")(1).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("Partyidentification")(0).InnerText + "+" + strXml.GetElementsByTagName("NAMEANDADDRESS")(0).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("PARTYNAME")(0).InnerText + "+" + strXml.GetElementsByTagName("STREETNAME")(0).InnerText + ":"
                strReturnString = strReturnString + strXml.GetElementsByTagName("Streetnumber")(0).InnerText + "+" + strXml.GetElementsByTagName("CITYNAME")(0).InnerText + "+" + strXml.GetElementsByTagName("COUNTRY")(0).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("POSTCODE")(1).InnerText + "+" + strXml.GetElementsByTagName("COUNTRYCODE")(0).InnerText + "'" & vbCrLf
                'LOC
                Try
                    Dim nodelistLOC As XmlNodeList
                    nodelistLOC = strXml.SelectNodes("/DHLFREIGHTEDI/LOC")
                    If (nodelistLOC.Count >= 1) Then
                        strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/LOC/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("PLACELOCATIONIDENTIFIER")(0).InnerText + "+" + strXml.GetElementsByTagName("Placelocationidentification")(0).InnerText + "/" + strXml.GetElementsByTagName("Placelocationidentification")(1).InnerText + "/" + strXml.GetElementsByTagName("Placelocationidentification")(2).InnerText + "'" & vbCrLf
                    End If

                Catch ex As Exception

                End Try
                'CTA
                Try
                    Dim nodelistCTA As XmlNodeList
                    nodelistCTA = strXml.SelectNodes("/DHLFREIGHTEDI/CTA")
                    If (nodelistCTA.Count >= 1) Then
                        strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/CTA/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("CONTACTFUNCTIONCODED")(0).InnerText + "'" & vbCrLf
                    End If

                Catch ex As Exception

                End Try
                'COM
                Try
                    Dim nodelistCOM As XmlNodeList
                    nodelistCOM = strXml.SelectNodes("/DHLFREIGHTEDI/COM")
                    If (nodelistCOM.Count >= 1) Then
                        strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/COM/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("Communicationnumber")(0).InnerText + ":" + strXml.GetElementsByTagName("Communicationqualifier")(0).InnerText + "'" & vbCrLf
                    End If

                Catch ex As Exception

                End Try
                'GID
                strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/GID/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("GOODSPIECENUMBER")(0).InnerText + "+" + strXml.GetElementsByTagName("Numberofpackages")(0).InnerText & vbCrLf
                'MEA
                strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/MEA/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("MEASUREMENTAPPLICATIONQUALIFIER")(i).InnerText + "+" + strXml.GetElementsByTagName("MEASUREMENTDETAILS")(i).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("Measureunitqualifier")(i).InnerText + ":" + strXml.GetElementsByTagName("Measurementvalue")(i).InnerText + "'" & vbCrLf
                'PCI
                strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/PCI/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("MARKINGINSTRUCTIONSCODED")(0).InnerText + "+" + strXml.GetElementsByTagName("Uniquenumber")(0).InnerText + "'" & vbCrLf
                'DGS
                Try
                    Dim nodelistDGS As XmlNodeList
                    nodelistDGS = strXml.SelectNodes("/DHLFREIGHTEDI/DGS")
                    If (nodelistDGS.Count >= 1) Then
                        strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/DGS/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("DANGEROUSGOODSREGULATIONSCODED")(0).InnerText + "+" + strXml.GetElementsByTagName("Hazardcodeidentification")(0).InnerText + ":" + strXml.GetElementsByTagName("Hazardsubstancepiecepagenumber")(0).InnerText + "+" + strXml.GetElementsByTagName("UNDGnumber")(0).InnerText + "'" & vbCrLf
                    End If
                Catch ex As Exception

                End Try
                'DGSMEA
                Try
                    Dim nodelistDGSMEA As XmlNodeList
                    nodelistDGSMEA = strXml.SelectNodes("/DHLFREIGHTEDI/DGSMEA")
                    If (nodelistDGSMEA.Count >= 1) Then
                        strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/DGSMEA/DGSTAGNAME").InnerText + "+" + strXml.GetElementsByTagName("DGSMEASUREMENTAPPLICATIONQUALIFIER")(i).InnerText + "+" + strXml.GetElementsByTagName("DGSMEASUREMENTDETAILS")(i).InnerText + "+"
                        strReturnString = strReturnString + strXml.GetElementsByTagName("DGSMeasureunitqualifier")(i).InnerText + ":" + strXml.GetElementsByTagName("DGSMeasurementvalue")(i).InnerText + "'" & vbCrLf
                    End If
                Catch ex As Exception

                End Try
            Next
            'UNT
            strReturnString = strReturnString + strXml.SelectSingleNode("DHLFREIGHTEDI/UNT/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("NUMBEROFSEGMENTSINAMESSAGE")(0).InnerText + "+" + strXml.GetElementsByTagName("MESSAGEREFERENCENUMBER")(0).InnerText + "'" & vbCrLf


            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(destFile, True)
            outputFile.Write(strReturnString)
            outputFile.close()
            Upload(destFile)
        Catch ex As Exception

        End Try
        Try
            Dim resmsg As String = "<ATSManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>DEP Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</ATSManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        Catch ex As Exception
            Dim resmsg As String = "<ATSManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>DEP Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</ATSManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try

    End Sub
    Public Sub Generate_DHLEURO_connectManifest(ByVal sxml As String, ByVal tar As String)

        Try

            Dim printstr As String

            printstr = labelpath & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".EDI"
            Dim strExportFile As String = printstr

            Dim destFile As String = labelpath & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".EDI"
            Dim strXml As XmlDocument = New XmlDocument
            strXml.LoadXml(sxml)

            Try
                URL = strXml.GetElementsByTagName("FTPURL")(0).InnerText
                ftpid = strXml.GetElementsByTagName("FTPID")(0).InnerText
                ftppassword = strXml.GetElementsByTagName("FTPPassword")(0).InnerText
            Catch ex As Exception

            End Try

            Dim strReturnString As String

            Dim nodelistGID As XmlNodeList
            Dim nodelistGID1 As XmlNodeList
            Dim iRC As Integer = 0
            Dim iTotalPaks As Integer = 0
            nodelistGID = strXml.SelectNodes("/EuroConnect/GID")

            nodelistGID1 = strXml.SelectNodes("/EuroConnect/CNI")
            'UNB
            strReturnString = strXml.SelectSingleNode("EuroConnect/UNB/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("UNBCode")(0).InnerText + ":" + strXml.GetElementsByTagName("UNBQualifier")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("AGENCY")(0).InnerText + "+" + strXml.GetElementsByTagName("AGENCYCODE")(0).InnerText + "+" + strXml.GetElementsByTagName("DATE")(0).InnerText + ":" + strXml.GetElementsByTagName("TIME")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("ACCOUNT")(0).InnerText + "'" & vbCrLf


            'UNH
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/UNH/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("MESSAGEREFERENCENUMBER")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("Messagetypeidentifier")(0).InnerText + ":" + strXml.GetElementsByTagName("Messagetypeversionnumber")(0).InnerText + ":" + strXml.GetElementsByTagName("Messagetypereleasenumber")(0).InnerText + ":" + strXml.GetElementsByTagName("Controllingagency")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("COMMONACCESREFERENCE")(0).InnerText + "'" & vbCrLf
            'BGM
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/BGM/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("Documentmessagenamecoded")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("DOCUMENTMESSAGENUMBER")(0).InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("MESSAGEFUNCTIONCODED")(0).InnerText + "'" & vbCrLf
            'DTM
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/DTM/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("Datetimeperiodqualifier")(0).InnerText + ":" + strXml.GetElementsByTagName("Datetimeperiod")(0).InnerText + ":" + strXml.GetElementsByTagName("Datetimeperiodformatqualifier")(0).InnerText + "'" & vbCrLf
            'DTM
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/DTM/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("Datetimeperiodqualifier")(1).InnerText + ":" + strXml.GetElementsByTagName("Datetimeperiod")(1).InnerText + ":" + strXml.GetElementsByTagName("Datetimeperiodformatqualifier")(1).InnerText + "'" & vbCrLf
            ' For k As Integer = 0 To nodelistGID.Count - 1
            'CNT
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/CNT/TAGNAME").InnerText + "+"
            strReturnString = strReturnString + strXml.GetElementsByTagName("CNTDatetimeperiodqualifier")(0).InnerText + ":" + strXml.GetElementsByTagName("CNTDatetimeperiod")(0).InnerText + ":" + strXml.GetElementsByTagName("CNTDatetimeperiodformatqualifier")(0).InnerText + "'" & vbCrLf
            'NAD
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/NAD/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("PARTYQUALIFIER")(0).InnerText + "+" + strXml.GetElementsByTagName("POSTCODE")(0).InnerText + "'" & vbCrLf

            For j As Integer = 0 To nodelistGID1.Count - 1


                'CNI
                strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/CNI/TAGNAME").InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("IDENTITYQUALIFIER")(j).InnerText + "+" + strXml.GetElementsByTagName("IDENTITYNUMBER")(j).InnerText + ":" + strXml.GetElementsByTagName("IDENTITYNUMBEREXT")(j).InnerText + "'" & vbCrLf
                'TSR
                strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/TSR/TAGNAME").InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("CONTRACTANDCARRIAGECONDITION")(j).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("SERVICE")(j).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("Transportproduct")(j).InnerText + ":" + strXml.GetElementsByTagName("coded1")(j).InnerText + ":" + strXml.GetElementsByTagName("coded2")(j).InnerText + "'" & vbCrLf
                'FTX
                strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/FTX/TAGNAME").InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTSUBJECTQUALIFIER")(j).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTFUNCTIONCODED")(j).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTREFERENTIE")(j).InnerText + "+" + strXml.GetElementsByTagName("Freetext")(j).InnerText + "'" & vbCrLf

                'FTX1
                'Remove the leading space 
                Dim strSubString As String = ""
                Try
                    Dim strFreeText As String = strXml.GetElementsByTagName("Freetext1")(j).InnerText
                    strSubString = strFreeText.Substring(1, strFreeText.Length - 2)
                Catch ex As Exception
                    strSubString = ""
                End Try
                strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/FTX1/TAGNAME").InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTSUBJECTQUALIFIER1")(j).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTFUNCTIONCODED1")(j).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTREFERENTIE1")(j).InnerText + "+" + strSubString + "'" & vbCrLf

                'TOD
                strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/TOD/TAGNAME").InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TERMSOFDELIVERYCODED")(j).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TRANSPORTCHARGESMETHODOFPAYMENTCODED")(j).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("TERMSOFDELIVERY")(j).InnerText + "'" & vbCrLf
                'NAD
                strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/NAD/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("PARTYQUALIFIER")(j + 1).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("Partyidentification")(j).InnerText + "+" + strXml.GetElementsByTagName("NAMEANDADDRESS")(j).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("PARTYNAME")(j).InnerText + "+" + strXml.GetElementsByTagName("STREETNAME")(j).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("CITYNAME")(j).InnerText + "+" + strXml.GetElementsByTagName("COUNTRY")(j).InnerText + "+"
                strReturnString = strReturnString + strXml.GetElementsByTagName("POSTCODE")(j + 1).InnerText + "+" + strXml.GetElementsByTagName("COUNTRYCODE")(j).InnerText + "'" & vbCrLf
                'GID
                iRC = Val(strXml.GetElementsByTagName("TOTALPACKAGES")(j).InnerText)

                For i As Integer = 0 To iRC - 1
                    strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/GID/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("GOODSPIECENUMBER")(i).InnerText + "+" + strXml.GetElementsByTagName("Numberofpackages")(i).InnerText + ":" + strXml.GetElementsByTagName("PackageCode")(i).InnerText + "'" & vbCrLf
                    'strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnectReq/MEA/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("MEASUREMENTAPPLICATIONQUALIFIER")(i).InnerText + "+" + strXml.GetElementsByTagName("MEASUREMENTDETAILS")(i).InnerText + "+"
                    'strReturnString = strReturnString + strXml.GetElementsByTagName("Measureunitqualifier")(i).InnerText + ":" + strXml.GetElementsByTagName("Measurementvalue")(i).InnerText + "'" & vbCrLf
                    'For j As Integer = 0 To nodelistMEA.Count - 3
                    strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/MEA/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("MEASUREMENTAPPLICATIONQUALIFIER")(i).InnerText + "+" + strXml.GetElementsByTagName("MEASUREMENTDETAILS")(i).InnerText + "+"
                    strReturnString = strReturnString + strXml.GetElementsByTagName("Measureunitqualifier")(iTotalPaks).InnerText + ":" + strXml.GetElementsByTagName("Measurementvalue")(iTotalPaks).InnerText + "'" & vbCrLf


                    strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/MEA2/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("MEASUREMENTAPPLICATIONQUALIFIER2")(i).InnerText + "+" + strXml.GetElementsByTagName("MEASUREMENTDETAILS2")(i).InnerText + "+"
                    strReturnString = strReturnString + strXml.GetElementsByTagName("Measureunitqualifier2")(iTotalPaks).InnerText + ":" + strXml.GetElementsByTagName("Measurementvalue2")(iTotalPaks).InnerText + "'" & vbCrLf
                    'Next
                    'PCI
                    strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/PCI/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("MARKINGINSTRUCTIONSCODED")(i).InnerText + "+" + strXml.GetElementsByTagName("Uniquenumber")(i).InnerText + "'" & vbCrLf
                    'GIN
                    strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/GIN/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("GINCODE")(i).InnerText + "+" + strXml.GetElementsByTagName("GINQUALIFIER")(i).InnerText + ":" + strXml.GetElementsByTagName("GINNUMBER")(iTotalPaks).InnerText + "'" & vbCrLf
                    iTotalPaks = iTotalPaks + 1
                Next
                ' Next

            Next

            ''CNI
            'strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/CNI/TAGNAME").InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("IDENTITYQUALIFIER")(1).InnerText + "+" + strXml.GetElementsByTagName("IDENTITYNUMBER")(1).InnerText + ":" + strXml.GetElementsByTagName("IDENTITYNUMBEREXT")(1).InnerText + "'" & vbCrLf
            ''TSR
            'strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/TSR/TAGNAME").InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("CONTRACTANDCARRIAGECONDITION")(1).InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("SERVICE")(1).InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("Transportproduct")(1).InnerText + ":" + strXml.GetElementsByTagName("coded1")(1).InnerText + ":" + strXml.GetElementsByTagName("coded2")(1).InnerText + "'" & vbCrLf
            ''FTX
            'strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/FTX/TAGNAME").InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTSUBJECTQUALIFIER")(1).InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTFUNCTIONCODED")(1).InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTREFERENTIE")(1).InnerText + "+" + strXml.GetElementsByTagName("Freetext")(1).InnerText + "'" & vbCrLf

            ''FTX1
            'strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/FTX1/TAGNAME").InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTSUBJECTQUALIFIER1")(0).InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTFUNCTIONCODED1")(0).InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTREFERENTIE1")(0).InnerText + "+" + strXml.GetElementsByTagName("Freetext1")(0).InnerText + "'" & vbCrLf

            ' ''FTXICN
            ''strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/FTXICN/TAGNAME").InnerText + "+"
            ''strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTSUBJECTQUALIFIER")(1).InnerText + "+"
            ''strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTFUNCTIONCODED")(1).InnerText + "+"
            ''strReturnString = strReturnString + strXml.GetElementsByTagName("TEXTREFERENTIE")(1).InnerText + "+" + strXml.GetElementsByTagName("Freetext")(1).InnerText + "'" & vbCrLf

            ''TOD
            'strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/TOD/TAGNAME").InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("TERMSOFDELIVERYCODED")(1).InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("TRANSPORTCHARGESMETHODOFPAYMENTCODED")(1).InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("TERMSOFDELIVERY")(1).InnerText + "'" & vbCrLf
            ''NAD
            'strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/NAD/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("PARTYQUALIFIER")(2).InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("Partyidentification")(0).InnerText + "+" + strXml.GetElementsByTagName("NAMEANDADDRESS")(0).InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("PARTYNAME")(0).InnerText + "+" + strXml.GetElementsByTagName("STREETNAME")(0).InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("CITYNAME")(0).InnerText + "+" + strXml.GetElementsByTagName("COUNTRY")(0).InnerText + "+"
            'strReturnString = strReturnString + strXml.GetElementsByTagName("POSTCODE")(2).InnerText + "+" + strXml.GetElementsByTagName("COUNTRYCODE")(0).InnerText + "'" & vbCrLf
            ''GID
            'For j As Integer = 0 To nodelistGID1.Count - 1
            '    strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/GID1/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("GOODSPIECENUMBER")(j).InnerText + "+" + strXml.GetElementsByTagName("Numberofpackages")(j).InnerText + ":" + strXml.GetElementsByTagName("PackageCode")(j).InnerText + "'" & vbCrLf
            '    'MEA1
            '    strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/MEA1/TAGNAME").InnerText + "+"
            '    strReturnString = strReturnString + strXml.GetElementsByTagName("MEASUREMENTAPPLICATIONQUALIFIER")(j).InnerText + "+"
            '    strReturnString = strReturnString + strXml.GetElementsByTagName("MEASUREMENTDETAILS")(j).InnerText + "+"
            '    strReturnString = strReturnString + strXml.GetElementsByTagName("Measureunitqualifier")(j).InnerText + ":" + strXml.GetElementsByTagName("Measurementvalue")(j).InnerText + "'" & vbCrLf
            '    'MEA1
            '    strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/MEA3/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("MEASUREMENTAPPLICATIONQUALIFIER3")(j).InnerText + "+" + strXml.GetElementsByTagName("MEASUREMENTDETAILS3")(j).InnerText + "+"
            '    strReturnString = strReturnString + strXml.GetElementsByTagName("Measureunitqualifier3")(j).InnerText + ":" + strXml.GetElementsByTagName("Measurementvalue3")(j).InnerText + "'" & vbCrLf

            '    'PCI
            '    strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/PCI1/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("MARKINGINSTRUCTIONSCODED")(j).InnerText + "+" + strXml.GetElementsByTagName("Uniquenumber")(j).InnerText + "'" & vbCrLf
            '    'GIN
            '    strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/GIN1/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("GINCODE1")(j).InnerText + "+" + strXml.GetElementsByTagName("GINQUALIFIER1")(j).InnerText + ":" + strXml.GetElementsByTagName("GINNUMBER1")(j).InnerText + "'" & vbCrLf
            'Next


            'UNT
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/UNT/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("NUMBEROFSEGMENTSINAMESSAGE")(0).InnerText + "+" + strXml.GetElementsByTagName("MESSAGEREFERENCENUMBER")(0).InnerText + "'" & vbCrLf

            'UNZ
            strReturnString = strReturnString + strXml.SelectSingleNode("EuroConnect/UNZ/TAGNAME").InnerText + "+" + strXml.GetElementsByTagName("NO_FUN_INTERCHANGE")(0).InnerText + "+" + strXml.GetElementsByTagName("INTERCHANGE_CONTROL_REF")(0).InnerText + "'" & vbCrLf


            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(destFile, True)
            outputFile.Write(strReturnString)
            outputFile.close()
            Upload(destFile)
        Catch ex As Exception

        End Try
        Try
            Dim resmsg As String = "<ATSManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</ATSManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        Catch ex As Exception
            Dim resmsg As String = "<ATSManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</ATSManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try

    End Sub
    Private Function RemovesplCharacters(ByVal pstrDate As String) As String
        Dim str As String = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function
    Private Sub Upload(ByVal filename As String)
        Dim fileInf As New FileInfo(filename)
        'Dim uri As String = ("ftp://" & ftpServerIP & "/") + fileInf.Name
        Dim uri As String = (URL) + "/" + fileInf.Name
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
End Class
