Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.IO
Imports System.Net
Imports System.Drawing
Imports GenCode128
Imports System.Data.OleDb
Public Class EasternConnection
    Dim MyXML As New System.Xml.XmlDocument
    Dim ManifestXml As New System.Xml.XmlDocument
    Public URL As String
    Public ftpid As String
    Public ftppassword As String
    Public proxyaddress As String
    Public portno As String
    Private strXml As String = ""
    Public globalprinter As String

    Dim SmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    Dim BigFont As New Font("Arial", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    Dim response As String = "Shipment Processed Successfully"

    Public Sub EasternLabel(ByVal strxml As String, ByVal tar As String)

        Try
            Dim spath As String = Nothing
            MyXML.LoadXml(strxml)

            'spath = "{0}\Eastern Connection\Eastern Connection\"
            'spath = [String].Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"))
            'Dim strExportFile As String = spath & "\" & sHandUnit & ".GIF"
            'Dim strDestPath As String = spath & "\" & sHandUnit & ".GIF"
            Dim bmpImage As New system.Drawing.Bitmap(1, 1)

            For i As Integer = 0 To MyXML.GetElementsByTagName("PACKAGE").Count - 1
                Dim Mygraphics As Graphics = Nothing

                Mygraphics = Graphics.FromImage(bmpImage)
                bmpImage = New system.Drawing.Bitmap(bmpImage, 800, 1150)

                Mygraphics = Graphics.FromImage(bmpImage)
                Mygraphics.Clear(Color.White)
                Mygraphics.DrawRectangle(Pens.Black, 10, 10, 780, 1130)
                '  Dim MyBodyFont As New Font("Agency FB", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point) 'Agency FB
                Dim MyBodyFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point) 'Agency FB
                ' Font MyBodyFont = new Font(" Berlin Sans FB", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point);
                Dim MyBody1Font As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBody2Font As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBEDFont As New Font("Arial Narrow", 68, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBED1Font As New Font("Arial Narrow", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)

                Dim MyHeaderFont As New Font("Arial", 48, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFooterFont As New Font("Arial", 30, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Mygraphics.DrawImage((system.Drawing.Bitmap)System.Drawing.Image.FromFile(MapPath("~/EasternConnection/logoATSService.JPG")), 30, 30, 300, 150);


                Mygraphics.DrawString("Shipped By:" & " Acct# " & MyXML.GetElementsByTagName("ACCOUNTNUMBER")(0).InnerText, MyBody1Font, New SolidBrush(Color.Black), 27, 30)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText.ToUpper(), MyBody2Font, New SolidBrush(Color.Black), 30, 80)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText.ToUpper(), MyBody2Font, New SolidBrush(Color.Black), 30, 110)
                Mygraphics.DrawString((MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText.ToUpper() & " " & MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText.ToUpper() & " ") + MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyBody2Font, New SolidBrush(Color.Black), 30, 140)
                Try
                    Mygraphics.DrawString("Phone:" & MyXML.GetElementsByTagName("SHIPFROMPHONENUMBER")(0).InnerText, MyBody1Font, New SolidBrush(Color.Black), 30, 190)
                Catch EX As Exception
                    Mygraphics.DrawString("Phone:", MyBody1Font, New SolidBrush(Color.Black), 30, 190)
                End Try
                Dim strRoteCode As String = "" '= GetRoute(MyXML.GetElementsByTagName("ShipToZipCode")(0).InnerText)
                Mygraphics.DrawString(strRoteCode, MyBEDFont, New SolidBrush(Color.Black), 490, 30)
                'Mygraphics.DrawString("BED", MyBEDFont, new SolidBrush(Color.Black), 490, 30);
                'Mygraphics.DrawString("01/27/09    09:14:39 A", MyBody2Font, new SolidBrush(Color.Black), 500, 130);
                'Dim dtShipdate As Date = Format(CDate(MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText.ToString()), "yyyyMMdd")


                Dim strDates As String = MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText
                'Dim dtShipdate As Date = Format(CDate(strDates), "MM/dd/yyyy")
                Dim strDate As String
                Try
                    strDate = Format(CDate(strDates), "MM/dd/yyyy").ToString()
                    ' strDate = Format(CDate(strDates), "yyyy/MM/dd").ToString()
                Catch ex As Exception
                    strDate = MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText
                End Try




                'Dim strDate As String = CDATE(Format(MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText.ToString()), "MM/dd/yyyy").ToString()
                'Mygraphics.DrawString(MyXml.GetElementsByTagName("ShipDate")[0].InnerText + "09:14:39 A", MyBody2Font, new SolidBrush(Color.Black), 500, 130);

                Try
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("URSA")(0).InnerText, MyBEDFont, New SolidBrush(Color.Black), 500, 25)
                Catch ex As Exception
                End Try

                Mygraphics.DrawString(strDate & "   " & DateTime.Now.ToString("T"), MyBody2Font, New SolidBrush(Color.Black), 500, 130)

                Mygraphics.DrawString(MyXML.GetElementsByTagName("SERVICE")(0).InnerText.ToUpper(), MyBED1Font, New SolidBrush(Color.Black), 490, 150)

                Mygraphics.DrawLine(Pens.Black, 30, 230, 770, 230)

                Mygraphics.DrawString("Ship To:", MyBody1Font, New SolidBrush(Color.Black), 30, 240)

                Try
                    Mygraphics.DrawString("Phone: " & MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText.ToString().Substring(0, 3) & " " & MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText.ToString().Substring(3, 3) & " " & MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText.ToString().Substring(6), MyBody1Font, New SolidBrush(Color.Black), 500, 240)
                Catch ex As Exception
                End Try




                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText.ToUpper(), MyBodyFont, New SolidBrush(Color.Black), 30, 280)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText.ToUpper(), MyBodyFont, New SolidBrush(Color.Black), 30, 310)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText.ToUpper(), MyBodyFont, New SolidBrush(Color.Black), 30, 340)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText.ToUpper(), MyBodyFont, New SolidBrush(Color.Black), 30, 370)
                Try
                    Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS3")(0).InnerText.ToUpper(), MyBodyFont, New SolidBrush(Color.Black), 30, 400)
                Catch ex As Exception
                End Try
                Mygraphics.DrawString((MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText.ToUpper() & "," & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText.ToUpper() & " ") + MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyBodyFont, New SolidBrush(Color.Black), 30, 430)





                'Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText.ToUpper(), MyBodyFont, New SolidBrush(Color.Black), 30, 300)
                'Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText.ToUpper(), MyBodyFont, New SolidBrush(Color.Black), 30, 330)
                'Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText.ToUpper(), MyBodyFont, New SolidBrush(Color.Black), 30, 360)
                'Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText.ToUpper(), MyBodyFont, New SolidBrush(Color.Black), 30, 390)
                'Mygraphics.DrawString((MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText.ToUpper() & "," & MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText.ToUpper() & " ") + MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyBodyFont, New SolidBrush(Color.Black), 30, 420)





                Mygraphics.DrawString("Reference:", MyBody1Font, New SolidBrush(Color.Black), 30, 480)
                Mygraphics.DrawString(MyXML.GetElementsByTagName("REFERENCE1")(0).InnerText, MyBodyFont, New SolidBrush(Color.Black), 200, 480)

                Mygraphics.DrawLine(Pens.Black, 30, 510, 770, 510)

                'Dim imgzip As System.Drawing.Bitmap = Nothing
                'imgzip = DirectCast(Code128Rendering.MakeBarcodeImage(MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText, 8, True), System.Drawing.Bitmap)
                'Mygraphics.DrawImage(imgzip, 85, 540, 650, 200)






                Dim b As New BarcodeLib.Barcode.Linear.Linear

                b.Data = MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText
                b.Type = BarcodeLib.Barcode.Linear.BarcodeType.CODE128C
                b.BarWidth = 5
                b.BarHeight = 200
                b.TextFont = New System.Drawing.Font("Arial", 18, FontStyle.Regular, GraphicsUnit.Point)
                Mygraphics.DrawImage(b.drawBarcode(), 110, 540)





                '  Mygraphics.DrawString(MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText, BigFont, New SolidBrush(Color.Black), 300, 760)

                Mygraphics.DrawLine(Pens.Black, 30, 810, 770, 810)

                Mygraphics.DrawString("Weight:", MyBody1Font, New SolidBrush(Color.Black), 355, 830)
                ' Mygraphics.DrawString(strWeight + " LBS", MyBodyFont, new SolidBrush(Color.Black), 465, 830);
                Mygraphics.DrawString(MyXML.GetElementsByTagName("WEIGHT")(i).InnerText + " LBS", MyBodyFont, New SolidBrush(Color.Black), 465, 830)
                Mygraphics.DrawString("Pieces:", MyBody1Font, New SolidBrush(Color.Black), 560, 830)
                Mygraphics.DrawString((i + 1 & "/") + MyXML.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText, MyBodyFont, New SolidBrush(Color.Black), 660, 830)

                Mygraphics.DrawString("EASTERN", MyFooterFont, New SolidBrush(Color.Black), 30, 900)
                Mygraphics.DrawString("CONNECTION", MyFooterFont, New SolidBrush(Color.Black), 30, 940)
                Mygraphics.DrawString("TM", SmallFont, New SolidBrush(Color.Black), 305, 960)
                Mygraphics.DrawString("DELIVERS", MyFooterFont, New SolidBrush(Color.Black), 30, 980)
                Mygraphics.DrawString("1-800-877-4745", SmallFont, New SolidBrush(Color.Black), 35, 1040)
                'Mygraphics.DrawString("TR  U4.7.88  ZAB2 08/08", SmallFont, new SolidBrush(Color.Black), 500, 1080);


                Mygraphics.Flush()
                Dim strExportFile As String = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("SHIPTRACK")(i).InnerText.ToString.Replace(" ", "") & ".gif"

                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)


                Try
                    printstr = strExportFile
                    Dim sPrinterID As String
                    Try
                        sPrinterID = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                    Catch ex As Exception

                    End Try
                    sPrinterID = globalprinter
                    If Not sPrinterID Is Nothing Then


                        carrier = "EASTRENCONNECTION"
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
                            response = ex.Message
                        End Try
                    End If
                Catch ex As Exception
                    response = ex.Message
                End Try

            Next
        Catch ex As Exception
            response = ex.Message
        End Try


        Dim resmsg As String
        resmsg = "<EastrenConnection>" & vbCrLf
        resmsg = resmsg & "<Status>" & response & "</Status>" & vbCrLf
        resmsg = resmsg & "</EastrenConnection>"
        Try
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()

        Catch ex As Exception

        End Try

    End Sub
    Private Function RemovesplCharacters(ByVal pstrDate As String) As String
        Dim str As String = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str & pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function
    Public Function Manifest(ByVal strShipXml As String, ByVal tar As String) As String
        Dim dref As String = ""
        Try
            ManifestXml = New System.Xml.XmlDocument()
            Dim strResponse As String = ""
            ManifestXml.LoadXml(strShipXml)
            Dim myXMLNodeList As XmlNodeList = ManifestXml.SelectNodes("MANIFEST/SHIPMENTDATA/SHIPMENT")
            Dim spath As String = Nothing
            Dim result As String = ""
            'spath = "{0}\Eastern Connection\"
            'spath = [String].Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"))
            'string strExportFile = spath + "Ex" + ".GIF";
            Dim flatfilename As String = ""
            ' Dim DReference As String = "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"))
            Dim DReference As String = "PW" & RemovesplCharacters(System.DateTime.Now.ToString("yyyy-MM-dd")) ' HH:mm:ss.ff"))

            Try
                dref = DReference
            Catch ex As Exception

            End Try
            result = result & "<ROOT xmlns=""http://tempuri.org/root.xsd"">" & vbCrLf
            ' result = result + "<root>";
            For j As Integer = 0 To myXMLNodeList.Count - 1
                Dim strAccountNo As String = ManifestXml.GetElementsByTagName("SHIPFROMACCOUNTNO")(j).InnerText
                result = result & "<BILLINGSECTION>" & vbCrLf
                result = (result & "<BOLSCOUNT>") & ManifestXml.GetElementsByTagName("PACKAGECOUNT")(j).InnerText & "</BOLSCOUNT>" & vbCrLf
                result = result & "<BILLTOACCOUNTNUMBER>" & strAccountNo & "</BILLTOACCOUNTNUMBER>" & vbCrLf
                result = (result & "<PICKUPDATE>") & ManifestXml.GetElementsByTagName("SHIPDATE")(j).InnerText & "</PICKUPDATE>" & vbCrLf
                result = result & "<PACKAGESECTION>" & vbCrLf
                result = (result & "<ECTRACKINGNR>") & ManifestXml.GetElementsByTagName("TRACKINGNO")(j).InnerText & "</ECTRACKINGNR>" & vbCrLf
                result = (result & "<PARCELCREATEDDATE>") & ManifestXml.GetElementsByTagName("SHIPDATE")(j).InnerText & "</PARCELCREATEDDATE>" & vbCrLf
                result = (result & "<PARCELPICKUPDATE>") & ManifestXml.GetElementsByTagName("SHIPDATE")(j).InnerText & "</PARCELPICKUPDATE>" & vbCrLf
                result = result & "<SHIPPEDBYACCOUNTNUMBER>" & strAccountNo & "</SHIPPEDBYACCOUNTNUMBER>" & vbCrLf
                result = (result & "<SHIPPERCOMPANYNAME>") & ManifestXml.GetElementsByTagName("SHIPFROMCOMPANY")(j).InnerText & "</SHIPPERCOMPANYNAME>" & vbCrLf
                result = (result & "<SHIPPERADDRESS1>") & ManifestXml.GetElementsByTagName("SHIPFROMADDRESSLINE1")(j).InnerText & "</SHIPPERADDRESS1>" & vbCrLf
                result = (result & "<SHIPPERCITY>") & ManifestXml.GetElementsByTagName("SHIPFROMCITY")(j).InnerText & "</SHIPPERCITY>" & vbCrLf
                result = (result & "<SHIPPERSTATE>") & ManifestXml.GetElementsByTagName("SHIPFROMSTATE")(j).InnerText & "</SHIPPERSTATE>" & vbCrLf
                result = (result & "<SHIPPERZIP>") & ManifestXml.GetElementsByTagName("SHIPFROMZIPCODE")(j).InnerText & "</SHIPPERZIP>" & vbCrLf
                result = (result & "<SHIPPERTELEPHONE>") & ManifestXml.GetElementsByTagName("SHIPFROMPHONE")(j).InnerText & "</SHIPPERTELEPHONE>" & vbCrLf
                result = result & "<BILLINGTERMS>PRE</BILLINGTERMS>" & vbCrLf
                result = result & "<BILLTOECACCOUNT>" & strAccountNo & "</BILLTOECACCOUNT>" & vbCrLf
                result = (result & "<CONSIGNEECOMPANYNAME>") & ManifestXml.GetElementsByTagName("COMPANY")(j).InnerText & "</CONSIGNEECOMPANYNAME>" & vbCrLf
                result = (result & "<CONSIGNEEADDRESS1>") & ManifestXml.GetElementsByTagName("ADDRESSLINE1")(j).InnerText & "</CONSIGNEEADDRESS1>" & vbCrLf
                result = (result & "<CONSIGNEECITY>") & ManifestXml.GetElementsByTagName("CITY")(j).InnerText & "</CONSIGNEECITY>" & vbCrLf
                result = (result & "<CONSIGNEESTATE>") & ManifestXml.GetElementsByTagName("STATE")(j).InnerText & "</CONSIGNEESTATE>" & vbCrLf
                result = (result & "<CONSIGNEEZIP>") & ManifestXml.GetElementsByTagName("ZIPCODE")(j).InnerText & "</CONSIGNEEZIP>" & vbCrLf
                result = (result & "<ACTUALWEIGHT>") & ManifestXml.GetElementsByTagName("TOTALWEIGHT")(j).InnerText & "</ACTUALWEIGHT>" & vbCrLf
                result = (result & "<BILLABLEWEIGHT>") & ManifestXml.GetElementsByTagName("TOTALWEIGHT")(j).InnerText & "</BILLABLEWEIGHT>" & vbCrLf
                result = result & "<SERVICETYPE>" & ManifestXml.GetElementsByTagName("SERVICETYPE")(j).InnerText & "</SERVICETYPE>" & vbCrLf
                result = (result & "<SERVICETYPEDESC>") & ManifestXml.GetElementsByTagName("SERVICE")(j).InnerText & "</SERVICETYPEDESC> " & vbCrLf

                result = result & "</PACKAGESECTION>" & vbCrLf
                result = result & "</BILLINGSECTION>" & vbCrLf
            Next

            Try
                result = result.Replace("&", " and ")
            Catch ex As Exception

            End Try
            Try
                ' strSDAccount = ManifestXml.GetElementsByTagName("AccountNumber")(0).InnerText
                URL = ManifestXml.GetElementsByTagName("FTPURL")(0).InnerText
                ftpid = ManifestXml.GetElementsByTagName("FTPID")(0).InnerText
                ftppassword = ManifestXml.GetElementsByTagName("FTPPassword")(0).InnerText
                proxyaddress = ManifestXml.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = ManifestXml.GetElementsByTagName("PortNo")(0).InnerText
            Catch ex As Exception

            End Try
            result = result & "</ROOT>"

            Dim fs As New FileStream(lookupfolder & "shipping\" & DReference & ".xml", FileMode.Create, FileAccess.Write)
            flatfilename = fs.Name
            Dim s As New StreamWriter(fs)
            s.WriteLine(result)
            s.Close()
            Upload(flatfilename)
            'Return ""
        Catch ex As Exception
            response = ex.Message
        End Try

        Dim resmsg As String
        resmsg = "<EastrenConnection>" & vbCrLf
        resmsg = resmsg & "<Status>" & response & "</Status>" & vbCrLf
        resmsg = resmsg & "<ManifestXML>" & lookupfolder & "shipping\" & dref & ".xml" & "</ManifestXML>" & vbCrLf
        resmsg = resmsg & "</EastrenConnection>"
        Try
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()

        Catch ex As Exception

        End Try

        Return ""
    End Function

    'Upload function Summary 
    '<summary>
    'Upload function Implements for Upload the EDI-Manifests to the FTP 
    '</summary>
    '<Parameter>Passing filename as parameters</Parameter>
    '<returns>Status Of the Shipment</returns>

    Private Sub Upload(ByVal filename As String)
        Dim fileInf As New FileInfo(filename)
        'Dim uri As String = ("ftp://" & ftpServerIP & "/") + fileInf.Name
        Dim uri As String = (URL) + fileInf.Name
        Dim reqFTP As FtpWebRequest

        ' Create FtpWebRequest object from the Uri provided 
        reqFTP = DirectCast(FtpWebRequest.Create(New Uri((URL) + fileInf.Name)), FtpWebRequest)

        ' Provide the WebPermission Credintials 
        ' reqFTP.Credentials = New NetworkCredential(ftpUserID, ftpPassword)
        'reqFTP.Credentials = New NetworkCredential("test3", "test0205")

        reqFTP.Credentials = New NetworkCredential(ftpid, ftppassword)


        Try
            
            If proxyaddress <> "" Then

                Dim pno As Integer = Val(portno)
                Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                pry.BypassProxyOnLocal = True
                pry.Credentials = CredentialCache.DefaultCredentials
                WebRequest.DefaultWebProxy = pry
                reqFTP.Proxy = pry
            End If
        Catch ex As Exception

        End Try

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
            'MessageBox.Show(ex.Message, "Upload Error")
        End Try
    End Sub

End Class
