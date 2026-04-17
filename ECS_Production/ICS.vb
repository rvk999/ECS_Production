Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.IO
Imports System.Net
Imports System.Drawing
Imports GenCode128
Public Class ICS
    Dim MyXML As New System.Xml.XmlDocument
    Dim ManifestXml As New System.Xml.XmlDocument
    Public URL As String
    Public ftpid As String
    Public ftppassword As String

    Public Sub PrintGenLabel(ByVal strxml As String, ByVal tar As String)
        Try


            'system.Drawing.Bitmap img;
            Dim response As String = "Shipment Processed Successfully"
            MyXML.LoadXml(strxml)
            Dim bmpImage As system.Drawing.Bitmap
            Dim trackingdata As String = ""
            Dim pinnumber As String = ""
            'ReDim Preserve bmpImage(MyXML.GetElementsByTagName("Package").Count - 1)
            For i As Integer = 0 To MyXML.GetElementsByTagName("PACKAGE").Count - 1

                bmpImage = New system.Drawing.Bitmap(1, 1)

                '/ Create the Font object for the image text drawing. 
                Dim MySmallFont As New Font("Arial", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim myNormalFont As New Font("Arial", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont As New Font("Arial", 50, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFont As New Font("Arial", 26, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFoot As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFont As New Font("Tahoma", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFontTo As New Font("Arial", 18, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFontToBold As New Font("Arial", 35, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                'Graphics(MyGraphics = Graphics.FromImage(bmpImage)) 
                Dim MyGraphics As Graphics = Nothing
                MyGraphics = Graphics.FromImage(bmpImage)
                '/ Create the bmpImage again with the correct size for the text and font. 
                bmpImage = New system.Drawing.Bitmap(bmpImage, New Size(800, 800))
                '/ Add the colors to the new system.Drawing.Bitmap. 
                MyGraphics = Graphics.FromImage(bmpImage)
                MyGraphics.Clear(Color.White)
                MyGraphics.DrawString("ICS", MyBoldFontToBold, New SolidBrush(Color.Black), 300, 15)
                MyGraphics.DrawString("COURIER", MyFont, New SolidBrush(Color.Black), 385, 30)
                Dim myBrush As New SolidBrush(Color.Black)
                Dim myPen As New Pen(myBrush, 2)
                ' MyGraphics.DrawRectangle(myPen, 10, 10, 780, 780)
                MyGraphics.DrawString("FROM", MySmallFont, New SolidBrush(Color.Black), 20, 80)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPPERID")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 120, 80)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMCOMPANY")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 110)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPFROMADDRESS1")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 140)
                MyGraphics.DrawString(((MyXML.GetElementsByTagName("SHIPFROMCITY")(0).InnerText.ToUpper() & " ") + MyXML.GetElementsByTagName("SHIPFROMSTATE")(0).InnerText & " ") + MyXML.GetElementsByTagName("SHIPFROMZIPCODE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 20, 170)
                MyGraphics.DrawString("TO", MySmallFont, New SolidBrush(Color.Black), 385, 80)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOID")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 468, 80)
                MyGraphics.DrawString("Contact: " & MyXML.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 385, 110)
                Try
                    MyGraphics.DrawString((("Tel: " & MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText.ToString().Substring(0, 3) & "-") + MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText.ToString().Substring(3, 3) & "-") + MyXML.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText.ToString().Substring(6), MySmallFont, New SolidBrush(Color.Black), 385, 140)

                Catch ex As Exception

                End Try

                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 385, 170)
                MyGraphics.DrawString((MyXML.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText & " ") + MyXML.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 385, 200)
                MyGraphics.DrawString((MyXML.GetElementsByTagName("SHIPTOCITY")(0).InnerText & " ") + MyXML.GetElementsByTagName("SHIPTOSTATE")(0).InnerText, MySmallFont, New SolidBrush(Color.Black), 385, 230)
                MyGraphics.DrawString("Date:", MyMediumFont, New SolidBrush(Color.Black), 20, 300)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPDATE")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 100, 300)
                MyGraphics.DrawString("Pieces:", MyMediumFont, New SolidBrush(Color.Black), 20, 330)
                MyGraphics.DrawString((i + 1), MyMediumFont, New SolidBrush(Color.Black), 100, 330)
                MyGraphics.DrawString("Insurance:", MyMediumFont, New SolidBrush(Color.Black), 20, 360)
                MyGraphics.DrawString("No", MyMediumFont, New SolidBrush(Color.Black), 110, 360)
                MyGraphics.DrawString("Weight(kg): " & MyXML.GetElementsByTagName("WEIGHT")(i).InnerText, MyFont, New SolidBrush(Color.Black), 200, 400)
                MyGraphics.DrawString(MyXML.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText, MyBoldFontToBold, New SolidBrush(Color.Black), 580, 400)
                'MyGraphics.DrawString("50", MyLargeFont, new SolidBrush(Color.Black), 680, 440);
                Dim _BranchCode As String = MyXML.GetElementsByTagName("BRANCHCODE")(0).InnerText
                MyGraphics.DrawString(_BranchCode, MyLargeFont, New SolidBrush(Color.Black), 680, 440)
                MyGraphics.DrawString("Service: " & MyXML.GetElementsByTagName("SERVICE")(0).InnerText, MyFont, New SolidBrush(Color.Black), 20, 520)
                MyGraphics.DrawString("Reference: IT Dept Reception", MyMediumFont, New SolidBrush(Color.Black), 20, 570)
                Dim imgzip As System.Drawing.Bitmap = Nothing
                'Dim _ProdCode As [String] = "ND"

                Try
                    Dim serviceid As String = "GD"
                    Try
                        If MyXML.GetElementsByTagName("SERVICE")(0).InnerText = "ICS Next Day" Or MyXML.GetElementsByTagName("SERVICE")(0).InnerText = "ICS NEXT DAY" Then
                            serviceid = "ND"
                        End If
                    Catch ex As Exception

                    End Try

                    Dim cobject As New Compress
                    pinnumber = cobject.GeneratePIN(MyXML.GetElementsByTagName("ACCOUNTNUMBER")(0).InnerText, serviceid, MyXML.GetElementsByTagName("PIN")(i).InnerText)
                    trackingdata = trackingdata & "<TrackingNumber>" & pinnumber & "</TrackingNumber>" & vbCrLf
                Catch ex As Exception

                End Try

                Dim strBar As String = pinnumber
                'Dim strBar As String = MyXML.GetElementsByTagName("PINNO")(i).InnerText
                'Dim strBar As String = "ND0004BBTCVW32"

                imgzip = Code128Rendering.MakeBarcodeImage(strBar, 2, True)
                'imgzip = (system.Drawing.Bitmap)Code128Rendering.MakeBarcodeImage(strBar, 2, true) 
                MyGraphics.DrawImage(imgzip, 20, 625, 760, 125)
                'imgzip = DirectCast(Code128Rendering.MakeBarcodeImage(_TempZip, 2, True), system.Drawing.Bitmap)
                'MyGraphics.DrawImage(imgzip, 20, 625, 760, 125)
                MyGraphics.DrawString(strBar, myNormalFont, New SolidBrush(Color.Black), 280, 750)
                MyGraphics.Flush()
                'Return bmpImage 
                ' Dim strExportFile As String = lookupfolder & "shipping\" & MyXML.GetElementsByTagName("PINNO")(i).InnerText.ToString.Replace(" ", "") & ".gif"
                Dim strExportFile As String = labelpath & pinnumber & ".gif"

                bmpImage.Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)


                Try
                    printstr = strExportFile
                    Dim sPrinterID As String = MyXML.GetElementsByTagName("PRINTERID")(0).InnerText
                    If Not sPrinterID Is Nothing Then


                        carrier = "ICS"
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
                Dim sReplyXML As String
                sReplyXML = "<ICSReply>" & vbCrLf
                sReplyXML = sReplyXML & "<Status>Shipment Processed Successfully</Status>" & vbCrLf
                If trackingdata <> "" Then
                    sReplyXML = sReplyXML & trackingdata
                End If
                sReplyXML = sReplyXML & "</ICSReply>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(sReplyXML)
                outputFile.close()
            Catch ex As Exception
            End Try

        Catch ex As Exception
            Dim sReplyXML As String
            sReplyXML = "<ICSReply>" & vbCrLf
            sReplyXML = sReplyXML & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
            sReplyXML = sReplyXML & "</ICSReply>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXML)
            outputFile.close()
        End Try
    End Sub
    Public Function Manifest(ByVal strShipxml As String, ByVal tar As String) As String
        ManifestXml = New System.Xml.XmlDocument()
        Dim strResponse As String = ""
        ManifestXml.LoadXml(strShipxml)
        Dim myXMLNodeList As XmlNodeList = ManifestXml.SelectNodes("MANIFEST/SHIPMENTDATA/SHIPMENT")
        Dim printstr As String

        printstr = lookupfolder & "shipping\" & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".EDI"
        Dim strExportFile As String = printstr

        Dim destFile As String = "" 'lookupfolder & "shipping\" & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".EDI"
        Dim result As String = ""


        'string strExportFile = spath + "Ex" + ".GIF";
        Dim flatfilename As String = ""
        ' string DReference = "PW" + RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff"));
        ' string DReference = "04X0980UCJ1A";
        Dim DReference As String = "4KKZ" & DateTime.Now.ToString("ddMMyymmHHss")
        For j As Integer = 0 To myXMLNodeList.Count - 1
            result = result & ManifestXml.GetElementsByTagName("SHIPTONO")(j).InnerText & vbTab
            result = result & ManifestXml.GetElementsByTagName("COMPANY")(j).InnerText & vbTab
            result = result & ManifestXml.GetElementsByTagName("ADDRESSLINE1")(j).InnerText & vbTab
            result = result & ManifestXml.GetElementsByTagName("ADDRESSLINE2")(j).InnerText & vbTab
            result = result & ManifestXml.GetElementsByTagName("CITY")(j).InnerText & vbTab
            result = result & ManifestXml.GetElementsByTagName("STATE")(j).InnerText & vbTab
            result = result & ManifestXml.GetElementsByTagName("ZIPCODE")(j).InnerText & vbTab
            result = result & ManifestXml.GetElementsByTagName("DELIVERYNO")(j).InnerText & vbTab
            ' result = result + "ND04X0980UCJ1A" + "\t";
            result = result & ManifestXml.GetElementsByTagName("TRACKINGNO")(j).InnerText & vbTab
            result = result & ManifestXml.GetElementsByTagName("TOTALWEIGHT")(j).InnerText & vbTab
            result = result & ManifestXml.GetElementsByTagName("SERVICE")(j).InnerText & vbTab
            result = result & ManifestXml.GetElementsByTagName("INVOICENO")(j).InnerText & vbTab
            result = result & ManifestXml.GetElementsByTagName("SHIPFROMACCOUNTNO")(j).InnerText & vbTab
            'result = result + "04X0980UCJ1A" + "\t";
            result = result & ManifestXml.GetElementsByTagName("TRACKINGNO")(j).InnerText.ToString().Substring(2) & vbTab
            Dim dtDate As DateTime = DateTime.Parse(ManifestXml.GetElementsByTagName("SHIPDATE")(j).InnerText)
            'Dim strArrdate As String() = strDate.Split("")
            Dim strDateTime As String = ManifestXml.GetElementsByTagName("SHIPTIME")(j).InnerText
            Dim strDate As String = dtDate.ToString("yy/MM/dd")
            result = result & strDate & vbTab
            result = result & strDateTime.ToString() & vbCr & vbLf
        Next

        Try
            myXMLNodeList = ManifestXml.SelectNodes("MANIFEST/FTP")
            URL = ManifestXml.GetElementsByTagName("FTPURL")(0).InnerText
            ftpid = ManifestXml.GetElementsByTagName("FTPID")(0).InnerText
            ftppassword = ManifestXml.GetElementsByTagName("FTPPASSWORD")(0).InnerText

        Catch ex As Exception

        End Try
        Try
            myXMLNodeList = ManifestXml.SelectNodes("MANIFEST/MANIFESTSUMMARY/SERVICE")
            destFile = lookupfolder & "shipping\" & ManifestXml.GetElementsByTagName("MANIFESTNO")(0).InnerText & ".TXT"
        Catch ex As Exception

        End Try

        Dim fso, outputFile
        fso = CreateObject("Scripting.FileSystemObject")
        outputFile = fso.CreateTextFile(destFile, True)
        outputFile.Write(result)
        outputFile.close()

        Try
            Upload(destFile)

            Dim resmsg As String = "<ICSManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Manifest Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</ICSManifestResponse>"
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()

        Catch ex As Exception
            Dim resmsg As String = "<ICSManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
            resmsg = resmsg & "</ICSManifestResponse>"

            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try



        Return ""
    End Function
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
            ' MessageBox.Show(ex.Message, "Upload Error")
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

End Class
