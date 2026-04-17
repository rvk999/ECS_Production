Imports System.Xml
Imports System.Drawing
Imports System.Text
Imports GenCode128
Imports System.IO
Imports System.Net

Public Class SameDay
    Public URL As String
    Public ftpid As String
    Public ftppassword As String
    Public strSDAccount As String
    Public MyXmlDoc As New XmlDocument
    Public ManifestXml As New XmlDocument

    Public ShipFromCompanyName As String
    Public ShipFromAddressLine1 As String
    Public ShipFromCity As String
    Public ShipFromState As String
    Public ShipFromZipCode As String
    Public ShipmentReference As String

    Public ShipToCompanyName As String
    Public ShipToAddressLine1 As String
    Public ShipToContact As String
    Public ShipToCity As String
    Public ShipToState As String
    Public ShipToZipCode As String

    Public PackageCount As String

    Public ServiceCode As String
    Public Service As String


    Public ShipDate As String

    Public ShipmentWeight() As String
    Public ShipTrack() As String
    Public Freight() As String
    Public iFlag As Integer = 0
    Public strError As String = ""

    Public Function ProcessShipment(ByVal strxml As String, ByVal tar As String)

        Dim response As String = "Shipment Processed Successfully"
        Try
            MyXmlDoc.LoadXml(strxml)
            Dim bmpImage() As system.Drawing.Bitmap
            ReDim Preserve bmpImage(MyXmlDoc.GetElementsByTagName("Package").Count - 1)


            For i As Integer = 0 To MyXmlDoc.GetElementsByTagName("Package").Count - 1
                bmpImage(i) = New system.Drawing.Bitmap(1, 1)
                Dim MySmallFont As New Font("Arial", 12, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyMediumFont As New Font("Arial", 10, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim myNormalFont As New Font("Arial", 14, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyLargeFont As New Font("Arial", 80, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFont As New Font("Arial", 20, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyHeaderFoot As New Font("Arial", 26, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyFont As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFont As New Font("Arial", 22, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFontTo As New Font("Arial", 18, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
                Dim MyBoldFontToBold As New Font("Arial", 35, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFontToBold As New Font("Arial", 16, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point)
                Dim MyFontNormal As New Font("Arial", 14, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)

                Dim MyGraphics As Graphics
                MyGraphics = Graphics.FromImage(bmpImage(i))
                bmpImage(i) = New system.Drawing.Bitmap(bmpImage(i), New Size(800, 600))
                MyGraphics = Graphics.FromImage(bmpImage(i))
                MyGraphics.Clear(Color.White)



                MyGraphics.DrawString("SAMEDAY RIGHT-O-WAY COURIER", MyHeaderFont, New SolidBrush(Color.Black), 10, 25)

                MyGraphics.DrawLine(Pens.Black, 15, 70, 480, 70)

                MyGraphics.DrawLine(Pens.Black, 15, 110, 680, 110)

                MyGraphics.DrawString("From:", MyMediumFont, New SolidBrush(Color.Black), 490, 25)

                MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("ShipFromCompany")(0).InnerText.ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 530, 25)
                MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("ShipFromAddress1")(0).InnerText.ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 530, 45)
                MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("ShipFromCity")(0).InnerText.ToUpper() + "," + MyXmlDoc.GetElementsByTagName("ShipFromState")(0).InnerText.ToUpper(), MyMediumFont, New SolidBrush(Color.Black), 530, 65)
                MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("ShipFromZipcode")(0).InnerText, MyMediumFont, New SolidBrush(Color.Black), 530, 85)

                MyGraphics.DrawString("DOC#: " & MyXmlDoc.GetElementsByTagName("Reference1")(0).InnerText, myNormalFont, New SolidBrush(Color.Black), 10, 80)

                MyGraphics.DrawString("P.I.N. # " & MyXmlDoc.GetElementsByTagName("Pin")(0).InnerText, myNormalFont, New SolidBrush(Color.Black), 320, 80)

                MyGraphics.DrawString("SHIP TO :", MyHeaderFont, New SolidBrush(Color.Black), 10, 120)

                MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("ShipToCompany")(0).InnerText.ToUpper(), MyHeaderFont, New SolidBrush(Color.Black), 10, 150)

                MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("ShipToAddress1")(0).InnerText.ToUpper(), MyHeaderFont, New SolidBrush(Color.Black), 10, 180)

                MyGraphics.DrawString("ATTN: " + MyXmlDoc.GetElementsByTagName("ShipToContact")(0).InnerText.ToUpper(), MyHeaderFont, New SolidBrush(Color.Black), 10, 210)

                'MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("ShipToCity")(0).InnerText.ToUpper() + " " + MyXmlDoc.GetElementsByTagName("ShipToState")(0).InnerText.ToUpper() + " " + MyXmlDoc.GetElementsByTagName("ShipToZipcode")(0).InnerText, MyHeaderFont, New SolidBrush(Color.Black), 10, 260)
                MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("ShipToCity")(0).InnerText.ToUpper(), MyHeaderFont, New SolidBrush(Color.Black), 10, 260)
                MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("ShipToState")(0).InnerText.ToUpper(), MyHeaderFont, New SolidBrush(Color.Black), 440, 260)
                MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("ShipToZipcode")(0).InnerText.ToUpper(), MyHeaderFont, New SolidBrush(Color.Black), 530, 260)

                ' + " " + MyXmlDoc.GetElementsByTagName("ShipToState")(0).InnerText.ToUpper() + " " + MyXmlDoc.GetElementsByTagName("ShipToZipcode")(0).InnerText

                Dim imgzip As system.Drawing.Bitmap

                ' Dim strBar As String = "STX" + "3396796" + getNumber(3396796) + "00"

                Dim strBar As String = MyXmlDoc.GetElementsByTagName("ProNumber")(i).InnerText

                imgzip = Code128Rendering.MakeBarcodeImage(strBar, 2, True)
                'imgzip = (system.Drawing.Bitmap)Code128Rendering.MakeBarcodeImage(strBar, 2, true) 
                MyGraphics.DrawImage(imgzip, 35, 300, 550, 75)

                Dim myBrush As New SolidBrush(Color.Black)
                Dim myPen As New Pen(myBrush, 1)

                MyGraphics.DrawRectangle(myPen, 10, 10, 780, 580)

                '   //MyGraphics.DrawString("SAMEDAY ", MyMediumFont, new SolidBrush(Color.Black), 350, 25) 
                '<ControlCode>STX</ControlCode>
                '<ControlNumber>8352491</ControlNumber>
                Dim controlnumber As String = MyXmlDoc.GetElementsByTagName("ControlCode")(0).InnerText & " " & MyXmlDoc.GetElementsByTagName("ControlNumber")(0).InnerText
                MyGraphics.DrawString("INSTRUCTIONS:", MyFontToBold, New SolidBrush(Color.Black), 10, 410)
                MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("ControlCode")(0).InnerText & " " & MyXmlDoc.GetElementsByTagName("ControlNumber")(0).InnerText, MyBoldFontTo, New SolidBrush(Color.Black), 500, 410)
                MyGraphics.DrawString("PIECE " & i + 1 & "  OF " & MyXmlDoc.GetElementsByTagName("Package").Count, MyFontNormal, New SolidBrush(Color.Black), 480, 450)

                MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("Service")(0).InnerText.ToUpper(), MyLargeFont, New SolidBrush(Color.Black), 0, 480)

                MyGraphics.FillRectangle(Brushes.Black, 450, 495, 195, 80)
                MyGraphics.DrawString(MyXmlDoc.GetElementsByTagName("ShipToZipcode")(0).InnerText.ToUpper().Substring(0, 3), MyLargeFont, New SolidBrush(Color.White), 425, 476)

                controlnumber = controlnumber.Replace(" ", "")
                MyGraphics.TranslateTransform(150, 0)
                MyGraphics.RotateTransform(90)
                MyGraphics.DrawString("SAMEDAY RIGHT-O-WAY", MyBoldFont, New SolidBrush(Color.Black), 65, -645)

                MyGraphics.DrawString("PRO#: " & controlnumber & "  DOC#: " + MyXmlDoc.GetElementsByTagName("Reference1")(0).InnerText, MyFont, New SolidBrush(Color.Black), 65, -610)

                MyGraphics.DrawString("SHIP DATE: " + MyXmlDoc.GetElementsByTagName("ShipDate")(0).InnerText, MyFont, New SolidBrush(Color.Black), 65, -585)


                MyGraphics.Flush()

                Dim strExportFile As String = labelpath & MyXmlDoc.GetElementsByTagName("ProNumber")(i).InnerText.ToString.Replace(" ", "") & ".gif"

                bmpImage(i).Save(strExportFile, System.Drawing.Imaging.ImageFormat.Gif)

                Try
                    printstr = strExportFile
                    Dim sPrinterID As String = MyXmlDoc.GetElementsByTagName("PrinterID")(0).InnerText
                    If Not sPrinterID Is Nothing Then


                        carrier = "Sameday"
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
        Catch ex As Exception

            response = ex.Message

            Dim resmsg1 As String
            resmsg1 = "<SameDayResponse>" & vbCrLf
            resmsg1 = resmsg1 & "<Status>" & response & "</Status>" & vbCrLf
            resmsg1 = resmsg1 & "</SameDayResponse>"
            Try
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg1)
                outputFile.close()

            Catch ex1 As Exception

            End Try
            Return ""
             Return ""


        End Try



        Dim resmsg As String
        resmsg = "<SameDayResponse>" & vbCrLf
        resmsg = resmsg & "<Status>" & response & "</Status>" & vbCrLf
        resmsg = resmsg & "</SameDayResponse>"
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


    Public Function Manifest(ByVal strShipxml As String, ByVal tar As String) As String
        Dim destFile As String
        Try
            ManifestXml = New System.Xml.XmlDocument()
            Dim strResponse As String = ""
            ManifestXml.LoadXml(strShipxml)
            Dim myXMLNodeList As XmlNodeList = ManifestXml.SelectNodes("Manifest/ShipmentData/Shipment")
            Dim result As String = ""
            Dim printstr As String
            printstr = lookupfolder & "shipping\" & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".204"
            Dim strExportFile As String = printstr
            destFile = lookupfolder & "shipping\" & "PW" & RemovesplCharacters(System.DateTime.Now.ToString("MM-dd-yyyy HH:mm:ss.ff")) & ".204"

            Try
                strSDAccount = ManifestXml.GetElementsByTagName("AccountNo")(0).InnerText
            Catch ex As Exception
            End Try

            result = result & "XX~" & ManifestXml.GetElementsByTagName("shipFromCompany")(0).InnerText & "~" & strSDAccount & vbCr & vbLf

            'Sameday Customer Account number
            For j As Integer = 0 To myXMLNodeList.Count - 1
                'result = result + "B2~~SAME~~~~STX3396796~~PP" + "\r\n";//Pro number given by the sameday to the customer
                result = (result & "B2~~SAME~~~~") + ManifestXml.GetElementsByTagName("ProNo")(j).InnerText & "~~PP" & vbCr & vbLf
                'Pro number given by the sameday to the customer
                result = result & "C3~CAD" & vbCr & vbLf
                'currency code for canadian dollars
                result = (result & "N9~SI~") + ManifestXml.GetElementsByTagName("deliveryno")(j).InnerText & vbCr & vbLf
                result = (result & "K1~") + ManifestXml.GetElementsByTagName("Service")(j).InnerText & vbCr & vbLf
                'Sameday Service code
                result = (result & "N1~SH~") + ManifestXml.GetElementsByTagName("shipFromCompany")(j).InnerText & vbCr & vbLf
                result = ((result & "N3~") + ManifestXml.GetElementsByTagName("shipFromAddressLine1")(j).InnerText & "~") + ManifestXml.GetElementsByTagName("shipFromAddressLine2")(j).InnerText & vbCr & vbLf
                result = (((result & "N4~") + ManifestXml.GetElementsByTagName("shipFromCity")(j).InnerText.ToUpper() & "~") + ManifestXml.GetElementsByTagName("shipFromState")(j).InnerText & "~") + ManifestXml.GetElementsByTagName("shipFromZipCode")(j).InnerText & vbCr & vbLf
                result = (result & "N1~CN~") + ManifestXml.GetElementsByTagName("Company")(j).InnerText & vbCr & vbLf
                result = ((result & "N3~") + ManifestXml.GetElementsByTagName("AddressLine1")(j).InnerText & "~") + ManifestXml.GetElementsByTagName("AddressLine2")(j).InnerText & vbCr & vbLf
                result = (((result & "N4~") + ManifestXml.GetElementsByTagName("City")(j).InnerText.ToUpper() & "~") + ManifestXml.GetElementsByTagName("State")(j).InnerText & "~") + ManifestXml.GetElementsByTagName("ZipCode")(j).InnerText & vbCr & vbLf
                result = result & "G61~NT~~TE~902-539-0738" & vbCr & vbLf
                result = result & "LX~01" & vbCr & vbLf
                result = result & "L5~~PACKAGES" & vbCr & vbLf
                result = ((result & "L0~~~~") + ManifestXml.GetElementsByTagName("TotalWeight")(j).InnerText & "~~~~") + ManifestXml.GetElementsByTagName("PackageCount")(j).InnerText & "~PCS~~L" & vbCr & vbLf
                result = result & "LX~04" & vbCr & vbLf
                result = result & "L1~~~~7.16~~~~FFC~~~~FREIGHT (TARIFF) CHARGES" & vbCr & vbLf
                result = (((result & "L3~") + ManifestXml.GetElementsByTagName("TotalWeight")(j).InnerText & "~B~~~") + ManifestXml.GetElementsByTagName("Freight")(j).InnerText & "~~~~~~") + ManifestXml.GetElementsByTagName("PackageCount")(j).InnerText & "~L~~0.00~BL" & vbCr & vbLf
                Try
                    ' strSDAccount = ManifestXml.GetElementsByTagName("AccountNumber")(0).InnerText
                    URL = ManifestXml.GetElementsByTagName("FTPURL")(0).InnerText
                    ftpid = ManifestXml.GetElementsByTagName("FTPID")(0).InnerText
                    ftppassword = ManifestXml.GetElementsByTagName("FTPPassword")(0).InnerText
                Catch ex As Exception

                End Try
            Next

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(destFile, True)
            outputFile.Write(result)
            outputFile.close()

            'Dim fs As New FileStream(spath + DReference & ".204", FileMode.Create, FileAccess.Write)
            'flatfilename = fs.Name
            'Dim s As New StreamWriter(fs)
            's.WriteLine(result)
            's.Close()
            Upload(destFile)
            'Return ""
        Catch ex As Exception
            Dim resmsg As String = "<SamedayManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
            resmsg = resmsg & "</SamedayManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try
        Try
            Dim resmsg As String = "<SamedayManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</SamedayManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        Catch ex As Exception
            Dim resmsg As String = "<SamedayManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</SamedayManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(tar, True)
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
            'MessageBox.Show(ex.Message, "Upload Error")
        End Try
    End Sub

    Public Sub FTPUpload(ByVal filename As String, ByVal tar As String)
        Try
            Dim fileInf As New FileInfo(filename)
            'Dim uri As String = ("ftp://" & ftpServerIP & "/") + fileInf.Name
            ' Dim uri As String = ("ftp://ftp.sameday.ca/Partship/receive/") + fileInf.Name

            Dim uri As String = (URL) + fileInf.Name
            Dim reqFTP As FtpWebRequest = Nothing

            'Partship

            ' Create FtpWebRequest object from the Uri provided 
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri((URL) + fileInf.Name)), FtpWebRequest)

            ' Provide the WebPermission Credintials 
            ' reqFTP.Credentials = New NetworkCredential(ftpUserID, ftpPassword)
            'reqFTP.Credentials = New NetworkCredential("test3", "test0205")

            '        reqFTP.Credentials = New NetworkCredential("suploads", "8pa3rob")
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
            Dim contentLen As Integer = 0

            ' Opens a file stream (System.IO.FileStream) to read the file to be uploaded 
            Dim fs As FileStream = fileInf.OpenRead()

            'Try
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
            Dim resmsg As String = "<SameDayManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Status>Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg = resmsg & "</SameDayManifestResponse>"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        Catch ex As Exception
            Dim resmsg1 As String = "<SameDayManifestResponse>" & vbCrLf
            resmsg1 = resmsg1 & "<Status>Manifest Upload Processed Successfully</Status>" & vbCrLf
            resmsg1 = resmsg1 & "</SameDayManifestResponse>"

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg1)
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
    Public Function getNumber(ByVal number As Long) As String
        Dim [rem] As Integer = 0, sum As Integer = 0, count As Integer = 0, Inum As Integer
        Try
            While number > 0
                [rem] = number Mod 10
                number = Math.Floor(number / 10)
                count += 1
                If count Mod 2 = 0 Then
                    sum += [rem]
                Else
                    Inum = [rem] * 2
                    sum += getSumNumber(Inum)
                End If
            End While
        Catch e As Exception
        End Try
        If sum Mod 10 = 0 Then
            Return "0"
        Else
            sum = (Math.Floor(sum / 10) + 1) * 10 - sum
            Return sum.ToString()
        End If

        Return ""
    End Function
    Public Function getSumNumber(ByVal SumNumber As Integer) As Integer
        Dim sum As Integer = 0
        Try
            While SumNumber > 0
                sum = (SumNumber Mod 10) + sum

                SumNumber = Math.Floor(SumNumber / 10)
            End While
        Catch e As Exception

        End Try
        Return sum
    End Function
End Class
