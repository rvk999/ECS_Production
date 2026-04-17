Imports System.Xml
Imports System.Net
Imports System.IO
Imports System.Text
Imports com.DSA
Imports com.SHA256.SHA256

Imports java.security
Imports System.Drawing
Imports System.Drawing.Imaging

Public Class SAP_FedexChinaprocess

    Dim strResponse As String = ""
    Dim strRequest As String = ""
    Dim WeightUnits As String = ""
    Dim LabelURL As String = ""
    Dim label_image_byte_code As String = ""
    Dim CompanyID As String = ""
    Dim StrprmData As String = ""
    Public Function ProcessRequest(ByVal sxml As String, ByVal tar As String) As String
        Dim strError As String = ""
        Try
            Dim url As String = ""
            Dim OrderNo As String = "", Trackingno As String = "", SerialId As String = ""
            Dim reqXML As New XmlDocument
            reqXML.LoadXml(sxml)

            Dim configXML As New XmlDocument
            configXML.LoadXml(reqXML.GetElementsByTagName("PWC")(0).OuterXml)
            reqXML.GetElementsByTagName("PWC")(0).InnerXml = ""


            strRequest = sxml
            'url = "https://cnciuat.apac.fedex.com:60443/ci/internal/remote/orderInfo"
            url = configXML.GetElementsByTagName("URL")(0).InnerText
            LabelURL = configXML.GetElementsByTagName("LabelURL")(0).InnerText
            Try
                ' StrprmData = configXML.GetElementsByTagName("PerFileData")(0).InnerText

                For x As Integer = 0 To configXML.GetElementsByTagName("PerFileData").Count - 1
                    If x = 0 Then
                        StrprmData = StrprmData & configXML.GetElementsByTagName("PerFileData")(x).InnerText
                    Else
                        StrprmData = StrprmData & vbCrLf & configXML.GetElementsByTagName("PerFileData")(x).InnerText
                    End If

                Next
            Catch ex As Exception

            End Try
            CompanyID = reqXML.GetElementsByTagName("companyCode")(0).InnerText

            sxml = reqXML.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")
            sxml = sxml.Replace("<?xml version=""1.0"" encoding=""UTF-8""?>", "")
            strRequest = sxml
            '<?xml version="1.0" encoding="UTF-8"?>
            Try

                Dim strBuilder As New StringBuilder()
                strBuilder.Append("<?xml version=""1.0"" encoding=""UTF-8""?>")
                strBuilder.Append("<RequestMessage>")
                strBuilder.Append("<MAC>")

                strBuilder.Append(DSA_encoding(SHA256(strRequest)))


                '插入DSA和SHA256加密后的MAC
                strBuilder.Append("</MAC>")
                strBuilder.Append(strRequest)
                strBuilder.Append("</RequestMessage>")

                strRequest = strBuilder.ToString()

                Try
                    Dim fso, outputFile
                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(labelpath + "CHFedEx_Request" & tar, True)
                    outputFile.Write(strRequest)
                    outputFile.close()
                Catch ex As Exception

                End Try


                Dim request As HttpWebRequest = DirectCast(WebRequest.Create(url), HttpWebRequest)
                Try
                    ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls Or SecurityProtocolType.Tls11 Or SecurityProtocolType.Tls12 Or SecurityProtocolType.Ssl3
                Catch ex As Exception

                End Try
                'Try
                '    'ServicePointManager.Expect100Continue = True
                '    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                'Catch ex As Exception

                'End Try
                ' request.Timeout = 40000
                'request.Timeout = 40000;
                'request.Proxy = New WebProxy("http://ps.setpac.ge.com/pac.pac")
                request.Method = "POST"
                request.ContentType = "text/xml"
                request.KeepAlive = True
                Dim sendData As String = strRequest
                Dim byteArray As Byte() = Encoding.UTF8.GetBytes(sendData)
                Dim dataStream As Stream = request.GetRequestStream()
                dataStream.Write(byteArray, 0, byteArray.Length)
                dataStream.Close()
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)
                dataStream = response.GetResponseStream()
                Dim reader As New StreamReader(dataStream, System.Text.Encoding.GetEncoding("utf-8"))
                Dim responseXml As String = reader.ReadToEnd()
                Dim MyXMLDocument As System.Xml.XmlDocument = Nothing
                MyXMLDocument = New System.Xml.XmlDocument()
                MyXMLDocument.LoadXml(responseXml)


                'Try
                '    Dim fso, outputFile
                '    fso = CreateObject("Scripting.FileSystemObject")
                '    outputFile = fso.CreateTextFile(labelpath + "CHFedEx_Respons" & tar, True)
                '    outputFile.Write(responseXml)
                '    outputFile.close()
                'Catch ex As Exception

                'End Try

                If MyXMLDocument.GetElementsByTagName("errCode")(0).InnerText <> "" Then
                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception
                    End Try

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(responseXml)
                    End Using
                    Return ""
                Else
                    Try
                        Trackingno = MyXMLDocument.GetElementsByTagName("trackingNumber")(0).InnerText
                        OrderNo = MyXMLDocument.GetElementsByTagName("orderNumber")(0).InnerText
                        GetLabel(OrderNo, Trackingno, CompanyID, tar)
                        Try
                            responseXml = responseXml.Replace("</MessageContent>", label_image_byte_code & "</MessageContent>")
                            'label_image_byte_code
                        Catch ex As Exception

                        End Try
                    Catch ex As Exception

                    End Try
                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception
                    End Try

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(responseXml)
                    End Using
                    Return ""


                End If


            Catch ex As Exception
                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                Catch ex1 As Exception
                End Try

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Error>" & ex.Message & "</Error>")
                End Using
                Return ""
            End Try
        Catch webExcp As System.Net.WebException
            strError = webExcp.Message
            Dim response As HttpWebResponse = webExcp.Response
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()
                strResponse = dkerror
            End Using
        Catch ex As Exception
            strResponse = "<Error>" & strError & "</Error>"
        End Try
        Try
            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
        Catch ex As Exception
        End Try

        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
            sw.Write(strResponse)
        End Using
        Return ""
    End Function
    Private Function DSA_encoding(content As String) As String 'DSA签名
        ' Dim strpripath As String = "pri_000010.pem"
        Dim strpripath As String = lookupfolder & "Shipping\ecs\pri_000010.pem"
        Try
            If StrprmData <> "" Then
                If Not File.Exists(lookupfolder & "Shipping\ecs\pri_000010.pem") Then
                    Try
                        File.Delete(lookupfolder & "Shipping\ecs\pri_000010.pem")
                    Catch ex As Exception
                    End Try
                    Try
                        'strpermd
                        Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\pri_000010.pem", True)
                            sw.WriteLine(StrprmData)
                        End Using
                        strpripath = lookupfolder & "Shipping\ecs\pri_000010.pem"
                    Catch ex As Exception

                    End Try

                Else

                    Try
                        File.Delete(lookupfolder & "Shipping\ecs\pri_000010.pem")
                        Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\pri_000010.pem", True)
                            sw.WriteLine(StrprmData)
                        End Using
                    Catch ex As Exception

                    End Try

                    strpripath = lookupfolder & "Shipping\ecs\pri_000010.pem"
                End If
            Else
                strpripath = lookupfolder & "Shipping\ecs\pri_000010.pem"
            End If
        Catch ex As Exception
            'strpripath = lookupfolder & "Shipping\ecs\pri_" & CompanyID & ".pem"
        End Try

        Dim source As Byte() = Encoding.UTF8.GetBytes(content)
        Try
            'Dim dsacontent As String = DSACoder.sign(source, DSACoder.initPublicKey(HttpContext.Current.Server.MapPath("~/Bin/pri_000010.pem")))
            Dim dsacontent As String = DSACoder.sign(source, DSACoder.initPublicKey(strpripath))
            Return dsacontent
        Catch ex As Exception
            Dim dsacontent As String = DSACoder.sign(source, DSACoder.initPublicKey("pri_000010.pem"))
            Return dsacontent
        End Try


    End Function
    'Private Function DSA_encoding(content As String) As String 'DSA签名
    '    Dim strpripath As String = "pri_000010.pem"
    '    Try
    '        If StrprmData <> "" Then
    '            If Not File.Exists("pri_000010.pem") Then
    '                Try
    '                    File.Delete("pri_000010.pem")
    '                Catch ex As Exception
    '                End Try
    '                Try
    '                    'strpermd
    '                    Using sw As New StreamWriter("pri_000010.pem", True)
    '                        sw.WriteLine(StrprmData)
    '                    End Using
    '                    strpripath = "pri_000010.pem"
    '                Catch ex As Exception

    '                End Try
    '            Else
    '                Try
    '                    File.Delete("pri_000010.pem")
    '                    Using sw As New StreamWriter("pri_000010.pem", True)
    '                        sw.WriteLine(StrprmData)
    '                    End Using
    '                Catch ex As Exception

    '                End Try
    '                strpripath = "pri_000010.pem"
    '            End If
    '        Else
    '            strpripath = "pri_000010.pem"
    '        End If
    '    Catch ex As Exception
    '        'strpripath = lookupfolder & "Shipping\ecs\pri_" & CompanyID & ".pem"
    '    End Try

    '    Dim source As Byte() = Encoding.UTF8.GetBytes(content)
    '    Try
    '        'Dim dsacontent As String = DSACoder.sign(source, DSACoder.initPublicKey(HttpContext.Current.Server.MapPath("~/Bin/pri_000010.pem")))
    '        Dim dsacontent As String = DSACoder.sign(source, DSACoder.initPublicKey(strpripath))
    '        Return dsacontent
    '    Catch ex As Exception
    '        Dim dsacontent As String = DSACoder.sign(source, DSACoder.initPublicKey("pri_000010.pem"))
    '        Return dsacontent
    '    End Try


    'End Function
    ''Private Function DSA_encoding(content As String) As String 'DSA签名
    '    Dim strpripath As String = "pri_000010.pem"
    '    Try
    '        If File.Exists("pri_000010.pem") Then
    '            Using sw As New StreamWriter(labelpath & "pri_Logs.txt", True)
    '                sw.Write("pri_000010.pem exist")
    '                sw.Close()
    '                sw.Dispose()
    '            End Using
    '        Else
    '            Using sw As New StreamWriter(labelpath & "pri_Logs.txt", True)
    '                sw.Write("pri_000010.pem not exist")
    '                sw.Close()
    '                sw.Dispose()
    '            End Using
    '            strpripath = lookupfolder & "Shipping\ecs\pri_" & CompanyID & ".pem"
    '        End If
    '    Catch ex As Exception
    '        strpripath = lookupfolder & "Shipping\ecs\pri_" & CompanyID & ".pem"
    '    End Try

    '    Dim source As Byte() = Encoding.UTF8.GetBytes(content)
    '    Try
    '        'Dim dsacontent As String = DSACoder.sign(source, DSACoder.initPublicKey(HttpContext.Current.Server.MapPath("~/Bin/pri_000010.pem")))
    '        Dim dsacontent As String = DSACoder.sign(source, DSACoder.initPublicKey(strpripath))
    '        Return dsacontent
    '    Catch ex As Exception
    '        Dim dsacontent As String = DSACoder.sign(source, DSACoder.initPublicKey("pri_000010.pem"))
    '        Return dsacontent
    '    End Try


    'End Function

    Private Function SHA256(content As String) As String     'SHA256摘要
        Dim md As java.security.MessageDigest = Nothing
        Dim strDes As String = Nothing
        Dim source As Byte() = Encoding.UTF8.GetBytes(content)    '将字符串转换为Byte[]  
        md = java.security.MessageDigest.getInstance("SHA-256")
        md.update(source)

        strDes = bytes2Hex(md.digest())    ' to HexString     
        Return strDes
    End Function
    Public Function GetLabel(ByVal OrderNo As String, ByVal TrackingNo As String, ByVal CompanyID As String, ByVal tar As String)
        Dim strError As String = ""
        Try
            Dim strreq As String = ""
            Dim url As String = ""
            Dim ImageLink As String = ""
            Dim sid As String = System.Guid.NewGuid().ToString()
            Dim requesttime As String = DateTime.Now.ToString("yyyyMMddhhmmss")

            Dim strBuilder As New StringBuilder()
            'strBuilder.Append("<?xml version=""1.0"" encoding=""UTF-8""?>")
            strBuilder.Append("<RequestMessage>")
            strBuilder.Append("<MAC>")
            strBuilder.Append(DSA_encoding(SHA256(LabelXML(sid, OrderNo, TrackingNo, requesttime, CompanyID)))) '插入DSA和SHA256加密后的MAC
            strBuilder.Append("</MAC>")
            strBuilder.Append(LabelXML(sid, OrderNo, TrackingNo, requesttime, CompanyID))
            strBuilder.Append("</RequestMessage>")

            strRequest = strBuilder.ToString()

            Try
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(labelpath & "Request_CHFedexLabel.xml", True)
                outputFile.Write(strRequest)
                outputFile.close()
            Catch ex As Exception

            End Try

            'url = "https://cnciuat.apac.fedex.com/ci/remote/orderPrint"

            Dim request As HttpWebRequest = DirectCast(WebRequest.Create(LabelURL), HttpWebRequest)

            'request.Proxy = New WebProxy("http://ps.setpac.ge.com/pac.pac")

            request.Timeout = 40000
            'request.Timeout = 40000;
            request.Method = "POST"
            request.ContentType = "text/xml"
            request.KeepAlive = True
            Dim sendData As String = strRequest
            Dim byteArray As Byte() = Encoding.UTF8.GetBytes(sendData)
            Dim dataStream As Stream = request.GetRequestStream()
            dataStream.Write(byteArray, 0, byteArray.Length)
            dataStream.Close()
            Threading.Thread.Sleep(2000)
            'Try
            '    ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls Or SecurityProtocolType.Tls11 Or SecurityProtocolType.Tls12 Or SecurityProtocolType.Ssl3
            'Catch ex As Exception

            'End Try
            ServicePointManager.Expect100Continue = True
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim response As HttpWebResponse = DirectCast(request.GetResponse(), HttpWebResponse)
            dataStream = response.GetResponseStream()
            Dim reader As New StreamReader(dataStream, System.Text.Encoding.GetEncoding("utf-8"))
            Dim responseXml As String = reader.ReadToEnd()
            Dim MyXMLDocument As System.Xml.XmlDocument = Nothing
            MyXMLDocument = New System.Xml.XmlDocument()
            MyXMLDocument.LoadXml(responseXml)


            Try
                Try
                    System.IO.File.Delete(labelpath & "Label_Response" & tar)
                Catch ex As Exception
                End Try

                Using sw As New StreamWriter(labelpath & "Label_Response" & tar, True)
                    sw.Write(responseXml)
                    sw.Close()
                    sw.Dispose()
                End Using


                'Dim fso, outputFile
                'fso = CreateObject("Scripting.FileSystemObject")
                'outputFile = fso.CreateTextFile(labelpath & "Response_CHFedexChinaLabel.xml", True)
                'outputFile.Write(responseXml)
                'outputFile.close()
            Catch ex As Exception

            End Try
            Dim lblPath As String = ""
            If MyXMLDocument.GetElementsByTagName("errCode")(0).InnerText <> "" Then

            Else
                Try
                    ImageLink = MyXMLDocument.GetElementsByTagName("downloadURL")(0).InnerText
                    lblPath = labelpath & TrackingNo & ".tif"

                    Dim Data() As Byte = GetURLDataBin(ImageLink)
                    Dim fstream As Stream = New FileStream(lblPath, FileMode.Create)
                    Dim bw As New BinaryWriter(fstream)
                    bw.Write(Data)
                    bw.Close()
                    fstream.Close()
                Catch ex As Exception

                End Try
                Try

                    'Dim bm As Bitmap = Bitmap.FromFile(lblPath)
                    'lblPath = lblPath.Replace(".tif", ".gif")
                    'bm.Save(lblPath, ImageFormat.Gif)
                    'bm.Dispose()
                    Try
                        ConvertTiffToJpeg(lblPath)
                    Catch ex As Exception

                    End Try
                Catch ex As Exception

                End Try
            End If

        Catch webExcp As System.Net.WebException
            strError = webExcp.Message
            Dim response As HttpWebResponse = webExcp.Response
            Try
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim dkerror As String = dkStream.ReadToEnd()
                    Using sw As New StreamWriter(labelpath & "Label_ErrorResponse" & tar, True)
                        sw.Write("<Error>" & dkerror & "</Error>")
                        sw.Close()
                        sw.Dispose()
                    End Using
                End Using
            Catch ex As Exception
                Using sw As New StreamWriter(labelpath & "Label_ErrorResponse" & tar, True)
                    sw.Write("<Error>" & strError & "</Error>")
                    sw.Close()
                    sw.Dispose()
                End Using
            End Try

        Catch ex As Exception
            Using sw As New StreamWriter(labelpath & "Label_ErrorResponse" & tar, True)
                sw.Write("<Error>" & strError & "</Error>")
                sw.Close()
                sw.Dispose()
            End Using

        End Try

        Return strResponse
    End Function
    Public Function LabelXML(SID As String, orderNo As String, trackingno As String, requesttime As String, CompanyID As String) As String
        '要发送的XML 
        Dim strBuilder As New StringBuilder()
        strBuilder.Append("<MessageContent>")
        strBuilder.Append((Convert.ToString("<serialId>") & SID) + "</serialId>")
        strBuilder.Append("<companyCode>" + CompanyID + "</companyCode>")
        strBuilder.Append("<functionCode>OrderPrint</functionCode>")
        strBuilder.Append((Convert.ToString("<requestTime>") & requesttime) + "</requestTime>")
        strBuilder.Append("<requestContent>")
        strBuilder.Append("<orderInfo>")
        strBuilder.Append((Convert.ToString("<orderNumber>") & orderNo) + "</orderNumber>")
        strBuilder.Append((Convert.ToString("<trackingNumber>") & trackingno) + "</trackingNumber>")
        strBuilder.Append("</orderInfo>")
        strBuilder.Append("</requestContent>")
        strBuilder.Append("</MessageContent>")
        Return strBuilder.ToString()
    End Function
    Public Function GetURLDataBin(ByVal URL As String,
     Optional ByRef UserName As String = "",
     Optional ByRef Password As String = "") As Byte()
        Dim Req As HttpWebRequest
        Dim SourceStream As System.IO.Stream
        Dim Response As HttpWebResponse
        Dim TempStream As New MemoryStream
        Try
            'create a web request to the URL   
            Req = HttpWebRequest.Create(URL)

            If Len(UserName) > 0 Then
                Req.Credentials = New NetworkCredential(UserName, Password)
            End If

            'get a response from web site   
            Response = Req.GetResponse()

            'Source stream with requested document   
            SourceStream = Response.GetResponseStream()

            Dim Buffer(4096) As Byte, BlockSize As Integer

            'Memory stream to store data   

            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0

            'return the document binary data   
            Return TempStream.ToArray()
        Catch ex As Exception
        Finally
        End Try
        Return TempStream.ToArray()
    End Function
    Public Function ConvertTiffToJpeg(fileName As String)
        Dim intExtra As Integer = 2
        Using imageFile As Image = Image.FromFile(fileName)
            Dim frameDimensions As New FrameDimension(imageFile.FrameDimensionsList(0))

            ' Gets the number of pages from the tiff image (if multipage) 
            Dim frameNum As Integer = imageFile.GetFrameCount(frameDimensions)
            Dim jpegPaths As String() = New String(frameNum - 1) {}
            'If extraLabel = "NO" Then
            '    intExtra = 2
            'Else
            '    intExtra = 0
            'End If
            For frame As Integer = 0 To (frameNum - 1) - 0
                ' Selects one frame at a time and save as jpeg. 
                imageFile.SelectActiveFrame(frameDimensions, frame)
                Using bmp As New Bitmap(imageFile)
                    jpegPaths(frame) = fileName.Replace(".tif", "_" & frame & ".gif")
                    bmp.Save(jpegPaths(frame), ImageFormat.Jpeg)
                End Using
                Try
                    printstr = jpegPaths(frame)
                    carrier = "IVAG"
                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0


                    Try
                        If globalprinter <> "" Then
                            PrintDocument2.PrinterSettings.PrinterName = globalprinter
                        Else
                            'PrintDocument2.PrinterSettings.PrinterName = sPrinterID
                        End If
                    Catch ex As Exception

                    End Try
                    PrintDocument2.Print()
                Catch ex As Exception
                    'addquery("PRINTERID Exception ...........")
                End Try

            Next

        End Using
        Return ""
    End Function
End Class
