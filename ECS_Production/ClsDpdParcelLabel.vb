Imports System.IO
Imports System.Net
Imports System.Security.Cryptography.X509Certificates
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.Windows.Forms
Imports System.Net.Mail
Imports System.Diagnostics

Public Class ClsDpdParcelLabel
    Dim xmlDoc As New XmlDocument()
    Public proxyurl As String = ""
    Public portno As Integer = 0
    'Dim xmlPdfData As New XmlDocument()
    Public globalprinter As String
    Public printername As String
    Public strpdfname As String

    Public Sub getAuthenticate()
        Dim outputStream As Stream = Nothing
        Dim reader As StreamReader = Nothing
        Dim response__1 As WebResponse = Nothing
        Try


            Dim strxml As String = "<soapenv:Envelope xmlns:soapenv='http://schemas.xmlsoap.org/soap/envelope/' xmlns:ns='http://dpd.com/common/service/LoginService/1.0'>"
            strxml = strxml & "<soapenv:Header/>"
            strxml = strxml & "<soapenv:Body>"
            strxml = strxml & "<ns:getAuth>"
            '<!--Optional:-->
            strxml = strxml & "<poUserInfo>"
            strxml = strxml & "<allowedToSeeAddressesOfSubusers>false</allowedToSeeAddressesOfSubusers>"
            strxml = strxml & "<allowedToSeeOrdersOfSubusers>false</allowedToSeeOrdersOfSubusers>"
            '<!--Optional:-->
            '<CLIENT_ID>?</CLIENT_ID>
            '<!--Optional:-->
            strxml = strxml & "<CUSTOMER_UID>tadis174</CUSTOMER_UID>"

            strxml = strxml & "<DELIS_USER_ID>tadis174</DELIS_USER_ID>"

            strxml = strxml & "<messageLanguage>de_DE</messageLanguage>"

            strxml = strxml & "<password>r27770e</password>"
            strxml = strxml & "</poUserInfo>"
            strxml = strxml & "</ns:getAuth>"
            strxml = strxml & "</soapenv:Body>"
            strxml = strxml & "</soapenv:Envelope>"
           

            Dim request As HttpWebRequest = DirectCast(WebRequest.Create("https://public-ws.dpd.com/services/LoginService/V1_0/"), HttpWebRequest)
            request.PreAuthenticate = True


            Dim ercotCert As X509Certificate = X509Certificate.CreateFromCertFile(System.Windows.Forms.Application.StartupPath & "\public-ws.dpd.com.cer")
            request.ClientCertificates.Clear()
            request.ClientCertificates.Add(ercotCert)
            request.Credentials = New NetworkCredential("services", "public")
            ServicePointManager.ServerCertificateValidationCallback = New System.Net.Security.RemoteCertificateValidationCallback(AddressOf customValidation)
            Try

                If Not proxyurl.ToUpper <> "NIL" And portno <> 0 Then
                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Proxy identified and assigning proxy to Https Request")
                        objWriter.Close()
                    Catch ex As Exception
                    End Try

                    Dim pry As New System.Net.WebProxy(proxyurl, portno)
                    pry.Credentials = CredentialCache.DefaultCredentials
                    pry.BypassProxyOnLocal = True
                    WebRequest.DefaultWebProxy = pry
                    request.Proxy = pry
                End If

            Catch ex As Exception

            End Try


            request.Method = "POST"
            request.ContentType = "text/xml;charset=""iso-8859-1"""
            request.ContentLength = strxml.Length

            Dim writer As New StreamWriter(request.GetRequestStream(), System.Text.Encoding.Default)
            writer.Write(strxml)
            writer.Close()

            response__1 = request.GetResponse()

            outputStream = response__1.GetResponseStream()

            reader = New StreamReader(outputStream)

            Dim str As String = ""
            str = vbCrLf & reader.ReadToEnd().ToString()

            MsgBox(str)
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

    End Sub
    Public Sub getParcelLable100(ByVal xmlfile As String, ByVal tar As String)
        Dim outputStream As Stream = Nothing
        Dim reader As StreamReader = Nothing
        Dim response__1 As WebResponse = Nothing




        Try
            Dim text As String = ""
            Try
                Dim filstream As New IO.FileStream(lookupfolder & "shipping\ecs\request\" & tar, FileMode.Open)
                Dim bufstream As New IO.BufferedStream(filstream)      'read from FILE
                Dim encodingString As String
                Dim _detectedEncoding As Encoding
                _detectedEncoding = Encoding.GetEncoding("iso-8859-1")
                filstream.Seek(0, SeekOrigin.Begin)
                Dim stream_reader As IO.StreamReader = Nothing
                Try
                    stream_reader = New IO.StreamReader(filstream, _detectedEncoding, True)
                Catch ex As Exception
                Finally
                    proxyurl = stream_reader.ReadLine
                    Try
                        portno = CInt(stream_reader.ReadLine)
                    Catch ex As Exception
                    End Try
                    printername = stream_reader.ReadLine
                    encodingString = stream_reader.ReadToEnd
                    stream_reader.Close()
                End Try
                text = encodingString

            Catch ex As Exception
                text = xmlfile.ToString()
            End Try

            Dim request As HttpWebRequest = DirectCast(WebRequest.Create("http://dpd.com/common/service/ParcelLabelService/1.0/getStandardParcelLabelPdf"), HttpWebRequest)
            ' Dim request As HttpWebRequest = DirectCast(WebRequest.Create("https://public-ws.dpd.com/stage/services/ParcelLabelService/V1_0/"), HttpWebRequest)
            request.PreAuthenticate = True

            'Dim ercotCert As X509Certificate = X509Certificate.CreateFromCertFile(System.Windows.Forms.Application.StartupPath & "\dpd.cer")
            Dim ercotCert As X509Certificate = X509Certificate.CreateFromCertFile(System.Windows.Forms.Application.StartupPath & "\public-ws.dpd.com.cer")
            request.ClientCertificates.Clear()
            request.ClientCertificates.Add(ercotCert)
            request.Credentials = New NetworkCredential("services", "public")
            ServicePointManager.ServerCertificateValidationCallback = New System.Net.Security.RemoteCertificateValidationCallback(AddressOf customValidation)
            Try

                If proxyurl.ToUpper <> "NIL" Then
                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Proxy identified and assigning proxy to Https Request")
                        objWriter.Close()
                    Catch ex As Exception
                    End Try

                    Dim pry As New System.Net.WebProxy(proxyurl, portno)
                    pry.Credentials = CredentialCache.DefaultCredentials
                    pry.BypassProxyOnLocal = True
                    WebRequest.DefaultWebProxy = pry
                    request.Proxy = pry
                End If

            Catch ex As Exception

            End Try


            request.Method = "POST"
            request.ContentType = "text/xml;charset=""iso-8859-1"""
            request.ContentLength = text.Length

            Dim writer As New StreamWriter(request.GetRequestStream(), System.Text.Encoding.Default)
            writer.Write(text)
            writer.Close()
            response__1 = request.GetResponse()
            outputStream = response__1.GetResponseStream()
            reader = New StreamReader(outputStream)
            Dim str As String = ""
            str = "<?xml version='1.0' encoding='ISO 8859-1' ?>" & vbCrLf & reader.ReadToEnd().ToString()

            xmlDoc.LoadXml(str)

            Dim xmlNode1 As XmlNodeList = xmlDoc.GetElementsByTagName("pdfData")
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Read PDF Data from response")
                objWriter.Close()
            Catch ex As Exception
            End Try
            str = xmlNode1(0).InnerText

            Dim xmlNode2 As XmlNodeList = xmlDoc.GetElementsByTagName("PARCELNO")
            Dim strPARCELNO As String
            strPARCELNO = xmlNode2(0).InnerText
            Dim strpath As String = lookupfolder & "shipping\" & strPARCELNO & ".pdf"

            Dim base64byte As Byte() = Convert.FromBase64String(str.Trim)
            Dim obj As FileStream = File.Create(strpath)
            obj.Write(base64byte, 0, base64byte.Length)
            obj.Close()

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  PDF file saved")
                objWriter.Close()
            Catch ex As Exception
            End Try

            Try
                strpdfname = strpath

                printlabel()
            Catch ex As Exception

            End Try

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  send to printer and preparing response file")
                objWriter.Close()
            Catch ex As Exception
            End Try




            Try
                Dim resmsg As String = "<DPDParcelLabelResponse>" & vbCrLf
                resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf

                For i As Integer = 0 To xmlDoc.GetElementsByTagName("PARCELNO").Count - 1
                    resmsg = resmsg & "<ParcelNumber>" & xmlDoc.GetElementsByTagName("PARCELNO")(i).InnerText & "</ParcelNumber>" & vbCrLf
                Next
                ' resmsg = resmsg & "<ParcelNumber>" & strPARCELNO & "</ParcelNumber>" & vbCrLf
                resmsg = resmsg & "</DPDParcelLabelResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Response file created for SAP")
                    objWriter.Close()
                Catch ex As Exception
                End Try
            Catch ex As Exception

            End Try
            ' This is where it ends up, with Status="ProtocolError"
            'Catch ex As Exception

        Catch e As WebException
            '    ' Never gets in here
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  got exception " & e.Message)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  got exception " & e.InnerException.Message)
                objWriter.Close()
            Catch ex As Exception
            End Try
            Dim resmsg As String = "<DPDParcelLabelResponse>" & vbCrLf
            resmsg = resmsg & "<Error>" & e.Message & "</Error>" & vbCrLf
            resmsg = resmsg & "<Status></Status>" & vbCrLf
            resmsg = resmsg & "</DPDParcelLabelResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()

        Catch soapE As System.Web.Services.Protocols.SoapException
            '    ' Never gets in here

            Dim resmsg As String = "<DPDParcelLabelResponse>" & vbCrLf
            resmsg = resmsg & "<Error>" & soapE.Message & "</Error>" & vbCrLf
            resmsg = resmsg & "<Status></Status>" & vbCrLf
            resmsg = resmsg & "</DPDParcelLabelResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()

        Catch e As Exception

            Dim resmsg As String = "<DPDParcelLabelResponse>" & vbCrLf
            resmsg = resmsg & "<Error>" & e.Message & "</Error>" & vbCrLf
            resmsg = resmsg & "<Status></Status>" & vbCrLf
            resmsg = resmsg & "</DPDParcelLabelResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()

        Finally
            If outputStream IsNot Nothing Then
                outputStream.Close()
            End If
            If reader IsNot Nothing Then
                reader.Close()
            End If
            If response__1 IsNot Nothing Then
                response__1.Close()
            End If
        End Try
    End Sub
    Public Sub getParcelLable(ByVal xmlfile As String, ByVal tar As String)
        Dim outputStream As Stream = Nothing
        Dim reader As StreamReader = Nothing
        Dim response__1 As WebResponse = Nothing

        ''  getAuthenticate()


        'getParcelLable100(xmlfile, tar)


        Try
            Dim text As String = ""
            Try
                Dim filstream As New IO.FileStream(lookupfolder & "shipping\ecs\request\" & tar, FileMode.Open)
                'read from file
                Dim bufstream As New IO.BufferedStream(filstream)      'read from FILE
                Dim encodingString As String
                Dim _detectedEncoding As Encoding
                _detectedEncoding = Encoding.GetEncoding("iso-8859-1")
                filstream.Seek(0, SeekOrigin.Begin)
                Dim stream_reader As IO.StreamReader = Nothing
                Try
                    stream_reader = New IO.StreamReader(filstream, _detectedEncoding, True)
                Catch ex As Exception
                    'do something
                Finally
                    proxyurl = stream_reader.ReadLine
                    Try
                        portno = CInt(stream_reader.ReadLine)
                    Catch ex As Exception
                    End Try
                    printername = stream_reader.ReadLine
                    encodingString = stream_reader.ReadToEnd
                    stream_reader.Close()
                    ' clean up
                End Try

                '&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&                                    

                text = encodingString
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Read ship request XML")
                    objWriter.Close()
                Catch ex As Exception
                End Try

            Catch ex As Exception
                text = xmlfile.ToString()
                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Read ship request XML from exception")
                    objWriter.Close()
                Catch ex1 As Exception
                End Try
            End Try

            Dim request As HttpWebRequest = DirectCast(WebRequest.Create("https://public-ws.dpd.com/services/ParcelLabelService/V1_0/"), HttpWebRequest)

            request.PreAuthenticate = True


            Dim ercotCert As X509Certificate = Nothing

            Try

                If System.IO.File.Exists(lookupfolder & "shipping\ecs\dpd_cer.cer") Then
                    ercotCert = X509Certificate.CreateFromCertFile(lookupfolder & "shipping\ecs\dpd_cer.cer")
                Else
                    ercotCert = X509Certificate.CreateFromCertFile(System.Windows.Forms.Application.StartupPath & "\dpd_cer.cer")
                End If

            Catch ex As Exception
                ercotCert = X509Certificate.CreateFromCertFile(System.Windows.Forms.Application.StartupPath & "\public-ws.dpd.com.cer")
            End Try

            request.ClientCertificates.Clear()
            request.ClientCertificates.Add(ercotCert)
            request.Credentials = New NetworkCredential("services", "public")
            ServicePointManager.ServerCertificateValidationCallback = New System.Net.Security.RemoteCertificateValidationCallback(AddressOf customValidation)
            Try

                If proxyurl.ToUpper <> "NIL" Then
                    Try
                        Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Proxy identified and assigning proxy to Https Request")
                        objWriter.Close()
                    Catch ex As Exception
                    End Try

                    Dim pry As New System.Net.WebProxy(proxyurl, portno)
                    pry.Credentials = CredentialCache.DefaultCredentials
                    pry.BypassProxyOnLocal = True
                    WebRequest.DefaultWebProxy = pry
                    request.Proxy = pry
                End If

            Catch ex As Exception

            End Try


            request.Method = "POST"
            request.ContentType = "text/xml;charset=""iso-8859-1"""
            '' request.ContentType = "text/xml"
            '  request.ContentType = "text/xml;charset=""iso-8859-1"""
            request.ContentLength = text.Length

            Dim writer As New StreamWriter(request.GetRequestStream(), System.Text.Encoding.Default)
            writer.Write(text)
            writer.Close()
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Request Stream Writer completed and send request")
                objWriter.Close()
            Catch ex As Exception
            End Try
            response__1 = request.GetResponse()
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Got Response")
                objWriter.Close()
            Catch ex As Exception
            End Try
            outputStream = response__1.GetResponseStream()
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Response Stream Reading completed")
                objWriter.Close()
            Catch ex As Exception
            End Try
            reader = New StreamReader(outputStream)
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Received Response XML")
                objWriter.Close()
            Catch ex As Exception
            End Try
            Dim str As String = ""
            str = "<?xml version='1.0' encoding='ISO 8859-1' ?>" & vbCrLf & reader.ReadToEnd().ToString()

            xmlDoc.LoadXml(str)

            Dim xmlNode1 As XmlNodeList = xmlDoc.GetElementsByTagName("pdfData")
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Read PDF Data from response")
                objWriter.Close()
            Catch ex As Exception
            End Try
            str = xmlNode1(0).InnerText

            Dim xmlNode2 As XmlNodeList = xmlDoc.GetElementsByTagName("PARCELNO")
            Dim strPARCELNO As String
            strPARCELNO = xmlNode2(0).InnerText
            Dim strpath As String = lookupfolder & "shipping\" & strPARCELNO & ".pdf"

            Dim base64byte As Byte() = Convert.FromBase64String(str.Trim)
            Dim obj As FileStream = File.Create(strpath)
            obj.Write(base64byte, 0, base64byte.Length)
            obj.Close()

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  PDF file saved")
                objWriter.Close()
            Catch ex As Exception
            End Try

            Try
                strpdfname = strpath

                printlabel()
            Catch ex As Exception

            End Try

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  send to printer and preparing response file")
                objWriter.Close()
            Catch ex As Exception
            End Try




            Try
                Dim resmsg As String = "<DPDParcelLabelResponse>" & vbCrLf
                resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf

                For i As Integer = 0 To xmlDoc.GetElementsByTagName("PARCELNO").Count - 1
                    resmsg = resmsg & "<ParcelNumber>" & xmlDoc.GetElementsByTagName("PARCELNO")(i).InnerText & "</ParcelNumber>" & vbCrLf
                Next
                ' resmsg = resmsg & "<ParcelNumber>" & strPARCELNO & "</ParcelNumber>" & vbCrLf
                resmsg = resmsg & "</DPDParcelLabelResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()

                Try
                    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  Response file created for SAP")
                    objWriter.Close()
                Catch ex As Exception
                End Try
            Catch ex As Exception

            End Try
            ' This is where it ends up, with Status="ProtocolError"
            'Catch ex As Exception

        Catch e As WebException


            Dim objHTTPRes As HttpWebResponse = e.Response


            Dim ReceiveStream As Stream = objHTTPRes.GetResponseStream()
            Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
            Dim readStream As StreamReader = New StreamReader(ReceiveStream)
            Dim Result As String = readStream.ReadToEnd()
            Try
                Dim objXML As New XmlDocument
                objXML.Load(Result)
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(objXML.OuterXml)
                End Using
            Catch ex As Exception

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(Result)
                End Using
            End Try

            '    ' Never gets in here
            'Try
            '    Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  got exception " & e.Message)
            '    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  -- File Found :  got exception " & e.InnerException.Message)
            '    objWriter.Close()
            'Catch ex As Exception
            'End Try
            '    Dim resmsg As String = "<DPDParcelLabelResponse>" & vbCrLf
            '    resmsg = resmsg & "<Error>" & e.Message & "</Error>" & vbCrLf
            '    resmsg = resmsg & "<Status></Status>" & vbCrLf
            '    resmsg = resmsg & "</DPDParcelLabelResponse>"

            '    Dim fso, outputFile


            '    fso = CreateObject("Scripting.FileSystemObject")
            '    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            '    outputFile.Write(resmsg)
            '    outputFile.close()

        Catch soapE As System.Web.Services.Protocols.SoapException
            '    ' Never gets in here

            Dim resmsg As String = "<DPDParcelLabelResponse>" & vbCrLf
            resmsg = resmsg & "<Error>" & soapE.Message & "</Error>" & vbCrLf
            resmsg = resmsg & "<Status></Status>" & vbCrLf
            resmsg = resmsg & "</DPDParcelLabelResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()

        Catch e As Exception

            Dim resmsg As String = "<DPDParcelLabelResponse>" & vbCrLf
            resmsg = resmsg & "<Error>" & e.Message & "</Error>" & vbCrLf
            resmsg = resmsg & "<Status></Status>" & vbCrLf
            resmsg = resmsg & "</DPDParcelLabelResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()

        Finally
            If outputStream IsNot Nothing Then
                outputStream.Close()
            End If
            If reader IsNot Nothing Then
                reader.Close()
            End If
            If response__1 IsNot Nothing Then
                response__1.Close()
            End If
        End Try
    End Sub
    Public Sub printlabel()
        Try


            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & globalprinter & """")
        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub


    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Dim starter As New ProcessStartInfo(executable, arguments)
        starter.CreateNoWindow = True
        starter.RedirectStandardOutput = True
        starter.UseShellExecute = False
        Dim process As New Process()
        process.StartInfo = starter
        process.Start()

        System.Threading.Thread.Sleep(5000)
        Try
            process.Kill()
        Catch ex As Exception

        End Try
        'Dim buffer As New StringBuilder()
        'Using reader As StreamReader = process.StandardOutput
        '    Dim line As String = reader.ReadLine()
        '    While line IsNot Nothing
        '        buffer.Append(line)
        '        buffer.Append(Environment.NewLine)
        '        line = reader.ReadLine()
        '        Thread.Sleep(100)
        '    End While


        'End Using



    End Sub
    Private Shared Function customValidation(ByVal sender As Object, ByVal cert As X509Certificate, ByVal chain As X509Chain, ByVal [error] As System.Net.Security.SslPolicyErrors) As Boolean
        Return True
    End Function
End Class
