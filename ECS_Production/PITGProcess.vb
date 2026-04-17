Imports System.IO
Imports System.Text
Imports System.net
Imports System.Xml
Imports System.Drawing.Printing
Imports ECS_Production.pitthio
Public Class PITGProcess

    Dim printerid As String
    Dim proxyurl As String = ""
    Dim portno As String = ""
    Dim prinstr As String
    Dim url As String = "http://www.pittohio.com/ground/sse/default.asmx"
    Dim transactionid As String = ""
    Dim account As String = ""
    Dim pwd As String = ""
    Dim transflag As Integer = 0
    Public Function processVoidShipment(ByVal sxml As String, ByVal tar As String)
        Try



            Dim requestxml As New Xml.XmlDocument
            requestxml.LoadXml(sxml)



            Dim service As New PaceJet
            Dim i As Integer = service.VoidPackage(requestxml.GetElementsByTagName("TransactionID")(0).InnerText, requestxml.GetElementsByTagName("TrackingNumber")(0).InnerText)

            Dim resmsg As String = "<PITGVoidResponse>" & vbCrLf
            resmsg = resmsg & "<Status>" & i & "</Status>" & vbCrLf
            resmsg = resmsg & "</PITGVoidResponse>"


            'VoidPackageResult

            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()


            Return ""

            Try
                proxyurl = requestxml.GetElementsByTagName("ProxyUrl")(0).InnerText

                sxml = sxml.Replace("<ProxyUrl>" & proxyurl & "</ProxyUrl>", "")
            Catch ex As Exception
            End Try

            Try
                portno = requestxml.GetElementsByTagName("PortNo")(0).InnerText
                sxml = sxml.Replace("<PortNo>" & portno & "</PortNo>", "")
            Catch ex As Exception
            End Try
            Try
                url = requestxml.GetElementsByTagName("Url")(0).InnerText
                sxml = sxml.Replace("<Url>" & url & "</Url>", "")
            Catch ex As Exception
            End Try

            Dim myRequestFDX As HttpWebRequest
            myRequestFDX = CType(HttpWebRequest.Create(url), HttpWebRequest)
            Try
                If proxyurl <> "" Then
                    Dim pno As Integer = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyurl, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    myRequestFDX.Proxy = pry
                End If
            Catch ex As Exception
            End Try


            myRequestFDX.AllowAutoRedirect = False
            myRequestFDX.Method = "POST"
            myRequestFDX.ContentType = "text/xml"

            'Create post stream
            Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
            RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

            RequestStreamFDX.Close()
            'Send request and get response
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)
                If myResponseFDX.StatusCode = HttpStatusCode.OK Then
                    'Get the stream.
                    Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
                    'Read the result
                    Dim Result As String = readStream.ReadToEnd()
                    Dim xmldoc As New Xml.XmlDocument
                    xmldoc.LoadXml(Result)


                    Dim resmsg1 As String = "<PITGVoidResponse>" & vbCrLf
                    resmsg1 = resmsg1 & "<Status>" & xmldoc.GetElementsByTagName("VoidPackageResult")(0).InnerText & "</Status>" & vbCrLf
                    resmsg1 = resmsg1 & "</PITGVoidResponse>"


                    'VoidPackageResult

                    Dim fso1, outputFile1


                    fso1 = CreateObject("Scripting.FileSystemObject")
                    outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile1.Write(resmsg1)
                    outputFile1.close()

                End If
            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function processShipment(ByVal sxml As String, ByVal tar As String)
        Dim additonalnote As String = ""
        Dim requestxml As New Xml.XmlDocument
        requestxml.LoadXml(sxml)
        Try
            printerid = requestxml.GetElementsByTagName("PrinterID")(0).InnerText
        Catch ex As Exception
        End Try

        Try
            proxyurl = requestxml.GetElementsByTagName("ProxyUrl")(0).InnerText
        Catch ex As Exception
        End Try

        Try
            portno = requestxml.GetElementsByTagName("PortNo")(0).InnerText
        Catch ex As Exception
        End Try
        Try
            url = requestxml.GetElementsByTagName("Url")(0).InnerText
        Catch ex As Exception
        End Try

        Try
            account = requestxml.GetElementsByTagName("Account")(0).InnerText
        Catch ex As Exception
        End Try

        Try
            pwd = requestxml.GetElementsByTagName("Key")(0).InnerText
        Catch ex As Exception
        End Try

        Try
            additonalnote = requestxml.GetElementsByTagName("AdditionalNote")(0).InnerText
            additonalnote = "^FO10,940^A0N,21,36^FD" & additonalnote & "^FS" & vbCrLf & "^XZ"
        Catch ex As Exception

        End Try
        Try




            If requestxml.GetElementsByTagName("TransactionID")(0).InnerText.Trim = "" Then
                transactionid = getTransactionID()
                transflag = 1
                sxml = sxml.Replace("<TransactionID></TransactionID>", "<TransactionID>" & transactionid & "</TransactionID>")
            End If
        Catch ex As Exception

        End Try
        ' 


        Dim myRequestFDX As HttpWebRequest
        myRequestFDX = CType(HttpWebRequest.Create(url), HttpWebRequest)
        Try
            If proxyurl <> "" Then
                Dim pno As Integer = Val(portno)
                Dim pry As New System.Net.WebProxy(proxyurl, pno)
                pry.BypassProxyOnLocal = True
                pry.Credentials = CredentialCache.DefaultCredentials
                WebRequest.DefaultWebProxy = pry
                myRequestFDX.Proxy = pry
            End If
        Catch ex As Exception
        End Try


        myRequestFDX.AllowAutoRedirect = False
        myRequestFDX.Method = "POST"
        myRequestFDX.ContentType = "text/xml"

        'Create post stream
        Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
        Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
        RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

        RequestStreamFDX.Close()
        'Send request and get response
        Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)
            If myResponseFDX.StatusCode = HttpStatusCode.OK Then
                'Get the stream.
                Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
                'Read the result
                Dim Result As String = readStream.ReadToEnd()
                Dim xmldoc As New Xml.XmlDocument
                xmldoc.LoadXml(Result)

                Try
                    Dim sw As New StreamWriter(lookupfolder & "shipping\xml\" & tar, True)
                    sw.Write(Result)
                    sw.Close()
                Catch ex As Exception
                End Try

                Try
                    If xmldoc.GetElementsByTagName("Error").Count > 0 Then

                        Dim resmsg As String = "<PITGResponse>" & vbCrLf
                        resmsg = resmsg & "<Error>" & xmldoc.GetElementsByTagName("Error")(0).InnerText & "</Error>" & vbCrLf
                        resmsg = resmsg & "</PITGResponse>"

                        Dim fso, outputFile


                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(resmsg)
                        outputFile.close()

                        Return ""
                    End If
                Catch ex As Exception

                End Try

                Try
                    Dim ress = xmldoc.GetElementsByTagName("SubmitPackageResult")(0).InnerText

                    Dim sresult As New Xml.XmlDocument
                    sresult.LoadXml(ress)
                    If sresult.GetElementsByTagName("TrackingNumber").Count > 0 Then


                        Dim labelimage As String = sresult.GetElementsByTagName("ZPL")(0).InnerText

                        Dim trackingnumber As String = sresult.GetElementsByTagName("TrackingNumber")(0).InnerText
                        Dim freight As String = sresult.GetElementsByTagName("TotalCharges")(0).InnerText
                        'Me.TXTTRACK.Text = sresult.GetElementsByTagName("TrackingNumber")(0).InnerText
                        'Me.txtfreight.Text = sresult.GetElementsByTagName("TotalCharges")(0).InnerText
                        '*********************************************************************
                        Dim resmsg As String = "<PITGResponse>" & vbCrLf
                        resmsg = resmsg & "<TrackingNumber>" & trackingnumber & "</TrackingNumber>" & vbCrLf
                        resmsg = resmsg & "<Freight>" & freight & "</Freight>" & vbCrLf
                        If transflag = 1 Then
                            resmsg = resmsg & "<TransactionID>" & transactionid & "</TransactionID>" & vbCrLf
                        End If
                        resmsg = resmsg & "</PITGResponse>"

                        Dim fso, outputFile


                        fso = CreateObject("Scripting.FileSystemObject")
                        outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                        outputFile.Write(resmsg)
                        outputFile.close()
                        '***********************************************************************************
                        Try
                            Dim s As String = System.Text.Encoding.ASCII.GetString(Convert.FromBase64String(labelimage))
                            Try
                                If additonalnote <> "" Then
                                    s = s.Replace("^XZ", additonalnote)
                                End If

                            Catch ex As Exception
                            End Try

                            Dim printstr As String = lookupfolder & "shipping\" & trackingnumber & ".txt"
                            Dim oWrite As System.IO.StreamWriter
                            oWrite = File.CreateText(printstr)
                            oWrite.Write(s)
                            oWrite.Dispose()


                            Dim sIPAdd As String = GetIP_by_Printer(printerid)

                            If Not sIPAdd Is Nothing Then
                                printerid = "\\" & sIPAdd & "\" & printerid
                            End If


                            Shell("cmd.exe /k copy " & printstr & " """ & printerid & """", AppWinStyle.NormalFocus, True, 1000)

                            System.Threading.Thread.Sleep(2000)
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
                        Catch ex As Exception

                        End Try





                    End If
                Catch ex As Exception
                End Try








                '    closeTransaction()


            End If
        Catch ex As Exception
            '  MsgBox(ex.Message)
        End Try

        Return ""
    End Function
    Public Function ProcessENDOfDay(ByVal sxml As String, ByVal tar As String)
        Try

            Dim requestxml As New Xml.XmlDocument
            requestxml.LoadXml(sxml)
            Try
                printerid = requestxml.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                proxyurl = requestxml.GetElementsByTagName("ProxyUrl")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                portno = requestxml.GetElementsByTagName("PortNo")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                url = requestxml.GetElementsByTagName("Url")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                account = requestxml.GetElementsByTagName("Account")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                pwd = requestxml.GetElementsByTagName("Key")(0).InnerText
            Catch ex As Exception
            End Try
            ' 


            Dim str As String = "<?xml version='1.0' encoding='utf-16'?>"
            str = str & "<soap:Envelope xmlns:soap='http://schemas.xmlsoap.org/soap/envelope/' xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema'>"
            str = str & "<soap:Body>"
            str = str & "<CloseTransaction xmlns='http://www.pittohio.com/ground/sse'>"
            str = str & "<TransactionID>" & requestxml.GetElementsByTagName("TransactionID")(0).InnerText & "</TransactionID>"
            str = str & "</CloseTransaction>"
            str = str & "</soap:Body>"
            str = str & "</soap:Envelope>"

            Dim myRequestFDX As HttpWebRequest
            myRequestFDX = CType(HttpWebRequest.Create(url), HttpWebRequest)
            Try
                If proxyurl <> "" Then
                    Dim pno As Integer = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyurl, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    myRequestFDX.Proxy = pry
                End If
            Catch ex As Exception
            End Try


            myRequestFDX.AllowAutoRedirect = False
            myRequestFDX.Method = "POST"
            myRequestFDX.ContentType = "text/xml"

            Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(str)
            RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

            RequestStreamFDX.Close()
            'Send request and get response
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)
                If myResponseFDX.StatusCode = HttpStatusCode.OK Then
                    'Get the stream.
                    Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
                    'Read the result
                    Dim Result As String = readStream.ReadToEnd()
                    Dim xmldoc As New Xml.XmlDocument
                    xmldoc.LoadXml(Result)



                    Try
                        If xmldoc.GetElementsByTagName("Error").Count > 0 Then

                            Dim resmsg As String = "<PITGEODResponse>" & vbCrLf
                            resmsg = resmsg & "<Error>" & xmldoc.GetElementsByTagName("Error")(0).InnerText & "</Error>" & vbCrLf
                            resmsg = resmsg & "</PITGEODResponse>"

                            Dim fso, outputFile


                            fso = CreateObject("Scripting.FileSystemObject")
                            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile.Write(resmsg)
                            outputFile.close()

                            Return ""
                        End If
                    Catch ex As Exception

                    End Try



                    Dim closetrans As String = xmldoc.GetElementsByTagName("CloseTransactionResult")(0).InnerText
                    Dim txml As New XmlDocument
                    txml.LoadXml(closetrans)

                    Dim closereport As String = txml.GetElementsByTagName("ZPL")(0).InnerText
                    Dim s As String = System.Text.Encoding.ASCII.GetString(Convert.FromBase64String(closereport))
                    Dim printstr As String = lookupfolder & "shipping\EOD" & requestxml.GetElementsByTagName("TransactionID")(0).InnerText & ".txt"
                    Dim oWrite As System.IO.StreamWriter
                    oWrite = File.CreateText(printstr)
                    oWrite.Write(s)
                    oWrite.Dispose()


                    Dim sIPAdd As String = GetIP_by_Printer(printerid)

                    If Not sIPAdd Is Nothing Then
                        printerid = "\\" & sIPAdd & "\" & printerid
                    End If


                    Shell("cmd.exe /k copy " & printstr & " " & printerid & "", AppWinStyle.Hide, False, 1000)

                    System.Threading.Thread.Sleep(2000)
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
                        If xmldoc.GetElementsByTagName("Error").Count > 0 Then

                            Dim resmsg As String = "<PITGEODResponse>" & vbCrLf
                            resmsg = resmsg & "<Status> End Of Day Processed Successfully. </Status>" & vbCrLf
                            resmsg = resmsg & "</PITGEODResponse>"

                            Dim fso, outputFile


                            fso = CreateObject("Scripting.FileSystemObject")
                            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                            outputFile.Write(resmsg)
                            outputFile.close()

                            Return ""
                        End If
                    Catch ex As Exception

                    End Try

                    'MsgBox("OK")
                End If
            Catch ex As Exception
            End Try

        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function getTransactionID()
        Dim str As String = "<?xml version='1.0' encoding='utf-16'?>"
        str = str & "<soap:Envelope xmlns:soap='http://schemas.xmlsoap.org/soap/envelope/' xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema'>"
        str = str & "<soap:Body>"
        str = str & "<OpenTransaction xmlns='http://www.pittohio.com/ground/sse/default.asmx'>"
        str = str & "<AccountNum>" & account & "</AccountNum>"
        str = str & "<AccountKey>" & pwd & "</AccountKey>"
        str = str & "</OpenTransaction>"
        str = str & "</soap:Body>"
        str = str & "</soap:Envelope>"




        'Dim str As String = "<?xml version='1.0' encoding='utf-16'?>"
        'str = str & "<soap:Envelope xmlns:soap='http://schemas.xmlsoap.org/soap/envelope/' xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance' xmlns:xsd='http://www.w3.org/2001/XMLSchema'>"
        'str = str & "<soap:Body>"
        'str = str & "<OpenTransaction xmlns='http://www.pittohio.com/ground/sse'>"
        'str = str & "<AccountNum>" & account & "</AccountNum>"
        'str = str & "<AccountKey>" & pwd & "</AccountKey>"
        'str = str & "</OpenTransaction>"
        'str = str & "</soap:Body>"
        'str = str & "</soap:Envelope>"


        Dim myRequestFDX As HttpWebRequest
        myRequestFDX = CType(HttpWebRequest.Create(url), HttpWebRequest)
        Try
            If proxyurl <> "" Then
                Dim pno As Integer = Val(portno)
                Dim pry As New System.Net.WebProxy(proxyurl, pno)
                pry.BypassProxyOnLocal = True
                pry.Credentials = CredentialCache.DefaultCredentials
                WebRequest.DefaultWebProxy = pry
                myRequestFDX.Proxy = pry
            End If
        Catch ex As Exception
        End Try


        myRequestFDX.AllowAutoRedirect = False
        myRequestFDX.Method = "POST"
        myRequestFDX.ContentType = "text/xml"

        'Create post stream
        Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
        Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(str)
        RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

        RequestStreamFDX.Close()
        'Send request and get response
        Try
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try
            Dim myResponseFDX As HttpWebResponse = CType(myRequestFDX.GetResponse(), HttpWebResponse)
            If myResponseFDX.StatusCode = HttpStatusCode.OK Then
                'Get the stream.
                Dim ReceiveStreamFDX As Stream = myResponseFDX.GetResponseStream()
                Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                'send the stream to a reader. 
                Dim readStream As StreamReader = New StreamReader(ReceiveStreamFDX, encode)
                'Read the result
                Dim Result As String = readStream.ReadToEnd()
                Dim xmldoc As New Xml.XmlDocument
                xmldoc.LoadXml(Result)

                Dim txml As New XmlDocument
                txml.LoadXml(xmldoc.GetElementsByTagName("OpenTransactionResult")(0).InnerText)

                Return txml.GetElementsByTagName("TransactionID")(0).InnerText
            End If
        Catch ex As Exception
        End Try


        Return ""
    End Function
End Class
