Imports System.Net
Imports System.IO
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports System.Drawing.Printing
Imports System.Diagnostics
Imports Bluegrace

Public Class BluegraceProcess
    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Try
            writeecslog("SAP_Direct Processrequest Start..")
        Catch ex As Exception

        End Try
        Dim OriginalResponseRequired As String = "0"
        Dim printerid As String = ""
        Dim proxyaddress As String = ""
        Dim portno As String = "0"
        Dim networkid As String = ""
        Dim networkpassword As String = ""
        Dim urlstring As String = ""
        Dim internalversionid As String = ""
        Dim printcommercialinvoice As String = ""
        Dim RequestUserID As String = ""
        Dim RequestPassword As String = ""
        Dim SOAPActionURL As String = ""
        Dim ContentType As String = ""
        Dim processURLOnly As String = ""
        Dim MyXml As New XmlDocument
        MyXml.LoadXml(sxml)

        Dim configXML As New XmlDocument

        Try
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)

            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            internalversionid = configXML.GetElementsByTagName("VersionID")(0).InnerText
            OriginalResponseRequired = configXML.GetElementsByTagName("OriginalResponseRequired")(0).InnerText
            printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            proxyaddress = configXML.GetElementsByTagName("ProxyAddress")(0).InnerText
            portno = configXML.GetElementsByTagName("PortNo")(0).InnerText
            networkid = configXML.GetElementsByTagName("NetWorkID")(0).InnerText
            networkpassword = configXML.GetElementsByTagName("NetWorkPassword")(0).InnerText
            printcommercialinvoice = configXML.GetElementsByTagName("PrintCommercialInvoice")(0).InnerText
            ' Taking additional data
            Try
                RequestUserID = configXML.GetElementsByTagName("RequestUserID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                RequestPassword = configXML.GetElementsByTagName("RequestPassword")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception
            End Try

            Try
                processURLOnly = configXML.GetElementsByTagName("ProcessURLOnly")(0).InnerText
            Catch ex As Exception

            End Try
            sxml = MyXml.OuterXml
            sxml = sxml.Replace("<PWC>", "")
            sxml = sxml.Replace("</PWC>", "")

            Try
                writeecslog(sxml)
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try


        Try
            Dim myRequest As HttpWebRequest
            myRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            Try
                If proxyaddress <> "" Then
                    Dim pno As Integer = Val(portno)
                    Dim pry As New System.Net.WebProxy(proxyaddress, pno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    myRequest.Proxy = pry
                    Try
                        If networkid <> "" Then
                            myRequest.Proxy.Credentials = New NetworkCredential(networkid, networkpassword)
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Catch ex As Exception
            End Try 'Creat

            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml;charset=UTF-8"


            Try

                If RequestUserID <> "" Then
                    myRequest.Credentials = New NetworkCredential(RequestUserID, RequestPassword)
                End If
                If SOAPActionURL <> "" Then
                    myRequest.Headers.Add("SOAPAction", SOAPActionURL)
                End If
                Try
                    If tar.ToUpper.Contains("WWE") Then
                        myRequest.Headers.Add("SOAPAction", "")
                    End If
                Catch ex As Exception

                End Try
                If ContentType <> "" Then
                    myRequest.ContentType = ContentType
                End If

            Catch ex As Exception
            End Try







            Try

                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.Default.GetBytes(sxml)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()

            Catch ex1111 As Exception
                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                Catch ex As Exception
                End Try

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Error>" & ex1111.Message & "</Error>")
                End Using

            End Try


            Try
                Dim myResponse As HttpWebResponse = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then

                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")

                    Dim readStream As StreamReader = New StreamReader(ReceiveStream)
                    Dim Result As String = readStream.ReadToEnd()
                    Dim MyXMLDocument As System.Xml.XmlDocument
                    MyXMLDocument = New System.Xml.XmlDocument

                    Try
                        Result = Result.Replace("&lt;", "<")
                        Result = Result.Replace("&gt;", ">")
                        Result = Result.Replace("&#xD;", "")
                        MyXMLDocument.LoadXml(Result)
                    Catch ex As Exception

                    End Try
                    Try
                        Result = Result.Replace("><", ">" & vbCrLf & "<")
                    Catch ex As Exception

                    End Try
                    Dim filename As String = labelpath & MyXml.GetElementsByTagName("blu:SearchValue")(0).InnerText & "BOL.pdf"

                    'Try
                    'Dim filename As String = labelpath & MyXml.GetElementsByTagName("blu:SearchValue")(0).InnerText & "BOL.pdf"
                    '    Dim DataContent As String = MyXMLDocument.GetElementsByTagName("Data")(0).InnerText

                    '    Dim dataBytes As Byte() = Convert.FromBase64String(DataContent)
                    '    Dim data As String = Encoding.UTF8.GetString(dataBytes)
                    '    Dim dataDoc As New XmlDocument()
                    '    dataDoc.LoadXml(data)

                    '    Dim filenameNode As XmlNode = dataDoc.GetElementsByTagName("FileName")(0)
                    '    'Dim fileName As String = filenameNode.InnerText

                    '    Dim contentNode As XmlNode = dataDoc.GetElementsByTagName("Content")(0)
                    '    Dim PDF As String = contentNode.InnerText
                    '    Dim PDFBytes As Byte() = Convert.FromBase64String(PDF)
                    '    Return PDFBytes


                    '    Dim fstream As Stream = New FileStream(filename, FileMode.Create)
                    '    Dim bw As New BinaryWriter(fstream)
                    '    bw.Write(Data)
                    '    bw.Close()
                    '    fstream.Close()
                    '    Try
                    '        RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalLaserPrinter & """")
                    '    Catch ex As Exception

                    '    End Try
                    'Catch ex As Exception

                    'End Try


                    Try
                        System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                    Catch ex As Exception
                    End Try

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result)
                    End Using
                    Try
                        Dim obj As New PDFConverter
                        Dim PDFBytes As Byte() = obj.ParsePDFFromXML(lookupfolder & "shipping\ecs\response\" & tar, filename)
                        Try
                            RunExecutable(strPdfEXE, "/t """ & filename & """ """ & globalLaserPrinter & """")
                        Catch ex As Exception

                        End Try
                    Catch ex As Exception

                    End Try
                Else

                End If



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
                        sw.Write(objXML.OuterXml.Replace("><", ">" & vbCrLf & "<"))
                    End Using
                Catch ex As Exception

                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(Result.Replace("><", ">" & vbCrLf & "<"))
                    End Using
                End Try

            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try




        Return ""
    End Function

    Public Sub writeecslog(ByVal s As String)
        Try
            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " -- " & s)
            End Using

        Catch ex As Exception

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

    End Sub
End Class
