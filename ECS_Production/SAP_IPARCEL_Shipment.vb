Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports System.Diagnostics
Imports System.Xml.Linq
Imports System.Linq

Public Class SAP_IPARCEL_Shipment
    Public labelpath As String = ""
    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim urlstring As String = ""
            Dim ContentType As String = "application/x-www-form-urlencoded"
            Dim parameter As String = ""
            Dim internalversionid As String = ""
            Dim OriginalResponseRequired As String = "0"
            Dim printerid As String = ""
            Dim proxyaddress As String = ""
            Dim portno As String = "0"
            Dim networkid As String = ""
            Dim networkpassword As String = ""
            Dim printcommercialinvoice As String = ""
            Dim RequestUserID As String = ""
            Dim RequestPassword As String = ""
            Dim SOAPActionURL As String = ""
            Dim processURLOnly As String = ""
            Dim ErrorRes As String = ""
            Dim TrackingNo As String = ""
            Dim Freight As Double = 0.0
            Dim LabelURL As String = ""

            Dim MyXMLDocument As System.Xml.XmlDocument = Nothing
            MyXMLDocument = New System.Xml.XmlDocument()

            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Dim configXML As New XmlDocument

            Try
                configXML.LoadXml(Myxml.GetElementsByTagName("PWC")(0).OuterXml)
                Myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
                Try
                    LabelURL = configXML.GetElementsByTagName("LABELURL")(0).InnerText
                Catch ex As Exception
                    LabelURL = ""
                End Try
                Try
                    TrackingNo = Myxml.GetElementsByTagName("TrackingNumber")(0).InnerText
                Catch ex As Exception

                End Try


                sxml = Myxml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")


                Dim myRequestFDX As HttpWebRequest = Nothing
                myRequestFDX = DirectCast(HttpWebRequest.Create(urlstring), HttpWebRequest)
                myRequestFDX.UseDefaultCredentials = True
                myRequestFDX.Credentials = New NetworkCredential(networkid, networkpassword)
                myRequestFDX.Headers.Add("SOAPAction", SOAPActionURL)
                myRequestFDX.Method = "POST"
                myRequestFDX.ContentType = "text/xml;charset=UTF-8"
                myRequestFDX.KeepAlive = True

                Dim RequestStreamFDX As Stream = myRequestFDX.GetRequestStream()
                Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(sxml)
                RequestStreamFDX.Write(SomeBytes, 0, SomeBytes.Length)

                RequestStreamFDX.Close()

                Dim myResponse As HttpWebResponse = Nothing
                Dim readStream As StreamReader = Nothing
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try

                myResponse = DirectCast(myRequestFDX.GetResponse(), HttpWebResponse)
                Dim MyXMLDocument1 As System.Xml.XmlDocument = Nothing
                Dim ServiceOptResnodelist As XmlNodeList = Nothing
                Dim Result As String = ""

                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'Get the stream. 
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    readStream = New StreamReader(ReceiveStream, encode)
                    'Read the result 
                    Result = readStream.ReadToEnd()
                    Result = RemoveAllNamespaces(Result)
                    MyXMLDocument.LoadXml(Result)
                    Try
                        If MyXMLDocument.GetElementsByTagName("Message")(0).InnerText.Trim() = "OK" Then

                            If LabelURL <> "" Then
                                Dim Label As String = ""
                                Try
                                    LabelURL = LabelURL + "&trackingnumber=" + TrackingNo + ""
                                Catch ex As Exception

                                End Try
                                Try
                                    Try
                                        Label = labelpath & TrackingNo & ".pdf"
                                    Catch ex As Exception

                                    End Try
                                    Dim Data() As Byte = GetURLDataBin(LabelURL)
                                    Dim fstream As Stream = New FileStream(Label, FileMode.Create)
                                    Dim bw As New BinaryWriter(fstream)
                                    bw.Write(Data)
                                    bw.Close()
                                    fstream.Close()
                                Catch ex As Exception

                                End Try

                                Try
                                    RunExecutable(strPdfEXE, "/t """ & Label & """ """ & globalprinter & """")
                                Catch ex As Exception
                                End Try
                            End If
                           

                            Dim ResultMS As String = ""
                            ResultMS = (ResultMS & "<ShipResult>") + Environment.NewLine
                            ResultMS = ResultMS & "<Carrier>IPARCEL</Carrier>"
                            ResultMS = ResultMS & "<TrackingNo>"
                            ResultMS = ResultMS & TrackingNo
                            ResultMS = ResultMS & "</TrackingNo>" + Environment.NewLine

                            ResultMS = ResultMS & "</ShipResult>"


                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ResultMS)
                            End Using

                        Else
                            ErrorRes = "<Response><Error>"
                            ErrorRes = ErrorRes + "<Message>" + MyXMLDocument.GetElementsByTagName("Message")(0).InnerText.Trim() + "</Message>"
                            ErrorRes = ErrorRes + "</Error></Response>"
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorRes)
                            End Using
                        End If
                    Catch ex As Exception
                        ErrorRes = "<Response><Error>"
                        ErrorRes = ErrorRes + "<Message>" + ex.Message + "</Message>"
                        ErrorRes = ErrorRes + "</Error></Response>"
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorRes)
                        End Using
                    End Try



                End If



            Catch ex As Exception
                ErrorRes = "<Response><Error>"
                ErrorRes = ErrorRes + "<Message>" + ex.Message + "</Message>"
                ErrorRes = ErrorRes + "</Error></Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorRes)
                End Using
            End Try


        Catch ex As Exception
            Dim ErrorRes As String = ""
            ErrorRes = ErrorRes + "<Response><Error>"
            ErrorRes = ErrorRes + "<Message>" + ex.Message + "</Message>"
            ErrorRes = ErrorRes + "</Error></Response>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorRes)
            End Using
        End Try
        Return ""
    End Function
    Public Shared Function RemoveAllNamespaces(xmlDocument As String) As String
        Dim xmlDocumentWithoutNs As XElement = RemoveAllNamespaces(XElement.Parse(xmlDocument))
        Return xmlDocumentWithoutNs.ToString()
    End Function

    Private Shared Function RemoveAllNamespaces(xmlDocument As XElement) As XElement
        If Not xmlDocument.HasElements Then
            Dim xElement As New XElement(xmlDocument.Name.LocalName)
            xElement.Value = xmlDocument.Value
            For Each attribute As XAttribute In xmlDocument.Attributes()
                xElement.Add(attribute)
            Next
            Return xElement
        End If
        Return New XElement(xmlDocument.Name.LocalName, xmlDocument.Elements().[Select](Function(el) RemoveAllNamespaces(el)))
    End Function
    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New ProcessStartInfo(executable, arguments)
            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Process()
            process.StartInfo = starter
            process.Start()
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("**************Printing started")
                objWriter.Close()
            Catch ex1 As Exception
            End Try
            Dim wtime As Integer = 3000
            Try
                Using sr As New StreamReader(lookupfolder & "shipping\ecs\PDFwaittime.txt")
                    wtime = sr.ReadLine
                End Using
            Catch ex As Exception

            End Try
            System.Threading.Thread.Sleep(wtime)
            Try
                process.Kill()
            Catch ex As Exception

            End Try

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Public Function GetURLDataBin(ByVal URL As String,
      Optional ByRef UserName As String = "",
      Optional ByRef Password As String = "") As Byte()
        Dim Req As HttpWebRequest
        Dim SourceStream As System.IO.Stream
        Dim Response As HttpWebResponse
        Dim TempStream As New MemoryStream
        Try
            Req = HttpWebRequest.Create(URL)
            If Len(UserName) > 0 Then
                Req.Credentials = New NetworkCredential(UserName, Password)
            End If
            Response = Req.GetResponse()
            SourceStream = Response.GetResponseStream()
            Dim Buffer(4096) As Byte, BlockSize As Integer
            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0
            Return TempStream.ToArray()
        Catch ex As Exception
        Finally
        End Try
        Return TempStream.ToArray()
    End Function

End Class
