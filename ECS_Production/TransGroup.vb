Imports Microsoft.VisualBasic
Imports System.Net
Imports System.IO
Imports System.Xml
Imports TransGroup
Imports System.Text
Imports System.Diagnostics

Public Class ProcessTransGroup

    Public Function processRequest(ByVal strxml As String, ByVal tar As String)
        Dim strShipResult As String = ""
        Dim requestXml As String
        Dim packagecount As Integer = 1
        Dim strRespPdfLabel As String = ""
        Dim filePath As String = ""
        Dim printerid As String = ""
        Try
            Dim MyXML As New XmlDocument
            MyXML.LoadXml(strxml)
            printerid = MyXML.GetElementsByTagName("PrinterID")(0).InnerText
            packagecount = Convert.ToInt32(MyXML.GetElementsByTagName("PackageCount")(0).InnerText)
            requestXml = MyXML.GetElementsByTagName("ShipRequest")(0).InnerText

            requestXml = requestXml.Replace("<![CDATA[", "")
            requestXml = requestXml.Replace("]]>", "")
            requestXml = requestXml.Replace("<content>", "")
            requestXml = requestXml.Replace("</content>", "")

            Try
                Dim MyXMLDocument As System.Xml.XmlDocument = Nothing

                Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create("http://transhipper.transgroup.com/silentsubmit.aspx"), HttpWebRequest)
                myRequest.AllowAutoRedirect = False
                myRequest.Method = "POST"
                '  myRequest.ContentType = "text/xml;charset=UTF-8"
                myRequest.ContentType = "application/x-www-form-urlencoded"
                ' myRequest.ContentLength = "794"

                'Create post stream
                Dim RequestStream As Stream = myRequest.GetRequestStream()
                Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(requestXml)
                RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream.Close()
                'Send request and get response
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    'Get the stream.
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    'send the stream to a reader. 
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    'Read the result
                    Dim Result As String = readStream.ReadToEnd()

                    Try
                        Dim fso1, outputFile1
                        fso1 = CreateObject("Scripting.FileSystemObject")
                        outputFile1 = fso1.CreateTextFile(labelpath & "TranGroupShipresult.txt", True)
                        outputFile1.Write(Result)
                        outputFile1.close()
                    Catch ex As Exception

                    End Try



                    If Result.StartsWith("Result=Success") Then

                        Dim strResultsplit = Result.Split("=")

                        Dim strtracking As String = strResultsplit(3)

                        Dim stronlytrack = strtracking.Split(" ")
                        Dim strtrackonly As String = stronlytrack(0)
                        strtrackonly = strtrackonly.Replace("Label", "")



                        Dim strlabelconcate As String = strResultsplit(4) + "=" + strResultsplit(5) + "=" + strResultsplit(6) + "=" + strResultsplit(7) + "=" + strResultsplit(8)
                        strlabelconcate = strlabelconcate.Replace("ServiceLevel", "")

                        strlabelconcate = strlabelconcate.Replace("transhipper.transgroup.com", "http://transhipper.transgroup.com")


                        Try
                            Dim obj As New clsTransGroupLabelGeneration
                            obj = New clsTransGroupLabelGeneration()
                            obj.labelPath = strlabelconcate
                            obj.ShipdirectoryPath = labelpath
                            obj.TrackingNumber = strtrackonly
                            obj.TransGroupLabelGenration()

                        Catch ex As Exception

                        End Try
                        Try
                            filePath = labelpath & strtrackonly.TrimEnd() & ".pdf"
                            Try
                                If printerid <> "" Then
                                    RunExecutable(strPdfEXE, "/t """ & filePath & """ """ & printerid & """")
                                Else
                                    RunExecutable(strPdfEXE, "/t """ & filePath & """ """ & globalprinter & """")
                                End If

                            Catch ex As Exception

                            End Try
                        Catch ex As Exception

                        End Try


                        strShipResult = "<TransReply>" & Environment.NewLine
                        strShipResult = strShipResult & "<Package>" & vbCrLf
                        strShipResult = strShipResult & "<TotalCharges>"
                        strShipResult = strShipResult & MyXML.GetElementsByTagName("TRGShippingRate")(0).InnerText
                        strShipResult = strShipResult & "</TotalCharges>"
                        For pakcount As Integer = 0 To packagecount - 1
                            strShipResult = strShipResult & "<TrackingNo>"
                            strShipResult = strShipResult & strtrackonly
                            strShipResult = strShipResult & "</TrackingNo>"
                        Next

                        strShipResult = strShipResult & "<Freight>"
                        strShipResult = strShipResult & MyXML.GetElementsByTagName("TRGShippingRate")(0).InnerText
                        strShipResult = strShipResult & "</Freight>"
                        strShipResult = strShipResult & "<DiscountFreight>"
                        strShipResult = strShipResult & MyXML.GetElementsByTagName("TRGShippingRate")(0).InnerText
                        strShipResult = strShipResult & "</DiscountFreight>"
                        strShipResult = strShipResult & strRespPdfLabel
                        strShipResult = strShipResult & "</Package>" & vbCrLf
                        strShipResult = strShipResult & "</TransReply>"

                        Try
                            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                        Catch ex11 As Exception
                        End Try

                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Error>" & strShipResult & "</Error>")
                        End Using

                        Return ""
                    Else
                        strShipResult = strShipResult & "<TransReply>" + Environment.NewLine
                        strShipResult = strShipResult & "<Error>" + Environment.NewLine
                        strShipResult = strShipResult & "<ErrorMessage>"
                        strShipResult = strShipResult & Result
                        strShipResult = strShipResult & "</ErrorMessage>" + Environment.NewLine
                        strShipResult = strShipResult & "</Error>" + Environment.NewLine
                        strShipResult = strShipResult & "</TransReply>"
                        Try
                            System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                        Catch ex11 As Exception
                        End Try

                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write("<Error>" & strShipResult & "</Error>")
                        End Using

                        Return ""
                    End If


                Else
                    Return ""
                End If
            Catch ex As Exception
                strShipResult = strShipResult & "<TransReply>" + Environment.NewLine
                strShipResult = strShipResult & "<Error>" + Environment.NewLine
                strShipResult = strShipResult & "<ErrorMessage>"
                strShipResult = strShipResult & ex.Message
                strShipResult = strShipResult & "</ErrorMessage>" + Environment.NewLine
                strShipResult = strShipResult & "</Error>" + Environment.NewLine
                strShipResult = strShipResult & "</TransReply>"

                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                Catch ex11 As Exception
                End Try

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Error>" & strShipResult & "</Error>")
                End Using

                Return ""
            End Try
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()
                strShipResult = strShipResult & "<TransReply>" + Environment.NewLine
                strShipResult = strShipResult & "<Error>" + Environment.NewLine
                strShipResult = strShipResult & "<ErrorMessage>"
                strShipResult = strShipResult & dkerror
                strShipResult = strShipResult & "</ErrorMessage>" + Environment.NewLine
                strShipResult = strShipResult & "</Error>" + Environment.NewLine
                strShipResult = strShipResult & "</TransReply>"

                Try
                    System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
                Catch ex11 As Exception
                End Try

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Error>" & strShipResult & "</Error>")
                End Using

                Return ""
            End Using
        Catch ex As Exception
            strShipResult = strShipResult & "<TransReply>" + Environment.NewLine
            strShipResult = strShipResult & "<Error>" + Environment.NewLine
            strShipResult = strShipResult & "<ErrorMessage>"
            strShipResult = strShipResult & ex.Message
            strShipResult = strShipResult & "</ErrorMessage>" + Environment.NewLine
            strShipResult = strShipResult & "</Error>" + Environment.NewLine
            strShipResult = strShipResult & "</TransReply>"
            Try
                System.IO.File.Delete(lookupfolder & "shipping\ecs\response\" & tar)
            Catch ex11 As Exception
            End Try

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write("<Error>" & strShipResult & "</Error>")
            End Using

            Return ""

        End Try
    End Function
    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Dim starter As New ProcessStartInfo(executable, arguments)
        starter.CreateNoWindow = True
        starter.RedirectStandardOutput = True
        starter.UseShellExecute = False
        Dim process As New Process()
        process.StartInfo = starter
        process.Start()

        System.Threading.Thread.Sleep(10000)
        Try
            process.Kill()
        Catch ex As Exception
        End Try

    End Sub
End Class

