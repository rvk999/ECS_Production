Imports Microsoft.VisualBasic
Imports System.Net
Imports System.IO
Imports System.Xml
Imports System.Text
Imports System.Diagnostics
Imports Newtonsoft.Json

Public Class UrgentCourier_Process
    Public URL As String
    Public PDFURL As String
    Public trackingno As String()
    Public htmlpath As String = ""
    Public labelurl() As String = Nothing
    Dim htmlbolurl As String = Nothing
    Dim ResultMs As String = ""
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim ErrorResponse As String = ""
    Dim myRequest As HttpWebRequest = Nothing
    Public labelpath As String = ""
    Dim id As New Integer
    'Dim pageType As New Integer
    Public Function processShipment(ByVal sXML As String, ByVal tar As String) As String
        Try
            Dim Myxml As New XmlDocument
            Dim Rexml As New XmlDocument
            Myxml.LoadXml(sXML)
            Dim request As String = ""
            Dim TokenURL As String = "", BeaverToken As String = ""

            Try
                URL = Myxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try

            If URL = "" Then
                URL = "http://www.urgent.co.nz/webservicestest/job.asmx"
            End If

            Try
                TokenURL = Myxml.GetElementsByTagName("TokenURL")(0).InnerText
            Catch ex As Exception

            End Try

            If TokenURL = "" Then
                TokenURL = "https://api.urgent.co.nz/api/token"
            End If


            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0

            Try
                ReDim Preserve labelurl(trackingno.Length - 1)
            Catch ex As Exception

            End Try


            Dim strLTLTrackno As String = ""

            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(Myxml.GetElementsByTagName("Sender")(0).OuterXml) 'Recipient
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(Myxml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim Packlist As XmlNodeList = Myxml.SelectNodes("Request/Packagedetails")

            ' For i As Integer = 0 To Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1

            Dim strTrackingNo As String = ""

            Try
                strTrackingNo = Myxml.GetElementsByTagName("XTRACKINGNO")(0).InnerText
            Catch ex As Exception

            End Try

            '***************************Token generation*********************************
            Try
                Dim Resulttoken As String = ""
                Dim LRequest1 As String = ""
                LRequest1 = LRequest1 & "{" & vbCrLf
                LRequest1 = LRequest1 & """Username""" & ": """ & Myxml.GetElementsByTagName("UserID")(0).InnerText & """," & vbCrLf
                LRequest1 = LRequest1 & """Password""" & ": """ & Myxml.GetElementsByTagName("Password")(0).InnerText & """" & vbCrLf
                LRequest1 = LRequest1 & "}" & vbCrLf

                Dim encoding As New ASCIIEncoding()
                Dim myrequestToken As HttpWebRequest = CType(WebRequest.Create(TokenURL), HttpWebRequest)
                myrequestToken.Method = "POST"
                myrequestToken.ContentType = "application/json"

                Dim data() As Byte
                data = encoding.GetBytes(LRequest1)

                myrequestToken.ContentLength = data.Length
                Dim newStream As Stream = myrequestToken.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()

                Dim myresponse As HttpWebResponse = CType(myrequestToken.GetResponse(), HttpWebResponse)
                Dim ReceiveStream As Stream

                If myresponse.StatusCode = HttpStatusCode.OK Or myresponse.StatusCode = HttpStatusCode.Created Then
                    ReceiveStream = myresponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Dim responseXML As String = ""
                    responseXML = readStream.ReadToEnd()

                    responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)

                        Resulttoken = myjsonresult.InnerXml
                    Catch ex As Exception
                        Resulttoken = responseXML
                    End Try
                    Dim tokenxml As New XmlDocument
                    tokenxml.LoadXml(Resulttoken)
                    BeaverToken = tokenxml.GetElementsByTagName("token")(0).InnerText

                End If

            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>CreateNewJob</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ex.Message.ToString())
                End Using
                Return ""
            End Try

            If BeaverToken.Trim() = "" Then
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>CreateNewJob</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & "Unable to generate the token"
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using

                Return ""
            End If


            Dim Result As String = ""

            Try

                request = request & "<soap:Envelope xmlns:xsi=""http://www.w3.org/2001/XMLSchema-instance"" xmlns:xsd=""http://www.w3.org/2001/XMLSchema"" xmlns:soap=""http://schemas.xmlsoap.org/soap/envelope/"">" & vbCrLf
                request = request & "<soap:Header>" & vbCrLf
                request = request & "<AuthenticationCredential xmlns=""http://www.urgent.co.nz/webservices/"">" & vbCrLf
                request = request & "<UserName>" & Myxml.GetElementsByTagName("UserID")(0).InnerText & "</UserName>" & vbCrLf
                request = request & "<Password>" & Myxml.GetElementsByTagName("Password")(0).InnerText & "</Password>" & vbCrLf
                request = request & "</AuthenticationCredential>" & vbCrLf
                request = request & "</soap:Header>" & vbCrLf
                request = request & "<soap:Body>" & vbCrLf
                request = request & "<InsertNewXML xmlns=""http://www.urgent.co.nz/webservices/"">" & vbCrLf

                request = request & "<jobs>" & vbCrLf
                request = request & "<NewJobDataSet xmlns=""http://tempuri.org/NewJobDataSet.xsd"">" & vbCrLf
                request = request & "<Job>" & vbCrLf
                request = request & "<BookedBy>" & shipTo.GetElementsByTagName("Contact")(0).InnerText & "</BookedBy>" & vbCrLf
                request = request & "<FromAddress>" & shipFrom.GetElementsByTagName("StreetLine1")(0).InnerText & "</FromAddress>" & vbCrLf 'shipFrom.GetElementsByTagName("CountryCode")(0).InnerText & "," & shipFrom.GetElementsByTagName("")(0).InnerText & shipFrom.GetElementsByTagName("")(0).InnerText &
                request = request & "<FromSuburb>" & shipFrom.GetElementsByTagName("StreetLine2")(0).InnerText & "</FromSuburb>" & vbCrLf
                request = request & "<FromAddressCode></FromAddressCode>" & vbCrLf
                Try
                    request = request & "<Speed>" & Myxml.GetElementsByTagName("URGENTCSPEED")(0).InnerText & "</Speed>" & vbCrLf '" & Myxml.GetElementsByTagName("")(0).InnerText & "
                Catch ex As Exception
                    request = request & "<Speed>60</Speed>" & vbCrLf '" & Myxml.GetElementsByTagName("")(0).InnerText & "
                End Try
                request = request & "<Time></Time>" & vbCrLf
                request = request & "<ToAddress>" & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & "</ToAddress>" & vbCrLf
                request = request & "<ToSuburb>" & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & "</ToSuburb>" & vbCrLf
                request = request & "<ToAddressCode></ToAddressCode>" & vbCrLf
                Try
                    request = request & "<ToAddressType>" & Myxml.GetElementsByTagName("ToAddressType")(0).InnerText & "</ToAddressType>" & vbCrLf
                Catch ex As Exception
                    request = request & "<ToAddressType></ToAddressType>" & vbCrLf
                End Try
                Try
                    request = request & "<ReferenceA>" & Myxml.GetElementsByTagName("PONUMBER")(0).InnerText & "</ReferenceA>" & vbCrLf
                Catch ex As Exception
                    request = request & "<ReferenceA></ReferenceA>" & vbCrLf
                End Try
                Try
                    request = request & "<ReferenceB>" & Myxml.GetElementsByTagName("INVOICENUMBER")(0).InnerText & "</ReferenceB>" & vbCrLf
                Catch ex As Exception
                    request = request & "<ReferenceB></ReferenceB>" & vbCrLf
                End Try
                Try
                    request = request & "<Size>" & Myxml.GetElementsByTagName("Size")(0).InnerText & "</Size>" & vbCrLf
                Catch ex As Exception
                    request = request & "<Size></Size>" & vbCrLf
                End Try

                request = request & "<Weight>" & Myxml.GetElementsByTagName("TotalWeight")(0).InnerText & "</Weight>" & vbCrLf
                Try
                    request = request & "<Return>" & Myxml.GetElementsByTagName("Return")(0).InnerText & "</Return>" & vbCrLf
                Catch ex As Exception
                    request = request & "<Return></Return>" & vbCrLf
                End Try
                Try
                    request = request & "<CourierNotes>" & Myxml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & "</CourierNotes>" & vbCrLf
                Catch ex As Exception
                    request = request & "<CourierNotes></CourierNotes>" & vbCrLf
                End Try
                Try
                    request = request & "<ClientNotes>" & Myxml.GetElementsByTagName("ClientNotes")(0).InnerText & "</ClientNotes>" & vbCrLf
                Catch ex As Exception
                    request = request & "<ClientNotes></ClientNotes>" & vbCrLf
                End Try
                Dim type As String = ""
                Try
                    type = Myxml.GetElementsByTagName("Type")(0).InnerText
                Catch ex As Exception
                End Try
                If type <> "" Or type <> "Pick up" Then 'type not is Pick up enter
                    Try
                        request = request & "<FromContactName>" & shipFrom.GetElementsByTagName("")(0).InnerText & "</FromContactName>" & vbCrLf
                    Catch ex As Exception
                        'Return "Deliver to ,3rd party Need FromContactName"
                        request = request & "<FromContactName></FromContactName>" & vbCrLf
                    End Try
                    Try
                        request = request & "<FromPhoneNumber>" & shipFrom.GetElementsByTagName("")(0).InnerText & "</FromPhoneNumber>" & vbCrLf
                    Catch ex As Exception
                        request = request & "<FromPhoneNumber></FromPhoneNumber>" & vbCrLf
                    End Try
                    Try
                        request = request & "<ToContactName>" & shipTo.GetElementsByTagName("")(0).InnerText & "</ToContactName>" & vbCrLf
                    Catch ex As Exception
                        request = request & "<ToContactName></ToContactName>" & vbCrLf
                    End Try
                    Try
                        request = request & "<ToPhoneNumber>" & shipTo.GetElementsByTagName("")(0).InnerText & "</ToPhoneNumber>" & vbCrLf
                    Catch ex As Exception
                        request = request & "<ToPhoneNumber></ToPhoneNumber>" & vbCrLf
                    End Try

                End If
                request = request & "<Type>" & type & "</Type>" & vbCrLf
                Try
                    request = request & "<FromPickUpLocation>" & Myxml.GetElementsByTagName("FromPickUpLocation")(0).InnerText & "</FromPickUpLocation>" & vbCrLf '
                Catch ex As Exception
                    request = request & "<FromPickUpLocation></FromPickUpLocation>" & vbCrLf '" & Myxml.GetElementsByTagName("")(0).InnerText & "
                End Try

                request = request & "<Quantity>" & Myxml.GetElementsByTagName("PackageCount")(0).InnerText & "</Quantity>" & vbCrLf
                Try
                    request = request & "<LeaveWhenNotHome>" & Myxml.GetElementsByTagName("")(0).InnerText & "</LeaveWhenNotHome>" & vbCrLf
                Catch ex As Exception
                    request = request & "<LeaveWhenNotHome></LeaveWhenNotHome>" & vbCrLf
                End Try
                Try
                    request = request & "<JobNotificationType>" & Myxml.GetElementsByTagName("")(0).InnerText & "</JobNotificationType>" & vbCrLf
                Catch ex As Exception
                    request = request & "<JobNotificationType></JobNotificationType>" & vbCrLf
                End Try
                Try
                    request = request & "<JobNotificationEmail>" & Myxml.GetElementsByTagName("")(0).InnerText & "</JobNotificationEmail>" & vbCrLf
                Catch ex As Exception
                    request = request & "<JobNotificationEmail></JobNotificationEmail>" & vbCrLf
                End Try
                Try
                    request = request & "<JobNotificationMobile>" & Myxml.GetElementsByTagName("")(0).InnerText & "</JobNotificationMobile>" & vbCrLf
                Catch ex As Exception
                    request = request & "<JobNotificationMobile></JobNotificationMobile>" & vbCrLf
                End Try
                Try
                    request = request & "<OurRef>" & Myxml.GetElementsByTagName("")(0).InnerText & "</OurRef>" & vbCrLf
                Catch ex As Exception
                    request = request & "<OurRef></OurRef>" & vbCrLf
                End Try
                request = request & "</Job>" & vbCrLf
                request = request & "</NewJobDataSet>" & vbCrLf
                request = request & "</jobs>" & vbCrLf
                request = request & "</InsertNewXML>" & vbCrLf
                request = request & "</soap:Body>" & vbCrLf
                request = request & "</soap:Envelope>" & vbCrLf
            Catch ex As Exception
            End Try
            Dim myRequest As HttpWebRequest = Nothing
            'Dim HttpPostStatus As Integer = 0
            myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml"
            myRequest.Headers.Add("Authorization", "Bearer " & BeaverToken)
            myRequest.Headers.Add("SOAPAction", Myxml.GetElementsByTagName("SOAPAction")(0).InnerText) '"http://www.urgent.co.nz/webservices/CreateNWJob"
            Dim RequestStream As Stream = myRequest.GetRequestStream()
            Dim SomeBytes As Byte() = Encoding.UTF8.GetBytes(request)
            RequestStream.Write(SomeBytes, 0, SomeBytes.Length)
            RequestStream.Close()

            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse As HttpWebResponse = CType(myRequest.GetResponse(), HttpWebResponse)
                If myResponse.StatusCode = HttpStatusCode.OK Then
                    Dim ReceiveStream As Stream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Result = readStream.ReadToEnd()
                    ' Return Result
                End If
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Using dkStream As New StreamReader(response.GetResponseStream())
                    Dim excepxml As New XmlDocument
                    excepxml.Load(response.GetResponseStream)
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>CreateNewJob</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & excepxml.GetElementsByTagName("faultstring")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return "<errorMessage>" & excepxml.GetElementsByTagName("faultstring")(0).InnerText & "</errorMessage>"
                End Using
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>CreateNewJob</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & webExcp.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return "<errorMessage>" & webExcp.Message & "</errorMessage>"
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>CreateNewJob</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ErrorResponse)
                End Using
                Return "<errorMessage>" & ex.Message & "</errorMessage>"
            End Try

            Try
                Rexml.LoadXml(Result)
                Try
                    If (Rexml.GetElementsByTagName("ID")(0).InnerText <> "") Then
                        trackingno(0) = Rexml.GetElementsByTagName("Number")(0).InnerText
                        Try
                            freight(0) = Rexml.GetElementsByTagName("Amount")(0).InnerText
                        Catch ex As Exception
                            freight(0) = "0.00"
                        End Try

                    End If
                Catch ex As Exception
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>CreateNewJob</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & Rexml.GetElementsByTagName("Message")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ErrorResponse
                End Try


                id = Rexml.GetElementsByTagName("ID")(0).InnerText

                Try
                    Dim LabelURL As String = ""
                    Try
                        LabelURL = Myxml.GetElementsByTagName("LabelURL")(0).InnerText
                    Catch ex As Exception

                    End Try
                    If LabelURL = "" Then
                        LabelURL = "http://api.urgent.co.nz/api/JobPackingSlips/"
                    End If
                    Dim client As New System.Net.WebClient
                    Dim remoteUri As String = LabelURL & id & "?pageType=Label" '"http://www.urgent.co.nz/Download/JobPackingSlip.aspx?JobID=10795462&Prebook=0&PageType=Label&gssConnote=&gssLabelFormat=LABEL_PDF_100X175&rotate=false"
                    Dim username As String = Myxml.GetElementsByTagName("UserID")(0).InnerText '"Holiday2017" 'Web API Credentionals
                    Dim password As String = Myxml.GetElementsByTagName("Password")(0).InnerText '"IVOVI"
                    client.Credentials = New NetworkCredential(username, password)
                    client.Headers.Add("Authorization", "Bearer " & BeaverToken)
                    client.DownloadFile(remoteUri, labelpath & trackingno(0) & ".pdf")
                Catch ex As Exception
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>CreateNewJob</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & ex.Message.ToString()
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(ErrorResponse)
                    End Using
                    Return ErrorResponse
                End Try
            Catch ex As Exception

            End Try
            labelurl(0) = labelpath & trackingno(0) & ".pdf"
            Try
                Dim pdfBytes As Byte() = File.ReadAllBytes(labelurl(0))
                Dim pdfBase64 As String = Convert.ToBase64String(pdfBytes)
                label_image_byte_code = label_image_byte_code & vbCrLf & "<ImageData>" & pdfBase64 & "</ImageData>" & vbCrLf
                Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & labelurl(0) & "</LabelUrl>" & vbCrLf
                Try
                    RunExecutable(strPdfEXE, "/t """ & labelurl(0) & """ """ & globalprinter & """")
                Catch ex As Exception
                End Try
            Catch ex As Exception
            End Try
            Dim ResultMs As String = ""
            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & trackingno(0)
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>" + freight(0) + "</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>" + freight(0) + "</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & trackingno(0) & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>" + freight(0) + "</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>" + freight(0) + "</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<DeliveryDate></DeliveryDate> " & vbCrLf
                    ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next
                ResultMs = ResultMs & label_image_byte_code & vbCrLf
                ResultMs = ResultMs & Imagedata_Tags & vbCrLf

                ResultMs = ResultMs & "</Response>"

            Catch ex As Exception
            End Try
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ResultMs)
            End Using
            Return ResultMs

        Catch ex As Exception
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>CreateNewJob</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
        End Try

        Return ErrorResponse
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

End Class

