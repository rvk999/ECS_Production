Imports System.Net
Imports System.Xml
Imports System.IO
Imports Newtonsoft.Json
Imports System.Drawing
Imports System.Text
Imports System.Diagnostics
Imports System.Xml.Linq
Imports System.Linq

Public Class DXFREIGHT_TWOMAN_Process
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public bolrdlc As String = ""
    Public reportpath As String = ""
    Public rdlcpath As String = ""
    Dim MyXml As New XmlDocument
    Dim label_image_byte_code As String = ""
    Dim Imagedata_Tags As String = ""
    Dim Result As String = "", StrReq As String = ""
    Dim ErrorResponse As String = "", errormsg As String = ""
    Dim htmlbolurl As String = Nothing
    Public labelurl() As String = Nothing
    Public labelurldata As String = ""
    Public PrinterId As String = ""
    Dim ResultMs As String = "", SessionKey As String = "", SessionKeyDXTWOMAN As String = "", ManifestDate As String = "", consignmentNumber As String = "", RoutingStream As String = "", TrackingNumber As String = ""
    Dim DXTWOMANURL As String = ""
    Dim DeliveryDate As String = ""
    Dim RoundNumber As String = ""
    Dim Depot As String = ""
    Public Function processShipment(ByVal sxml As String, ByVal tar As String) As String

        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Dim DXTWOMAN As String = ""
            Try
                PrinterId = Myxml.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception

            End Try
            Dim trackingno As String() = New [String](Integer.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim freight As [String]() = New [String](Double.Parse(Myxml.GetElementsByTagName("PackageCount")(0).InnerText) - 1) {}
            Dim packcount As Integer = Convert.ToInt32(Myxml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim TotalFreight As Double = 0.0
            freight(0) = "0.0"
            Try
                ReDim Preserve labelurl(packcount - 1)
            Catch ex As Exception
            End Try


            'DXTWOMAN SessionKey Start 
            Try
                DXTWOMANURL = Myxml.GetElementsByTagName("DXTWOMANURL")(0).InnerText
            Catch ex As Exception

            End Try
            If DXTWOMANURL = "" Or DXTWOMANURL = Nothing Then
                DXTWOMANURL = "https://itd.dx-track.com/CustomerWebServiceTest/D2HRequest.asmx"
            End If
            Dim GetsessionDXTWOMAN As String = ""
            Try
                GetsessionDXTWOMAN = GetSessionKeyDXTWOMAN(sxml)
                If GetsessionDXTWOMAN <> "" Then
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(GetsessionDXTWOMAN)
                    End Using
                    Return ""
                    'Return GetsessionDXTWOMAN
                End If
            Catch ex As Exception
            End Try
            Dim GetSpecialPostcodeResult As String = ""
            Try
                GetSpecialPostcodeResult = GetSpecialPostcode(sxml)
                If GetSpecialPostcodeResult <> "" Then
                    If GetSpecialPostcodeResult.ToUpper() = "GETDATESFORPOSTCODE" Then
                        Try
                            DeliveryDate = Myxml.GetElementsByTagName("DeliveryDate")(0).InnerText.Replace("-", "")
                        Catch ex As Exception
                        End Try
                        If DeliveryDate = "" Then
                            ErrorResponse = ""
                            ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & "Please Select Delivery Date."
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            ErrorResponse = ErrorResponse
                            'Return ErrorResponse
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(ErrorResponse)
                            End Using
                            Return ""
                        End If
                        Dim GetDatesForPostcodeResult As String = ""
                        GetDatesForPostcodeResult = GetDatesForPostcode(sxml)
                        If GetDatesForPostcodeResult <> "" Then
                            'Return GetDatesForPostcodeResult
                            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                                sw.Write(GetDatesForPostcodeResult)
                            End Using
                            Return ""
                        End If
                    Else
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(GetSpecialPostcodeResult)
                        End Using
                        Return ""
                        'Return GetSpecialPostcodeResult
                    End If
                End If
            Catch ex As Exception
            End Try
            Dim BookSlotTypeResult As String = ""
            Try
                BookSlotTypeResult = BookSlotType(sxml)
                If BookSlotTypeResult <> "" Then
                    ' Return BookSlotTypeResult
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write(BookSlotTypeResult)
                    End Using
                    Return ""
                End If
            Catch ex As Exception
            End Try


            Dim Getsession As String = ""

            Try
                Getsession = GetSessionKey(sxml)
                Dim Getsessionxml As New XmlDocument
                Getsessionxml.LoadXml(Getsession)
                Try
                    If Getsessionxml.GetElementsByTagName("Error").Count > 0 Then
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & Getsessionxml.GetElementsByTagName("ErrorMessage")(0).InnerText
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        ErrorResponse = ErrorResponse
                        ' Return ErrorResponse
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End If
                Catch ex As Exception

                End Try
            Catch ex As Exception

            End Try

            Dim AddConsignment As String = ""
            Try
                AddConsignment = AddConsignmentRequest(sxml)
                Dim AddConsigneexml As New XmlDocument
                AddConsigneexml.LoadXml(AddConsignment)
                Dim xmlnode As XmlNodeList
                xmlnode = AddConsigneexml.SelectNodes("rootNode/TrackingNumbers")
                Try

                    If (AddConsigneexml.GetElementsByTagName("Status")(0).InnerText = "0") Then
                        For i As Integer = 0 To xmlnode.Count - 1
                            trackingno(i) = xmlnode(i).SelectSingleNode("TrackingNumber").InnerText
                        Next
                    Else

                    End If
                Catch ex As Exception

                End Try
                Try
                    If AddConsigneexml.GetElementsByTagName("Error").Count > 0 Then
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & AddConsigneexml.GetElementsByTagName("ErrorMessage")(0).InnerText
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        ErrorResponse = ErrorResponse
                        'Return ErrorResponse
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    End If
                Catch ex As Exception

                End Try
            Catch ex As Exception

            End Try
            Dim Labelstr As String = ""
            Try
                Labelstr = GETLABELS(sxml, tar)
                Dim GETLABELSxml As New XmlDocument
                GETLABELSxml.LoadXml(Labelstr)
                Try
                    Dim Labeldata As String = ""
                    If GETLABELSxml.GetElementsByTagName("Error").Count > 0 Then
                        ErrorResponse = ""
                        ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & GETLABELSxml.GetElementsByTagName("ErrorMessage")(0).InnerText
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        ErrorResponse = ErrorResponse
                        'Return ErrorResponse
                        Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                            sw.Write(ErrorResponse)
                        End Using
                        Return ""
                    Else
                        Try
                            If (Myxml.GetElementsByTagName("LabelReturnType")(0).InnerText = "ZPL") Then
                                Labeldata = GETLABELSxml.GetElementsByTagName("label")(0).InnerText
                                labelurl(0) = labelpath & trackingno(0) & "_" & 0 & ".ZPL"
                                Dim base64byte() As Byte = Convert.FromBase64String(Labeldata)
                                Dim obj As FileStream = File.Create(labelpath & trackingno(0) & "_" & 0 & ".ZPL")
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()
                                'Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & labelurl(0) & "</LabelUrl>" & vbCrLf
                                label_image_byte_code = label_image_byte_code & "<ZPLImageData>" & Labeldata & "</ZPLImageData>" & vbCrLf

                            ElseIf (Myxml.GetElementsByTagName("LabelReturnType")(0).InnerText = "PDF") Then
                                Labeldata = GETLABELSxml.GetElementsByTagName("label")(0).InnerText
                                labelurl(0) = labelpath & trackingno(0) & "_" & 0 & ".PDF"
                                Dim base64byte() As Byte = Convert.FromBase64String(Labeldata)
                                Dim obj As FileStream = File.Create(labelpath & trackingno(0) & "_" & 0 & ".PDF")
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()

                                'Imagedata_Tags = Imagedata_Tags & "<PDFUrl>" & labelurl(0) & "</PDFUrl>" & vbCrLf
                                label_image_byte_code = label_image_byte_code & "<PDFLABEL>" & Labeldata & "</PDFLABEL>" & vbCrLf
                            Else
                                If (tar.ToUpper.Contains("ZPL")) Then
                                    Labeldata = GETLABELSxml.GetElementsByTagName("label")(0).InnerText
                                    labelurl(0) = labelpath & trackingno(0) & "_" & 0 & ".ZPL"
                                    Dim base64byte() As Byte = Convert.FromBase64String(Labeldata)
                                    Dim obj As FileStream = File.Create(labelpath & trackingno(0) & "_" & 0 & ".ZPL")
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()
                                    'Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & labelurl(0) & "</LabelUrl>" & vbCrLf
                                    label_image_byte_code = label_image_byte_code & "<ZPLImageData>" & Labeldata & "</ZPLImageData>" & vbCrLf

                                Else
                                    Labeldata = GETLABELSxml.GetElementsByTagName("label")(0).InnerText
                                    labelurl(0) = labelpath & trackingno(0) & "_" & 0 & ".PDF"
                                    Dim base64byte() As Byte = Convert.FromBase64String(Labeldata)
                                    Dim obj As FileStream = File.Create(labelpath & trackingno(0) & "_" & 0 & ".PDF")
                                    obj.Write(base64byte, 0, base64byte.Length)
                                    obj.Close()

                                    'Imagedata_Tags = Imagedata_Tags & "<PDFUrl>" & labelurl(0) & "</PDFUrl>" & vbCrLf
                                    label_image_byte_code = label_image_byte_code & "<PDFLABEL>" & Labeldata & "</PDFLABEL>" & vbCrLf
                                End If
                            End If
                        Catch ex As Exception
                            If (tar.ToUpper.Contains("ZPL")) Then
                                Labeldata = GETLABELSxml.GetElementsByTagName("label")(0).InnerText
                                labelurl(0) = labelpath & trackingno(0) & "_" & 0 & ".ZPL"
                                Dim base64byte() As Byte = Convert.FromBase64String(Labeldata)
                                Dim obj As FileStream = File.Create(labelpath & trackingno(0) & "_" & 0 & ".ZPL")
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()
                                'Imagedata_Tags = Imagedata_Tags & "<LabelUrl>" & labelurl(0) & "</LabelUrl>" & vbCrLf
                                label_image_byte_code = label_image_byte_code & "<ZPLImageData>" & Labeldata & "</ZPLImageData>" & vbCrLf

                            Else
                                Labeldata = GETLABELSxml.GetElementsByTagName("label")(0).InnerText
                                labelurl(0) = labelpath & trackingno(0) & "_" & 0 & ".PDF"
                                Dim base64byte() As Byte = Convert.FromBase64String(Labeldata)
                                Dim obj As FileStream = File.Create(labelpath & trackingno(0) & "_" & 0 & ".PDF")
                                obj.Write(base64byte, 0, base64byte.Length)
                                obj.Close()

                                'Imagedata_Tags = Imagedata_Tags & "<PDFUrl>" & labelurl(0) & "</PDFUrl>" & vbCrLf
                                label_image_byte_code = label_image_byte_code & "<PDFLABEL>" & Labeldata & "</PDFLABEL>" & vbCrLf
                            End If
                        End Try
                        '**************************************PrintingCode****************************
                        Try
                            If labelurl(0).Trim().ToUpper().Contains(".PDF") Then
                                Try
                                    RunExecutable(strPdfEXE, "/t """ & labelurl(0) & """ """ & globalprinter & """")
                                Catch ex As Exception
                                End Try
                            Else
                                Try
                                    Dim zpldata As String = ""
                                    Using sr As New StreamReader(labelurl(0))
                                        zpldata = sr.ReadToEnd
                                    End Using
                                    RawPrinterHelper.printgltl(globalprinter, zpldata)
                                Catch ex As Exception
                                End Try
                            End If
                        Catch ex As Exception
                        End Try
                    End If
                Catch ex As Exception

                End Try
            Catch ex As Exception
            End Try

            Dim BOLURL As String = ""

            Dim ResultMs As String = ""
            Try
                ResultMs = ResultMs & "<Response>" & vbCrLf
                ResultMs = ResultMs & "<SIN>"
                ResultMs = ResultMs & trackingno(0)
                ResultMs = ResultMs & "</SIN>" & vbCrLf
                ResultMs = ResultMs & "<TotalFreight>" + TotalFreight.ToString("#0.00") + "</TotalFreight>" & vbCrLf
                ResultMs = ResultMs & "<TotalDiscountedFreight>" + TotalFreight.ToString("#0.00") + "</TotalDiscountedFreight>" & vbCrLf
                For pc As Integer = 0 To packcount - 1
                    ResultMs = ResultMs & "<Package>" & vbCrLf
                    ResultMs = ResultMs & "<TrackingNumber>" & trackingno(pc) & "</TrackingNumber>" & vbCrLf
                    ResultMs = ResultMs & "<Freight>" + freight(0) + "</Freight>" & vbCrLf
                    ResultMs = ResultMs & "<DiscountedFreight>" + freight(0) + "</DiscountedFreight>" & vbCrLf
                    ResultMs = ResultMs & "<LabelUrl></LabelUrl> " & vbCrLf
                    ResultMs = ResultMs & "</Package>" & vbCrLf
                Next

                ResultMs = ResultMs & "<BOLUrl>" & BOLURL & "</BOLUrl>"
                ResultMs = ResultMs + "</Response>"
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(ResultMs)
                End Using
                Return ""
            Catch ex As Exception
            End Try

            Return ResultMs
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            'Return ErrorResponse
            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                sw.Write(ErrorResponse)
            End Using
            Return ""
        End Try



    End Function
    Public Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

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

    Private Sub PrintDocument2_PrintPage(ByVal sender As System.Object, ByVal e As System.Drawing.Printing.PrintPageEventArgs)
        Dim im As Drawing.Image
        im = Drawing.Image.FromFile(printstr)

        e.Graphics.DrawImage(im, 5, 5, 390, 600)

        Try
            im.Dispose()
        Catch ex As Exception
        End Try
    End Sub
    Public Function AddConsignmentRequest(ByVal strxml As String) As String
        Try
            MyXml.LoadXml(strxml)
            Dim URL As String = ""
            Try
                URL = MyXml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If URL = "" Then
                    URL = System.Configuration.ConfigurationManager.AppSettings("DXFREIGHTAPIURL")
                End If
            Catch ex As Exception

            End Try
            If URL = "" Then
                URL = "http://itd.dx-track.com/DespatchManager.API.Service.DM6Lite_test/DM6LiteService.svc/AddConsignment"
            End If
            Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim Request As String = ""
            Request = Request & <![CDATA[{]]>.Value
            'Request = Request & <![CDATA["BookInFlag":false,]]>.Value CustomerTransactionId
            Request = Request & <![CDATA["ConsignmentReference1":"]]>.Value & MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & <![CDATA[",]]>.Value
            Try

                Request = Request & <![CDATA["ConsignmentReference2":"]]>.Value & MyXml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & <![CDATA[",]]>.Value

            Catch ex As Exception
                Request = Request & <![CDATA["ConsignmentReference2":"]]>.Value & "" & <![CDATA[",]]>.Value

            End Try
            Request = Request & <![CDATA["Contents":[]]>.Value
            For i As Integer = 0 To packcount - 1
                Request = Request & <![CDATA[{]]>.Value
                Try
                    Request = Request & <![CDATA["ContentDescription":"]]>.Value & MyXml.GetElementsByTagName("PackageType")(i).InnerText & <![CDATA[",]]>.Value
                    Request = Request & <![CDATA["ContentDescriptionID":]]>.Value & GetDescriptionIDKey(MyXml.GetElementsByTagName("PackageType")(i).InnerText) & <![CDATA[,]]>.Value
                Catch ex As Exception

                End Try
                Try
                    If (MyXml.GetElementsByTagName("Height")(i).InnerText = "") Then
                        Request = Request & <![CDATA["ContentDimension1":]]>.Value & "0" & <![CDATA[,]]>.Value
                    Else
                        Request = Request & <![CDATA["ContentDimension1":]]>.Value & MyXml.GetElementsByTagName("Height")(i).InnerText & <![CDATA[,]]>.Value
                    End If

                Catch ex As Exception
                    Request = Request & <![CDATA["ContentDimension1":]]>.Value & "0" & <![CDATA[,]]>.Value
                End Try
                Try
                    If (MyXml.GetElementsByTagName("Width")(i).InnerText = "") Then
                        Request = Request & <![CDATA["ContentDimension2":]]>.Value & "0" & <![CDATA[,]]>.Value
                    Else
                        Request = Request & <![CDATA["ContentDimension2":]]>.Value & MyXml.GetElementsByTagName("Width")(i).InnerText & <![CDATA[,]]>.Value
                    End If
                Catch ex As Exception
                    Request = Request & <![CDATA["ContentDimension2":]]>.Value & "0" & <![CDATA[,]]>.Value
                End Try
                Try
                    If (MyXml.GetElementsByTagName("Length")(i).InnerText = "") Then
                        Request = Request & <![CDATA["ContentDimension3":]]>.Value & "0" & <![CDATA[,]]>.Value
                    Else
                        Request = Request & <![CDATA["ContentDimension3":]]>.Value & MyXml.GetElementsByTagName("Length")(i).InnerText & <![CDATA[,]]>.Value
                    End If
                Catch ex As Exception
                    Request = Request & <![CDATA["ContentDimension3":]]>.Value & "0" & <![CDATA[,]]>.Value

                End Try
                Try
                    Request = Request & <![CDATA["ContentQuantity":]]>.Value & MyXml.GetElementsByTagName("ContentQuantity")(i).InnerText & <![CDATA[,]]>.Value
                Catch ex As Exception
                    Request = Request & <![CDATA["ContentQuantity":]]>.Value & "1" & <![CDATA[,]]>.Value
                End Try
                Request = Request & <![CDATA["ContentTotalWeight":]]>.Value & MyXml.GetElementsByTagName("WeightValue")(i).InnerText & <![CDATA[]]>.Value
                'Request = Request & <![CDATA[}]]>.Value
                If (packcount > 1) Then
                    If ((packcount - 1) > i) Then
                        Request = Request & "}" & "," & vbCrLf
                    Else
                        Request = Request & "}" & vbCrLf
                    End If
                Else
                    Request = Request & "}" & vbCrLf
                End If
            Next
            Request = Request & <![CDATA[],]]>.Value
            Request = Request & <![CDATA["DXAccountNumber":"]]>.Value & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA[",]]>.Value
            'Request = Request & <![CDATA["DeliveryAccountNumber":"]]>.Value & MyXml.GetElementsByTagName("OriginCenterID")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["DeliveryAddress1":"]]>.Value & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["DeliveryAddress2":"]]>.Value & shipTo.GetElementsByTagName("StreetLine2")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["DeliveryAddress3":"]]>.Value & shipTo.GetElementsByTagName("StreetLine3")(0).InnerText & <![CDATA[",]]>.Value
            'Request = Request & <![CDATA["DeliveryAddress4":"]]>.Value & shipTo.GetElementsByTagName("StreetLine1")(0).InnerText & <![CDATA[",]]>.Value
            'Request = Request & <![CDATA["DeliveryAddress5":"]]>.Value & shipTo.GetElementsByTagName("OriginCenterID")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["DeliveryContact":"]]>.Value & shipTo.GetElementsByTagName("Contact")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["DeliveryEmail":"]]>.Value & shipTo.GetElementsByTagName("Email")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["DeliveryName":"]]>.Value & shipTo.GetElementsByTagName("CompanyName")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["DeliveryPhoneNumber":"]]>.Value & shipTo.GetElementsByTagName("Phone")(0).InnerText & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["DeliveryPostcode":"]]>.Value & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & <![CDATA[",]]>.Value
            'Request = Request & <![CDATA["InsuranceValue":0,]]>.Value
            Request = Request & <![CDATA["ManifestDate":"]]>.Value & ManifestDate & <![CDATA[",]]>.Value ' )/",1530090435094+0000
            If consignmentNumber <> "" Then
                Request = Request & <![CDATA["ConsignmentNumber":"]]>.Value & consignmentNumber & <![CDATA[",]]>.Value
            End If
            Try
                Request = Request & <![CDATA["OrigServiceCentre":"]]>.Value & MyXml.GetElementsByTagName("OriginCenterID")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
                Request = Request & <![CDATA["OrigServiceCentre":"]]>.Value & "" & <![CDATA[",]]>.Value
            End Try
            Request = Request & <![CDATA["PrintingUser":"",]]>.Value
            Request = Request & <![CDATA["PrivateAddress":false,]]>.Value

            Request = Request & <![CDATA["ServiceCode":"]]>.Value & GetServiceCode(MyXml.GetElementsByTagName("ServiceType")(0).InnerText) & <![CDATA["]]>.Value
            'Request = Request & <![CDATA["SpecialInstruction1":"test",]]>.Value
            'Request = Request & <![CDATA["SpecialInstruction2":"test",]]>.Value
            'Request = Request & <![CDATA["SpecialInstruction3":"test"]]>.Value
            Request = Request & <![CDATA[}]]>.Value
            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_DXFREIGHT_AddConsignment" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".json", True)
                    sw.WriteLine(Request)
                End Using
            Catch ex As Exception
            End Try
            Try
                Dim myrequest As HttpWebRequest = CType(WebRequest.Create(URL), HttpWebRequest)

                myrequest.Method = "POST"
                myrequest.ContentType = "application/json"
                Dim AuthHeader As String = "<AuthHeader><SessionKey>" & SessionKey & "</SessionKey></AuthHeader>"
                myrequest.Headers.Add("AuthHeader", AuthHeader)
                Dim data() As Byte
                Dim encoding1 As New ASCIIEncoding()
                data = encoding1.GetBytes(Request)
                myrequest.ContentLength = data.Length
                Dim newStream As Stream = myrequest.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()

                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                Dim ReceiveStream As Stream
                Dim Result As String = ""
                If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = HttpStatusCode.Created Then
                    ReceiveStream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Dim responseXML As String = ""
                    responseXML = readStream.ReadToEnd()
                    responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML
                    End Try
                End If
                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_DXFREIGHT_AddConsignment" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(Result)
                    End Using
                Catch ex As Exception
                End Try
                Dim Resultxml As New XmlDocument
                Resultxml.LoadXml(Result)
                If (Resultxml.GetElementsByTagName("Status")(0).InnerText = "0") Then
                    RoutingStream = Resultxml.GetElementsByTagName("RoutingStream")(0).InnerText
                    consignmentNumber = Resultxml.GetElementsByTagName("ConsignmentNumber")(0).InnerText
                    TrackingNumber = Resultxml.GetElementsByTagName("TrackingNumber")(0).InnerText
                Else
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & Resultxml.GetElementsByTagName("StatusMessage")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End If
                Return Result
            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim Result As String = ""
                Using dkStream As New StreamReader(response.GetResponseStream())

                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_DXFREIGHT_AddConsignment" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try

                    Dim responseXML As String = ""
                    responseXML = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                    responseXML = responseXML.Replace("[{", "")
                    responseXML = responseXML.Replace("}]", "")

                    Dim myjsonresult As XmlDocument = New XmlDocument()

                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML
                    End Try
                End Using

                Try
                    Dim MYRESXML As New XmlDocument
                    MYRESXML.LoadXml(Result)
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("Message")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & webExcp.Message
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End Try

            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try

    End Function

    Public Function GetConsignmentTrackingInfo(ByVal strxml As String, tar As String) As String
        Try
            MyXml.LoadXml(strxml)

            Dim TRACKURL As String = ""
            Try
                TRACKURL = MyXml.GetElementsByTagName("TRACKURL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If TRACKURL = "" Then
                    TRACKURL = System.Configuration.ConfigurationManager.AppSettings("DXFREIGHTTRACKAPIURL")
                End If
            Catch ex As Exception

            End Try
            If TRACKURL = "" Or TRACKURL = Nothing Then
                TRACKURL = "http://itd.dx-track.com/DespatchManager.API.Service.DM6Lite_test/DM6LiteService.svc/GetConsignmentTrackingInfo"
            End If

            Dim Request As String = ""
            Request = Request & <![CDATA[{]]>.Value
            Request = Request & <![CDATA["ConsignmentNumber":"]]>.Value & consignmentNumber & <![CDATA[",]]>.Value
            Request = Request & <![CDATA["RoutingStream":"]]>.Value & RoutingStream & <![CDATA["]]>.Value
            Request = Request & <![CDATA[}]]>.Value


            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_DXFREIGHT_TRACK" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".json", True)
                    sw.WriteLine(Request)
                End Using
            Catch ex As Exception
            End Try
            Try
                Dim myrequest As HttpWebRequest = CType(WebRequest.Create(TRACKURL), HttpWebRequest)

                myrequest.Method = "POST"
                myrequest.ContentType = "application/json"
                Dim AuthHeader As String = "<AuthHeader><SessionKey>" & SessionKey & "</SessionKey></AuthHeader>"
                myrequest.Headers.Add("AuthHeader", AuthHeader)
                Dim data() As Byte
                Dim encoding1 As New ASCIIEncoding()
                data = encoding1.GetBytes(Request)
                myrequest.ContentLength = data.Length
                Dim newStream As Stream = myrequest.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()

                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                Dim ReceiveStream As Stream
                Dim Result As String = ""
                If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = HttpStatusCode.Created Then
                    ReceiveStream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Dim responseXML As String = ""
                    responseXML = readStream.ReadToEnd()
                    responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML
                    End Try
                End If
                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_DXFREIGHT_TRACK" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(Result)
                    End Using
                Catch ex As Exception
                End Try
                Dim Resultxml As New XmlDocument
                Resultxml.LoadXml(Result)
                If (Resultxml.GetElementsByTagName("Status")(0).InnerText = "0") Then
                    'label_image_byte_code = Resultxml.GetElementsByTagName("label")(0).InnerText
                Else
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & Resultxml.GetElementsByTagName("StatusMessage")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End If
                Return Result
            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim Result As String = ""
                Using dkStream As New StreamReader(response.GetResponseStream())

                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_DXFREIGHT_TRACK" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try

                    Dim responseXML As String = ""
                    responseXML = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                    responseXML = responseXML.Replace("[{", "")
                    responseXML = responseXML.Replace("}]", "")

                    Dim myjsonresult As XmlDocument = New XmlDocument()

                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML
                    End Try
                End Using
                Dim MYRESXML As New XmlDocument
                MYRESXML.LoadXml(Result)
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("Message")(0).InnerText
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try

    End Function


    Public Function GETLABELS(ByVal strxml As String, tar As String) As String
        Try
            MyXml.LoadXml(strxml)

            Dim LABELURL As String = ""
            Try
                LABELURL = MyXml.GetElementsByTagName("LABELURL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If LABELURL = "" Then
                    LABELURL = System.Configuration.ConfigurationManager.AppSettings("DXFREIGHTLABELAPIURL")
                End If
            Catch ex As Exception

            End Try
            If LABELURL = "" Or LABELURL = Nothing Then
                LABELURL = "http://itd.dx-track.com/DespatchManager.API.Service.DM6Lite_test/DM6LiteService.svc/GetLabels"
            End If

            Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)

            Dim Request As String = ""
            Request = Request & <![CDATA[{]]>.Value
            Request = Request & <![CDATA["ConsignmentNumber":"]]>.Value & consignmentNumber & <![CDATA[",]]>.Value
            Try
                If (MyXml.GetElementsByTagName("LabelReturnType")(0).InnerText = "PDF") Then
                    Request = Request & <![CDATA["LabelReturnType":0,]]>.Value
                ElseIf (MyXml.GetElementsByTagName("LabelReturnType")(0).InnerText = "ZPL") Then
                    Request = Request & <![CDATA["LabelReturnType":1,]]>.Value
                ElseIf (MyXml.GetElementsByTagName("LabelReturnType")(0).InnerText = "Datamax") Then
                    Request = Request & <![CDATA["LabelReturnType":2,]]>.Value
                Else
                    If (tar.ToUpper.Contains("ZPL")) Then
                        Request = Request & <![CDATA["LabelReturnType":1,]]>.Value
                    Else
                        Request = Request & <![CDATA["LabelReturnType":0,]]>.Value
                    End If
                End If
            Catch ex As Exception
                If (tar.ToUpper.Contains("ZPL")) Then
                    Request = Request & <![CDATA["LabelReturnType":1,]]>.Value
                Else
                    Request = Request & <![CDATA["LabelReturnType":0,]]>.Value
                End If
            End Try

            Request = Request & <![CDATA["PDFLabelConfig":{]]>.Value
            Try
                If (MyXml.GetElementsByTagName("labelSetup")(0).InnerText <> "") Then
                    Request = Request & <![CDATA["labelSetup":]]>.Value & MyXml.GetElementsByTagName("labelSetup")(0).InnerText & <![CDATA[,]]>.Value
                Else
                    Request = Request & <![CDATA["labelSetup":]]>.Value & "1" & <![CDATA[,]]>.Value
                End If
            Catch ex As Exception
                Request = Request & <![CDATA["labelSetup":]]>.Value & "1" & <![CDATA[,]]>.Value
            End Try
            Try
                If (MyXml.GetElementsByTagName("labelSetup")(0).InnerText = "2") Then
                    Request = Request & <![CDATA["startingPosition":]]>.Value & MyXml.GetElementsByTagName("startingPosition")(0).InnerText & <![CDATA[]]>.Value
                Else
                    Request = Request & <![CDATA["startingPosition":1]]>.Value
                End If
            Catch ex As Exception
                Request = Request & <![CDATA["startingPosition":1]]>.Value
            End Try
            Request = Request & <![CDATA[},]]>.Value
            Try
                If (MyXml.GetElementsByTagName("PrintSelection")(0).InnerText.ToUpper = "DEFAULT") Then
                    Request = Request & <![CDATA["PrintSelection":0,]]>.Value
                ElseIf (MyXml.GetElementsByTagName("PrintSelection")(0).InnerText.ToUpper = "UNPRINTED") Then
                    Request = Request & <![CDATA["PrintSelection":1,]]>.Value
                ElseIf (MyXml.GetElementsByTagName("PrintSelection")(0).InnerText.ToUpper = "ALL") Then
                    Request = Request & <![CDATA["PrintSelection":2,]]>.Value
                Else
                    Request = Request & <![CDATA["PrintSelection":0,]]>.Value
                End If
            Catch ex As Exception
                Request = Request & <![CDATA["PrintSelection":0,]]>.Value
            End Try
            Request = Request & <![CDATA["RoutingStream":"]]>.Value & RoutingStream & <![CDATA["]]>.Value
            Request = Request & <![CDATA[}]]>.Value
            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_DXFREIGHT_GETLABEL" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".json", True)
                    sw.WriteLine(Request)
                End Using
            Catch ex As Exception
            End Try
            Try
                Dim myrequest As HttpWebRequest = CType(WebRequest.Create(LABELURL), HttpWebRequest)

                myrequest.Method = "POST"
                myrequest.ContentType = "application/json"
                Dim AuthHeader As String = "<AuthHeader><SessionKey>" & SessionKey & "</SessionKey></AuthHeader>"
                myrequest.Headers.Add("AuthHeader", AuthHeader)
                Dim data() As Byte
                Dim encoding1 As New ASCIIEncoding()
                data = encoding1.GetBytes(Request)
                myrequest.ContentLength = data.Length
                Dim newStream As Stream = myrequest.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()

                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                Dim ReceiveStream As Stream
                Dim Result As String = ""
                If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = HttpStatusCode.Created Then
                    ReceiveStream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Dim responseXML As String = ""
                    responseXML = readStream.ReadToEnd()
                    responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML
                    End Try
                End If
                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_DXFREIGHT_GETLABEL" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(Result)
                    End Using
                Catch ex As Exception
                End Try
                Dim Resultxml As New XmlDocument
                Resultxml.LoadXml(Result)
                If (Resultxml.GetElementsByTagName("Status")(0).InnerText = "0") Then
                    'label_image_byte_code = Resultxml.GetElementsByTagName("label")(0).InnerText
                Else
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & Resultxml.GetElementsByTagName("StatusMessage")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End If
                Return Result
            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim Result As String = ""
                Using dkStream As New StreamReader(response.GetResponseStream())

                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_DXFREIGHT_GETLABEL" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try

                    Dim responseXML As String = ""
                    responseXML = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                    responseXML = responseXML.Replace("[{", "")
                    responseXML = responseXML.Replace("}]", "")

                    Dim myjsonresult As XmlDocument = New XmlDocument()

                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML
                    End Try
                End Using
                Dim MYRESXML As New XmlDocument
                MYRESXML.LoadXml(Result)
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("Message")(0).InnerText
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try

    End Function

    Public Function GetServiceCode(ByVal strxml As String) As String
        Dim ServiceID As String = ""
        If (strxml.ToUpper.Replace(" ", "") = "OVERNIGHT") Then
            ServiceID = "ON"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "3DAY") Then
            ServiceID = "3D"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "OVERNIGHT9:30") Then
            ServiceID = "930"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "OVERNIGHTPRENOON") Then
            ServiceID = "AM"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "SATURDAY") Then
            ServiceID = "SAT"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "SATURDAY9:30") Then
            ServiceID = "S93"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "2MANSTANDARD") Then
            ServiceID = "H2"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "2MANOVERNIGHT") Then
            ServiceID = "H1"
        Else
            ServiceID = "H1"
        End If
        Return ServiceID
    End Function


    Public Function GetDescriptionIDKey(ByVal strxml As String) As String
        Dim DescriptionId As String = ""
        If (strxml.ToUpper = "CARTONKG") Then
            DescriptionId = "1"
        ElseIf (strxml.ToUpper = "KILOS") Then
            DescriptionId = "2"
        ElseIf (strxml.ToUpper = "LENGTH") Then
            DescriptionId = "3"
        ElseIf (strxml.ToUpper.Replace(" ", "") = "LENGTHGREATERTHAN3METERS") Then
            DescriptionId = "4"
        ElseIf (strxml.ToUpper = "IDW") Then
            DescriptionId = "5"
        ElseIf (strxml.ToUpper = "PALLET") Then
            DescriptionId = "6"
        ElseIf (strxml.ToUpper = "NIGHTPAK") Then
            DescriptionId = "7"
        ElseIf (strxml.ToUpper = "DOCPAK") Then
            DescriptionId = "8"
        ElseIf (strxml.ToUpper = "CARTONCA") Then
            DescriptionId = "9"
        ElseIf (strxml.ToUpper = "EUROBAG") Then
            DescriptionId = "10"
        Else
            DescriptionId = "10"
        End If
        Return DescriptionId
    End Function


    Public Function GetSessionKey(ByVal strxml As String) As String
        Try
            MyXml.LoadXml(strxml)
            Dim SessionURL As String = ""
            Try
                SessionURL = MyXml.GetElementsByTagName("SESSIONURL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If SessionURL = "" Then
                    SessionURL = System.Configuration.ConfigurationManager.AppSettings("DXFREIGHTSESSIONAPIURL")
                End If
            Catch ex As Exception

            End Try
            If SessionURL = "" Or SessionURL = Nothing Then
                SessionURL = "http://itd.dx-track.com/DespatchManager.API.Service.DM6Lite_test/DM6LiteService.svc/GetSessionKey"
            End If
            Dim Request As String = ""
            Request = Request & <![CDATA[{]]>.Value
            Request = Request & <![CDATA["DXAccountNumber":"]]>.Value & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & <![CDATA[",]]>.Value
            Try
                Request = Request & <![CDATA["OrigServiceCentre":"]]>.Value & MyXml.GetElementsByTagName("OriginCenterID")(0).InnerText & <![CDATA[",]]>.Value
            Catch ex As Exception
                Request = Request & <![CDATA["OrigServiceCentre":"]]>.Value & "" & <![CDATA[",]]>.Value
            End Try
            Request = Request & <![CDATA["Password":"]]>.Value & MyXml.GetElementsByTagName("Password")(0).InnerText & <![CDATA["]]>.Value
            Request = Request & <![CDATA[}]]>.Value
            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_DXFREIGHT_SESSION" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".json", True)
                    sw.WriteLine(Request)
                End Using
            Catch ex As Exception
            End Try
            Try
                Dim myrequest As HttpWebRequest = CType(WebRequest.Create(SessionURL), HttpWebRequest)
                myrequest.Method = "POST"
                myrequest.ContentType = "application/json"
                Dim data() As Byte
                Dim encoding1 As New ASCIIEncoding()
                data = encoding1.GetBytes(Request)
                myrequest.ContentLength = data.Length
                Dim newStream As Stream = myrequest.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()

                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myResponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                Dim ReceiveStream As Stream
                Dim Result As String = ""
                If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = HttpStatusCode.Created Then
                    ReceiveStream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Dim responseXML As String = ""
                    responseXML = readStream.ReadToEnd()
                    Dim obj As DXFREIGHTResponseXml
                    obj = JsonConvert.DeserializeObject(Of DXFREIGHTResponseXml)(responseXML)
                    ManifestDate = obj.SessionExpiration
                    responseXML = "{ ""rootNode"": {" + responseXML.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"
                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML
                    End Try
                End If
                Dim Resultxml As New XmlDocument
                Resultxml.LoadXml(Result)
                Try
                    Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_DXFREIGHT_SESSION" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                        sw.WriteLine(Result)
                    End Using
                Catch ex As Exception
                End Try
                If (Resultxml.GetElementsByTagName("Status")(0).InnerText = "0") Then

                Else
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & Resultxml.GetElementsByTagName("StatusMessage")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End If
                SessionKey = Resultxml.GetElementsByTagName("SessionKey")(0).InnerText
                Return Result
            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim Result As String = ""
                Using dkStream As New StreamReader(response.GetResponseStream())

                    Dim dkerror As String = dkStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_DXFREIGHT_SESSION" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try

                    Dim responseXML As String = ""
                    responseXML = "{ ""rootNode"": {" + dkerror.Trim().TrimStart("{"c).TrimEnd("}"c) + "} }"

                    responseXML = responseXML.Replace("[{", "")
                    responseXML = responseXML.Replace("}]", "")

                    Dim myjsonresult As XmlDocument = New XmlDocument()

                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(responseXML), XmlDocument)
                        Result = myjsonresult.InnerXml
                    Catch ex As Exception
                        Result = responseXML
                    End Try
                End Using
                Dim MYRESXML As New XmlDocument
                MYRESXML.LoadXml(Result)
                ErrorResponse = ""
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("Message")(0).InnerText
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try

    End Function


    Private Function RemovesplCharacters(ByVal pstrDate As [String]) As [String]
        Dim str As [String] = ""
        For i As Integer = 0 To pstrDate.Length - 1
            If Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) >= 48 AndAlso Convert.ToInt32(Convert.ToChar(pstrDate(i).ToString())) <= 57 Then
                str = str + pstrDate(i).ToString()
            End If
        Next
        Return str
    End Function

    Public Function GetSessionKeyDXTWOMAN(ByVal strxml As String) As String
        Try
            MyXml.LoadXml(strxml)
            Dim LoginSoapActionURL As String = ""
            Dim Username As String = ""
            Dim password As String = ""
            Try
                LoginSoapActionURL = MyXml.GetElementsByTagName("LoginSoapAction")(0).InnerText
            Catch ex As Exception

            End Try
            If LoginSoapActionURL = "" Or LoginSoapActionURL = Nothing Then
                LoginSoapActionURL = "http://www.nightfreight.com/webservices/Login"
            End If
            Try
                Username = MyXml.GetElementsByTagName("DXTWOMANUserID")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                password = MyXml.GetElementsByTagName("DXTWOMANPassword")(0).InnerText
            Catch ex As Exception
            End Try
            Dim Request As String = ""
            Try
                Request = Request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:web=""http://www.nightfreight.com/webservices"">" & vbCrLf
                Request = Request & "<soapenv:Header/>" & vbCrLf
                Request = Request & "<soapenv:Body>" & vbCrLf
                Request = Request & "<web:Login>" & vbCrLf
                Request = Request & "<web:username>" & Username & "</web:username>" & vbCrLf
                Request = Request & "<web:password>" & password & "</web:password>" & vbCrLf
                Request = Request & "</web:Login>" & vbCrLf
                Request = Request & "</soapenv:Body>" & vbCrLf
                Request = Request & "</soapenv:Envelope>" & vbCrLf
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try
            Try
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim myrequest As HttpWebRequest = CType(WebRequest.Create(DXTWOMANURL), HttpWebRequest)
                myrequest.Method = "POST"
                myrequest.ContentType = "text/xml;charset=UTF-8"
                myrequest.Headers.Add("SOAPAction", LoginSoapActionURL)
                Dim data() As Byte
                Dim encoding1 As New ASCIIEncoding()
                data = encoding1.GetBytes(Request)
                myrequest.ContentLength = data.Length
                Dim newStream As Stream = myrequest.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()
                Dim myResponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim ReceiveStream As Stream
                If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = HttpStatusCode.Created Then
                    ReceiveStream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Dim responseXML As String = ""
                    responseXML = readStream.ReadToEnd()
                    Dim Resultxml As New XmlDocument
                    Resultxml.LoadXml(responseXML)
                    If (Resultxml.GetElementsByTagName("IsAuthenticated")(0).InnerText.ToUpper() = "TRUE") Then
                        SessionKeyDXTWOMAN = Resultxml.GetElementsByTagName("SessionKey")(0).InnerText
                        Return ""
                    Else
                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & "Authentication Failed.Please check User Name and Password."
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Return ErrorResponse
                    End If
                End If
            Catch webExcp As System.Net.WebException
                Dim response As HttpWebResponse = webExcp.Response
                Try
                    Using dkStream As New StreamReader(response.GetResponseStream())
                        Dim dkerror As String = dkStream.ReadToEnd()
                        Dim errorxml As XmlDocument = New XmlDocument
                        errorxml.LoadXml(dkerror)
                        'errorxml.LoadXml(dkerror)
                        ErrorResponse = ""
                        ErrorResponse = "<Result>"
                        ErrorResponse = ErrorResponse & "<Message>Error</Message>"
                        ErrorResponse = ErrorResponse & "<Error>" & errorxml.GetElementsByTagName("faultstring")(0).InnerText & "</Error>"
                        ErrorResponse = ErrorResponse & "</Result>"
                        Return ErrorResponse
                    End Using
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = ErrorResponse & "<ShipResult>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>" & vbCrLf
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & webExcp.Message + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" & vbCrLf
                    ErrorResponse = ErrorResponse & "</Error>" & vbCrLf
                    ErrorResponse = (ErrorResponse & "</ShipResult>") + Environment.NewLine
                    Return ErrorResponse
                End Try
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try
        Return ""
    End Function
    Public Function BookSlotType(ByVal strxml As String) As String
        Try
            MyXml.LoadXml(strxml)
            Dim TypeFlag As String = ""
            Dim DeliveryInstructions As String = ""
            Dim ProductDescription As String = ""
            Dim Directions As String = ""
            Dim EmailNotification As String = ""
            Dim packcount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
            Dim shipFrom As New XmlDocument
            shipFrom.LoadXml(MyXml.GetElementsByTagName("Sender")(0).OuterXml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim Referencexml As New XmlDocument
            Referencexml.LoadXml(MyXml.GetElementsByTagName("Referencedetails")(0).OuterXml)
            Dim Request As String = ""
            Dim BookSlotTypedSoapActionURL As String = ""
            Try
                BookSlotTypedSoapActionURL = MyXml.GetElementsByTagName("DXTWOMANSoapActionURL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If BookSlotTypedSoapActionURL = "" Or BookSlotTypedSoapActionURL Is Nothing Then
                    BookSlotTypedSoapActionURL = System.Configuration.ConfigurationManager.AppSettings("DXTWOMANSOAPACTIONURL")
                End If
            Catch ex As Exception

            End Try
            If BookSlotTypedSoapActionURL = "" Or BookSlotTypedSoapActionURL = Nothing Then
                BookSlotTypedSoapActionURL = "http://www.nightfreight.com/webservices/BookSlotTyped"
            End If
            Try
                TypeFlag = MyXml.GetElementsByTagName("TypeFlag")(0).InnerText
            Catch ex As Exception
            End Try
            Try
                DeliveryInstructions = MyXml.GetElementsByTagName("DeliveryInstructions")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                ProductDescription = MyXml.GetElementsByTagName("PackageType")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                Directions = MyXml.GetElementsByTagName("Directions")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                EmailNotification = MyXml.GetElementsByTagName("EmailNotification")(0).InnerText
            Catch ex As Exception

            End Try
            If TypeFlag.ToUpper() = "DELIVERY" Then
                TypeFlag = "D"
            ElseIf TypeFlag.ToUpper() = "COLLECTION" Then
                TypeFlag = "C"
            ElseIf TypeFlag.ToUpper() = "BOTH" Then
                TypeFlag = "B"
            Else
                TypeFlag = "D"
            End If
            Try
                Request = Request & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:web=""http://www.nightfreight.com/webservices"">" & vbCrLf
                Request = Request & "<soapenv:Header>" & vbCrLf
                Request = Request & "<web:AuthHeader>" & vbCrLf
                Request = Request & "<web:SessionKey>" & SessionKeyDXTWOMAN & "</web:SessionKey>" & vbCrLf
                Request = Request & "</web:AuthHeader>" & vbCrLf
                Request = Request & "</soapenv:Header>" & vbCrLf
                Request = Request & "<soapenv:Body>" & vbCrLf
                Request = Request & "<web:BookSlotTyped>" & vbCrLf
                Request = Request & "<web:ConsignmentInfo>" & vbCrLf
                Request = Request & "<web:TypeFlag>" & TypeFlag & "</web:TypeFlag>" & vbCrLf
                Request = Request & "<web:CustomerOrderNumber>" & MyXml.GetElementsByTagName("CustomerTransactionId")(0).InnerText & "</web:CustomerOrderNumber>" & vbCrLf
                Request = Request & "<web:CustomerOrderNumber2>" & Referencexml.GetElementsByTagName("CUSTOMERREFERENCE")(0).InnerText & "</web:CustomerOrderNumber2>" & vbCrLf
                Request = Request & "<web:NFAccountnumber>" & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & "</web:NFAccountnumber>" & vbCrLf
                'Type of Delivery
                If TypeFlag = "B" Then
                    If MyXml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper() = "KGS" Or MyXml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper() = "KG" Then
                        Request = Request & "<web:TotalDeliveryWeight>" & MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & "</web:TotalDeliveryWeight>" & vbCrLf
                        Request = Request & "<web:TotalCollectionWeight>" & MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & "</web:TotalCollectionWeight>" & vbCrLf
                    Else
                        Request = Request & "<web:TotalDeliveryWeight>" & Convert.ToDouble(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText) * 0.45359237 & "</web:TotalDeliveryWeight>" & vbCrLf
                        Request = Request & "<web:TotalCollectionWeight>" & Convert.ToDouble(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText) * 0.45359237 & "</web:TotalCollectionWeight>" & vbCrLf
                    End If
                    Request = Request & "<web:NumberOfItemsToDeliver>" & MyXml.GetElementsByTagName("PackageCount")(0).InnerText & "</web:NumberOfItemsToDeliver>" & vbCrLf
                    Request = Request & "<web:NumberOfItemsToCollect>" & MyXml.GetElementsByTagName("PackageCount")(0).InnerText & "</web:NumberOfItemsToCollect>" & vbCrLf
                ElseIf TypeFlag = "D" Then
                    If MyXml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper() = "KGS" Or MyXml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper() = "KG" Then
                        Request = Request & "<web:TotalDeliveryWeight>" & MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & "</web:TotalDeliveryWeight>" & vbCrLf
                    Else
                        Request = Request & "<web:TotalDeliveryWeight>" & Convert.ToDouble(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText) * 0.45359237 & "</web:TotalDeliveryWeight>" & vbCrLf
                    End If
                    Request = Request & "<web:NumberOfItemsToDeliver>" & MyXml.GetElementsByTagName("PackageCount")(0).InnerText & "</web:NumberOfItemsToDeliver>" & vbCrLf
                ElseIf TypeFlag = "C" Then
                    If MyXml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper() = "KGS" Or MyXml.GetElementsByTagName("WeightUnits")(0).InnerText.ToUpper() = "KG" Then
                        Request = Request & "<web:TotalCollectionWeight>" & MyXml.GetElementsByTagName("TotalWeight")(0).InnerText & "</web:TotalCollectionWeight>" & vbCrLf
                    Else
                        Request = Request & "<web:TotalCollectionWeight>" & Convert.ToDouble(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText) * 0.45359237 & "</web:TotalCollectionWeight>" & vbCrLf
                    End If
                    Request = Request & "<web:NumberOfItemsToCollect>" & MyXml.GetElementsByTagName("PackageCount")(0).InnerText & "</web:NumberOfItemsToCollect>" & vbCrLf
                End If

                'Recipent Address
                Request = Request & "<web:DeliveryAddress1>" & removeSplcharactersXML(shipTo.GetElementsByTagName("StreetLine1")(0).InnerText) & "</web:DeliveryAddress1>" & vbCrLf
                Request = Request & "<web:DeliveryAddress2>" & removeSplcharactersXML(shipTo.GetElementsByTagName("StreetLine2")(0).InnerText) & "</web:DeliveryAddress2>" & vbCrLf
                Request = Request & "<web:DeliveryAddress3>" & removeSplcharactersXML(shipTo.GetElementsByTagName("StreetLine3")(0).InnerText) & "</web:DeliveryAddress3>" & vbCrLf
                Request = Request & "<web:DeliveryAddress4></web:DeliveryAddress4>" & vbCrLf
                Request = Request & "<web:DeliveryPostcode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</web:DeliveryPostcode>" & vbCrLf
                Request = Request & "<web:DeliveryTitle></web:DeliveryTitle>" & vbCrLf
                Request = Request & "<web:DeliveryForename>" & removeSplcharactersXML(shipTo.GetElementsByTagName("CompanyName")(0).InnerText) & "</web:DeliveryForename>" & vbCrLf
                Request = Request & "<web:DeliverySurname></web:DeliverySurname>" & vbCrLf
                Request = Request & "<web:DeliveryTelephoneNumber1>" & shipTo.GetElementsByTagName("Phone")(0).InnerText & "</web:DeliveryTelephoneNumber1>" & vbCrLf
                Request = Request & "<web:DeliveryTelephoneNumber2></web:DeliveryTelephoneNumber2>" & vbCrLf
                Request = Request & "<web:DeliveryTelephoneNumber3></web:DeliveryTelephoneNumber3>" & vbCrLf
                Request = Request & "<web:DeliveryEmail>" & shipTo.GetElementsByTagName("Email")(0).InnerText & "</web:DeliveryEmail>" & vbCrLf


                Request = Request & "<web:OrderDate>" & MyXml.GetElementsByTagName("ShipDate")(0).InnerText.Replace("-", "") & "</web:OrderDate>" & vbCrLf
                Request = Request & "<web:DeliveryInstructions>" & DeliveryInstructions & "</web:DeliveryInstructions>" & vbCrLf
                If TypeFlag = "B" Then
                    Request = Request & "<web:DeliveryProductDescription>" & ProductDescription & "</web:DeliveryProductDescription>" & vbCrLf
                    Request = Request & "<web:CollectionProductDescription>" & ProductDescription & "</web:CollectionProductDescription>" & vbCrLf
                ElseIf TypeFlag = "D" Then
                    Request = Request & "<web:DeliveryProductDescription>" & ProductDescription & "</web:DeliveryProductDescription>" & vbCrLf
                ElseIf TypeFlag = "C" Then
                    Request = Request & "<web:CollectionProductDescription>" & ProductDescription & "</web:CollectionProductDescription>" & vbCrLf
                End If
                Request = Request & "<web:Directions>" & Directions & "</web:Directions>" & vbCrLf
                If EmailNotification.ToUpper() = "TRUE" Then
                    Request = Request & "<web:MethodOfNotification>E</web:MethodOfNotification>" & vbCrLf
                Else
                    Request = Request & "<web:MethodOfNotification>N</web:MethodOfNotification>" & vbCrLf
                End If
                'Delivery date

                Request = Request & "<web:DeliveryDate>" & DeliveryDate & "</web:DeliveryDate>" & vbCrLf
                Request = Request & "<web:RoundNumber>" & RoundNumber & "</web:RoundNumber>" & vbCrLf
                Request = Request & "<web:Depot>" & Depot & "</web:Depot>" & vbCrLf
                Request = Request & "<web:InsReq>N</web:InsReq>" & vbCrLf
                If TypeFlag = "B" Then
                    Request = Request & "<web:AdditionalService>XX</web:AdditionalService>" & vbCrLf
                    Request = Request & "<web:AdditionalServiceColl>XX</web:AdditionalServiceColl>" & vbCrLf
                ElseIf TypeFlag = "D" Then
                    Request = Request & "<web:AdditionalService>XX</web:AdditionalService>" & vbCrLf
                ElseIf TypeFlag = "C" Then
                    Request = Request & "<web:AdditionalServiceColl>XX</web:AdditionalServiceColl>" & vbCrLf
                End If
                Request = Request & "<web:LocalAccountID></web:LocalAccountID>" & vbCrLf
                Request = Request & "<web:ExpressDeliveryType></web:ExpressDeliveryType>" & vbCrLf
                Request = Request & "</web:ConsignmentInfo>" & vbCrLf
                Request = Request & "</web:BookSlotTyped>" & vbCrLf
                Request = Request & "</soapenv:Body>" & vbCrLf
                Request = Request & "</soapenv:Envelope>" & vbCrLf
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try
            Try
                Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Request_DXFREIGHT_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") & ".xml", True)
                    sw.WriteLine(Request)
                End Using
            Catch ex As Exception
            End Try
            Try
                Dim myrequest As HttpWebRequest = CType(WebRequest.Create(DXTWOMANURL), HttpWebRequest)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myrequest.Method = "POST"
                myrequest.ContentType = "text/xml;charset=UTF-8"
                'Dim AuthHeader As String = "<AuthHeader><SessionKey>" & SessionKey & "</SessionKey></AuthHeader>"
                myrequest.Headers.Add("SOAPAction", BookSlotTypedSoapActionURL)
                Dim data() As Byte
                Dim encoding1 As New ASCIIEncoding()
                data = encoding1.GetBytes(Request)
                myrequest.ContentLength = data.Length
                Dim newStream As Stream = myrequest.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()
                Dim myResponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim ReceiveStream As Stream
                Dim Result As String = ""
                If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = HttpStatusCode.Created Then
                    ReceiveStream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Dim responseXML As String = ""
                    responseXML = readStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "Response_DXFREIGHT_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(responseXML)
                        End Using
                    Catch ex As Exception
                    End Try
                    Dim Resultxml As New XmlDocument
                    Resultxml.LoadXml(responseXML)
                    Try
                        If (Resultxml.GetElementsByTagName("faultstring")(0).InnerText.ToUpper() <> "") Then
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & Resultxml.GetElementsByTagName("faultstring")(0).InnerText.ToUpper
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Return ErrorResponse
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If (Resultxml.GetElementsByTagName("DeliveryConsignmentNumber")(0).InnerText.ToUpper() = "DENIED") Then
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & "Consignment Number Denied for DX"
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Return ErrorResponse
                        ElseIf (Resultxml.GetElementsByTagName("CollectionConsignmentNumber")(0).InnerText.ToUpper() = "DENIED") Then
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & "Consignment Number Denied for DX"
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Return ErrorResponse
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If (Resultxml.GetElementsByTagName("DeliveryConsignmentNumber")(0).InnerText.ToUpper() <> "DENIED") Then
                            consignmentNumber = Resultxml.GetElementsByTagName("DeliveryConsignmentNumber")(0).InnerText
                            Return ""
                        ElseIf (Resultxml.GetElementsByTagName("CollectionConsignmentNumber")(0).InnerText.ToUpper() <> "DENIED") Then
                            consignmentNumber = Resultxml.GetElementsByTagName("CollectionConsignmentNumber")(0).InnerText
                            Return ""
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim Result As String = ""
                Dim dkerror As String = ""
                Using dkStream As New StreamReader(response.GetResponseStream())
                    dkerror = dkStream.ReadToEnd()
                    Try
                        Using sw As New System.IO.StreamWriter(System.Configuration.ConfigurationManager.AppSettings("XFILEBACKUPPATH") & "WEBResponse_DXFREIGHT_Consignment" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.WriteLine(dkerror)
                        End Using
                    Catch ex As Exception
                    End Try
                End Using
                Try
                    Dim MYRESXML As New XmlDocument
                    MYRESXML.LoadXml(dkerror)
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("faultstring")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & webExcp.Message
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End Try

            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try
        Return ErrorResponse
    End Function
    Public Function removeSplcharactersXML(ByVal strValue As String) As String
        strValue = strValue.Replace("&", "&amp;")
        strValue = strValue.Replace("<", "&lt;")
        strValue = strValue.Replace(">", "&gt;")
        strValue = strValue.Replace("""", "&quot;")
        strValue = strValue.Replace("'", "&apos;")
        Return strValue
    End Function
    Public Function GetSpecialPostcode(ByVal strxml As String) As String
        Try
            MyXml.LoadXml(strxml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim GetSpecialPostcodeSoapActionURL As String = ""
            Try
                GetSpecialPostcodeSoapActionURL = MyXml.GetElementsByTagName("DXTWOMANPostCodeSoapActionURL")(0).InnerText
            Catch ex As Exception

            End Try
            If GetSpecialPostcodeSoapActionURL = "" Or GetSpecialPostcodeSoapActionURL = Nothing Then
                GetSpecialPostcodeSoapActionURL = "http://www.nightfreight.com/webservices/GetSpecialPostcode"
            End If
            Dim PostcodeReq As String = ""
            Try
                PostcodeReq = PostcodeReq & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:web=""http://www.nightfreight.com/webservices"">" & vbCrLf
                PostcodeReq = PostcodeReq & "<soapenv:Header>" & vbCrLf
                PostcodeReq = PostcodeReq & "<web:AuthHeader>" & vbCrLf
                PostcodeReq = PostcodeReq & "<web:SessionKey>" & SessionKeyDXTWOMAN & "</web:SessionKey>" & vbCrLf
                PostcodeReq = PostcodeReq & "</web:AuthHeader>" & vbCrLf
                PostcodeReq = PostcodeReq & "</soapenv:Header>" & vbCrLf
                PostcodeReq = PostcodeReq & "<soapenv:Body>" & vbCrLf
                PostcodeReq = PostcodeReq & "<web:GetSpecialPostcode>" & vbCrLf
                PostcodeReq = PostcodeReq & "<web:Postcode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</web:Postcode>" & vbCrLf
                PostcodeReq = PostcodeReq & "</web:GetSpecialPostcode>" & vbCrLf
                PostcodeReq = PostcodeReq & "</soapenv:Body>" & vbCrLf
                PostcodeReq = PostcodeReq & "</soapenv:Envelope>"
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try
            Try
                Dim myrequest As HttpWebRequest = CType(WebRequest.Create(DXTWOMANURL), HttpWebRequest)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myrequest.Method = "POST"
                myrequest.ContentType = "text/xml;charset=UTF-8"
                'Dim AuthHeader As String = "<AuthHeader><SessionKey>" & SessionKey & "</SessionKey></AuthHeader>"
                myrequest.Headers.Add("SOAPAction", GetSpecialPostcodeSoapActionURL)
                Dim data() As Byte
                Dim encoding1 As New ASCIIEncoding()
                data = encoding1.GetBytes(PostcodeReq)
                myrequest.ContentLength = data.Length
                Dim newStream As Stream = myrequest.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()
                Dim myResponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim ReceiveStream As Stream
                Dim Result As String = ""
                If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = HttpStatusCode.Created Then
                    ReceiveStream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Dim responseXML As String = ""
                    responseXML = readStream.ReadToEnd()
                    Dim Resultxml As New XmlDocument
                    Resultxml.LoadXml(responseXML)
                    Try
                        If (Resultxml.GetElementsByTagName("faultstring")(0).InnerText.ToUpper() <> "") Then
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & Resultxml.GetElementsByTagName("faultstring")(0).InnerText.ToUpper
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Return ErrorResponse
                        End If
                    Catch ex As Exception
                    End Try
                    Try
                        If (Resultxml.GetElementsByTagName("GetSpecialPostcodeResult")(0).InnerText.ToUpper() = "TRUE") Then
                            DeliveryDate = "0"
                            RoundNumber = "0"
                            Depot = "0"
                            Return ""
                        ElseIf (Resultxml.GetElementsByTagName("GetSpecialPostcodeResult")(0).InnerText.ToUpper() = "FALSE") Then
                            Return "GETDATESFORPOSTCODE"
                        End If
                    Catch ex As Exception
                    End Try
                End If
            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim Result As String = ""
                Dim dkerror As String = ""
                Using dkStream As New StreamReader(response.GetResponseStream())
                    dkerror = dkStream.ReadToEnd()
                End Using
                Try
                    Dim MYRESXML As New XmlDocument
                    MYRESXML.LoadXml(dkerror)
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("faultstring")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & webExcp.Message
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End Try

            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
        End Try
        Return ""
    End Function
    Public Function GetDatesForPostcode(ByVal strxml As String) As String
        Try
            MyXml.LoadXml(strxml)
            Dim shipTo As New XmlDocument
            shipTo.LoadXml(MyXml.GetElementsByTagName("Recipient")(0).OuterXml)
            Dim GetDatesForPostcodeSoapActionURL As String = ""
            Try
                GetDatesForPostcodeSoapActionURL = MyXml.GetElementsByTagName("DXTWOMANGetDatesSoapActionURL")(0).InnerText
            Catch ex As Exception

            End Try
            If GetDatesForPostcodeSoapActionURL = "" Or GetDatesForPostcodeSoapActionURL = Nothing Then
                GetDatesForPostcodeSoapActionURL = "http://www.nightfreight.com/webservices/GetDatesForPostcode"
            End If
            Dim PostcodeReq As String = ""
            Try
                PostcodeReq = PostcodeReq & "<soapenv:Envelope xmlns:soapenv=""http://schemas.xmlsoap.org/soap/envelope/"" xmlns:web=""http://www.nightfreight.com/webservices"">" & vbCrLf
                PostcodeReq = PostcodeReq & "<soapenv:Header>" & vbCrLf
                PostcodeReq = PostcodeReq & "<web:AuthHeader>" & vbCrLf
                PostcodeReq = PostcodeReq & "<web:SessionKey>" & SessionKeyDXTWOMAN & "</web:SessionKey>" & vbCrLf
                PostcodeReq = PostcodeReq & "</web:AuthHeader>" & vbCrLf
                PostcodeReq = PostcodeReq & "</soapenv:Header>" & vbCrLf
                PostcodeReq = PostcodeReq & "<soapenv:Body>" & vbCrLf
                PostcodeReq = PostcodeReq & "<web:GetDatesForPostcode>" & vbCrLf
                PostcodeReq = PostcodeReq & "<web:Postcode>" & shipTo.GetElementsByTagName("PostalCode")(0).InnerText & "</web:Postcode>" & vbCrLf
                PostcodeReq = PostcodeReq & "<web:Account>" & MyXml.GetElementsByTagName("AccountNumber")(0).InnerText & "</web:Account>" & vbCrLf
                PostcodeReq = PostcodeReq & "</web:GetDatesForPostcode>" & vbCrLf
                PostcodeReq = PostcodeReq & "</soapenv:Body>" & vbCrLf
                PostcodeReq = PostcodeReq & "</soapenv:Envelope>" & vbCrLf
            Catch ex As Exception
                ErrorResponse = "<ShipResult>" & Environment.NewLine
                ErrorResponse = ErrorResponse & "<Error>"
                ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                ErrorResponse = ErrorResponse & "<ErrorMessage>"
                ErrorResponse = ErrorResponse & ex.Message.ToString()
                ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                ErrorResponse = ErrorResponse & "</Error>"
                ErrorResponse = ErrorResponse & "</ShipResult>"
                Return ErrorResponse
            End Try
            Try
                Dim myrequest As HttpWebRequest = CType(WebRequest.Create(DXTWOMANURL), HttpWebRequest)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myrequest.Method = "POST"
                myrequest.ContentType = "text/xml;charset=UTF-8"
                'Dim AuthHeader As String = "<AuthHeader><SessionKey>" & SessionKey & "</SessionKey></AuthHeader>"
                myrequest.Headers.Add("SOAPAction", GetDatesForPostcodeSoapActionURL)
                Dim data() As Byte
                Dim encoding1 As New ASCIIEncoding()
                data = encoding1.GetBytes(PostcodeReq)
                myrequest.ContentLength = data.Length
                Dim newStream As Stream = myrequest.GetRequestStream()
                newStream.Write(data, 0, data.Length)
                newStream.Close()
                Dim myResponse As HttpWebResponse = CType(myrequest.GetResponse(), HttpWebResponse)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                Dim ReceiveStream As Stream
                Dim Result As String = ""
                If myResponse.StatusCode = HttpStatusCode.OK Or myResponse.StatusCode = HttpStatusCode.Created Then
                    ReceiveStream = myResponse.GetResponseStream()
                    Dim encode As Encoding = System.Text.Encoding.GetEncoding("utf-8")
                    Dim readStream As StreamReader = New StreamReader(ReceiveStream, encode)
                    Dim responseXML As String = ""
                    responseXML = readStream.ReadToEnd()
                    responseXML = RemoveAllNamespaces(responseXML)

                    Dim Resultxml As New XmlDocument
                    Resultxml.LoadXml(responseXML)
                    Try
                        If (Resultxml.GetElementsByTagName("faultstring")(0).InnerText.ToUpper() <> "") Then
                            ErrorResponse = ""
                            ErrorResponse = "<ShipResult>" & Environment.NewLine
                            ErrorResponse = ErrorResponse & "<Error>"
                            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                            ErrorResponse = ErrorResponse & "<ErrorMessage>"
                            ErrorResponse = ErrorResponse & Resultxml.GetElementsByTagName("faultstring")(0).InnerText.ToUpper
                            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                            ErrorResponse = ErrorResponse & "</Error>"
                            ErrorResponse = ErrorResponse & "</ShipResult>"
                            Return ErrorResponse
                        End If
                    Catch ex As Exception
                    End Try 'GetDatesForPostcodeResponse/GetDatesForPostcodeResult/diffgram/NewDataSet/RoundInfo
                    Try
                        Dim ResDates As XmlNodeList = Resultxml.SelectNodes("Envelope/Body/GetDatesForPostcodeResponse/GetDatesForPostcodeResult/diffgram/NewDataSet/RoundInfo")
                        For i As Integer = 0 To ResDates.Count - 1
                            If DeliveryDate = ResDates(i).SelectSingleNode("DeliveryDate").InnerText Then
                                RoundNumber = ResDates(i).SelectSingleNode("RoundNumber").InnerText
                                Depot = ResDates(i).SelectSingleNode("Depot").InnerText
                                Return ""
                            End If
                        Next
                        ErrorResponse = ""
                        ErrorResponse = "<ShipResult>" & Environment.NewLine
                        ErrorResponse = ErrorResponse & "<Error>"
                        ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                        ErrorResponse = ErrorResponse & "<ErrorMessage>"
                        ErrorResponse = ErrorResponse & "Please select Next Avaliable Delivery Dates " & ResDates(0).SelectSingleNode("DeliveryDate").InnerText & " , " & ResDates(1).SelectSingleNode("DeliveryDate").InnerText & " , " & ResDates(2).SelectSingleNode("DeliveryDate").InnerText & " , " & ResDates(3).SelectSingleNode("DeliveryDate").InnerText & " , " & ResDates(4).SelectSingleNode("DeliveryDate").InnerText & " , " & ResDates(5).SelectSingleNode("DeliveryDate").InnerText & " ."
                        ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                        ErrorResponse = ErrorResponse & "</Error>"
                        ErrorResponse = ErrorResponse & "</ShipResult>"
                        Return ErrorResponse
                    Catch ex As Exception
                    End Try
                End If
            Catch webExcp As WebException
                Dim response As HttpWebResponse = webExcp.Response
                Dim Result As String = ""
                Dim dkerror As String = ""
                Using dkStream As New StreamReader(response.GetResponseStream())
                    dkerror = dkStream.ReadToEnd()
                End Using
                Try
                    Dim MYRESXML As New XmlDocument
                    MYRESXML.LoadXml(dkerror)
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & MYRESXML.GetElementsByTagName("faultstring")(0).InnerText
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                Catch ex As Exception
                    ErrorResponse = ""
                    ErrorResponse = "<ShipResult>" & Environment.NewLine
                    ErrorResponse = ErrorResponse & "<Error>"
                    ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
                    ErrorResponse = ErrorResponse & "<ErrorMessage>"
                    ErrorResponse = ErrorResponse & webExcp.Message
                    ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
                    ErrorResponse = ErrorResponse & "</Error>"
                    ErrorResponse = ErrorResponse & "</ShipResult>"
                    Return ErrorResponse
                End Try

            End Try
        Catch ex As Exception
            ErrorResponse = ""
            ErrorResponse = "<ShipResult>" & Environment.NewLine
            ErrorResponse = ErrorResponse & "<Error>"
            ErrorResponse = ErrorResponse & "<Carrier>DXFREIGHT</Carrier>"
            ErrorResponse = ErrorResponse & "<ErrorMessage>"
            ErrorResponse = ErrorResponse & ex.Message.ToString()
            ErrorResponse = ErrorResponse & "</ErrorMessage>" + Environment.NewLine
            ErrorResponse = ErrorResponse & "</Error>"
            ErrorResponse = ErrorResponse & "</ShipResult>"
            Return ErrorResponse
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

End Class

