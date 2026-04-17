Imports Microsoft.VisualBasic
Imports System.Xml
Imports System.Net
Imports System.IO
Imports System.Xml.Linq
Imports ECS_Production.WebTNTItaly
Imports System.Text

Public Class SAP_TNT_Italy

    Public MyXml As New System.Xml.XmlDocument
    Public labelpath As String = ""
    Dim printerid As String = ""


    Public Function Webmethod_RATE(ByVal sxml As String) As String
        Dim resxml As String = "", strRate = "", division1 = ""
        Dim strConfig As String = ""
        Dim errorMsg As String = ""
        Dim urlstring As String = ""
        Dim ContentType As String = ""
        Dim SOAPActionURL As String = ""

        Dim configXML As New XmlDocument
        MyXml.LoadXml(sxml)
        Try
            strConfig = MyXml.GetElementsByTagName("PWC")(0).OuterXml
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception

            End Try


            sxml = MyXml.OuterXml
        Catch ex As Exception

        End Try
        sxml = sxml.Replace("<PWC>", "")
        sxml = sxml.Replace("</PWC>", "")

        Try
            Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml;charset=UTF-8"
            myRequest.Headers.Add("SOAPAction", SOAPActionURL)
            'Create post stream
            Dim RequestStream As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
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
                    Result = Result.Replace("""", "'")
                    Result = Result.Replace("<?xml version='1.0' encoding='ISO-8859-1' standalone='no'?>", "")
                    Result = Result.Replace("<!DOCTYPE ResultSet SYSTEM 'shpOU.dtd'>", "")

                Catch ex As Exception

                End Try

                Result = Result.Replace("<!DOCTYPE ResultSet SYSTEM ""shpOU.dtd"">", "")
                Result = Result.Replace("><", ">" & vbCrLf & "<")
                ' <!DOCTYPE Label SYSTEM "rtlOU.dtd">
                Return Result
            Else
                Return ""
            End If
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            errorMsg = webExcp.Message
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()
                Return dkerror
            End Using
        Catch ex As Exception
            Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>TNT Italy: " & errorMsg & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg
        End Try
    End Function




    Public Function Webmethod(ByVal sxml As String) As String
        Dim resxml As String = "", strRate = "", division1 = ""
        Dim strConfig As String = ""
        Dim errorMsg As String = ""
        Dim urlstring As String = ""
        Dim ContentType As String = ""
        Dim SOAPActionURL As String = ""

        Dim configXML As New XmlDocument
        MyXml.LoadXml(sxml)
        Try
            strConfig = MyXml.GetElementsByTagName("PWC")(0).OuterXml
            configXML.LoadXml(MyXml.GetElementsByTagName("PWC")(0).OuterXml)
            MyXml.GetElementsByTagName("PWC")(0).InnerXml = ""
            urlstring = configXML.GetElementsByTagName("URL")(0).InnerText
            Try
                ContentType = configXML.GetElementsByTagName("ContentType")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                SOAPActionURL = configXML.GetElementsByTagName("SOAPActionURL")(0).InnerText
            Catch ex As Exception

            End Try

            Try
                printerid = configXML.GetElementsByTagName("PrinterID")(0).InnerText
            Catch ex As Exception

            End Try


            sxml = MyXml.OuterXml
        Catch ex As Exception

        End Try
        sxml = sxml.Replace("<PWC>", "")
        sxml = sxml.Replace("</PWC>", "")

        Try
            Dim myRequest As HttpWebRequest = CType(HttpWebRequest.Create(urlstring), HttpWebRequest)
            myRequest.AllowAutoRedirect = False
            myRequest.Method = "POST"
            myRequest.ContentType = "text/xml;charset=UTF-8"
            myRequest.Headers.Add("SOAPAction", SOAPActionURL)
            'Create post stream
            Dim RequestStream As Stream = myRequest.GetRequestStream()
            Dim SomeBytes() As Byte = Encoding.UTF8.GetBytes(sxml)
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
                Result = Result.Replace("<!DOCTYPE Label SYSTEM ""rtlOU.dtd"">", "")
                Result = Result.Replace("><", ">" & vbCrLf & "<")
                ' <!DOCTYPE Label SYSTEM "rtlOU.dtd">
                Return Result
            Else
                Return ""
            End If
        Catch webExcp As System.Net.WebException
            Dim response As HttpWebResponse = webExcp.Response
            errorMsg = webExcp.Message
            Using dkStream As New StreamReader(response.GetResponseStream())
                Dim dkerror As String = dkStream.ReadToEnd()
                Return dkerror
            End Using
        Catch ex As Exception
            Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>TNT Italy: " & errorMsg & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg
        End Try
    End Function


    Public Function processRequest_Rate(ByVal sxml As String, ByVal tar As String) As String

        Dim strResponse As String = ""
        Dim strResXml As String = ""
        Dim lblResponse As String = ""
        Dim zplxmldoc As New XmlDocument
        Dim sndXml As New XmlDocument
        Dim zplImgxml As String = ""
        Dim StrZplData As String = ""
        Dim strDocString As String = ""
        Dim FileName As String = ""
        Dim MyXml As New XmlDocument
        Dim sourcexml As New XmlDocument
        Try
            sourcexml.LoadXml(sxml)
            strResponse = Webmethod_RATE(sxml)


            Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
            Dim s As New StreamWriter(fs)
            s.WriteLine(strResponse)
            s.Close()

          
        Catch ex As Exception
        End Try


        Return ""
    End Function


    Public Function processRequest(ByVal sxml As String, ByVal tar As String) As String
        Dim strResponse As String = ""
        Dim strResXml As String = ""
        Dim lblResponse As String = ""
        Dim zplxmldoc As New XmlDocument
        Dim sndXml As New XmlDocument
        Dim zplImgxml As String = ""
        Dim StrZplData As String = ""
        Dim strDocString As String = ""
        Dim FileName As String = ""
        Dim MyXml As New XmlDocument
        Dim sourcexml As New XmlDocument
        Try
            sourcexml.LoadXml(sxml)
            strResponse = Webmethod(sxml)
            Try
                Try
                    MyXml.LoadXml(sxml)
                Catch ex As Exception

                End Try
                zplxmldoc.LoadXml(strResponse)



                For i As Integer = 0 To zplxmldoc.GetElementsByTagName("Item").Count - 1

                    strDocString = ""

                    If MyXml.GetElementsByTagName("application")(0).InnerText = "MYRTLI" Then


                        'strDocString = strDocString & "^XA" & vbCrLf
                        'strDocString = strDocString & "^CI27" & vbCrLf
                        'strDocString = strDocString & "^CI0,154,220" & vbCrLf
                        'strDocString = strDocString & "^SZ2" & vbCrLf
                        'strDocString = strDocString & "^JMA" & vbCrLf
                        'strDocString = strDocString & "^MCY" & vbCrLf
                        'strDocString = strDocString & "^PMN" & vbCrLf
                        'strDocString = strDocString & "^PW791~JSN" & vbCrLf
                        'strDocString = strDocString & "^JZY" & vbCrLf
                        'strDocString = strDocString & "^LH0,0" & vbCrLf
                        'strDocString = strDocString & "^LRN" & vbCrLf
                        'strDocString = strDocString & "^XZ" & vbCrLf
                        strDocString = strDocString & "~DGR:SSGFX000.GRF,1750,25,:Z64:eJyNlV1uHSEMhUHzwCNLYCksjbkr6JIyVRcSlkDUh04linv8A5mJbqJE0ZjwOTYYfHDORdod/0QS4/JQ6wo1s1Us0SE2EJFZcU1E3SK"
                        strDocString = strDocString & "QxEpmszkgAkkstojlYTQWD06bgMNG6qCDoak4+LQ6ILNDUwmIAnbOebGymO45W6ZzY4tdBQEZXhFZ+Y+ErGwzL6sQLwBAFtA8x08MeKmOw8mSEa6qo0y40mUCXoGd"
                        strDocString = strDocString & "vYAqBVVQupYa3ptsP1HQeg2tfelOJwLpRBpJK9ztdDb6MbT0uauDi0PB6wSnHAVA5+I8UOCEPTzopaH8WAqiyQEB5JMBVQO5CUCFEja5G8BogXoFbgGULbFfoUPBkesC"
                        strDocString = strDocString & "xAGYCSiHgPQBlHeA38cduCAnDfCTPxhjj/mgCdwd1Cv49QREBm8AY4H9BuJT8Pc7oF3An3+fgN/0HXDN8fYZaHTbx3EHz0qCa3ABl+q2/AXIq+wLHAmnzwcloODMvwZ8GV"
                        strDocString = strDocString & "rkc1WAW9IElAWOj6AmdCtfOAa4L/gqaKltcncNxM7A86VW0BjgUkdpFE+vp/bJy6l9shpnddRsnGDqNkGarbZJc0aKs2vFAZ2o/T3bOVufo529yl6fArCUwS3JaO9aoqDLhIlME4f"
                        strDocString = strDocString & "An3LRq0jVq/wdXNcqAlZE9ljIdi6piaNIn2pimZo4xTLZRDI1vevuMMfuTKGHOZzmcE5tP03Kp7bLe5FtUEzsyV4F+V8t5Ho/9JnwNgj2oARLYfs0zdakap3Tl8d5fapcEPsfYAUjKA="
                        strDocString = strDocString & "=:4FF6"
                        strDocString = strDocString & "^XA" & vbCrLf
                        strDocString = strDocString & "^CI27" & vbCrLf
                        strDocString = strDocString & "^FO16,183^GB775,0,4^FS" & vbCrLf
                        strDocString = strDocString & "^FO16,327^GB775,0,4^FS" & vbCrLf
                        strDocString = strDocString & "^FO16,423^GB400,0,4^FS" & vbCrLf
                        strDocString = strDocString & "^FO16,619^GB400,0,1^FS" & vbCrLf
                        strDocString = strDocString & "^FO16,820^GB400,0,4^FS" & vbCrLf
                        strDocString = strDocString & "^FO16,924^GB775,0,4^FS" & vbCrLf
                        strDocString = strDocString & "^FO414,184^GB0,740,4^FS" & vbCrLf
                        strDocString = strDocString & "^FO214,24^GB0,161,4^FS" & vbCrLf
                        strDocString = strDocString & "^FO416,398^GB375,0,1^FS" & vbCrLf
                        strDocString = strDocString & "^FO416,775^GB375,0,1^FS" & vbCrLf
                        strDocString = strDocString & "^FO416,840^GB375,0,1^FS" & vbCrLf
                        strDocString = strDocString & "^FO614,24^GB0,161,4^FS" & vbCrLf
                        strDocString = strDocString & "^FO415,257^GB376,0,73^FS" & vbCrLf
                        strDocString = strDocString & "^FO127,831^GB282,0,86^FS" & vbCrLf
                        strDocString = strDocString & "^FT240,1210^A0N,16,16^FD^FS" & vbCrLf
                        strDocString = strDocString & "^CI0" & vbCrLf
                        strDocString = strDocString & "^FT24,207^A0N,17,19^FDCon No.^FS" & vbCrLf
                        strDocString = strDocString & "^FT24,286^A0N,17,19^FDPiece^FS" & vbCrLf
                        strDocString = strDocString & "^FT24,350^A0N,17,19^FDCustomer Reference^FS" & vbCrLf
                        strDocString = strDocString & "^FT24,414^A0N,17,19^FDS/R Account No.^FS" & vbCrLf
                        strDocString = strDocString & "^FT24,447^A0N,17,19^FDCollection Address^FS" & vbCrLf
                        strDocString = strDocString & "^FT24,641^A0N,17,19^FDDelivery Address^FS" & vbCrLf
                        strDocString = strDocString & "^FT24,868^A0N,17,19^FDPostcode /^FS" & vbCrLf
                        strDocString = strDocString & "^FT24,892^A0N,17,19^FDCluster Code^FS" & vbCrLf
                        strDocString = strDocString & "^FT240,286^A0N,17,19^FDWeight^FS" & vbCrLf
                        strDocString = strDocString & "^FT424,207^A0N,17,23^FDService^FS" & vbCrLf
                        strDocString = strDocString & "^FT424,275^A0N,17,23^FR^FDOption^FS" & vbCrLf
                        strDocString = strDocString & "^FT424,347^A0N,17,19^FDOrigin^FS" & vbCrLf
                        strDocString = strDocString & "^FT424,424^A0N,17,19^FDRouting^FS" & vbCrLf
                        strDocString = strDocString & "^FT424,800^A0N,17,19^FDSort^FS" & vbCrLf
                        strDocString = strDocString & "^FT424,876^A0N,17,19^FDDest^FS" & vbCrLf
                        strDocString = strDocString & "^FT424,900^A0N,17,19^FDDepot^FS" & vbCrLf
                        strDocString = strDocString & "^FT635,347^A0N,17,19^FDPickup Date^FS" & vbCrLf
                        strDocString = strDocString & "^CI27" & vbCrLf
                        strDocString = strDocString & "^FT32,248^A0N,45,57^FD" & zplxmldoc.GetElementsByTagName("TNTConNo")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT32,317^A0N,28,32^FD" & Val(zplxmldoc.GetElementsByTagName("ItemSequenceNo")(i).InnerText) & " of " & zplxmldoc.GetElementsByTagName("ItemNo")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT232,74^A0N,39,54^FDINT/" & zplxmldoc.GetElementsByTagName("RoutingDescription")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT232,120^A0N,39,54^FD" & zplxmldoc.GetElementsByTagName("SortHazardCode")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FB400,3,0,L,0^FT232,177^A0N,17,18^FD^FS" & vbCrLf
                        strDocString = strDocString & "^FT439,240^A0N,34,39^FD" & zplxmldoc.GetElementsByTagName("ProductDescription")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT440,310^A0N,34,39^FR^FD" & zplxmldoc.GetElementsByTagName("OptionDescription")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT480,388^A0N,56,64^FD" & zplxmldoc.GetElementsByTagName("OriginDepotID")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT640,375^A0N,23,28^FD" & zplxmldoc.GetElementsByTagName("Date")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT710,138^A0N,102,150^FD" & zplxmldoc.GetElementsByTagName("SortSplitCode")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT630,138^A0N,102,150^FR^FD" & zplxmldoc.GetElementsByTagName("ValueCode")(0).InnerText & "^FS" & vbCrLf

                        Try
                            strDocString = strDocString & "^FT256,317^A0N,28,35^FD" & Val(sourcexml.GetElementsByTagName("weight")(i).InnerText) & "kg^FS" & vbCrLf
                        Catch ex As Exception
                            strDocString = strDocString & "^FT256,317^A0N,28,35^FD" & sourcexml.GetElementsByTagName("weight")(i).InnerText & "kg^FS" & vbCrLf
                        End Try

                        Try
                            strDocString = strDocString & "^FT24,373^A0N,25,23^FD" & zplxmldoc.GetElementsByTagName("CustomerRef")(0).InnerText & "^FS" & vbCrLf
                        Catch ex As Exception
                            strDocString = strDocString & "^FT24,373^A0N,25,23^FD" & zplxmldoc.GetElementsByTagName("SenderReference")(0).InnerText & "^FS" & vbCrLf
                        End Try
                        Try
                            strDocString = strDocString & "^FT184,417^A0N,25,27^FD" & zplxmldoc.GetElementsByTagName("AccountNo")(0).InnerText & "^FS" & vbCrLf

                        Catch ex As Exception
                            strDocString = strDocString & "^FT184,417^A0N,25,27^FD" & zplxmldoc.GetElementsByTagName("Account")(0).InnerText & "^FS" & vbCrLf
                        End Try
                        Try
                            strDocString = strDocString & "^FT141,902^A0N,73,58^FR^FD" & zplxmldoc.GetElementsByTagName("SndZIPCode")(0).InnerText & "^FS" & vbCrLf
                        Catch ex As Exception
                            'strDocString = strDocString & "^FT141,902^A0N,73,58^FR^FD" & zplxmldoc.GetElementsByTagName("IZIPCode")(0).InnerText & "^FS" & vbCrLf
                        End Try

                        Dim sadr As New XmlDocument
                        Dim radr As New XmlDocument
                        Try

                            Dim adrsxml As New XmlDocument
                            adrsxml.LoadXml(sourcexml.GetElementsByTagName("addresses")(0).OuterXml)


                            For ai As Integer = 0 To adrsxml.GetElementsByTagName("address").Count - 1

                                Try
                                    Dim axml As New XmlDocument
                                    axml.LoadXml(adrsxml.GetElementsByTagName("address")(ai).OuterXml)
                                    If axml.GetElementsByTagName("addressType")(0).InnerText.ToUpper = "S" Then
                                        sadr.LoadXml(axml.OuterXml)
                                    ElseIf axml.GetElementsByTagName("addressType")(0).InnerText.ToUpper = "R" Then
                                        radr.LoadXml(axml.OuterXml)
                                    End If
                                Catch ex As Exception
                                End Try
                            Next


                            sndXml.LoadXml(zplxmldoc.GetElementsByTagName("Sender")(0).OuterXml)
                        Catch ex As Exception

                        End Try
                        Dim yindex As Integer = 480
                        Dim gap As Integer = 33
                        Try

                            If sadr.GetElementsByTagName("name")(0).InnerText <> "" Then
                                strDocString = strDocString & "^FT40," & yindex & "^A0N,25,20^FD" & sadr.GetElementsByTagName("name")(0).InnerText & "^FS" & vbCrLf
                                yindex = yindex + gap
                            End If


                            If sadr.GetElementsByTagName("contactname")(0).InnerText <> "" Then
                                strDocString = strDocString & "^FT40," & yindex & "^A0N,25,20^FD" & sadr.GetElementsByTagName("contactname")(0).InnerText & "^FS" & vbCrLf
                                yindex = yindex + gap
                            End If

                            If sadr.GetElementsByTagName("addrline1")(0).InnerText <> "" Then
                                strDocString = strDocString & "^FT40," & yindex & "^A0N,25,20^FD" & sadr.GetElementsByTagName("addrline1")(0).InnerText & "^FS" & vbCrLf
                                yindex = yindex + gap
                            End If


                            If sadr.GetElementsByTagName("addrline2")(0).InnerText <> "" Then
                                strDocString = strDocString & "^FT40," & yindex & "^A0N,25,20^FD" & sadr.GetElementsByTagName("addrline2")(0).InnerText & "^FS" & vbCrLf
                                yindex = yindex + gap
                            End If

                            If sadr.GetElementsByTagName("town")(0).InnerText <> "" Then
                                strDocString = strDocString & "^FT40," & yindex & "^A0N,25,20^FD" & sadr.GetElementsByTagName("town")(0).InnerText & " " & sadr.GetElementsByTagName("province")(0).InnerText & "  " & sadr.GetElementsByTagName("country")(0).InnerText & "^FS" & vbCrLf
                                yindex = yindex + gap
                            End If


                            If sadr.GetElementsByTagName("postcode")(0).InnerText <> "" Then
                                strDocString = strDocString & "^FT40," & yindex & "^A0N,25,20^FD" & sadr.GetElementsByTagName("postcode")(0).InnerText & "^FS" & vbCrLf
                                Try
                                    strDocString = strDocString & "^FT240," & yindex & "^A0N,25,20^FD Ph: " & sadr.GetElementsByTagName("phone1")(0).InnerText & "" & sadr.GetElementsByTagName("phone2")(0).InnerText & "^FS" & vbCrLf
                                Catch ex As Exception

                                End Try
                                yindex = yindex + gap
                            End If
                        Catch ex As Exception
                        End Try
                        yindex = 680
                        Try

                            If radr.GetElementsByTagName("name")(0).InnerText <> "" Then
                                strDocString = strDocString & "^FT40," & yindex & "^A0N,25,20^FD" & radr.GetElementsByTagName("name")(0).InnerText & "^FS" & vbCrLf
                                yindex = yindex + gap
                            End If


                            If radr.GetElementsByTagName("contactname")(0).InnerText <> "" Then
                                strDocString = strDocString & "^FT40," & yindex & "^A0N,25,20^FD" & radr.GetElementsByTagName("contactname")(0).InnerText & "^FS" & vbCrLf
                                yindex = yindex + gap
                            End If

                            If radr.GetElementsByTagName("addrline1")(0).InnerText <> "" Then
                                strDocString = strDocString & "^FT40," & yindex & "^A0N,25,20^FD" & radr.GetElementsByTagName("addrline1")(0).InnerText & "^FS" & vbCrLf
                                yindex = yindex + gap
                            End If


                            If radr.GetElementsByTagName("addrline2")(0).InnerText <> "" Then
                                strDocString = strDocString & "^FT40," & yindex & "^A0N,25,20^FD" & radr.GetElementsByTagName("addrline2")(0).InnerText & "^FS" & vbCrLf
                                yindex = yindex + gap
                            End If

                            If radr.GetElementsByTagName("town")(0).InnerText <> "" Then
                                strDocString = strDocString & "^FT40," & yindex & "^A0N,25,20^FD" & radr.GetElementsByTagName("town")(0).InnerText & " " & radr.GetElementsByTagName("province")(0).InnerText & "  " & radr.GetElementsByTagName("country")(0).InnerText & "^FS" & vbCrLf
                                yindex = yindex + gap
                            End If


                            If radr.GetElementsByTagName("postcode")(0).InnerText <> "" Then
                                strDocString = strDocString & "^FT40," & yindex & "^A0N,25,20^FD" & radr.GetElementsByTagName("postcode")(0).InnerText & "^FS" & vbCrLf
                                Try
                                    strDocString = strDocString & "^FT240," & yindex & "^A0N,25,20^FD Ph: " & radr.GetElementsByTagName("phone1")(0).InnerText & "" & radr.GetElementsByTagName("phone2")(0).InnerText & "^FS" & vbCrLf

                                Catch ex As Exception

                                End Try
                                yindex = yindex + gap
                            End If

                        Catch ex As Exception
                        End Try






                        'Try
                        '    strDocString = strDocString & "^FT40,671^A0N,25,20^FD" & zplxmldoc.GetElementsByTagName("Name")(1).InnerText & "^FS" & vbCrLf
                        '    strDocString = strDocString & "^FT40,704^A0N,25,20^FD" & zplxmldoc.GetElementsByTagName("Address")(1).InnerText & "^FS" & vbCrLf
                        'Catch ex As Exception

                        'End Try

                        'strDocString = strDocString & "^FT40,735^A0N,25,20^FD^FS" & vbCrLf
                        'Try
                        '    If zplxmldoc.GetElementsByTagName("ZIPCode").Count > 0 Then
                        '        strDocString = strDocString & "^FT40,768^A0N,25,20^FD" & zplxmldoc.GetElementsByTagName("Town")(0).InnerText & " " & zplxmldoc.GetElementsByTagName("ZIPCode")(0).InnerText & "^FS" & vbCrLf
                        '    Else
                        '        strDocString = strDocString & "^FT40,768^A0N,25,20^FD" & zplxmldoc.GetElementsByTagName("Town")(0).InnerText & "^FS" & vbCrLf
                        '    End If

                        'Catch ex As Exception
                        '    strDocString = strDocString & "^FT40,768^A0N,25,20^FD" & zplxmldoc.GetElementsByTagName("ITown")(1).InnerText & " " & zplxmldoc.GetElementsByTagName("IZIPCode")(1).InnerText & "^FS" & vbCrLf
                        'End Try
                        'Try
                        '    If zplxmldoc.GetElementsByTagName("Country").Count > 0 Then
                        '        strDocString = strDocString & "^FT40,799^A0N,25,20^FD" & zplxmldoc.GetElementsByTagName("Country")(0).InnerText & "^FS" & vbCrLf
                        '    ElseIf zplxmldoc.GetElementsByTagName("ICountry").Count > 1 Then
                        '        strDocString = strDocString & "^FT40,799^A0N,25,20^FD" & zplxmldoc.GetElementsByTagName("ICountry")(1).InnerText & "^FS" & vbCrLf

                        '    End If

                        'Catch ex As Exception


                        'End Try
                        strDocString = strDocString & "^FT496,479^A0N,80,82^FD" & zplxmldoc.GetElementsByTagName("ViaDepot1")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT496,570^A0N,80,82^FD" & zplxmldoc.GetElementsByTagName("ViaDepot2")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT496,661^A0N,80,82^FD" & zplxmldoc.GetElementsByTagName("ViaDepot3")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT496,752^A0N,80,82^FD" & zplxmldoc.GetElementsByTagName("ViaDepot4")(0).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT470,830^A0N,56,64^FD" & zplxmldoc.GetElementsByTagName("LocalHubToDepotDescription")(0).InnerText & "^FS" & vbCrLf
                        Try
                            If zplxmldoc.GetElementsByTagName("Depot").Count > 0 Then
                                If zplxmldoc.GetElementsByTagName("DepotActionDate").Count > 0 Then
                                    strDocString = strDocString & "^FT496,915^A0N,80,82^FD" & zplxmldoc.GetElementsByTagName("Depot")(0).InnerText & " " & zplxmldoc.GetElementsByTagName("DepotActionDate")(0).InnerText & "^FS" & vbCrLf
                                Else
                                    strDocString = strDocString & "^FT496,915^A0N,80,82^FD" & zplxmldoc.GetElementsByTagName("Depot")(0).InnerText & "^FS" & vbCrLf
                                End If
                            Else
                                If zplxmldoc.GetElementsByTagName("DepotActionDate").Count > 0 Then
                                    strDocString = strDocString & "^FT496,915^A0N,80,82^FD" & zplxmldoc.GetElementsByTagName("DepotActionDate")(0).InnerText & "^FS" & vbCrLf
                                End If


                            End If


                        Catch ex As Exception

                        End Try

                        strDocString = strDocString & "^FO82,945^BY3^BCN,220,N,N^FD>;" & zplxmldoc.GetElementsByTagName("Barcode")(i).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FT160,1187^A0N,23,32^FD" & zplxmldoc.GetElementsByTagName("Barcode")(i).InnerText & "^FS" & vbCrLf
                        strDocString = strDocString & "^FO17,66 ^XGR:SSGFX000.GRF,1,1^FS" & vbCrLf
                        strDocString = strDocString & "^PQ1,0,1,Y" & vbCrLf
                        strDocString = strDocString & "^XZ" & vbCrLf



                        Dim labelname1 As String = labelpath & zplxmldoc.GetElementsByTagName("TNTConNo")(0).InnerText & "_" & i + 1 & ".txt"

                        Using sw As New StreamWriter(labelname1, True)
                            sw.WriteLine(strDocString)
                        End Using

                        'Try

                        '    Dim byt As Byte() = System.Text.Encoding.UTF8.GetBytes(strDocString)
                        '    zplImgxml = Convert.ToBase64String(byt)

                        'Catch ex As Exception

                        'End Try
                        'StrZplData = StrZplData & "<ZPLImageData>" & zplImgxml & "</ZPLImageData>" & vbCrLf


                    Else
                        Try
                            ' strDocString = strDocString & "^XA~TA000~JSN^LT0^MMT^MNW^MTD^PON^PMN^LH0,0^JMA^PR7,7^MD0^JUS^LRN^CI0^XZ" & vbCrLf
                            strDocString = strDocString & "~DG000.GRF,04096,032," & vbCrLf
                            strDocString = strDocString & ",::::::::::::::::::::::::::::P057FHF40P05FHF40P017FFD40,P0KFE0O02FJF80O0BFIFE0,N017FKFD0M05FLF40L017FKFD,N03FMF80L0BFLFE0L03FMF80,M01" & vbCrLf
                            strDocString = strDocString & "FOFL07FNFC0K07FNF0,M03FOF80J0PFE0J03FOF8,L017FOFD0I01FPFJ017FOFD,M0IFE8002FIF80H03FHFA800BFHF80I0JF8002FIF80,L07FHFC0I07FHFC0H07FHF40" & vbCrLf
                            strDocString = strDocString & "H01FIFI07FHFC0I07FHFC0,L07FFE0K07FFE0H0IF80J02FHF8003FFE0K07FFE0,K01FHFC0K01FHFH07FHFL017FFD01FHFC0J0H1IF0,K03FFE0M0BFF807FF80L03FFE0" & vbCrLf
                            strDocString = strDocString & "1FFE0M0IF8,K07FFC0M07FFC1FHFN017FF07FFC0M07FFC,K07FE0O0HFE0FFC0N03FF03FE0O0HFE,J01FHFO017FF3FFC0N01FFDFHFP07FF,K0HF80O03FF3FF0P0HF8FF" & vbCrLf
                            strDocString = strDocString & "C0O03FF,J01FF400404040401FIFE0040J04007FIFC04040404001FF80,J03FE00FLFE00FIF803FE0H0HFC03FHFE00FMF80FF80,J07FF01FMF01FIFC07FF801FFC03F" & vbCrLf
                            strDocString = strDocString & "IF01FMF01FFC0,J03FE01FMFH03FHF803FF800FFC01FHFE00FMF807FE0,J07FC01FMFH07FHFH07FFC00FFC01FHFC01FMFH07FE0,J0HF800FMFH03FFE003FFE00FFC00" & vbCrLf
                            strDocString = strDocString & "FHF800FMF803FE0,I01FF801FMFH01FHFH07FHF01FFC007FF801FMFH01FF0,J0HF800FMFH01FFE003FHF80FFC007FF800FMF801FF0,I01FF001557FFD55001FFC007F" & vbCrLf
                            strDocString = strDocString & "HFC07FC007FF001557FFD55001FF0,I01FE0J03FF80J0HF8003FHFE0FFC003FE0J03FF80J0FE0,I01FF0J03FFC0I01FFC007FIF1FFC003FF0J03FFC0I01FF0,I03FE0" & vbCrLf
                            strDocString = strDocString & "J03FF80J0HF8003FIF8FFC003FE0J03FF80J0HF8,I03FE0J03FFC0J0HFC007FIFCFFC001FF0J03FFC0J07FC,I03FE0J03FF80J0HF8003FIFCFFC003FE0J03FF80J07F" & vbCrLf
                            strDocString = strDocString & "8,I03FF0J03FFC0J0HF8007FLFC001FF0J03FFC0J07FC,I03FE0J03FF80J0HF8003FEFJFC001FE0J03FF80J0HF8,I03FE0J03FFC0J07FC007FF7FIFC001FE0J03FFC0" & vbCrLf
                            strDocString = strDocString & "J07FC,I03FE0J03FF80J0HF8003FE3FIFC003FE0J03FF80J07F8,I01FF0J03FFC0J0HFC007FF1FIFC003FF0J03FFC0I017FC,I01FE0J03FF80J0HF8003FE0FIFC003F" & vbCrLf
                            strDocString = strDocString & "E0J03FF80J0HF8,I01FF0J03FFC0I01FFC007FF07FHFC007FF0J01FFC0J0HF0,J0HFK03FF80J0HFC003FE03FHFC003FE0J03FF80J0HF0,I01FF0J03FFC0I01FFC007F" & vbCrLf
                            strDocString = strDocString & "F03FHFC007FF0J01FFC0I01FF0,J0HF80I03FF80I01FFE003FE01FHFC007FF80I03FF80I01FE0,J0HFC0I03FFC0I03FHFH07FF01FHFC00FHFC0I01FFC0I03FF0,J07F" & vbCrLf
                            strDocString = strDocString & "80I03FF80I03FFE003FE007FFC00FHF80I03FF80I03FE0,J07FD0I03FFC0H017FHFH07FF007FFC01FHFC0I01FFC0I07FD0,J03FE0I03FF80I0JF803FE003FFC03FHFE" & vbCrLf
                            strDocString = strDocString & "0I03FF80I0HFC0,J07FF0I03FFC0H01FIFC07FF001FFC07FIFJ01FFC0H01FFC0,J01FF80H02AA0J0JFE02AA0H02A807FIF80I0HA80I0HF80,J01FFC0O07FF7FF0O01F" & vbCrLf
                            strDocString = strDocString & "FDFFC0O03FF,K0HFE0O07FE3FF80N01FF8FFE0O03FE,K07FF0N01FFE1FFC0N07FF47FF0O07FE,K03FF80M03FF80FFE0N0HFE03FE80M02FF8,K01FFD0L017FFC1FHFN0" & vbCrLf
                            strDocString = strDocString & "1FHF01FFD0M07FFC,L0IF80L0IFH03FF80L03FFC00FHF80L0IF8,L07FFC0K07FFE001FHFL01FHFC007FFC0K07FHF0,L03FHF80J0IF80H0IFE0J03FFE0H03FFE0K0IF8" & vbCrLf
                            strDocString = strDocString & "0,L01FIF5015FIFJ07FHFD0115FHFD0H01FIF51H1JFC0,M0KFHAJFE0I03FIFHABFIF80I0JFEAABFHFE,M07FOFC0I01FPFK07FOFC,N0OFE0K02FNF80K0OFE0,N07FMFD" & vbCrLf
                            strDocString = strDocString & "0K01FNFL017FMFD0,O0MFE0M03FLF80M0MFE,O05FKF40N07FJFD0N05FKF4,P02FHFE80P0JFE0P02FHFE80,Q015D0R017FD0R01FF4,,::::::::::::::::::::::::::" & vbCrLf
                            strDocString = strDocString & ":::::::::^XA^LL1399" & vbCrLf



                            strDocString = strDocString & "^PW791" & vbCrLf
                            strDocString = strDocString & "^FT544,128^XG000.GRF,1,1^FS" & vbCrLf
                            strDocString = strDocString & "^ID000.GRF^FS" & vbCrLf
                            strDocString = strDocString & "^PW791" & vbCrLf
                            strDocString = strDocString & "^LS0" & vbCrLf
                            strDocString = strDocString & "^PRC^MMT^MSY^PF0^FS" & vbCrLf
                            strDocString = strDocString & "^COY,56^FS" & vbCrLf
                            strDocString = strDocString & "^LH0,30^FS" & vbCrLf
                            strDocString = strDocString & "^LT0^FS" & vbCrLf
                            strDocString = strDocString & "^LS0^FS" & vbCrLf

                            strDocString = strDocString & "^FO007,311^AB,55,21^FD" & zplxmldoc.GetElementsByTagName("OriginDepotID")(0).InnerText & "^FS" & vbCrLf
                            strDocString = strDocString & "^FO007,380^AD,36,10^FDCOLLI:" & i + 1 & "/" & zplxmldoc.GetElementsByTagName("Item").Count & "^FS" & vbCrLf
                            strDocString = strDocString & "^FO007,420^AD,36,10^FDPESO:" & sourcexml.GetElementsByTagName("weight")(i).InnerText & " KG^FS" & vbCrLf
                            strDocString = strDocString & "^FO427,377^AD,36,10^FD" & zplxmldoc.GetElementsByTagName("OperationalOption")(0).InnerText & "^FS" & vbCrLf
                            strDocString = strDocString & "^FO427,487^AD,18,10^FDData:" & zplxmldoc.GetElementsByTagName("Date")(0).InnerText & "^FS" & vbCrLf
                            strDocString = strDocString & "^FO427,507^AD,36,10^FDLDV:" & zplxmldoc.GetElementsByTagName("TNTConNo")(0).InnerText & "^FS" & vbCrLf
                            strDocString = strDocString & "^FO007,480^AD,36,10^FR^FDMITTENTE " & zplxmldoc.GetElementsByTagName("SenderName")(0).InnerText & "^FS" & vbCrLf
                            'reciver
                            strDocString = strDocString & "^FO007,513^AD,36,10^FR^FD" & zplxmldoc.GetElementsByTagName("Name")(0).InnerText & "^FS" & vbCrLf
                            strDocString = strDocString & "^FO007,547^AD,36,10^FR^FD" & zplxmldoc.GetElementsByTagName("Address")(0).InnerText & "^FS" & vbCrLf
                            strDocString = strDocString & "^FO007,588^AD,38,18^^FR^FD" & zplxmldoc.GetElementsByTagName("Town")(0).InnerText & "^FS" & vbCrLf
                            strDocString = strDocString & "^FO160,640^AD,120,40^FR^FD" & zplxmldoc.GetElementsByTagName("DepotID")(0).InnerText & "^FS" & vbCrLf
                            strDocString = strDocString & "^FO007,652^A0,98,80^FR^FD" & zplxmldoc.GetElementsByTagName("ItemIncrNo")(0).InnerText & "^FS" & vbCrLf

                            strDocString = strDocString & "^BY3^FS" & vbCrLf
                            strDocString = strDocString & "^FO70,880^BC,253,Y,N,N^FD>;" & zplxmldoc.GetElementsByTagName("Barcode")(0).InnerText & "^FS" & vbCrLf
                            strDocString = strDocString & "^FO007,747^AD,65,20^FD" & zplxmldoc.GetElementsByTagName("DepotName")(0).InnerText & "^FS" & vbCrLf


                            Try
                                strDocString = strDocString & "^FO007,831^AD,36,10^FDR.C.:" & zplxmldoc.GetElementsByTagName("CustomerRef")(0).InnerText & "^FS" & vbCrLf
                            Catch ex As Exception
                                Try
                                    strDocString = strDocString & "^FO007,831^AD,36,10^FDR.C.:" & zplxmldoc.GetElementsByTagName("SenderReference")(0).InnerText & "^FS" & vbCrLf
                                Catch ex1 As Exception

                                End Try
                            End Try
                            strDocString = strDocString & "^FO400,540^GB0,240,247,B^FS" & vbCrLf

                            strDocString = strDocString & "^FO407,544^AD,90,60^FR^FD" & zplxmldoc.GetElementsByTagName("SpecialGoods")(0).InnerText & "^FS" & vbCrLf


                            strDocString = strDocString & "^FO407,620^AD,90,60^FR^FD" & zplxmldoc.GetElementsByTagName("Service")(0).InnerText & "^FS" & vbCrLf


                            strDocString = strDocString & "^FO407,704^AD,90,60^FR^FD" & zplxmldoc.GetElementsByTagName("DestinationHUB")(0).InnerText & "^FS" & vbCrLf


                            strDocString = strDocString & "^FO400,793^AD,90,30^FR^FD" & zplxmldoc.GetElementsByTagName("Microzone")(0).InnerText & "^FS" & vbCrLf

                            'reciver
                            strDocString = strDocString & "^FO0680,520^A0R,40,30^FD" & zplxmldoc.GetElementsByTagName("Name")(0).InnerText & "^FS" & vbCrLf


                            strDocString = strDocString & "^FO0720,520^A0R,40,30^FDEXT1^FS" & vbCrLf


                            'Try

                            '    strDocString = strDocString & "^FO007,900^AD,36,18^FD" & zplxmldoc.GetElementsByTagName("CAMPO_COMMENTO1")(0).InnerText & "^FS" & vbCrLf
                            '    strDocString = strDocString & "^FO007,950^AD,36,10^FD" & zplxmldoc.GetElementsByTagName("CAMPO_COMMENTO2")(0).InnerText & "^FS" & vbCrLf
                            '    strDocString = strDocString & "^FO007,1000^AD,36,10^FD" & zplxmldoc.GetElementsByTagName("CAMPO_COMMENTO3")(0).InnerText & "^FS" & vbCrLf

                            'Catch ex As Exception

                            'End Try
                            strDocString = strDocString & "^PQ1,0,1,Y^XZ" & vbCrLf
                        Catch ex As Exception

                        End Try

                    End If



                    Dim labelname As String = labelpath & zplxmldoc.GetElementsByTagName("TNTConNo")(0).InnerText & "_" & i + 1 & ".txt"

                    Using sw As New StreamWriter(labelname, True)
                        sw.WriteLine(strDocString)
                    End Using

                    Try

                        RawPrinterHelper.printgltl(globalprinter, strDocString)

                    Catch ex As Exception

                    End Try
                    Try

                        Dim byt As Byte() = System.Text.Encoding.UTF8.GetBytes(strDocString)
                        zplImgxml = Convert.ToBase64String(byt)

                    Catch ex As Exception

                    End Try
                    StrZplData = StrZplData & "<ZPLImageData>" & zplImgxml & "</ZPLImageData>" & vbCrLf
                Next
                Try
                    strResXml = "</Complete>" & vbCrLf
                    strResXml = strResXml & "<ZPLImage>" & vbCrLf
                    strResXml = strResXml & StrZplData
                    strResXml = strResXml & "</ZPLImage>" & vbCrLf
                    lblResponse = strResponse.Replace("</Complete>", strResXml)
                    Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                    Dim s As New StreamWriter(fs)
                    s.WriteLine(lblResponse)
                    s.Close()
                Catch ex As Exception

                End Try

            Catch ex As Exception

            End Try
        Catch ex As Exception
            Dim sErrorMsg As String = "<ShipResult>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "<ErrorMessage>TNT Italy: " & ex.Message & "</ErrorMessage>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</Error>" & Environment.NewLine
            sErrorMsg = sErrorMsg & "</ShipResult>" & Environment.NewLine
            Return sErrorMsg
        End Try
        Return strResponse
    End Function


End Class
