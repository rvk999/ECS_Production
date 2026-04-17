Imports Microsoft.VisualBasic
Imports System.Net
Imports System.Text
Imports System.IO
Imports System
Imports System.Xml
Imports Newtonsoft.Json
Imports System.Xml.Serialization
Imports System.Linq

Public Class PacurateService
    Dim qt As String = """"
    Dim reqxml As New XmlDocument
    Public labelpath As String = ""

    Public Function processRequest(sxml As String, ByVal tar As String) As String
        Dim response As String = ""
        Dim Authorization As String = ""
        Dim URL As String = "https://cloud.api.paccurate.io/"
        Try
            reqxml.LoadXml(sxml)
            Try
                Authorization = reqxml.GetElementsByTagName("AuthorizationCode")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                URL = reqxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            Dim boxTypeChoiceStyleTag As String = "estimated"
            Try
                boxTypeChoiceStyleTag = reqxml.GetElementsByTagName("boxTypeChoiceStyleTag")(0).InnerText
            Catch ex As Exception

            End Try
            Dim jsonrequest As String = Nothing
            jsonrequest = jsonrequest & "{" & vbCrLf
            jsonrequest = jsonrequest & "'itemSets': [" & vbCrLf

            For x As Integer = 0 To reqxml.GetElementsByTagName("itemSets").Count - 1
                Try
                    Dim itxml As New XmlDocument
                    itxml.LoadXml(reqxml.GetElementsByTagName("itemSets")(x).OuterXml)

                    jsonrequest = jsonrequest & "{" & vbCrLf
                    jsonrequest = jsonrequest & "'refId': " & itxml.GetElementsByTagName("refId")(0).InnerText & "," & vbCrLf
                    Try
                        jsonrequest = jsonrequest & "'name': '" & itxml.GetElementsByTagName("name")(0).InnerText & "'," & vbCrLf
                    Catch ex As Exception

                    End Try
                    jsonrequest = jsonrequest & "'color': '" & itxml.GetElementsByTagName("color")(0).InnerText & "'," & vbCrLf
                    jsonrequest = jsonrequest & "'weight': " & itxml.GetElementsByTagName("weight")(0).InnerText & "," & vbCrLf
                    jsonrequest = jsonrequest & "'dimensions': {" & vbCrLf
                    jsonrequest = jsonrequest & "'x': " & itxml.GetElementsByTagName("x")(0).InnerText & "," & vbCrLf
                    jsonrequest = jsonrequest & "'y': " & itxml.GetElementsByTagName("y")(0).InnerText & "," & vbCrLf
                    jsonrequest = jsonrequest & "'z': " & itxml.GetElementsByTagName("z")(0).InnerText & "" & vbCrLf
                    jsonrequest = jsonrequest & "}," & vbCrLf
                    jsonrequest = jsonrequest & "'quantity': " & itxml.GetElementsByTagName("quantity")(0).InnerText & "" & vbCrLf

                    If x = reqxml.GetElementsByTagName("itemSets").Count - 1 Then
                        jsonrequest = jsonrequest & "}" & vbCrLf
                    Else
                        jsonrequest = jsonrequest & "}," & vbCrLf
                    End If
                Catch ex As Exception
                End Try

            Next

            jsonrequest = jsonrequest & "]," & vbCrLf
            Try
                jsonrequest = jsonrequest & "'usableSpace': " & reqxml.GetElementsByTagName("usableSpace")(0).InnerText & "," & vbCrLf
            Catch ex As Exception

            End Try
            jsonrequest = jsonrequest & "'boxTypes': [" & vbCrLf
            For x As Integer = 0 To reqxml.GetElementsByTagName("boxTypes").Count - 1

                Try
                    Dim bxml As New XmlDocument
                    bxml.LoadXml(reqxml.GetElementsByTagName("boxTypes")(x).OuterXml)

                    jsonrequest = jsonrequest & "{" & vbCrLf
                    Try
                        jsonrequest = jsonrequest & "'weightTare': " & bxml.GetElementsByTagName("weightTare")(0).InnerText & "," & vbCrLf
                    Catch ex As Exception

                    End Try
                    jsonrequest = jsonrequest & "'weightMax': " & bxml.GetElementsByTagName("weightMax")(0).InnerText & "," & vbCrLf
                    jsonrequest = jsonrequest & "'name': '" & bxml.GetElementsByTagName("name")(0).InnerText & "'," & vbCrLf
                    jsonrequest = jsonrequest & "'dimensions': {" & vbCrLf
                    jsonrequest = jsonrequest & "'x': " & bxml.GetElementsByTagName("x")(0).InnerText & "," & vbCrLf
                    jsonrequest = jsonrequest & "'y': " & bxml.GetElementsByTagName("y")(0).InnerText & "," & vbCrLf
                    jsonrequest = jsonrequest & "'z': " & bxml.GetElementsByTagName("z")(0).InnerText & "" & vbCrLf
                    jsonrequest = jsonrequest & "}" & vbCrLf
                    Try
                        If bxml.GetElementsByTagName("ReservedSpace").Count > 0 Then
                            jsonrequest = jsonrequest & "," & vbCrLf
                            jsonrequest = jsonrequest & "'reservedSpace': " & bxml.GetElementsByTagName("ReservedSpace")(0).InnerText & "" & vbCrLf
                        End If
                    Catch ex As Exception

                    End Try
                    If bxml.GetElementsByTagName("boxrefId").Count > 0 Then
                        jsonrequest = jsonrequest & "," & vbCrLf
                        jsonrequest = jsonrequest & "'refId': " & bxml.GetElementsByTagName("boxrefId")(0).InnerText & "" & vbCrLf
                    End If
                    If x = reqxml.GetElementsByTagName("boxTypes").Count - 1 Then
                        jsonrequest = jsonrequest & "}" & vbCrLf
                    Else
                        jsonrequest = jsonrequest & "}," & vbCrLf
                    End If
                Catch ex As Exception
                End Try
            Next




            jsonrequest = jsonrequest & "]," & vbCrLf
            Try
                If reqxml.GetElementsByTagName("rule").Count > 0 Then
                    jsonrequest = jsonrequest & "'rules': [" & vbCrLf
                    Try
                        jsonrequest = jsonrequest & "{" & vbCrLf
                        jsonrequest = jsonrequest & "'operation': ""group-pack""," & vbCrLf
                        jsonrequest = jsonrequest & "'itemMatch':{" & vbCrLf
                        jsonrequest = jsonrequest & "'all' :  true"
                        jsonrequest = jsonrequest & "}," & vbCrLf
                        jsonrequest = jsonrequest & "'options':{" & vbCrLf
                        jsonrequest = jsonrequest & "'type': ""auto""" & vbCrLf
                        jsonrequest = jsonrequest & "}" & vbCrLf
                        jsonrequest = jsonrequest & "}," & vbCrLf
                    Catch ex As Exception

                    End Try
                    For x As Integer = 0 To reqxml.GetElementsByTagName("rule").Count - 1
                        jsonrequest = jsonrequest & "{" & vbCrLf
                        Try
                            Dim bxml As New XmlDocument
                            bxml.LoadXml(reqxml.GetElementsByTagName("rule")(x).OuterXml)



                            jsonrequest = jsonrequest & "'itemRefId': " & bxml.GetElementsByTagName("refId")(0).InnerText & "," & vbCrLf
                            If bxml.GetElementsByTagName("targetrefId").Count > 0 Then
                                Try
                                    jsonrequest = jsonrequest & "'targetItemRefIds':[" & vbCrLf
                                    For k As Integer = 0 To bxml.GetElementsByTagName("targetrefId").Count - 1
                                        If k = bxml.GetElementsByTagName("targetrefId").Count - 1 Then
                                            jsonrequest = jsonrequest & bxml.GetElementsByTagName("targetrefId")(k).InnerText & "" & vbCrLf
                                        Else
                                            jsonrequest = jsonrequest & bxml.GetElementsByTagName("targetrefId")(k).InnerText & "," & vbCrLf
                                        End If
                                    Next
                                    jsonrequest = jsonrequest & "]," & vbCrLf
                                Catch ex As Exception

                                End Try
                            End If

                            Try
                                If bxml.GetElementsByTagName("targetBoxrefId").Count > 0 Then
                                    jsonrequest = jsonrequest & "'targetBoxRefIds':[" & vbCrLf
                                    For b As Integer = 0 To bxml.GetElementsByTagName("targetBoxrefId").Count - 1
                                        If b = bxml.GetElementsByTagName("targetBoxrefId").Count - 1 Then
                                            jsonrequest = jsonrequest & bxml.GetElementsByTagName("targetBoxrefId")(b).InnerText & "" & vbCrLf
                                        Else
                                            jsonrequest = jsonrequest & bxml.GetElementsByTagName("targetBoxrefId")(b).InnerText & "," & vbCrLf
                                        End If
                                    Next
                                    jsonrequest = jsonrequest & "]," & vbCrLf
                                End If

                            Catch ex As Exception

                            End Try
                            Try
                                jsonrequest = jsonrequest & "'operation': """ & bxml.GetElementsByTagName("operation")(0).InnerText & """" & vbCrLf
                            Catch ex As Exception
                                jsonrequest = jsonrequest & "'operation': ""exclude""" & vbCrLf
                            End Try
                            If x = reqxml.GetElementsByTagName("rule").Count - 1 Then
                                jsonrequest = jsonrequest & "}" & vbCrLf
                            Else
                                jsonrequest = jsonrequest & "}," & vbCrLf
                            End If
                        Catch ex As Exception
                        End Try
                    Next
                    jsonrequest = jsonrequest & "]," & vbCrLf
                End If
            Catch ex As Exception

            End Try
            jsonrequest = jsonrequest & "'includeScripts': false," & vbCrLf
            jsonrequest = jsonrequest & "'reservedSpace': " & reqxml.GetElementsByTagName("ReservedSpace")(0).InnerText & "," & vbCrLf
            jsonrequest = jsonrequest & "'includeImages': " & reqxml.GetElementsByTagName("includeImagesTag")(0).InnerText & "," & vbCrLf
            jsonrequest = jsonrequest & "'boxTypeChoiceGoal': """ & reqxml.GetElementsByTagName("boxTypeChoiceGoalTag")(0).InnerText & """," & vbCrLf
            Try
                jsonrequest = jsonrequest & "'boxTypeChoiceStyle': """ & boxTypeChoiceStyleTag & """," & vbCrLf
            Catch ex As Exception
            End Try
            jsonrequest = jsonrequest & "'itemSort': """ & reqxml.GetElementsByTagName("itemSortTag")(0).InnerText & """" & vbCrLf
            jsonrequest = jsonrequest & "}" & vbCrLf
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\xml\" & "Pacurate_Request_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                    sw.Write(jsonrequest)
                End Using
            Catch ex As Exception

            End Try
            jsonrequest = jsonrequest.Replace("'", qt)

            ''jsonrequest = ""
            ''Dim objReader As StreamReader
            ''objReader = New StreamReader("D:\C\SAP\CARRIER DETAILS\123.txt")
            ''jsonrequest = objReader.ReadToEnd()
            ''objReader.Close()

            Try

                Dim myRequest As HttpWebRequest
                myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myRequest.AllowAutoRedirect = False
                '   myRequest.Timeout = "120000"
                myRequest.Method = "POST"
                myRequest.ContentType = "application/json"
                If Authorization <> "" Then
                    myRequest.Headers.Add("Authorization", Authorization)
                End If
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim SomeBytes() As Byte = encoding.GetBytes(jsonrequest)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()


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
                    Dim Result As String = "{ ""Result"" : " & readStream.ReadToEnd() & "}"

                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\xml\Pacurate_Response_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                            sw.Write(Result)
                        End Using
                    Catch ex As Exception

                    End Try

                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(Result), XmlDocument)
                    Catch ex As Exception
                    End Try

                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\xml\Pacurate_Response_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.Write(myjsonresult.InnerXml)
                        End Using
                    Catch ex As Exception

                    End Try
                    'Me.TextBox2.Text = myjsonresult.OuterXml.Replace("><", ">" & vbCrLf & "<")

                    '  Dim labelpath As String = "c:\shipping\cart\"
                    Dim csspath As String = labelpath & "CSS\styles.css"
                    Dim htmlpath As String = labelpath
                    'Try
                    '    If reqxml.GetElementsByTagName("csspath")(0).InnerText <> "" Then
                    '        csspath = reqxml.GetElementsByTagName("csspath")(0).InnerText
                    '    End If
                    'Catch ex As Exception

                    'End Try
                    'Try
                    '    If reqxml.GetElementsByTagName("Labelpath")(0).InnerText <> "" Then
                    '        labelpath = reqxml.GetElementsByTagName("Labelpath")(0).InnerText
                    '    End If
                    'Catch ex As Exception

                    'End Try
                    'Try
                    '    If reqxml.GetElementsByTagName("htmlpath")(0).InnerText <> "" Then
                    '        htmlpath = reqxml.GetElementsByTagName("htmlpath")(0).InnerText
                    '    End If
                    'Catch ex As Exception

                    'End Try

                    Dim svgname As String = Now.Hour & Now.Minute & Now.Second & "_" & Now.Day & Now.Month & Now.Year & ".html"

                    Try
                        svgname = reqxml.GetElementsByTagName("TransactionId")(0).InnerText & ".html"

                    Catch ex As Exception

                    End Try

                    Try
                        If File.Exists(labelpath & svgname) Then
                            File.Delete(labelpath & svgname)
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqxml.GetElementsByTagName("includeImagesTag")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                            Using sw As New StreamWriter(labelpath & svgname, True)
                                sw.WriteLine("<!DOCTYPE HTML><html><head>    <meta http-equiv='x-ua-compatible' content='IE=11'>    <meta http-equiv='Content-Type' content='text/html; charset=utf-8'>    <title>SVG View</title>    <link rel='stylesheet' type='text/css' href='" & csspath & "'> ")
                                Try
                                    For x As Integer = 0 To myjsonresult.GetElementsByTagName("svgs").Count - 1
                                        Dim svg As String = myjsonresult.GetElementsByTagName("svgs")(x).InnerText.Replace("<figure class='box-figure' data-box-index=0>", "<figure  style='width:20%;background-color:E6E6FA;'>")
                                        svg = svg.Replace("<svg", "<svg style='background-color:E6E6FA'")
                                        sw.WriteLine(svg)
                                    Next
                                Catch ex As Exception
                                End Try
                                sw.WriteLine("</body></html>")
                            End Using
                        End If
                    Catch ex As Exception

                    End Try



                    'Preparing response xml
                    Try


                        response = response & "<Response>" & vbCrLf

                        Try
                            If reqxml.GetElementsByTagName("includeImagesTag")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                                response = response & "<PreviewURL>" & labelpath & svgname & "</PreviewURL>" & vbCrLf
                            End If
                        Catch ex As Exception

                        End Try

                        Try
                            response = response & "<TotalBoxes>" & myjsonresult.GetElementsByTagName("lenBoxes")(0).InnerText & "</TotalBoxes>" & vbCrLf
                            Dim itemspacked As Integer = 0
                            Try
                                Dim totitems As Integer = CInt(myjsonresult.GetElementsByTagName("lenItems")(0).InnerText)
                                Dim leftoveritems As Integer = CInt(myjsonresult.GetElementsByTagName("lenLeftovers")(0).InnerText)
                                itemspacked = totitems - leftoveritems
                                response = response & "<TotalItemsPacked>" & itemspacked & "</TotalItemsPacked>" & vbCrLf
                            Catch ex As Exception

                            End Try

                            response = response & "<TotalItemsRemaining>" & myjsonresult.GetElementsByTagName("leftovers").Count & "</TotalItemsRemaining>" & vbCrLf
                        Catch ex As Exception
                        End Try

                        'Packed Items box wise details

                        Try

                            For x As Integer = 0 To myjsonresult.GetElementsByTagName("boxes").Count - 1

                                Dim bxml As New XmlDocument
                                bxml.LoadXml(myjsonresult.GetElementsByTagName("boxes")(x).OuterXml)
                                response = response & "<Box>" & vbCrLf
                                response = response & "<BoxNumber>" & x + 1 & "</BoxNumber>" & vbCrLf
                                response = response & "<BoxType>" & bxml.GetElementsByTagName("name")(0).InnerText & "</BoxType>" & vbCrLf
                                Try
                                    response = response & "<BoxrefId>" & bxml.GetElementsByTagName("refId")(0).InnerText & "</BoxrefId>" & vbCrLf
                                Catch ex As Exception

                                End Try
                                Try
                                    response = response & "<weightUsed>" & bxml.GetElementsByTagName("weightUsed")(0).InnerText & "</weightUsed>" & vbCrLf
                                Catch ex As Exception

                                End Try
                                'For rid As Integer = 0 To reqxml.GetElementsByTagName("refId").Count - 1

                                '    Dim s As String = getItemCountInbox(reqxml.GetElementsByTagName("refId")(rid).InnerText, bxml.OuterXml)
                                '    If s <> "" Then
                                '        response = response & s
                                '    End If
                                'Next
                                Dim Itemlist As New List(Of String)
                                For rid As Integer = 0 To reqxml.GetElementsByTagName("refId").Count - 1
                                    Itemlist.Add(reqxml.GetElementsByTagName("refId")(rid).InnerText)
                                Next
                                Dim groups1 = Itemlist.GroupBy(Function(value) value)
                                Try
                                    For Each grp As IGrouping(Of String, String) In groups1
                                        Dim s As String = getItemCountInbox(grp(0), bxml.OuterXml)
                                        If s <> "" Then
                                            response = response & s
                                        End If
                                    Next
                                Catch ex As Exception
                                    MsgBox(ex.Message)
                                End Try
                                'Dim Itemlist1 As New List(Of String)
                                'For rid As Integer = 0 To reqxml.GetElementsByTagName("name").Count - 1
                                '    Itemlist1.Add(reqxml.GetElementsByTagName("name")(rid).InnerText)
                                'Next
                                'Dim groups11 = Itemlist1.GroupBy(Function(value) value)
                                'For Each grp As IGrouping(Of String, String) In groups11
                                '    Dim s As String = getItemCountInbox1(grp(0), bxml.OuterXml)
                                '    If s <> "" Then
                                '        response = response & s
                                '    End If
                                'Next
                                response = response & "</Box>" & vbCrLf

                            Next


                        Catch ex As Exception

                        End Try



                        Try

                            response = response & "<leftovers>" & vbCrLf




                            For rid As Integer = 0 To reqxml.GetElementsByTagName("refId").Count - 1

                                Dim s As String = getItemsRemaing(reqxml.GetElementsByTagName("refId")(rid).InnerText, myjsonresult.OuterXml)
                                If s <> "" Then
                                    response = response & s
                                End If
                            Next



                            response = response & "</leftovers>" & vbCrLf

                        Catch ex As Exception

                        End Try




                        response = response & "</Response>"

                        Try
                            If File.Exists(lookupfolder & "Shipping\ecs\response\" & tar) Then
                                File.Delete(lookupfolder & "Shipping\ecs\response\" & tar)
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                            objWriter.WriteLine(response)
                            objWriter.Close()
                        Catch ex1 As Exception

                        End Try
                    Catch ex As Exception
                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                            objWriter.WriteLine(ex.Message.ToString)
                            objWriter.Close()
                        Catch ex1 As Exception

                        End Try
                    End Try


                End If



            Catch webEx As WebException

                Dim response1 As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)
                Dim responseAsString As String = ""
                If response1 IsNot Nothing Then
                    responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                    objWriter.Close()
                    ' Retrieve errors from messages object
                    Try

                        ' Deserialize xml response to messages object
                        Dim serializer As New XmlSerializer(GetType(messages))
                        Dim reader As TextReader = New StreamReader(response1.GetResponseStream())
                        Dim ermsg As String = reader.ReadToEnd()
                        Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                        If myMessages.message IsNot Nothing Then
                            For Each item As Object In myMessages.message
                                responseAsString += "Error Code: " & Convert.ToString(item.code) & vbCr & vbLf
                                responseAsString += "Error Msg: " & Convert.ToString(item.description) & vbCr & vbLf
                            Next
                        End If
                    Catch ex As Exception
                        ' Misc Exception
                        responseAsString += "ERROR: " + ex.Message
                    End Try
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()

            End Try




        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                objWriter.WriteLine(ex.Message.ToString)
                objWriter.Close()
            Catch ex1 As Exception

            End Try
        End Try

    End Function



    Public Function processRequest_New(sxml As String, ByVal tar As String) As String
        Dim response As String = ""
        Dim Authorization As String = ""
        Dim URL As String = "https://cloud.api.paccurate.io/"
        Try
            reqxml.LoadXml(sxml)
            Try
                Authorization = reqxml.GetElementsByTagName("AuthorizationCode")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                URL = reqxml.GetElementsByTagName("URL")(0).InnerText
            Catch ex As Exception

            End Try
            Dim boxTypeChoiceStyleTag As String = "estimated"
            Try
                boxTypeChoiceStyleTag = reqxml.GetElementsByTagName("boxTypeChoiceStyleTag")(0).InnerText
            Catch ex As Exception

            End Try
            Dim jsonrequest As String = Nothing
            jsonrequest = jsonrequest & "{" & vbCrLf
            jsonrequest = jsonrequest & "'itemSets': [" & vbCrLf

            For x As Integer = 0 To reqxml.GetElementsByTagName("itemSets").Count - 1
                Try
                    Dim itxml As New XmlDocument
                    itxml.LoadXml(reqxml.GetElementsByTagName("itemSets")(x).OuterXml)

                    jsonrequest = jsonrequest & "{" & vbCrLf
                    jsonrequest = jsonrequest & "'refId': " & itxml.GetElementsByTagName("refId")(0).InnerText & "," & vbCrLf
                    Try
                        jsonrequest = jsonrequest & "'name': '" & itxml.GetElementsByTagName("name")(0).InnerText & "'," & vbCrLf
                    Catch ex As Exception

                    End Try
                    jsonrequest = jsonrequest & "'color': '" & itxml.GetElementsByTagName("color")(0).InnerText & "'," & vbCrLf
                    jsonrequest = jsonrequest & "'weight': " & itxml.GetElementsByTagName("weight")(0).InnerText & "," & vbCrLf
                    jsonrequest = jsonrequest & "'dimensions': {" & vbCrLf
                    jsonrequest = jsonrequest & "'x': " & itxml.GetElementsByTagName("x")(0).InnerText & "," & vbCrLf
                    jsonrequest = jsonrequest & "'y': " & itxml.GetElementsByTagName("y")(0).InnerText & "," & vbCrLf
                    jsonrequest = jsonrequest & "'z': " & itxml.GetElementsByTagName("z")(0).InnerText & "" & vbCrLf
                    jsonrequest = jsonrequest & "}," & vbCrLf
                    jsonrequest = jsonrequest & "'quantity': " & itxml.GetElementsByTagName("quantity")(0).InnerText & "" & vbCrLf

                    If x = reqxml.GetElementsByTagName("itemSets").Count - 1 Then
                        jsonrequest = jsonrequest & "}" & vbCrLf
                    Else
                        jsonrequest = jsonrequest & "}," & vbCrLf
                    End If
                Catch ex As Exception
                End Try

            Next

            jsonrequest = jsonrequest & "]," & vbCrLf
            Try
                jsonrequest = jsonrequest & "'usableSpace': " & reqxml.GetElementsByTagName("usableSpace")(0).InnerText & "," & vbCrLf
            Catch ex As Exception

            End Try
            jsonrequest = jsonrequest & "'boxTypes': [" & vbCrLf
            For x As Integer = 0 To reqxml.GetElementsByTagName("boxTypes").Count - 1

                Try
                    Dim bxml As New XmlDocument
                    bxml.LoadXml(reqxml.GetElementsByTagName("boxTypes")(x).OuterXml)

                    jsonrequest = jsonrequest & "{" & vbCrLf
                    Try
                        jsonrequest = jsonrequest & "'weightTare': " & bxml.GetElementsByTagName("weightTare")(0).InnerText & "," & vbCrLf
                    Catch ex As Exception

                    End Try
                    jsonrequest = jsonrequest & "'weightMax': " & bxml.GetElementsByTagName("weightMax")(0).InnerText & "," & vbCrLf
                    jsonrequest = jsonrequest & "'name': '" & bxml.GetElementsByTagName("name")(0).InnerText & "'," & vbCrLf
                    jsonrequest = jsonrequest & "'dimensions': {" & vbCrLf
                    jsonrequest = jsonrequest & "'x': " & bxml.GetElementsByTagName("x")(0).InnerText & "," & vbCrLf
                    jsonrequest = jsonrequest & "'y': " & bxml.GetElementsByTagName("y")(0).InnerText & "," & vbCrLf
                    jsonrequest = jsonrequest & "'z': " & bxml.GetElementsByTagName("z")(0).InnerText & "" & vbCrLf
                    jsonrequest = jsonrequest & "}" & vbCrLf
                    Try
                        If bxml.GetElementsByTagName("ReservedSpace").Count > 0 Then
                            jsonrequest = jsonrequest & "," & vbCrLf
                            jsonrequest = jsonrequest & "'reservedSpace': " & bxml.GetElementsByTagName("ReservedSpace")(0).InnerText & "" & vbCrLf
                        End If
                    Catch ex As Exception

                    End Try
                    If bxml.GetElementsByTagName("boxrefId").Count > 0 Then
                        jsonrequest = jsonrequest & "," & vbCrLf
                        jsonrequest = jsonrequest & "'refId': " & bxml.GetElementsByTagName("boxrefId")(0).InnerText & "" & vbCrLf
                    End If
                    If x = reqxml.GetElementsByTagName("boxTypes").Count - 1 Then
                        jsonrequest = jsonrequest & "}" & vbCrLf
                    Else
                        jsonrequest = jsonrequest & "}," & vbCrLf
                    End If
                Catch ex As Exception
                End Try
            Next




            jsonrequest = jsonrequest & "]," & vbCrLf
            Try
                If reqxml.GetElementsByTagName("rule").Count > 0 Then
                    jsonrequest = jsonrequest & "'rules': [" & vbCrLf
                    Try
                        jsonrequest = jsonrequest & "{" & vbCrLf
                        jsonrequest = jsonrequest & "'operation': ""group-pack""," & vbCrLf
                        jsonrequest = jsonrequest & "'itemMatch':{" & vbCrLf
                        jsonrequest = jsonrequest & "'all' :  true"
                        jsonrequest = jsonrequest & "}," & vbCrLf
                        jsonrequest = jsonrequest & "'options':{" & vbCrLf
                        jsonrequest = jsonrequest & "'type': ""auto""" & vbCrLf
                        jsonrequest = jsonrequest & "}" & vbCrLf
                        jsonrequest = jsonrequest & "}," & vbCrLf
                    Catch ex As Exception

                    End Try
                    For x As Integer = 0 To reqxml.GetElementsByTagName("rule").Count - 1
                        jsonrequest = jsonrequest & "{" & vbCrLf
                        Try
                            Dim bxml As New XmlDocument
                            bxml.LoadXml(reqxml.GetElementsByTagName("rule")(x).OuterXml)



                            jsonrequest = jsonrequest & "'itemRefId': " & bxml.GetElementsByTagName("refId")(0).InnerText & "," & vbCrLf
                            If bxml.GetElementsByTagName("targetrefId").Count > 0 Then
                                Try
                                    jsonrequest = jsonrequest & "'targetItemRefIds':[" & vbCrLf
                                    For k As Integer = 0 To bxml.GetElementsByTagName("targetrefId").Count - 1
                                        If k = bxml.GetElementsByTagName("targetrefId").Count - 1 Then
                                            jsonrequest = jsonrequest & bxml.GetElementsByTagName("targetrefId")(k).InnerText & "" & vbCrLf
                                        Else
                                            jsonrequest = jsonrequest & bxml.GetElementsByTagName("targetrefId")(k).InnerText & "," & vbCrLf
                                        End If
                                    Next
                                    jsonrequest = jsonrequest & "]," & vbCrLf
                                Catch ex As Exception

                                End Try
                            End If

                            Try
                                If bxml.GetElementsByTagName("targetBoxrefId").Count > 0 Then
                                    jsonrequest = jsonrequest & "'targetBoxRefIds':[" & vbCrLf
                                    For b As Integer = 0 To bxml.GetElementsByTagName("targetBoxrefId").Count - 1
                                        If b = bxml.GetElementsByTagName("targetBoxrefId").Count - 1 Then
                                            jsonrequest = jsonrequest & bxml.GetElementsByTagName("targetBoxrefId")(b).InnerText & "" & vbCrLf
                                        Else
                                            jsonrequest = jsonrequest & bxml.GetElementsByTagName("targetBoxrefId")(b).InnerText & "," & vbCrLf
                                        End If
                                    Next
                                    jsonrequest = jsonrequest & "]," & vbCrLf
                                End If

                            Catch ex As Exception

                            End Try
                            Try
                                jsonrequest = jsonrequest & "'operation': """ & bxml.GetElementsByTagName("operation")(0).InnerText & """" & vbCrLf
                            Catch ex As Exception
                                jsonrequest = jsonrequest & "'operation': ""exclude""" & vbCrLf
                            End Try
                            If x = reqxml.GetElementsByTagName("rule").Count - 1 Then
                                jsonrequest = jsonrequest & "}" & vbCrLf
                            Else
                                jsonrequest = jsonrequest & "}," & vbCrLf
                            End If
                        Catch ex As Exception
                        End Try
                    Next
                    jsonrequest = jsonrequest & "]," & vbCrLf
                End If
            Catch ex As Exception

            End Try
            jsonrequest = jsonrequest & "'includeScripts': false," & vbCrLf
            jsonrequest = jsonrequest & "'reservedSpace': " & reqxml.GetElementsByTagName("ReservedSpace")(0).InnerText & "," & vbCrLf
            jsonrequest = jsonrequest & "'includeImages': " & reqxml.GetElementsByTagName("includeImagesTag")(0).InnerText & "," & vbCrLf
            jsonrequest = jsonrequest & "'boxTypeChoiceGoal': """ & reqxml.GetElementsByTagName("boxTypeChoiceGoalTag")(0).InnerText & """," & vbCrLf
            Try
                jsonrequest = jsonrequest & "'boxTypeChoiceStyle': """ & boxTypeChoiceStyleTag & """," & vbCrLf
            Catch ex As Exception
            End Try
            jsonrequest = jsonrequest & "'itemSort': """ & reqxml.GetElementsByTagName("itemSortTag")(0).InnerText & """" & vbCrLf
            jsonrequest = jsonrequest & "}" & vbCrLf
            Try
                Using sw As New StreamWriter(lookupfolder & "shipping\xml\" & "Pacurate_Request_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                    sw.Write(jsonrequest)
                End Using
            Catch ex As Exception

            End Try
            jsonrequest = jsonrequest.Replace("'", qt)

            ''jsonrequest = ""
            ''Dim objReader As StreamReader
            ''objReader = New StreamReader("D:\C\SAP\CARRIER DETAILS\123.txt")
            ''jsonrequest = objReader.ReadToEnd()
            ''objReader.Close()

            Try

                Dim myRequest As HttpWebRequest
                myRequest = CType(HttpWebRequest.Create(URL), HttpWebRequest)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception
                End Try
                myRequest.AllowAutoRedirect = False
                '   myRequest.Timeout = "120000"
                myRequest.Method = "POST"
                myRequest.ContentType = "application/json"
                If Authorization <> "" Then
                    myRequest.Headers.Add("Authorization", Authorization)
                End If
                Dim RequestStream1 As Stream = myRequest.GetRequestStream()
                Dim encoding As Encoding = System.Text.Encoding.GetEncoding("UTF-8")
                Dim SomeBytes() As Byte = encoding.GetBytes(jsonrequest)
                RequestStream1.Write(SomeBytes, 0, SomeBytes.Length)
                RequestStream1.Close()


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
                    Dim Result As String = "{ ""Result"" : " & readStream.ReadToEnd() & "}"

                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\xml\Pacurate_Response_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".txt", True)
                            sw.Write(Result)
                        End Using
                    Catch ex As Exception

                    End Try

                    Dim myjsonresult As XmlDocument = New XmlDocument()
                    Try
                        myjsonresult = DirectCast(JsonConvert.DeserializeXmlNode(Result), XmlDocument)
                    Catch ex As Exception
                    End Try

                    Try
                        Using sw As New StreamWriter(lookupfolder & "shipping\xml\Pacurate_Response_" & System.DateTime.Now.ToString("yyyyMMddTHHmmssff") + ".xml", True)
                            sw.Write(myjsonresult.InnerXml)
                        End Using
                    Catch ex As Exception

                    End Try
                    'Me.TextBox2.Text = myjsonresult.OuterXml.Replace("><", ">" & vbCrLf & "<")

                    '  Dim labelpath As String = "c:\shipping\cart\"
                    Dim csspath As String = labelpath & "CSS\styles.css"
                    Dim htmlpath As String = labelpath
                    'Try
                    '    If reqxml.GetElementsByTagName("csspath")(0).InnerText <> "" Then
                    '        csspath = reqxml.GetElementsByTagName("csspath")(0).InnerText
                    '    End If
                    'Catch ex As Exception

                    'End Try
                    'Try
                    '    If reqxml.GetElementsByTagName("Labelpath")(0).InnerText <> "" Then
                    '        labelpath = reqxml.GetElementsByTagName("Labelpath")(0).InnerText
                    '    End If
                    'Catch ex As Exception

                    'End Try
                    'Try
                    '    If reqxml.GetElementsByTagName("htmlpath")(0).InnerText <> "" Then
                    '        htmlpath = reqxml.GetElementsByTagName("htmlpath")(0).InnerText
                    '    End If
                    'Catch ex As Exception

                    'End Try

                    Dim svgname As String = Now.Hour & Now.Minute & Now.Second & "_" & Now.Day & Now.Month & Now.Year & ".html"

                    Try
                        svgname = reqxml.GetElementsByTagName("TransactionId")(0).InnerText & ".html"

                    Catch ex As Exception

                    End Try

                    Try
                        If File.Exists(labelpath & svgname) Then
                            File.Delete(labelpath & svgname)
                        End If
                    Catch ex As Exception

                    End Try
                    Try
                        If reqxml.GetElementsByTagName("includeImagesTag")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                            Using sw As New StreamWriter(labelpath & svgname, True)
                                sw.WriteLine("<!DOCTYPE HTML><html><head>    <meta http-equiv='x-ua-compatible' content='IE=11'>    <meta http-equiv='Content-Type' content='text/html; charset=utf-8'>    <title>SVG View</title>    <link rel='stylesheet' type='text/css' href='" & csspath & "'> ")
                                Try
                                    For x As Integer = 0 To myjsonresult.GetElementsByTagName("svgs").Count - 1
                                        Dim svg As String = myjsonresult.GetElementsByTagName("svgs")(x).InnerText.Replace("<figure class='box-figure' data-box-index=0>", "<figure  style='width:20%;background-color:E6E6FA;'>")
                                        svg = svg.Replace("<svg", "<svg style='background-color:E6E6FA'")
                                        sw.WriteLine(svg)
                                    Next
                                Catch ex As Exception
                                End Try
                                sw.WriteLine("</body></html>")
                            End Using
                        End If
                    Catch ex As Exception

                    End Try



                    'Preparing response xml
                    Try


                        response = response & "<Response>" & vbCrLf

                        Try
                            If reqxml.GetElementsByTagName("includeImagesTag")(0).InnerText.Trim().ToUpper() = "TRUE" Then
                                response = response & "<PreviewURL>" & labelpath & svgname & "</PreviewURL>" & vbCrLf
                            End If
                        Catch ex As Exception

                        End Try

                        Try
                            response = response & "<TotalBoxes>" & myjsonresult.GetElementsByTagName("lenBoxes")(0).InnerText & "</TotalBoxes>" & vbCrLf
                            Dim itemspacked As Integer = 0
                            Try
                                Dim totitems As Integer = CInt(myjsonresult.GetElementsByTagName("lenItems")(0).InnerText)
                                Dim leftoveritems As Integer = CInt(myjsonresult.GetElementsByTagName("lenLeftovers")(0).InnerText)
                                itemspacked = totitems - leftoveritems
                                response = response & "<TotalItemsPacked>" & itemspacked & "</TotalItemsPacked>" & vbCrLf
                            Catch ex As Exception

                            End Try

                            response = response & "<TotalItemsRemaining>" & myjsonresult.GetElementsByTagName("leftovers").Count & "</TotalItemsRemaining>" & vbCrLf
                        Catch ex As Exception
                        End Try

                        'Packed Items box wise details
                        Dim resxml As New XmlDocument
                        resxml = myjsonresult
                        Try


                            For x As Integer = 0 To resxml.GetElementsByTagName("box").Count - 1



                                response = response & "<Box>" & vbCrLf

                                Dim itemxml As String = ""



                                Dim bxml As New XmlDocument
                                bxml.LoadXml(resxml.GetElementsByTagName("box")(x).OuterXml)
                                '---------------------- add box property yags  here -------------------------


                                response = response & "<BoxNumber>" & x + 1 & "</BoxNumber>" & vbCrLf
                                response = response & "<BoxType>" & bxml.GetElementsByTagName("name")(0).InnerText & "</BoxType>" & vbCrLf
                                Try
                                    response = response & "<BoxrefId>" & bxml.GetElementsByTagName("refId")(0).InnerText & "</BoxrefId>" & vbCrLf
                                Catch ex As Exception

                                End Try
                                Try
                                    response = response & "<weightUsed>" & bxml.GetElementsByTagName("weightUsed")(0).InnerText & "</weightUsed>" & vbCrLf
                                Catch ex As Exception

                                End Try



                                '----------------------------------------------------------------------------------------
                                Dim xmlNodeRdr As New XmlNodeReader(bxml)
                                Dim ds As New DataSet
                                ds.ReadXml(xmlNodeRdr)




                                Dim Itemview As New DataView(ds.Tables("item"))
                                Dim distinctItems As New DataTable()
                                distinctItems = Itemview.ToTable(True, "refId")




                                Dim packnames As New DataTable()
                                packnames = Itemview.ToTable(True, "name")




                                For ic As Integer = 0 To distinctItems.Rows.Count - 1



                                    For pindex As Integer = 0 To packnames.Rows.Count - 1




                                        '  Dim result() As DataRow = ds.Tables("item").Select("refId = '" &  distinctItems.Rows(ic).")
                                        Dim results() As DataRow = ds.Tables("item").Select("refId = '" & distinctItems.Rows(ic).Item("refId") & "' AND name = '" & packnames.Rows(pindex).Item("name") & "'")





                                        If results.Length > 0 Then
                                            '  MsgBox("Box Number is: " & bxml.GetElementsByTagName("name")(0).InnerText & vbCrLf & "Item Id: " & distinctItems.Rows(ic).Item("refId") & vbCrLf & "Packing type: " & packnames.Rows(pindex).Item("name") & vbCrLf & "Quantity: " & results.Length)




                                            itemxml = itemxml & "<item>" & vbCrLf
                                            itemxml = itemxml & "<refId>" & distinctItems.Rows(ic).Item("refId") & "</refId>" & vbCrLf
                                            itemxml = itemxml & "<quantity>" & results.Length & "</quantity>" & vbCrLf
                                            itemxml = itemxml & "<PK>" & packnames.Rows(pindex).Item("name") & "</PK>" & vbCrLf
                                            itemxml = itemxml & "</item>" & vbCrLf



                                        End If






                                    Next



                                Next





                                response = response & itemxml
                                response = response & "</Box>" & vbCrLf
                            Next


                        Catch ex As Exception

                        End Try



                        'Try

                        '    response = response & "<leftovers>" & vbCrLf




                        '    For rid As Integer = 0 To reqxml.GetElementsByTagName("refId").Count - 1

                        '        Dim s As String = getItemsRemaing(reqxml.GetElementsByTagName("refId")(rid).InnerText, myjsonresult.OuterXml)
                        '        If s <> "" Then
                        '            response = response & s
                        '        End If
                        '    Next



                        '    response = response & "</leftovers>" & vbCrLf

                        'Catch ex As Exception

                        'End Try




                        response = response & "</Response>"

                        Try
                            If File.Exists(lookupfolder & "Shipping\ecs\response\" & tar) Then
                                File.Delete(lookupfolder & "Shipping\ecs\response\" & tar)
                            End If
                        Catch ex As Exception

                        End Try
                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                            objWriter.WriteLine(response)
                            objWriter.Close()
                        Catch ex1 As Exception

                        End Try
                    Catch ex As Exception
                        Try
                            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                            objWriter.WriteLine(ex.Message.ToString)
                            objWriter.Close()
                        Catch ex1 As Exception

                        End Try
                    End Try


                End If



            Catch webEx As WebException

                Dim response1 As HttpWebResponse = DirectCast(webEx.Response, HttpWebResponse)
                Dim responseAsString As String = ""
                If response1 IsNot Nothing Then
                    responseAsString += "HTTP  Response Status: " + webEx.Message & vbCr & vbLf
                    Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Got Exception for : ")
                    objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Exception is : " & webEx.Message & vbCr & vbLf)
                    objWriter.Close()
                    ' Retrieve errors from messages object
                    Try

                        ' Deserialize xml response to messages object
                        Dim serializer As New XmlSerializer(GetType(messages))
                        Dim reader As TextReader = New StreamReader(response1.GetResponseStream())
                        Dim ermsg As String = reader.ReadToEnd()
                        Dim myMessages As messages = DirectCast(serializer.Deserialize(reader), messages)


                        If myMessages.message IsNot Nothing Then
                            For Each item As Object In myMessages.message
                                responseAsString += "Error Code: " & Convert.ToString(item.code) & vbCr & vbLf
                                responseAsString += "Error Msg: " & Convert.ToString(item.description) & vbCr & vbLf
                            Next
                        End If
                    Catch ex As Exception
                        ' Misc Exception
                        responseAsString += "ERROR: " + ex.Message
                    End Try
                Else
                    ' Invalid Request
                    responseAsString += "ERROR: " + webEx.Message

                End If
                Dim resmsg As String = "<CanadaPostResponse>" & vbCrLf
                resmsg = resmsg & "<Status>Error</Status>" & vbCrLf
                resmsg = resmsg & "<Message>" & responseAsString & "</Message>" & vbCrLf
                resmsg = resmsg & "</CanadaPostResponse>"

                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile("c:\shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()

            End Try




        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                objWriter.WriteLine(ex.Message.ToString)
                objWriter.Close()
            Catch ex1 As Exception

            End Try
        End Try

    End Function





    Public Function getItemCountInbox1(itemid As String, boxml As String) As String
        Dim response As String = ""
        Dim bxml As New XmlDocument
        bxml.LoadXml(boxml)
        Dim count As Integer = 0
        Dim name As String = ""
        For x As Integer = 0 To bxml.GetElementsByTagName("item").Count - 1
            Try
                Dim itxml As New XmlDocument
                itxml.LoadXml(bxml.GetElementsByTagName("item")(x).OuterXml)

                If itxml.GetElementsByTagName("name")(0).InnerText = itemid Then
                    count = count + 1
                    '         name = itxml.GetElementsByTagName("name")(0).InnerText
                End If
            Catch ex As Exception
                MsgBox(ex.Message)
            End Try
        Next

        If count > 0 Then



            response = "<item>" & vbCrLf
            response = response & "<refId>" & itemid & "</refId>" & vbCrLf
            response = response & "<quantity>" & count & "</quantity>" & vbCrLf
            '  response = response & "<name>" & name & "</name>" & vbCrLf
            response = response & "</item>" & vbCrLf





        End If

        'response = "" & count
        Return response
    End Function


    Public Function getItemCountInbox(itemid As String, boxml As String) As String
        Dim response As String = ""
        Dim bxml As New XmlDocument
        Try
            bxml.LoadXml(boxml)
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Dim count As Integer = 0
        Dim CTN As Integer = 0
        Dim PK As Integer = 0
        Dim VL As Integer = 0
        Dim BTL As Integer = 0
        Dim EA As Integer = 0
        Dim IRU As Integer = 0
        Dim CS As Integer = 0
        Dim PAL As Integer = 0

        Dim name As String = ""
        For x As Integer = 0 To bxml.GetElementsByTagName("item").Count - 1
            Try
                Dim itxml As New XmlDocument
                itxml.LoadXml(bxml.GetElementsByTagName("item")(x).OuterXml)

                If itxml.GetElementsByTagName("refId")(0).InnerText = itemid Then
                    count = count + 1
                    If itxml.GetElementsByTagName("name")(0).InnerText.Contains("CTN") Then
                        CTN = CTN + 1
                    ElseIf itxml.GetElementsByTagName("name")(0).InnerText.Contains("PK") Then
                        PK = PK + 1
                    ElseIf itxml.GetElementsByTagName("name")(0).InnerText.Contains("VL") Then
                        VL = VL + 1
                    ElseIf itxml.GetElementsByTagName("name")(0).InnerText.Contains("BTL") Then
                        BTL = BTL + 1
                    ElseIf itxml.GetElementsByTagName("name")(0).InnerText.Contains("EA") Then
                        EA = EA + 1
                    ElseIf itxml.GetElementsByTagName("name")(0).InnerText.Contains("IRU") Then
                        IRU = IRU + 1
                    ElseIf itxml.GetElementsByTagName("name")(0).InnerText.Contains("CS") Then
                        CS = CS + 1
                    ElseIf itxml.GetElementsByTagName("name")(0).InnerText.Contains("PAL") Then
                        PAL = PAL + 1
                    End If
                End If
            Catch ex As Exception
                MsgBox(ex.Message)
            End Try
        Next

        Try
            If count > 0 Then



                response = "<item>" & vbCrLf
                response = response & "<refId>" & itemid & "</refId>" & vbCrLf
                response = response & "<quantity>" & count & "</quantity>" & vbCrLf
                Try
                    If CTN > 0 Then
                        response = response & "<CTN>" & CTN & "</CTN>" & vbCrLf
                    End If
                    If PK > 0 Then
                        response = response & "<PK>" & PK & "</PK>" & vbCrLf
                    End If
                    If VL > 0 Then
                        response = response & "<VL>" & VL & "</VL>" & vbCrLf
                    End If
                    If BTL > 0 Then
                        response = response & "<BTL>" & BTL & "</BTL>" & vbCrLf
                    End If
                    If EA > 0 Then
                        response = response & "<EA>" & EA & "</EA>" & vbCrLf
                    End If
                    If IRU > 0 Then
                        response = response & "<IRU>" & IRU & "</IRU>" & vbCrLf
                    End If
                    If CS > 0 Then
                        response = response & "<CS>" & CS & "</CS>" & vbCrLf
                    End If
                    If PAL > 0 Then
                        response = response & "<PAL>" & PAL & "</PAL>" & vbCrLf
                    End If
                Catch ex As Exception
                    MsgBox(ex.Message)
                End Try
                response = response & "</item>" & vbCrLf

            End If
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

        'response = "" & count
        Return response
    End Function


    Public Function getItemsRemaing(itemid As String, boxml As String) As String
        Dim response As String = ""
        Dim bxml As New XmlDocument
        bxml.LoadXml(boxml)
        Dim count As Integer = 0
        Dim message As String = ""
        For x As Integer = 0 To bxml.GetElementsByTagName("leftovers").Count - 1
            Try
                Dim lxml As New XmlDocument
                lxml.LoadXml(bxml.GetElementsByTagName("leftovers")(x).OuterXml)

                Dim itxml As New XmlDocument
                itxml.LoadXml(lxml.GetElementsByTagName("item")(0).OuterXml)

                If itxml.GetElementsByTagName("refId")(0).InnerText = itemid Then
                    count = count + 1
                    message = itxml.GetElementsByTagName("message")(0).InnerText
                End If
            Catch ex As Exception
                MsgBox(ex.Message)
            End Try
        Next

        If count > 0 Then



            response = "<item>" & vbCrLf
            response = response & "<refId>" & itemid & "</refId>" & vbCrLf
            response = response & "<quantity>" & count & "</quantity>" & vbCrLf
            response = response & "<message>" & message & "</message>" & vbCrLf
            response = response & "</item>" & vbCrLf





        End If

        'response = "" & count
        Return response
    End Function



End Class
