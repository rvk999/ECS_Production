Imports System.Xml
Imports System.IO
Imports System.Text
Imports System.Net
Imports ECS_Production.FEDEX_UPLOAD
Imports System.Xml.Serialization

Public Class FEDEX_UPLOAD_Process

    Public Function processRequest(ByVal sxml As String, ByVal tar As String)
        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Dim service As New UploadDocumentService



            Dim request As New UploadDocumentsRequest
            'CLINET DETAILS
            request.ClientDetail = New ClientDetail
            request.ClientDetail.AccountNumber = MyXml.GetElementsByTagName("AccountNumber")(0).InnerText
            '  request.ClientDetail.AccountNumber = "630125685"
            request.ClientDetail.ClientProductId = "CGCS"
            request.ClientDetail.ClientProductVersion = "2383"
            request.ClientDetail.MeterNumber = MyXml.GetElementsByTagName("MeterNumber")(0).InnerText


            request.Version = New VersionId()
            'CREDENTIALS 
            request.WebAuthenticationDetail = New WebAuthenticationDetail
            request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential
            request.WebAuthenticationDetail.CspCredential.Key = "SgWAZxDXzotwhvHw"
            request.WebAuthenticationDetail.CspCredential.Password = "pvcEnvlETvT3iIydLNczwf2ln"
            request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential
            request.WebAuthenticationDetail.UserCredential.Key = MyXml.GetElementsByTagName("UserCredentialKey")(0).InnerText
            request.WebAuthenticationDetail.UserCredential.Password = MyXml.GetElementsByTagName("UserCredentialPassword")(0).InnerText


            '   request.Version.Intermediate = 0
            request.TransactionDetail = New TransactionDetail()
            request.TransactionDetail.CustomerTransactionId = Myxml.GetElementsByTagName("CustomerTransactionId")(0).InnerText


            request.OriginCountryCode = Myxml.GetElementsByTagName("CountryCode")(0).InnerText
            request.DestinationCountryCode = Myxml.GetElementsByTagName("CountryCode")(1).InnerText


            Dim udd() As UploadDocumentDetail
            ReDim Preserve udd(Myxml.GetElementsByTagName("UploadDocument").Count - 1)

            For i As Integer = 0 To Myxml.GetElementsByTagName("UploadDocument").Count - 1
                Dim udoc As New XmlDocument
                udoc.LoadXml(Myxml.GetElementsByTagName("UploadDocument")(i).OuterXml)
                udd(i) = New UploadDocumentDetail
                udd(i).CustomerReference = udoc.GetElementsByTagName("CustomerReference")(0).InnerText
                Dim base64byte() As Byte = Convert.FromBase64String(udoc.GetElementsByTagName("DocumentContent")(0).InnerText)
                udd(i).DocumentContent = base64byte
                udd(i).DocumentType = DirectCast([Enum].Parse(GetType(UploadDocumentType), udoc.GetElementsByTagName("DocumentType")(0).InnerText), UploadDocumentType)
                udd(i).DocumentTypeSpecified = True
                udd(i).FileName = udoc.GetElementsByTagName("FileName")(0).InnerText
                udd(i).LineNumber = udoc.GetElementsByTagName("LineNumber")(0).InnerText
            Next

            request.Documents = udd

            Try
                WriteRequest(request, lookupfolder & "shipping\XML\UploadDocument_Request_" & tar)
            Catch ex As Exception

            End Try


            Dim urlst As String = ""
            Try
                urlst = Myxml.GetElementsByTagName("FEDEXWEB_UPLOADURL")(0).InnerText
            Catch ex As Exception

            End Try
            Try
                If urlst <> "" Then
                    service.Url = urlst.ToLower
                End If
            Catch ex As Exception

            End Try

            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try

            Dim response As UploadDocumentsReply = service.uploadDocuments(request)

            Try
                WriteReply(response, lookupfolder & "shipping\XML\UploadDocument_Response_" & tar)
            Catch ex As Exception

            End Try

            If response.HighestSeverity = NotificationSeverityType.ERROR Or response.HighestSeverity = NotificationSeverityType.FAILURE Then
                If tar = "" Then
                    Return "<response><Error>" & response.Notifications(0).Message & "</Error></response>"
                Else
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<response><Error>" & response.Notifications(0).Message & "</Error></response>")
                    End Using
                End If


            Else
                If tar = "" Then
                    Dim returnResponse As String = ""
                    For i As Integer = 0 To response.DocumentStatuses.Length - 1
                        returnResponse = returnResponse & "<id>" & response.DocumentStatuses(i).DocumentId & "</id>"
                    Next
                    Return "<response>" & returnResponse & "</response>"
                Else
                    Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                        sw.Write("<response><id>" & response.DocumentStatuses(0).DocumentId & "</id></response>")
                    End Using
                End If

            End If
            MsgBox("OK")


        Catch ex As Exception
        End Try
        Return ""
    End Function


    Public Sub WriteRequest(ByVal request As UploadDocumentsRequest, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(UploadDocumentsRequest))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
            writer.Dispose()
        Catch ex As Exception
        End Try
    End Sub


    Public Sub WriteReply(ByVal request As UploadDocumentsReply, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(UploadDocumentsReply))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
            writer.Dispose()

        Catch ex As Exception
        End Try
    End Sub
End Class
