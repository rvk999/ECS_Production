Imports System.IO
Imports System.Xml
Imports System.Net
Imports System.FtpStyleUriParser
Imports System.Text
Imports System
Imports Renci.SshNet

Public Class Credential_Intra_Process

    Public uri1 As String = ""
    Public ftpid As String = ""
    Public ftppassword As String = ""
    Public filename As String = ""

    Public Sub Upload(ByVal filename As String)


        'Dim url As String = ""
        'Dim ftpid As String = ""
        'Dim ftppassword As String = ""
        Dim intPort As Integer = 21
        Dim remotFilePath As String = ""
        Dim sftpResponse As String = ""
        Dim myxml As New XmlDocument
        myxml.Load(lookupfolder & "shipping\ecs\request\" & filename)

        uri1 = myxml.GetElementsByTagName("Url")(0).InnerText
        ftpid = myxml.GetElementsByTagName("UserId")(0).InnerText
        ftppassword = myxml.GetElementsByTagName("Password")(0).InnerText
        intPort = myxml.GetElementsByTagName("Port")(0).InnerText
        remotFilePath = myxml.GetElementsByTagName("RemoteFilePath")(0).InnerText
        Dim originalrequest As String = myxml.InnerXml
        Try
            originalrequest = originalrequest.Replace("<Url>" & uri1 & "</Url>", "")
            originalrequest = originalrequest.Replace("<UserId>" & ftpid & "</UserId>", "")
            originalrequest = originalrequest.Replace("<Password>" & ftppassword & "</Password>", "")
            originalrequest = originalrequest.Replace("<Port>" & intPort & "</Port>", "")
            originalrequest = originalrequest.Replace("<RemoteFilePath>" & remotFilePath & "</RemoteFilePath>", "")
        Catch ex As Exception
        End Try
        Try


            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ecs\" & filename, True)
            objWriter.WriteLine(originalrequest)
            objWriter.Close()
            objWriter.Dispose()
        Catch ex As Exception
        End Try
        If intPort = 22 Then
            sftpResponse = UploadFileToSFTP(uri1, ftpid, ftppassword, intPort, filename, lookupfolder & "Shipping\ecs", remotFilePath)
            Dim sResponse As String = ""
            If sftpResponse.ToUpper = "SUCCESS" Then
                sResponse = "<InttraUploadResponse>"
                sResponse = sResponse & "</InttraDownloadResponse>"
                sResponse = sResponse & "<Status>Booking Request Uploaded Sucussfully.</Status>" & vbCrLf
                sResponse = sResponse & "</InttraUploadResponse>"
            Else
                sResponse = "<InttraUploadResponse>"
                sResponse = sResponse & "</InttraDownloadResponse>"
                sResponse = sResponse & "<Status>Booking Request Uploaded faild.</Status>" & vbCrLf
                sResponse = sResponse & "</InttraUploadResponse>"
            End If


            Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & filename, FileMode.Create, FileAccess.Write)
            Dim strmr As New StreamWriter(fsr)
            strmr.WriteLine(sResponse)
            strmr.Close()
            Return
        End If
        'ftpid = "v0090216"
        'ftppassword = "mOPNTIjj"
        Dim fileInf As New FileInfo(lookupfolder & "shipping\ecs\" & filename)
        'Dim uri As String = ("ftp://" & ftpServerIP & "/") + fileInf.Name
        'Dim uri As String = "ftp://ftp.inttraworks.inttra.com/inbound/" & fileInf.Name
        Dim uri As String = uri1 & fileInf.Name
        Dim reqFTP As FtpWebRequest

        ' Create FtpWebRequest object from the Uri provided 
        reqFTP = DirectCast(FtpWebRequest.Create(New Uri(uri1 & fileInf.Name)), FtpWebRequest)

        ' Provide the WebPermission Credintials 
        ' reqFTP.Credentials = New NetworkCredential(ftpUserID, ftpPassword)
        'reqFTP.Credentials = New NetworkCredential("test3", "test0205")

        reqFTP.Credentials = New NetworkCredential(ftpid, ftppassword)

        ' By default KeepAlive is true, where the control connection is not closed 
        ' after a command is executed. 
        reqFTP.KeepAlive = False

        ' Specify the command to be executed. 
        reqFTP.Method = WebRequestMethods.Ftp.UploadFile

        ' Specify the data transfer type. 
        reqFTP.UseBinary = True

        ' Notify the server about the size of the uploaded file 
        reqFTP.ContentLength = fileInf.Length

        ' The buffer size is set to 2kb 
        Dim buffLength As Integer = 2048
        Dim buff As Byte() = New Byte(buffLength - 1) {}
        Dim contentLen As Integer

        ' Opens a file stream (System.IO.FileStream) to read the file to be uploaded 
        Dim fs As FileStream = fileInf.OpenRead()

        Try
            ' Stream to which the file to be upload is written 
            Dim strm As Stream = reqFTP.GetRequestStream()

            ' Read from the file stream 2kb at a time 
            contentLen = fs.Read(buff, 0, buffLength)

            ' Till Stream content ends 
            While contentLen <> 0
                ' Write Content from the file stream to the FTP Upload Stream 
                strm.Write(buff, 0, contentLen)
                contentLen = fs.Read(buff, 0, buffLength)
            End While

            ' Close the file stream and the Request Stream 
            strm.Close()
            fs.Close()

            Dim sResponse As String = "<InttraUploadResponse>"
            sResponse = sResponse & "</InttraDownloadResponse>"
            sResponse = sResponse & "<Status>Booking Request Uploaded Sucussfully.</Status>" & vbCrLf
            sResponse = sResponse & "</InttraUploadResponse>"

            Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & filename, FileMode.Create, FileAccess.Write)
            Dim strmr As New StreamWriter(fsr)
            strmr.WriteLine(sResponse)
            strmr.Close()

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub
    Public Function UploadFileToSFTP(ByVal strHostName As String, ByVal strUserID As String, ByVal strPassword As String, ByVal strPort As Integer, ByVal strFileName As String, ByVal strLabelPath As String, ByVal strRemoteFilePath As String) As String

        Try
            Dim Client As SftpClient
            Dim status As Boolean = False
            'Dim myxml As New XmlDocument
            'myxml.LoadXml(sXML)
            Dim localPath As String = strLabelPath & "\"
            Dim remoteFile As String = strRemoteFilePath & strFileName
            'Dim Client As New SftpClient(strHostName, strPort, strUserID, strPassword)
            If strPort <> 22 Then
                Client = New SftpClient(strHostName, strUserID, strPassword)
            Else
                Client = New SftpClient(strHostName, strPort, strUserID, strPassword)
            End If

            If Not Client.IsConnected Then
                Client.Connect()
            End If

            Dim fileInfo As New FileInfo(localPath & Convert.ToString(strFileName))
            Dim fileStream As FileStream = fileInfo.OpenRead()

            Dim bufferLength As Integer = fileStream.Length
            Dim buffer As Byte() = New Byte(bufferLength - 1) {}
            fileStream.Read(buffer, 0, bufferLength)

            Dim fs As New MemoryStream(buffer)
            Client.UploadFile(fs, remoteFile, status)

            If status = False Then
                Return "Success"
            End If
        Catch ex As Exception
            Return ex.Message
        End Try

        Return ""



    End Function


    Public Function GetResponseFiles(ByVal strxml As String, ByVal tar As String)
        Dim sResponse As String = "<InttraDownloadResponse>" & vbCrLf
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(strxml)
            'uri = myxml.GetElementsByTagName("Uri")(0).InnerText
            'ftpid = myxml.GetElementsByTagName("Uid")(0).InnerText
            'ftppassword = myxml.GetElementsByTagName("Pwd")(0).InnerText

            Dim sfile() As String = GetFileList(strxml)


            Try

                For i As Integer = 0 To sfile.Length - 1
                    sResponse = sResponse & "<FileName>" & sfile(i) & "</FileName>" & vbCrLf
                    Download(sfile(i))
                Next
            Catch ex As Exception
            End Try
            If sfile.Length = 0 Then
                sResponse = sResponse & "<Error> Booking request is still in process. </Error>" & vbCrLf
            Else
                sResponse = sResponse & "<Status> Files Downloaded Sucussfully </Status>" & vbCrLf
            End If
            sResponse = sResponse & "<Status> Files Downloaded Sucussfully </Status>" & vbCrLf
            sResponse = sResponse & "</InttraDownloadResponse>"

            Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
            Dim strm As New StreamWriter(fs)
            strm.WriteLine(sResponse)
            strm.Close()

            For j As Integer = 0 To sfile.Length - 1

                deletefile(sfile(j))
            Next

        Catch ex As Exception
            Try

                sResponse = sResponse & "<Error> Booking request is still in process.</Error>" & vbCrLf
                sResponse = sResponse & "</InttraDownloadResponse>"

                Dim fs As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim strm As New StreamWriter(fs)
                strm.WriteLine(sResponse)
                strm.Close()

            Catch ex1 As Exception

            End Try
        End Try



        Return ""
    End Function


    Public Function GetFileList(ByVal strxml As String) As String()
        Dim downloadFiles As String()
        Dim result As New StringBuilder()
        Dim response As WebResponse = Nothing
        Dim reader As StreamReader = Nothing
        Dim wildcard As String = "*.xml"

        Dim myxml As New XmlDocument
        myxml.LoadXml(strxml)

        uri1 = myxml.GetElementsByTagName("Uri")(0).InnerText
        ftpid = myxml.GetElementsByTagName("Uid")(0).InnerText
        ftppassword = myxml.GetElementsByTagName("Pwd")(0).InnerText
        Try
            Dim reqFTP As FtpWebRequest
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri(uri1 + wildcard)), FtpWebRequest)

            'reqFTP = DirectCast(FtpWebRequest.Create(New Uri(myxml.GetElementsByTagName("Uri")(0).InnerText & wildcard)), FtpWebRequest)

            reqFTP.UseBinary = True
            reqFTP.Credentials = New NetworkCredential(ftpid, ftppassword)
            'reqFTP.Credentials = New NetworkCredential(myxml.GetElementsByTagName("Uid")(0).InnerText, myxml.GetElementsByTagName("Pwd")(0).InnerText)
            reqFTP.Method = WebRequestMethods.Ftp.ListDirectory
            reqFTP.Proxy = Nothing
            reqFTP.KeepAlive = False
            reqFTP.UsePassive = False
            response = reqFTP.GetResponse()
            reader = New StreamReader(response.GetResponseStream())
            Dim line As String = reader.ReadLine()
            While line IsNot Nothing
                result.Append(line)
                result.Append(vbLf)
                line = reader.ReadLine()
            End While
            ' to remove the trailing '\n'
            result.Remove(result.ToString().LastIndexOf(ControlChars.Lf), 1)
            Return result.ToString().Split(ControlChars.Lf)
        Catch ex As Exception
            If reader IsNot Nothing Then
                reader.Close()
            End If
            If response IsNot Nothing Then
                response.Close()
            End If
            downloadFiles = Nothing
            Return downloadFiles
        End Try
    End Function

    Public Function Download(ByVal file As String)
        Dim ftpid As String = ""
        Dim ftppassword As String = ""
        Try


            Dim serverUri As New Uri(uri1 & file)
            'If serverUri.Scheme <> uri.UriSchemeFtp Then
            '    Return ""
            'End If
            Dim reqFTP As FtpWebRequest
            '            reqFTP = DirectCast(FtpWebRequest.Create(New Uri("ftp://ftp.cvt.inttra.com/outbound/" & file)), FtpWebRequest)
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri(uri1 & file)), FtpWebRequest)
            reqFTP.Credentials = New NetworkCredential(ftpid, ftppassword)
            reqFTP.KeepAlive = False
            reqFTP.Method = WebRequestMethods.Ftp.DownloadFile
            reqFTP.UseBinary = True
            reqFTP.Proxy = Nothing
            reqFTP.UsePassive = False
            Dim response As FtpWebResponse = DirectCast(reqFTP.GetResponse(), FtpWebResponse)
            Dim responseStream As Stream = response.GetResponseStream()

            Dim writestream As New FileStream(lookupfolder & "Shipping\ecs\Inttra\" & file, FileMode.Create)
            Dim Length As Integer = 2048
            Dim buffer As [Byte]() = New [Byte](Length - 1) {}
            Dim bytesRead As Integer = responseStream.Read(buffer, 0, Length)
            While bytesRead > 0
                writestream.Write(buffer, 0, bytesRead)
                bytesRead = responseStream.Read(buffer, 0, Length)
            End While
            writestream.Close()
            response.Close()


            Try
                Dim fi As New FileInfo(lookupfolder & "Shipping\ecs\Inttra\" & file)
                If fi.Exists Then
                    fi.CopyTo(lookupfolder & "shipping\ecs\response\" & file)
                End If
            Catch ex As Exception

            End Try
        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function deletefile(ByVal file As String)
        Try
            Dim filename As String = uri1 & file
            Dim ftpReq As FtpWebRequest = WebRequest.Create(filename)
            ftpReq.Method = WebRequestMethods.Ftp.DeleteFile
            ftpReq.Credentials = New NetworkCredential(ftpid, ftppassword)

            Dim ftpResp As FtpWebResponse = ftpReq.GetResponse
            ' MsgBox(ftpResp.StatusDescription)
        Catch ex As Exception
            MsgBox("Error " + ex.ToString)
        End Try

        Return ""
    End Function

End Class
