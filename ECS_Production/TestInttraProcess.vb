Imports System.IO
Imports System.Xml
Imports System.Net
Imports System.FtpStyleUriParser
Imports System.Text
Imports System
Public Class TestInttraProcess
    Public uri As String = "ftp://ftp.cvt.inttra.com/outbound/"
    Public ftpid As String = "v0090216"
    Public ftppassword As String = "woK4CJYu"

    Public Sub Upload(ByVal filename As String)

        ftpid = "v0090216"
        ftppassword = "woK4CJYu"
        Dim fileInf As New FileInfo(lookupfolder & "shipping\ecs\request\" & filename)
        'Dim uri As String = ("ftp://" & ftpServerIP & "/") + fileInf.Name
        Dim uri As String = "ftp://ftp.cvt.inttra.com/inbound/" & fileInf.Name
        Dim reqFTP As FtpWebRequest

        ' Create FtpWebRequest object from the Uri provided 
        reqFTP = DirectCast(FtpWebRequest.Create(New Uri("ftp://ftp.cvt.inttra.com/inbound/" & fileInf.Name)), FtpWebRequest)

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
        Try
            Dim reqFTP As FtpWebRequest
            '  reqFTP = DirectCast(FtpWebRequest.Create(New Uri("ftp://ftp.cvt.inttra.com/outbound/" + wildcard)), FtpWebRequest)

            reqFTP = DirectCast(FtpWebRequest.Create(New Uri("ftp:/ftp.intrraworks.inttra.com/outbound/" & wildcard)), FtpWebRequest)

            reqFTP.UseBinary = True
            reqFTP.Credentials = New NetworkCredential("v0090216", "woK4CJYu")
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

        Try
            Dim uri1 As String = "ftp://ftp.cvt.inttra.com/outbound/" & file
            Dim serverUri As New Uri(uri1)
            'If serverUri.Scheme <> uri.UriSchemeFtp Then
            '    Return ""
            'End If
            Dim reqFTP As FtpWebRequest
            '            reqFTP = DirectCast(FtpWebRequest.Create(New Uri("ftp://ftp.cvt.inttra.com/outbound/" & file)), FtpWebRequest)
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri(uri & file)), FtpWebRequest)


            'ftp:/ftp.intrraworks.inttra.com/outbound/
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri("ftp:/ftp.intrraworks.inttra.com/outbound/" & file)), FtpWebRequest)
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
            Dim filename As String = uri & file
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
