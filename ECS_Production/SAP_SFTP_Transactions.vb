Imports System.Xml
Imports System.IO
Imports System.Text
Imports System.Net
Imports Renci.SshNet
Imports WinSCP


Public Class SAP_SFTP_Transactions
    Public strLabelPath As String = "C:\Shipping"
    Dim PRINTSTR As String = ""

    Public schlogo As String = ""
    Dim printerName As String = ""
    Public strHostName As [String] = ""
    Public strRemoteFilePath As [String] = ""
    Public backupfilepath As String = ""
    Public strUserID As [String] = ""
    Public strPassword As [String] = ""
    Public strPort As [String] = ""
    Dim proxyId As String = ""
    Dim portno As Integer = 0
    Dim uploadfilename As String = ""
    Public strFileName As [String] = ""

    Dim labeltext As String = ""
    Public Function deleteFile(ByVal sxml As String, ByVal tar As String)


        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            Dim filename As String = mxml.GetElementsByTagName("FTPURL")(0).InnerText & mxml.GetElementsByTagName("FILENAME")(0).InnerText
            Dim ftpReq As FtpWebRequest = WebRequest.Create(filename)
            ftpReq.Method = WebRequestMethods.Ftp.DeleteFile
            ftpReq.Credentials = New NetworkCredential(mxml.GetElementsByTagName("FTPID")(0).InnerText, mxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText)

            Dim ftpResp As FtpWebResponse = ftpReq.GetResponse
            Return "<response><Status> File Deleted from ftp. </Status></response>"
        Catch ex As Exception
            Return "<response><Error>" & ex.Message & "</Error></response>"
        End Try




        Return ""
    End Function





    Public Function processXMLupload_secure(ByVal sxml As String, ByVal tar As String)
        Dim strHostName As [String] = ""
        Dim strRemoteFilePath As [String] = ""
        Dim backupfilepath As String = ""
        Dim strUserID As [String] = ""
        Dim strPassword As [String] = ""
        Dim strPort As [String] = ""
        Dim proxyId As String = ""
        Dim portno As Integer = 0
        Dim uploadfilename As String = ""
        Dim strFileName As [String] = ""
        Dim remotepath As String = ""
        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Try
                If Myxml.GetElementsByTagName("Winscp")(0).InnerText.ToUpper() = "TRUE" Then
                    UploadXMLToSFTPwithWinSCP(sxml, tar)
                    Return ""
                End If
            Catch ex As Exception

            End Try
            Try
                Dim configXML As New XmlDocument
                configXML.LoadXml(Myxml.GetElementsByTagName("PWC")(0).OuterXml)



                strHostName = Myxml.GetElementsByTagName("FTPURL")(0).InnerText
                strRemoteFilePath = Myxml.GetElementsByTagName("REMOTEFILEPATH")(0).InnerText
                Try
                    backupfilepath = Myxml.GetElementsByTagName("BACKUPFILEPATH")(0).InnerText
                Catch ex As Exception

                End Try
                strUserID = Myxml.GetElementsByTagName("FTPID")(0).InnerText
                strPassword = Myxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText
                strPort = Myxml.GetElementsByTagName("PORT")(0).InnerText
                strFileName = Myxml.GetElementsByTagName("FILENAME")(0).InnerText()


                Myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                sxml = Myxml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")
            Catch ex As Exception

            End Try
            Try
                If uploadfilename.Trim() = "" Then
                    uploadfilename = strFileName
                End If
            Catch ex As Exception

            End Try









            Using sw As New StreamWriter(labelpath & uploadfilename, True)
                sw.Write(sxml)
            End Using



            Try
                Dim status As Boolean = False

                'Dim myxml As New XmlDocument
                'myxml.LoadXml(sXML)
                Dim localPath As String = strLabelPath & "\"
                Dim remoteFile As String = strRemoteFilePath & strFileName
                Dim Client As New SftpClient(strHostName, strPort, strUserID, strPassword)
                'Dim Client As New SftpClient(strHostName, strUserID, strPassword)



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



                Try

                    If backupfilepath <> "" Then
                        remoteFile = backupfilepath & strFileName
                        Client.UploadFile(fs, remoteFile, status)
                    End If

                Catch ex As Exception

                End Try

                If status = False Then

                    Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        sw.WriteLine("<response><Status>File uploaded successfully.</Status></response>")
                    End Using


                End If
            Catch ex As Exception

                Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    sw.WriteLine("<response><Error>" & ex.Message & "</Error></response>")
                End Using

            End Try





        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                sw.WriteLine("<response><Error>" & ex.Message & "</Error></response>")
            End Using
        End Try
        Return ""
    End Function

    Public Function processSFTPUploadFiles(ByVal sxml As String, ByVal tar As String)
        Try
            Dim uploadfileName = ""
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Try

                strHostName = Myxml.GetElementsByTagName("FTPURL")(0).InnerText
                strRemoteFilePath = Myxml.GetElementsByTagName("REMOTEFILEPATH")(0).InnerText
                Try
                    backupfilepath = Myxml.GetElementsByTagName("BACKUPFILEPATH")(0).InnerText
                Catch ex As Exception

                End Try
                strUserID = Myxml.GetElementsByTagName("FTPID")(0).InnerText
                strPassword = Myxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText
                strPort = Myxml.GetElementsByTagName("PORT")(0).InnerText
                strFileName = Myxml.GetElementsByTagName("FILENAME")(0).InnerText()

            Catch ex As Exception
            End Try





            Dim shipdata As String = ""
            For i As Integer = 0 To Myxml.GetElementsByTagName("ShipmentData").Count - 1
                If i = Myxml.GetElementsByTagName("ShipmentData").Count - 1 Then
                    shipdata = shipdata & Myxml.GetElementsByTagName("ShipmentData")(i).InnerText
                Else
                    shipdata = shipdata & Myxml.GetElementsByTagName("ShipmentData")(i).InnerText & vbCrLf
                End If

            Next


            Using sw As New StreamWriter(strLabelPath & strFileName, True)
                sw.Write(shipdata)
            End Using



            Try
                Dim status As Boolean = False
                'Dim myxml As New XmlDocument
                'myxml.LoadXml(sXML)
                Dim localPath As String = strLabelPath & "\"
                Dim remoteFile As String = strRemoteFilePath & strFileName
                Dim Client As New SftpClient(strHostName, strPort, strUserID, strPassword)
                'Dim Client As New SftpClient(strHostName, strUserID, strPassword)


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



                Try

                    If backupfilepath <> "" Then
                        remoteFile = backupfilepath & strFileName
                        Client.UploadFile(fs, remoteFile, status)
                    End If

                Catch ex As Exception

                End Try

                If status = False Then
                    Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        sw.WriteLine("<response><Status>File uploaded successfully.</Status></response>")
                    End Using

                End If
            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    sw.WriteLine("<response><Error>" & ex.Message & "</Error></response>")
                End Using

            End Try


        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                sw.WriteLine("<response><Error>" & ex.Message & "</Error></response>")
            End Using
        End Try
        Return ""
    End Function
    Public Function UploadPDFDocsToSFTPwithWinSCP(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim uploadfileName = ""
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Try

                strHostName = Myxml.GetElementsByTagName("FTPURL")(0).InnerText
                strRemoteFilePath = Myxml.GetElementsByTagName("REMOTEFILEPATH")(0).InnerText
                Try
                    backupfilepath = Myxml.GetElementsByTagName("BACKUPFILEPATH")(0).InnerText
                Catch ex As Exception

                End Try
                strUserID = Myxml.GetElementsByTagName("FTPID")(0).InnerText
                strPassword = Myxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText
                strPort = Myxml.GetElementsByTagName("PORT")(0).InnerText
                strFileName = Myxml.GetElementsByTagName("FILENAME")(0).InnerText()

            Catch ex As Exception
            End Try
            Dim shipdata As String = ""
            For i As Integer = 0 To Myxml.GetElementsByTagName("ShipmentData").Count - 1
                If i = Myxml.GetElementsByTagName("ShipmentData").Count - 1 Then
                    shipdata = shipdata & Myxml.GetElementsByTagName("ShipmentData")(i).InnerText
                Else
                    shipdata = shipdata & Myxml.GetElementsByTagName("ShipmentData")(i).InnerText & vbCrLf
                End If

            Next
            strRemoteFilePath = Myxml.GetElementsByTagName("REMOTEFILEPATH")(0).InnerText
            Using sw As New StreamWriter(strLabelPath & strFileName, True)
                sw.Write(shipdata)
            End Using
            Dim crtFile As String = ""
            Dim hostkey As String = ""
            Dim file As FileInfo
            file = New FileInfo(strLabelPath & strFileName)
            Try
                hostkey = System.Configuration.ConfigurationManager.AppSettings("SSHOSTKEY")
            Catch ex As Exception
                hostkey = ""
            End Try

            Try
                Try
                    Dim sessionOptions As New SessionOptions
                    With sessionOptions
                        .Protocol = Protocol.Sftp
                        .HostName = strHostName
                        .PortNumber = strPort
                        .UserName = strUserID
                        .Password = strPassword
                        .GiveUpSecurityAndAcceptAnySshHostKey = "true"
                        Try
                            If hostkey <> "" Then
                                .SshHostKeyFingerprint = hostkey
                            End If
                        Catch ex As Exception

                        End Try
                        ' .SshHostKeyFingerprint = hostkey
                        '.SshPrivateKeyPath = crtFile
                    End With

                    Using session As New WinSCP.Session
                        ' Connect
                        session.Open(sessionOptions)

                        ' Upload files
                        Dim transferOptions As New TransferOptions
                        transferOptions.TransferMode = TransferMode.Binary
                        transferOptions.FilePermissions = Nothing
                        transferOptions.PreserveTimestamp = False

                        Dim transferResult As TransferOperationResult
                        transferResult = session.PutFiles(Convert.ToString(strLabelPath & strFileName), strRemoteFilePath & strFileName, False, transferOptions)

                        ' Throw on any error
                        transferResult.Check()

                        ' Print results
                        'For Each transfer In transferResult.Transfers
                        '    Console.WriteLine("Upload of {0} succeeded", transfer.FileName)
                        'Next
                    End Using

                    Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        sw.WriteLine("<response><Status>File uploaded successfully.</Status></response>")
                    End Using
                Catch e As Exception
                    Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        sw.WriteLine("<response><Error>" & e.Message & "</Error></response>")
                    End Using
                End Try
            Catch e As Exception
                Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    sw.WriteLine("<response><Error>" & e.Message & "</Error></response>")
                End Using
            End Try
        Catch e As Exception
            Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                sw.WriteLine("<response><Error>" & e.Message & "</Error></response>")
            End Using
        End Try
    End Function

    Public Function UploadXMLToSFTPwithWinSCP(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim uploadfileName = ""
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Try
                Dim configXML As New XmlDocument
                configXML.LoadXml(Myxml.GetElementsByTagName("PWC")(0).OuterXml)



                strHostName = Myxml.GetElementsByTagName("FTPURL")(0).InnerText
                strRemoteFilePath = Myxml.GetElementsByTagName("REMOTEFILEPATH")(0).InnerText
                Try
                    backupfilepath = Myxml.GetElementsByTagName("BACKUPFILEPATH")(0).InnerText
                Catch ex As Exception

                End Try
                strUserID = Myxml.GetElementsByTagName("FTPID")(0).InnerText
                strPassword = Myxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText
                strPort = Myxml.GetElementsByTagName("PORT")(0).InnerText
                strFileName = Myxml.GetElementsByTagName("FILENAME")(0).InnerText()


                Myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                sxml = Myxml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")
            Catch ex As Exception

            End Try
            Try
                If uploadfileName.Trim() = "" Then
                    uploadfileName = strFileName
                End If
            Catch ex As Exception

            End Try
            Try
                sxml = System.Xml.Linq.XElement.Parse(sxml).ToString()
            Catch ex As Exception
            End Try
            Using sw As New StreamWriter(labelpath & uploadfileName, True)
                sw.Write(sxml)
            End Using
            Dim crtFile As String = ""
            Dim hostkey As String = ""
            Dim file As FileInfo
            file = New FileInfo(labelpath & uploadfileName)
            Try
                If Myxml.GetElementsByTagName("SSHOSTKEY").Count > 0 Then
                    hostkey = Myxml.GetElementsByTagName("SSHOSTKEY")(0).InnerText
                Else
                    hostkey = ""
                End If
            Catch ex As Exception
                hostkey = ""
            End Try
            Try
                hostkey = System.Configuration.ConfigurationManager.AppSettings("SSHOSTKEY")
            Catch ex As Exception
                hostkey = ""
            End Try

            Try
                Try
                    Dim sessionOptions As New SessionOptions
                    With sessionOptions
                        .Protocol = Protocol.Sftp
                        .HostName = strHostName
                        .PortNumber = strPort
                        .UserName = strUserID
                        .Password = strPassword
                        .GiveUpSecurityAndAcceptAnySshHostKey = "true"
                        Try
                            If hostkey <> "" Then
                                .SshHostKeyFingerprint = hostkey
                            End If
                        Catch ex As Exception

                        End Try
                        ' .SshHostKeyFingerprint = hostkey
                        '.SshPrivateKeyPath = crtFile
                    End With

                    Using session As New WinSCP.Session
                        ' Connect
                        session.Open(sessionOptions)

                        ' Upload files
                        Dim transferOptions As New TransferOptions
                        transferOptions.TransferMode = TransferMode.Binary
                        transferOptions.FilePermissions = Nothing
                        transferOptions.PreserveTimestamp = False

                        Dim transferResult As TransferOperationResult
                        transferResult = session.PutFiles(Convert.ToString(labelpath & uploadfileName), strRemoteFilePath & uploadfileName, False, transferOptions)

                        ' Throw on any error
                        transferResult.Check()

                        ' Print results
                        'For Each transfer In transferResult.Transfers
                        '    Console.WriteLine("Upload of {0} succeeded", transfer.FileName)
                        'Next
                    End Using

                    Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        sw.WriteLine("<response><Status>File uploaded successfully.</Status></response>")
                    End Using
                Catch e As Exception
                    Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        sw.WriteLine("<response><Error>" & e.Message & "</Error></response>")
                    End Using
                End Try
            Catch e As Exception
                Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    sw.WriteLine("<response><Error>" & e.Message & "</Error></response>")
                End Using
            End Try
        Catch e As Exception
            Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                sw.WriteLine("<response><Error>" & e.Message & "</Error></response>")
            End Using
        End Try
    End Function

    Public Function processUploadFiles(ByVal sxml As String, ByVal tar As String)
        Try
            Dim uploadfileName = ""
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)

            Try
                If Myxml.GetElementsByTagName("Winscp")(0).InnerText.ToUpper() = "TRUE" Then
                    UploadPDFDocsToSFTPwithWinSCP(sxml, tar)
                    Return ""
                End If
            Catch ex As Exception

            End Try
            Try

                strHostName = Myxml.GetElementsByTagName("FTPURL")(0).InnerText
                strRemoteFilePath = Myxml.GetElementsByTagName("REMOTEFILEPATH")(0).InnerText
                Try
                    backupfilepath = Myxml.GetElementsByTagName("BACKUPFILEPATH")(0).InnerText
                Catch ex As Exception

                End Try
                strUserID = Myxml.GetElementsByTagName("FTPID")(0).InnerText
                strPassword = Myxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText
                strPort = Myxml.GetElementsByTagName("PORT")(0).InnerText
                strFileName = Myxml.GetElementsByTagName("FILENAME")(0).InnerText()

            Catch ex As Exception
            End Try





            Dim shipdata As String = ""
            For i As Integer = 0 To Myxml.GetElementsByTagName("ShipmentData").Count - 1
                If i = Myxml.GetElementsByTagName("ShipmentData").Count - 1 Then
                    shipdata = shipdata & Myxml.GetElementsByTagName("ShipmentData")(i).InnerText
                Else
                    shipdata = shipdata & Myxml.GetElementsByTagName("ShipmentData")(i).InnerText & vbCrLf
                End If

            Next


            Using sw As New StreamWriter(strLabelPath & strFileName, True)
                sw.Write(shipdata)
            End Using



            Try
                Dim status As Boolean = False
                'Dim myxml As New XmlDocument
                'myxml.LoadXml(sXML)
                Dim localPath As String = strLabelPath & "\"
                Dim remoteFile As String = strRemoteFilePath & strFileName
                Dim Client As New SftpClient(strHostName, strPort, strUserID, strPassword)
                'Dim Client As New SftpClient(strHostName, strUserID, strPassword)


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



                Try

                    If backupfilepath <> "" Then
                        remoteFile = backupfilepath & strFileName
                        Client.UploadFile(fs, remoteFile, status)
                    End If

                Catch ex As Exception

                End Try

                If status = False Then
                    Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                        sw.WriteLine("<response><Status>File uploaded successfully.</Status></response>")
                    End Using

                End If
            Catch ex As Exception
                Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                    sw.WriteLine("<response><Error>" & ex.Message & "</Error></response>")
                End Using

            End Try


        Catch ex As Exception
            Using sw As New StreamWriter(lookupfolder & "Shipping\ecs\response\" & tar, True)
                sw.WriteLine("<response><Error>" & ex.Message & "</Error></response>")
            End Using
        End Try
        Return ""
    End Function

    Public Function UploadFileToSFTP(ByVal strFileName As String) As String

        Try
            Dim status As Boolean = False
            'Dim myxml As New XmlDocument
            'myxml.LoadXml(sXML)
            Dim localPath As String = strLabelPath & "\"
            Dim remoteFile As String = strRemoteFilePath & strFileName
            'Dim Client As New SftpClient(strHostName, strPort, strUserID, strPassword)
            Dim Client As New SftpClient(strHostName, strUserID, strPassword)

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



    Public Function getFileData(ByVal sxml As String)
        Try
            Dim response As String = Download(sxml)
            Dim resxml As New XmlDocument
            resxml.LoadXml(response)
            Return resxml.GetElementsByTagName("KMLShipmentResponse")(0).OuterXml
        Catch ex As Exception
            Return "<response><Error>" & ex.Message & "</Error></response>"
        End Try
        Return ""
    End Function


    Public Function getFileNames(ByVal sxml As String)
        Try
            Dim s() As String = GetFileList(sxml)
            If s.Length > 0 Then
                Dim res As String = "<response>"
                res = res & "<TotalNumberOfFiles>" & s.Length & "</TotalNumberOfFiles>" & vbCrLf
                For i As Integer = 0 To s.Length - 1
                    res = res & "<FileName>" & s(i) & "</FileName>" & vbCrLf
                Next
                res = res & "</response>"
                Return res
            Else
                Return "<response><TotalNumberOfFiles>0</TotalNumberOfFiles></response>"
            End If
        Catch ex As Exception
            Return "<response><Error>" & ex.Message & "</Error></response>"
        End Try
        Return ""
    End Function

    Public Function GetFileList(ByVal strxml As String) As String()
        Dim downloadFiles As String()
        Dim result As New StringBuilder()
        Dim response As WebResponse = Nothing
        Dim reader As StreamReader = Nothing
        Dim wildcard As String = "*"

        Dim myxml As New XmlDocument
        myxml.LoadXml(strxml)

        Try
            wildcard = myxml.GetElementsByTagName("WILDCARD")(0).InnerText
        Catch ex As Exception

        End Try
        Try
            Dim reqFTP As FtpWebRequest
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri(myxml.GetElementsByTagName("FTPURL")(0).InnerText + wildcard)), FtpWebRequest)

            'reqFTP = DirectCast(FtpWebRequest.Create(New Uri(myxml.GetElementsByTagName("Uri")(0).InnerText & wildcard)), FtpWebRequest)

            reqFTP.UseBinary = True
            reqFTP.Credentials = New NetworkCredential(myxml.GetElementsByTagName("FTPID")(0).InnerText, myxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText)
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


    Public Function Download(ByVal strxml As String)

        Try

            Dim mxml As New XmlDocument
            mxml.LoadXml(strxml)
            Dim uri1 As String = mxml.GetElementsByTagName("FTPURL")(0).InnerText & mxml.GetElementsByTagName("FILENAME")(0).InnerText '"ftp://ftp.inttraworks.inttra.com/outbound/" & File
            Dim serverUri As New Uri(uri1)

            Dim reqFTP As FtpWebRequest

            reqFTP = DirectCast(FtpWebRequest.Create(New Uri(mxml.GetElementsByTagName("FTPURL")(0).InnerText & mxml.GetElementsByTagName("FILENAME")(0).InnerText)), FtpWebRequest)
            reqFTP.Credentials = New NetworkCredential(mxml.GetElementsByTagName("FTPID")(0).InnerText, mxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText)
            reqFTP.KeepAlive = False
            reqFTP.Method = WebRequestMethods.Ftp.DownloadFile
            reqFTP.UseBinary = True
            reqFTP.Proxy = Nothing
            reqFTP.UsePassive = False
            Dim response As FtpWebResponse = DirectCast(reqFTP.GetResponse(), FtpWebResponse)
            Dim responseStream As Stream = response.GetResponseStream()

            Dim writestream As New FileStream(labelpath & mxml.GetElementsByTagName("FILENAME")(0).InnerText, FileMode.Create)
            Dim Length As Integer = 2048
            Dim buffer As [Byte]() = New [Byte](Length - 1) {}
            Dim bytesRead As Integer = responseStream.Read(buffer, 0, Length)
            While bytesRead > 0
                writestream.Write(buffer, 0, bytesRead)
                bytesRead = responseStream.Read(buffer, 0, Length)
            End While
            writestream.Close()
            response.Close()
            Dim resfiledata As String = ""
            Try
                Using sr As New StreamReader(labelpath & mxml.GetElementsByTagName("FILENAME")(0).InnerText)
                    resfiledata = sr.ReadToEnd
                End Using
            Catch ex As Exception
            End Try

            Return resfiledata

        Catch ex As Exception
            Return "<response><Error>" & ex.Message & "</Error></response>"
        End Try
        Return ""
    End Function

End Class
