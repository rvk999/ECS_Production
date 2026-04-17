Imports GenCode128
Imports System.IO
Imports System.Xml
Imports System.Net
Imports System.Drawing
Imports System.Drawing.Printing
Public Class SAP_FTPProcess
    Dim PRINTSTR As String = ""

    Dim printerName As String = ""
    Dim ftpurl As String = ""
    Dim ftpuser As String = ""
    Dim ftppassword As String = ""
    Dim proxyId As String = ""
    Dim portno As Integer = 0
    Dim uploadfilename As String = ""
    Public strLabelPath As String
    Dim labeltext As String = ""
    Public Function processmanifest(ByVal sxml As String, ByVal tar As String)


        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Try
                ftpurl = Myxml.GetElementsByTagName("FTPURL")(0).InnerText
                ftpuser = Myxml.GetElementsByTagName("FTPID")(0).InnerText
                ftppassword = Myxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText
                uploadfilename = Myxml.GetElementsByTagName("UPLOADFILENAME")(0).InnerText
                proxyId = Myxml.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = Val(Myxml.GetElementsByTagName("PortNo")(0).InnerText)
            Catch ex As Exception
            End Try





            Dim shipdata As String = ""
            For i As Integer = 0 To Myxml.GetElementsByTagName("ShipmentData").Count - 1

                If i = Myxml.GetElementsByTagName("ShipmentData").Count - 1 Then
                    shipdata = shipdata & Myxml.GetElementsByTagName("ShipmentData")(i).InnerText.Replace("*", "")
                Else
                    shipdata = shipdata & Myxml.GetElementsByTagName("ShipmentData")(i).InnerText.Replace("*", "") & vbCrLf
                End If


            Next


            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\request\processed\" & uploadfilename, True)
                sw.Write(shipdata)
            End Using



            writeecslog("File createated @ " & lookupfolder & "shipping\ecs\request\processed\" & uploadfilename)

            ' UPLOAD PROCESS STARTED
            Dim fileInf As New FileInfo(lookupfolder & "shipping\ecs\request\processed\" & uploadfilename)
            Dim uri As String = ftpurl & fileInf.Name
            Dim reqFTP As FtpWebRequest



            writeecslog(" Connecting FTP Servr: " & ftpurl & fileInf.Name)
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri(ftpurl & fileInf.Name)), FtpWebRequest)
            reqFTP.Credentials = New NetworkCredential(ftpuser, ftppassword)






            reqFTP.KeepAlive = False
            reqFTP.Method = WebRequestMethods.Ftp.UploadFile
            reqFTP.UseBinary = True
            reqFTP.ContentLength = fileInf.Length


            'reqFTP.KeepAlive = True
            'reqFTP.Method = WebRequestMethods.Ftp.UploadFile
            'reqFTP.UseBinary = True
            'reqFTP.UsePassive = True
            'reqFTP.ContentLength = fileInf.Length

            Try
                If proxyId <> "" Then
                    Dim pry As New System.Net.WebProxy(proxyId, portno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    reqFTP.Proxy = pry
                End If
            Catch ex As Exception

            End Try
            Dim buffLength As Integer = 2048
            Dim buff As Byte() = New Byte(buffLength - 1) {}
            Dim contentLen As Integer
            Dim fs As FileStream = fileInf.OpenRead()
            Try
                Dim strm As Stream = reqFTP.GetRequestStream()
                contentLen = fs.Read(buff, 0, buffLength)
                While contentLen <> 0
                    strm.Write(buff, 0, contentLen)
                    contentLen = fs.Read(buff, 0, buffLength)
                End While
                strm.Close()
                fs.Close()



                Dim sResponse As String = "<Response>" & vbCrLf
                sResponse = sResponse & "<Status>Manifest Processed Successfully.</Status>" & vbCrLf
                sResponse = sResponse & "</Response>"

                Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim strmr As New StreamWriter(fsr)
                strmr.WriteLine(sResponse)
                strmr.Close()

            Catch ex As Exception
                Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim strmr As New StreamWriter(fsr)
                strmr.WriteLine("<response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</response>")
                strmr.Close()
            End Try


        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Function processUploadXmlFile(ByVal sxml As String, ByVal tar As String)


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
                Dim configXML As New XmlDocument
                configXML.LoadXml(Myxml.GetElementsByTagName("PWC")(0).OuterXml)



                strHostName = Myxml.GetElementsByTagName("FTPURL")(0).InnerText
                strRemoteFilePath = Myxml.GetElementsByTagName("REMOTEFILEPATH")(0).InnerText

                strUserID = Myxml.GetElementsByTagName("FTPID")(0).InnerText
                strPassword = Myxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText
                strPort = Myxml.GetElementsByTagName("PORT")(0).InnerText
                uploadfilename = Myxml.GetElementsByTagName("UPLOADFILENAME")(0).InnerText
                proxyId = Myxml.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = Val(Myxml.GetElementsByTagName("PortNo")(0).InnerText)

                Myxml.GetElementsByTagName("PWC")(0).InnerXml = ""
                sxml = Myxml.OuterXml
                sxml = sxml.Replace("<PWC>", "")
                sxml = sxml.Replace("</PWC>", "")
            Catch ex As Exception

            End Try


            'Using sw As New StreamWriter(labelpath & uploadfilename, True)
            '    sw.Write(sxml)
            'End Using

            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\request\processed\" & uploadfilename, True)
                sw.Write(sxml)
            End Using



            writeecslog("File createated @ " & lookupfolder & "shipping\ecs\request\processed\" & uploadfilename)

            ' UPLOAD PROCESS STARTED
            Dim fileInf As New FileInfo(lookupfolder & "shipping\ecs\request\processed\" & uploadfilename)
            Dim uri As String = strHostName & fileInf.Name
            Dim reqFTP As FtpWebRequest



            writeecslog(" Connecting FTP Servr: " & strHostName & fileInf.Name)
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri(strHostName & fileInf.Name)), FtpWebRequest)
            reqFTP.Credentials = New NetworkCredential(strUserID, strPassword)






            reqFTP.KeepAlive = False
            reqFTP.Method = WebRequestMethods.Ftp.UploadFile
            reqFTP.UseBinary = True
            reqFTP.ContentLength = fileInf.Length


            'reqFTP.KeepAlive = True
            'reqFTP.Method = WebRequestMethods.Ftp.UploadFile
            'reqFTP.UseBinary = True
            'reqFTP.UsePassive = True
            'reqFTP.ContentLength = fileInf.Length

            Try
                If proxyId <> "" Then
                    Dim pry As New System.Net.WebProxy(proxyId, portno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    reqFTP.Proxy = pry
                End If
            Catch ex As Exception

            End Try
            Dim buffLength As Integer = 2048
            Dim buff As Byte() = New Byte(buffLength - 1) {}
            Dim contentLen As Integer
            Dim fs As FileStream = fileInf.OpenRead()
            Try
                Dim strm As Stream = reqFTP.GetRequestStream()
                contentLen = fs.Read(buff, 0, buffLength)
                While contentLen <> 0
                    strm.Write(buff, 0, contentLen)
                    contentLen = fs.Read(buff, 0, buffLength)
                End While
                strm.Close()
                fs.Close()



                Dim sResponse As String = "<Response>" & vbCrLf
                sResponse = sResponse & "<Status>Processed Successfully.</Status>" & vbCrLf
                sResponse = sResponse & "</Response>"

                Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim strmr As New StreamWriter(fsr)
                strmr.WriteLine(sResponse)
                strmr.Close()

            Catch ex As Exception
                Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim strmr As New StreamWriter(fsr)
                strmr.WriteLine("<response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</response>")
                strmr.Close()
            End Try


        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Function processEDIUpload(ByVal sxml As String, ByVal tar As String)


        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            Try
                ftpurl = Myxml.GetElementsByTagName("FTPURL")(0).InnerText
                ftpuser = Myxml.GetElementsByTagName("FTPID")(0).InnerText
                ftppassword = Myxml.GetElementsByTagName("FTPPASSWORD")(0).InnerText
                uploadfilename = Myxml.GetElementsByTagName("UPLOADFILENAME")(0).InnerText
                proxyId = Myxml.GetElementsByTagName("ProxyAddress")(0).InnerText
                portno = Val(Myxml.GetElementsByTagName("PortNo")(0).InnerText)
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


            Using sw As New StreamWriter(lookupfolder & "shipping\ecs\request\processed\" & uploadfilename, True)
                sw.Write(shipdata)
            End Using



            writeecslog("File createated @ " & lookupfolder & "shipping\ecs\request\processed\" & uploadfilename)

            ' UPLOAD PROCESS STARTED
            Dim fileInf As New FileInfo(lookupfolder & "shipping\ecs\request\processed\" & uploadfilename)
            Dim uri As String = ftpurl & fileInf.Name
            Dim reqFTP As FtpWebRequest



            writeecslog(" Connecting FTP Servr: " & ftpurl & fileInf.Name)
            reqFTP = DirectCast(FtpWebRequest.Create(New Uri(ftpurl & fileInf.Name)), FtpWebRequest)
            reqFTP.Credentials = New NetworkCredential(ftpuser, ftppassword)






            reqFTP.KeepAlive = False
            reqFTP.Method = WebRequestMethods.Ftp.UploadFile
            reqFTP.UseBinary = True
            reqFTP.ContentLength = fileInf.Length


            'reqFTP.KeepAlive = True
            'reqFTP.Method = WebRequestMethods.Ftp.UploadFile
            'reqFTP.UseBinary = True
            'reqFTP.UsePassive = True
            'reqFTP.ContentLength = fileInf.Length

            Try
                If proxyId <> "" Then
                    Dim pry As New System.Net.WebProxy(proxyId, portno)
                    pry.BypassProxyOnLocal = True
                    pry.Credentials = CredentialCache.DefaultCredentials
                    WebRequest.DefaultWebProxy = pry
                    reqFTP.Proxy = pry
                End If
            Catch ex As Exception

            End Try
            Dim buffLength As Integer = 2048
            Dim buff As Byte() = New Byte(buffLength - 1) {}
            Dim contentLen As Integer
            Dim fs As FileStream = fileInf.OpenRead()
            Try
                Dim strm As Stream = reqFTP.GetRequestStream()
                contentLen = fs.Read(buff, 0, buffLength)
                While contentLen <> 0
                    strm.Write(buff, 0, contentLen)
                    contentLen = fs.Read(buff, 0, buffLength)
                End While
                strm.Close()
                fs.Close()



                Dim sResponse As String = "<Response>" & vbCrLf
                sResponse = sResponse & "<Status>Manifest Processed Successfully.</Status>" & vbCrLf
                sResponse = sResponse & "</Response>"

                Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim strmr As New StreamWriter(fsr)
                strmr.WriteLine(sResponse)
                strmr.Close()

            Catch ex As Exception
                Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim strmr As New StreamWriter(fsr)
                strmr.WriteLine("<response>" & vbCrLf & "<Error>" & ex.Message & "</Error>" & vbCrLf & "</response>")
                strmr.Close()
            End Try


        Catch ex As Exception
        End Try
        Return ""
    End Function
    Public Sub writeecslog(ByVal s As String)
        Try
            Using sw As New StreamWriter(lookupfolder & "shipping\ecslog.txt", True)
                sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " -- " & s)
            End Using

        Catch ex As Exception

        End Try
    End Sub

End Class
