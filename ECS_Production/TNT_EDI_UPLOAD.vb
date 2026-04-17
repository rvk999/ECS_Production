Imports System.IO
Imports System.Xml
Imports System.Net
Imports System.FtpStyleUriParser
Imports System.Text
Imports System
Public Class TNT_EDI_UPLOAD

    Public uri As String
    Public ftpid As String
    Public ftppassword As String
    Public proxyid As String = ""
    Public proxyport As Integer
    Public Sub Upload(ByVal filename As String)



        Try


            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  SCRIPT Executaion process Started. ")
                objWriter.Close()
                objWriter.Dispose()
            Catch ex As Exception

            End Try



            System.Diagnostics.Process.Start("C:\Shipping\ecs\Processweaver.bat")

            Try
                'filename = filename.Replace(".000", ".xml")
            Catch ex As Exception

            End Try


            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  File name is  : " & filename)
                objWriter.Close()
                objWriter.Dispose()
            Catch ex As Exception
            End Try

            Dim sResponse As String = "<TNTEDIUploadResponse>" & vbCrLf
            sResponse = sResponse & "<Status>TNT EOD Uploaded Successfully.</Status>" & vbCrLf
            sResponse = sResponse & "</TNTEDIUploadResponse>"



            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Response XML is   : " & sResponse)
                objWriter.Close()
                objWriter.Dispose()
            Catch ex As Exception
            End Try


            Dim fsr As New FileStream("c:\shipping\ecs\response\" & filename, FileMode.Create, FileAccess.Write)
            Dim strmr As New StreamWriter(fsr)
            strmr.WriteLine(sResponse)
            strmr.Close()

            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Response XML file created   : " & "c:\shipping\ecs\response\" & filename)
                objWriter.Close()
                objWriter.Dispose()
            Catch ex As Exception
            End Try

        Catch ex As Exception

            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "  Response XML file create Exception    : " & ex.Message)
                objWriter.Close()
                objWriter.Dispose()
            Catch ex1 As Exception
            End Try
        End Try

        'Exit Sub
        Dim fileInf As New FileInfo("C:\shipping\ecs\" & filename)


        Dim reqFTP As FtpWebRequest

        ' Create FtpWebRequest object from the Uri provided 
        reqFTP = DirectCast(FtpWebRequest.Create(New Uri(uri & "/" & fileInf.Name)), FtpWebRequest)

        reqFTP.Credentials = New NetworkCredential(ftpid, ftppassword)
        reqFTP.KeepAlive = False
        reqFTP.Method = WebRequestMethods.Ftp.UploadFile
        reqFTP.UseBinary = True
        reqFTP.ContentLength = fileInf.Length


        Try

            reqFTP.Proxy = Nothing
            'If Not proxyid Is Nothing And proxyid <> "" Then
            '    Try
            '        Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
            '        objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "-- Proxy Found : " & proxyid & "          " & proxyport)
            '        objWriter.Close()
            '    Catch ex As Exception
            '    End Try

            '    Dim pry As New System.Net.WebProxy(proxyid, proxyport)
            '    pry.Credentials = CredentialCache.DefaultCredentials
            '    pry.BypassProxyOnLocal = True
            '    WebRequest.DefaultWebProxy = pry
            '    reqFTP.Proxy = pry


            Try
                Dim objWriter As New System.IO.StreamWriter("C:\Shipping\ECSLOG.txt", True)
                objWriter.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & "-- Proxy Added to request : " & proxyid & "          " & proxyport)
                objWriter.Close()
            Catch ex As Exception
            End Try
            'End If
        Catch ex As Exception
        End Try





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

            Dim sResponse As String = "<TNTEDIUploadResponse>" & vbCrLf
            sResponse = sResponse & "<Status>TNT EOD Uploaded Sucussfully.</Status>" & vbCrLf
            sResponse = sResponse & "</TNTEDIUploadResponse>"

            Dim fsr As New FileStream("c:\shipping\ecs\response\" & filename, FileMode.Create, FileAccess.Write)
            Dim strmr As New StreamWriter(fsr)
            strmr.WriteLine(sResponse)
            strmr.Close()
            strmr.Dispose()
        Catch ex As Exception
            ' MsgBox(ex.Message)
        End Try
    End Sub

End Class
