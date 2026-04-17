Imports System.net
Imports System.FtpStyleUriParser
Imports System.IO
Imports System.Xml
Public Class JCL_Process
    Public uri As String '= "ftp://ftp.wimbosman.nl/pub/out/"
    Public ftpid As String ' = "cannonda"
    Public ftppassword As String ' = "Sl3pQ!4"

    Public Sub Upload(ByVal filename As String)


        'ftpid = "cannonda"
        'ftppassword = "Sl3pQ!4"
        Dim fileInf As New FileInfo(lookupfolder & "shipping\ecs\" & filename)
        'Dim uri As String = ("ftp://" & ftpServerIP & "/") + fileInf.Name
        ' Dim uri As String = "ftp://ftp.wimbosman.nl/pub/out/" & fileInf.Name
        Dim reqFTP As FtpWebRequest

        ' Create FtpWebRequest object from the Uri provided 
        reqFTP = DirectCast(FtpWebRequest.Create(New Uri(uri & fileInf.Name)), FtpWebRequest)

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

            Dim sResponse As String = "<WimBosManUploadResponse>"
            'sResponse = sResponse & "</InttraDownloadResponse>"
            sResponse = sResponse & "<Status>EDI Uploaded Sucussfully.</Status>" & vbCrLf
            sResponse = sResponse & "</WimBosManUploadResponse>"

            Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & filename, FileMode.Create, FileAccess.Write)
            Dim strmr As New StreamWriter(fsr)
            strmr.WriteLine(sResponse)
            strmr.Close()

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Public Sub UploadIPD(ByVal filename As String)


        'ftpid = "cannonda"
        'ftppassword = "Sl3pQ!4"
        Dim fileInf As New FileInfo(lookupfolder & "shipping\ecs\" & filename)
        'Dim uri As String = ("ftp://" & ftpServerIP & "/") + fileInf.Name
        ' Dim uri As String = "ftp://ftp.wimbosman.nl/pub/out/" & fileInf.Name
        Dim reqFTP As FtpWebRequest

        ' Create FtpWebRequest object from the Uri provided 
        reqFTP = DirectCast(FtpWebRequest.Create(New Uri(uri & fileInf.Name)), FtpWebRequest)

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

            Dim sResponse As String = "<WimBosManUploadResponse>"
            'sResponse = sResponse & "</InttraDownloadResponse>"
            sResponse = sResponse & "<Status>EDI Uploaded Sucussfully.</Status>" & vbCrLf
            sResponse = sResponse & "</WimBosManUploadResponse>"

            Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & filename, FileMode.Create, FileAccess.Write)
            Dim strmr As New StreamWriter(fsr)
            strmr.WriteLine(sResponse)
            strmr.Close()

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Public Function printLabel(ByVal sxml As String, ByVal tar As String)
        Try
            Dim Myxml As New XmlDocument
            Myxml.LoadXml(sxml)
            For i As Integer = 0 To Myxml.GetElementsByTagName("TrackingNumber").Count - 1
                Dim sLabelImg As String = "^XA" & vbCrLf
                sLabelImg = sLabelImg & "^CWX,E:TT0003M_.FNT^FS" & vbCrLf
                sLabelImg = sLabelImg & "^PR2,2^FS" & vbCrLf
                sLabelImg = sLabelImg & "^MTD^FS" & vbCrLf
                sLabelImg = sLabelImg & "^LH20,10^FS" & vbCrLf

                sLabelImg = sLabelImg & "^FO0,0^GB780,1190,4^FS" & vbCrLf
                sLabelImg = sLabelImg & "^FWN" & vbCrLf

                sLabelImg = sLabelImg & "^FO4,4^GB785,50,50^FS" & vbCrLf
                sLabelImg = sLabelImg & "^FO10,10^A0,40,24^FR^FD" & Myxml.GetElementsByTagName("Service")(0).InnerText & " ^FS" & vbCrLf

                sLabelImg = sLabelImg & "^FO250,10^A0,40,24^FR^FD" & Myxml.GetElementsByTagName("Service")(0).InnerText & " CYCLING SPORTS GROUP^FS" & vbCrLf

                sLabelImg = sLabelImg & "^FO10,65^A0,30,20^FDFrom^FS" & vbCrLf

                sLabelImg = sLabelImg & "^FO15,115^A0,30,20^FD" & Myxml.GetElementsByTagName("FromCompany")(0).InnerText & "^FS" & vbCrLf
                sLabelImg = sLabelImg & "^FO15,150^A0,30,20^FD" & Myxml.GetElementsByTagName("FromStreet1")(0).InnerText & "^FS" & vbCrLf
                Try
                    sLabelImg = sLabelImg & "^FO15,185^A0,30,20^FD" & Myxml.GetElementsByTagName("FromStreet2")(0).InnerText & "^FS" & vbCrLf
                Catch ex As Exception
                    sLabelImg = sLabelImg & "^FO15,185^A0,30,20^FD^FS" & vbCrLf
                End Try
                sLabelImg = sLabelImg & "^FO15,220^A0,30,20^FD" & Myxml.GetElementsByTagName("FromCityStateZip")(0).InnerText & "^FS" & vbCrLf
                sLabelImg = sLabelImg & "^FO15,255^A0,30,20^FD" & Myxml.GetElementsByTagName("FromCountry")(0).InnerText & "^FS" & vbCrLf
                Try
                    sLabelImg = sLabelImg & "^FO15,290^A0,30,20^FD" & Myxml.GetElementsByTagName("FromPhone")(0).InnerText & "^FS" & vbCrLf
                Catch ex As Exception
                End Try


                sLabelImg = sLabelImg & "^FO250,65^A0,30,20^FDTo^FS" & vbCrLf
                Try
                    If Myxml.GetElementsByTagName("ToCompany")(0).InnerText <> "" Then
                        sLabelImg = sLabelImg & "^FO270,115^AX,45,35^FD" & Myxml.GetElementsByTagName("ToCompany")(0).InnerText & "^FS" & vbCrLf
                    Else
                        sLabelImg = sLabelImg & "^FO270,115^A0,45,40^FD" & Myxml.GetElementsByTagName("ToCompany")(0).InnerText & "^FS" & vbCrLf
                    End If
                Catch ex As Exception
                    sLabelImg = sLabelImg & "^FO270,115^A0,45,40^FD" & "" & "^FS" & vbCrLf
                End Try



                Try
                    If Myxml.GetElementsByTagName("ToStreet1")(0).InnerText <> "" Then
                        sLabelImg = sLabelImg & "^FO270,165^AX,45,35^FD" & Myxml.GetElementsByTagName("ToStreet1")(0).InnerText & "^FS" & vbCrLf
                    Else
                        sLabelImg = sLabelImg & "^FO270,165^A0,45,35^FD" & Myxml.GetElementsByTagName("ToStreet1")(0).InnerText & "^FS" & vbCrLf
                    End If
                Catch ex As Exception
                    sLabelImg = sLabelImg & "^FO270,165^A0,45,35^FD" & "" & "^FS" & vbCrLf
                End Try

                Try
                    If Myxml.GetElementsByTagName("ToStreet2")(0).InnerText <> "" Then
                        sLabelImg = sLabelImg & "^FO270,215^AX,45,35^FD" & Myxml.GetElementsByTagName("ToStreet2")(0).InnerText & "^FS" & vbCrLf
                    Else
                        sLabelImg = sLabelImg & "^FO270,215^A0,45,40^FD" & Myxml.GetElementsByTagName("ToStreet2")(0).InnerText & "^FS" & vbCrLf
                    End If

                Catch ex As Exception
                    sLabelImg = sLabelImg & "^FO270,215^A0,45,40^FD^FS" & vbCrLf
                End Try

                Try
                    If Myxml.GetElementsByTagName("ToCityStateZip")(0).InnerText <> "" Then
                        sLabelImg = sLabelImg & "^FO270,265^AX,45,35^FD" & Myxml.GetElementsByTagName("ToCityStateZip")(0).InnerText & "^FS" & vbCrLf
                    Else
                        sLabelImg = sLabelImg & "^FO270,265^A0,45,40^FD" & Myxml.GetElementsByTagName("ToCityStateZip")(0).InnerText & "^FS" & vbCrLf
                    End If

                Catch ex As Exception
                    sLabelImg = sLabelImg & "^FO270,265^A0,45,40^FD" & "" & "^FS" & vbCrLf
                End Try

                Try
                    If Myxml.GetElementsByTagName("ToCountry")(0).InnerText <> "" Then

                        sLabelImg = sLabelImg & "^FO270,315^A0,45,35^FD" & Myxml.GetElementsByTagName("ToCountry")(0).InnerText & "^FS" & vbCrLf
                    Else
                        sLabelImg = sLabelImg & "^FO270,315^A0,45,35^FD" & Myxml.GetElementsByTagName("ToCountry")(0).InnerText & "^FS" & vbCrLf
                    End If
                Catch ex As Exception
                    sLabelImg = sLabelImg & "^FO270,315^A0,45,40^FD" & "" & "^FS" & vbCrLf
                End Try




                sLabelImg = sLabelImg & "^FO10,370^GB800,4,4^FS" & vbCrLf
                sLabelImg = sLabelImg & "^FO10,380^A0,30,20^FDOrder^FS" & vbCrLf

                sLabelImg = sLabelImg & "^FO160,380^A0,40,40^FD" & Myxml.GetElementsByTagName("Matno")(i).InnerText & "^FS" & vbCrLf

                Try
                    sLabelImg = sLabelImg & "^FO40,430^A0,30,20^FD" & Myxml.GetElementsByTagName("Order")(0).InnerText & "^FS" & vbCrLf

                Catch ex As Exception

                End Try
                Try
                    If Myxml.GetElementsByTagName("StorageType")(i).InnerText.Trim() <> "" Then
                        sLabelImg = sLabelImg & "^FO460,430^A0,30,20^FD" & Myxml.GetElementsByTagName("StorageType")(i).InnerText & "^FS" & vbCrLf
                    End If
                Catch ex As Exception
                End Try

                sLabelImg = sLabelImg & "^FO20,420^A0,45,40^FD^FS" & vbCrLf
                sLabelImg = sLabelImg & "^FO600,374^GB4,91,4^FS" & vbCrLf
                sLabelImg = sLabelImg & "^FO620,420^A0,45,40^FD " & i + 1 & " / " & Myxml.GetElementsByTagName("NumberOfPackages")(0).InnerText & "^FS" & vbCrLf
                sLabelImg = sLabelImg & "^FO610,380^A0,30,20^FDCOLLI ^FS" & vbCrLf

                sLabelImg = sLabelImg & "^FO04,465^GB800,4,4^FS" & vbCrLf
                sLabelImg = sLabelImg & "^FO280,500^BY4,2^B2N,200,N,N,N^FD" & Myxml.GetElementsByTagName("RouteBarcode")(0).InnerText & "^FS" & vbCrLf

                sLabelImg = sLabelImg & "^FO50,490^A0,120,90^FDD^FS" & vbCrLf

                sLabelImg = sLabelImg & "^FO30,610^A0,70,60^FD" & Myxml.GetElementsByTagName("ToZip")(0).InnerText & "^FS" & vbCrLf

                'sLabelImg = sLabelImg & "^FO300,490^GB320,10,10^FS" & vbCrLf
                sLabelImg = sLabelImg & "^FO60,730^BY4,3^BCN,210,N,N,N,^FD>;>" & Myxml.GetElementsByTagName("TrackingNumber")(i).InnerText & "^FS" & vbCrLf

                sLabelImg = sLabelImg & "^FO20,950^A0,55,50^FDNVE^FS" & vbCrLf
                sLabelImg = sLabelImg & "^FO175,950^A0,45,42^FD" & Myxml.GetElementsByTagName("FormatedTrackingNumber")(i).InnerText & "^FS" & vbCrLf
                sLabelImg = sLabelImg & "^FO10,999^A0,50,40^FD" & Myxml.GetElementsByTagName("Service")(0).InnerText & "^FS" & vbCrLf

                sLabelImg = sLabelImg & "^FO4,1055^GB800,4,4^FS" & vbCrLf



                ' sLabelImg = sLabelImg & "^FO20,1070^A0,30,50^FD" & Myxml.GetElementsByTagName("Matno")(i).InnerText & "^FS" & vbCrLf


                sLabelImg = sLabelImg & "^FO40,1060^BY2^BCN,100,Y,N,N^FD>:" & Myxml.GetElementsByTagName("Matno")(i).InnerText & "^FS"

                Try

                    sLabelImg = sLabelImg & "^FO520,1080^A0,30,30^FD" & Myxml.GetElementsByTagName("Serialno")(i).InnerText & "^FS" & vbCrLf
                Catch ex As Exception

                End Try


                '^FO400,1060^BY2^BCN,100,Y,N,N^FD>:CE121932/^FS
                'Meterial Code and description      Matno
                'sLabelImg = sLabelImg & "^FO20,1065^A0,30,20^FD" & Myxml.GetElementsByTagName("Matno")(i).InnerText & "^FS" & vbCrLf
                'sLabelImg = sLabelImg & "^FO100,1060^BY2^BCN,100,Y,N,N^FD>:" & Myxml.GetElementsByTagName("Matno")(i).InnerText & "^FS" & vbCrLf
                'sLabelImg = sLabelImg & "^FO30,1090^BY4,3^BCN,80,N,N,N,^FD>;>" & Myxml.GetElementsByTagName("Matno")(i).InnerText & "^FS" & vbCrLf

                'sLabelImg = sLabelImg & "^FO20,1065^A0,30,20^FD" & Myxml.GetElementsByTagName("MeterialCode")(0).InnerText & "^FS" & vbCrLf
                'sLabelImg = sLabelImg & "^FO20,1105^A0,45,38^FD" & Myxml.GetElementsByTagName("MeterialDescription")(0).InnerText & "^FS" & vbCrLf
                'sLabelImg = sLabelImg & "^FO560,1075^A0,30,23^FD1072011000103212^FS" & vbCrLf
                'sLabelImg = sLabelImg & "^FO550,1059^GB4,138,4^FS" & vbCrLf
                sLabelImg = sLabelImg & "^XZ"



                System.Threading.Thread.Sleep(1000)

                Try
                    If Myxml.GetElementsByTagName("PrinterID")(0).InnerText <> "" Then
                        RawPrinterHelper.printgltl(Myxml.GetElementsByTagName("PrinterID")(0).InnerText, sLabelImg)
                    End If

                Catch ex As Exception

                End Try

                Dim printstr As String = ""
                Dim sIPAdd As String = ""
                Dim sPrinterID As String = ""
                Try
                    sIPAdd = GetIP_by_Printer(Myxml.GetElementsByTagName("PrinterID")(0).InnerText)

                    If Not sIPAdd Is Nothing Then
                        sPrinterID = "\\" & sIPAdd & "\" & Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                    Else
                        sPrinterID = "\\127.0.0.1\" & Myxml.GetElementsByTagName("PrinterID")(0).InnerText
                    End If
                Catch ex As Exception
                End Try



                printstr = labelpath & Myxml.GetElementsByTagName("TrackingNumber")(i).InnerText & ".txt"

                Dim oWrite As System.IO.StreamWriter
                oWrite = File.CreateText(printstr)
                oWrite.Write(sLabelImg)
                oWrite.Dispose()

                'Try

                '    ' Shell("cmd.exe /k copy " & printstr & " " & sPrinterID & "", AppWinStyle.Hide, True, 1000)
                'Catch ex As Exception
                'End Try

                'Try
                '    Dim MatchingNames As System.Diagnostics.Process()
                '    Dim TargetName As String
                '    TargetName = "cmd"
                '    MatchingNames = System.Diagnostics.Process.GetProcessesByName(TargetName)
                '    If MatchingNames.Length >= 1 Then
                '        MatchingNames(0).Kill()
                '    End If
                'Catch ex As Exception
                'End Try

            Next

            Dim sResponse As String = "<JCLShipmentResponse>" & vbCrLf
            'sResponse = sResponse & "</InttraDownloadResponse>"
            sResponse = sResponse & "<Status>Shipment Processed Successfully.</Status>" & vbCrLf
            sResponse = sResponse & "</JCLShipmentResponse>"

            Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
            Dim strmr As New StreamWriter(fsr)
            strmr.WriteLine(sResponse)
            strmr.Close()
        Catch ex As Exception
            Try
                Dim sResponse As String = "<JCLShipmentResponse>" & vbCrLf
                'sResponse = sResponse & "</InttraDownloadResponse>"
                sResponse = sResponse & "<Error>" & ex.Message & "</Error>" & vbCrLf
                sResponse = sResponse & "</JCLShipmentResponse>"

                Dim fsr As New FileStream(lookupfolder & "shipping\ecs\response\" & tar, FileMode.Create, FileAccess.Write)
                Dim strmr As New StreamWriter(fsr)
                strmr.WriteLine(sResponse)
                strmr.Close()
            Catch ex1 As Exception
            End Try
        End Try
        Return ""
    End Function
End Class
