Imports System.Xml
Imports System.Net
Imports System.IO
Imports System.Drawing
Imports System.Text
Imports System.Diagnostics


Public Class MDT
    Dim RateXml As String
    Dim BOLXml As String
    Dim printername As String
    Dim strpdfname As String
    Public Function ProcessMDT(ByVal strxml As String, ByVal tar As String)

        Dim MyXml As New XmlDocument
        MyXml.LoadXml(strxml)

        RateXml = "<?xml version='1.0' ?>" & vbCrLf
        RateXml = RateXml & "<mtdirect>" & vbCrLf
        RateXml = RateXml & "<aaa>" & vbCrLf
        RateXml = RateXml & "<uid>" & MyXml.GetElementsByTagName("uid")(0).InnerText & "</uid> " & vbCrLf
        RateXml = RateXml & "<pwd>" & MyXml.GetElementsByTagName("pwd")(0).InnerText & "</pwd> " & vbCrLf
        RateXml = RateXml & "<account_number>" & MyXml.GetElementsByTagName("account_number")(0).InnerText & "</account_number> " & vbCrLf
        RateXml = RateXml & "<portlet>rapidrater</portlet> " & vbCrLf
        RateXml = RateXml & "</aaa>" & vbCrLf
        RateXml = RateXml & "<rapidrater>" & vbCrLf

        RateXml = RateXml & "<stype>" & MyXml.GetElementsByTagName("SType")(0).InnerText & "</stype> " & vbCrLf
        RateXml = RateXml & "<edate>" & MyXml.GetElementsByTagName("scr_sdate")(0).InnerText & "</edate> " & vbCrLf

        RateXml = RateXml & "<shipcity>" & MyXml.GetElementsByTagName("ShipCity")(0).InnerText & "</shipcity> " & vbCrLf
        RateXml = RateXml & "<shipprov>" & MyXml.GetElementsByTagName("ShipProv")(0).InnerText & "</shipprov> " & vbCrLf
        RateXml = RateXml & "<shippc>" & MyXml.GetElementsByTagName("ShipPC")(0).InnerText & "</shippc> " & vbCrLf

        RateXml = RateXml & "<conscity>" & MyXml.GetElementsByTagName("ConsCity")(0).InnerText & "</conscity> " & vbCrLf
        RateXml = RateXml & "<consprov>" & MyXml.GetElementsByTagName("ConsProv")(0).InnerText & "</consprov> " & vbCrLf
        RateXml = RateXml & "<conspc>" & MyXml.GetElementsByTagName("ConsPC")(0).InnerText & "</conspc> " & vbCrLf


        For i As Integer = 0 To MyXml.GetElementsByTagName("class").Count - 1
            RateXml = RateXml & "<item_" & i & ">" & vbCrLf
            RateXml = RateXml & "<class>" & MyXml.GetElementsByTagName("class")(i).InnerText & "</class> " & vbCrLf
            RateXml = RateXml & "<weight>" & MyXml.GetElementsByTagName("weight")(i).InnerText & "</weight> " & vbCrLf
            RateXml = RateXml & "<units>LBS</units> " & vbCrLf
            RateXml = RateXml & "<qty>" & MyXml.GetElementsByTagName("qty")(i).InnerText & "</qty> " & vbCrLf
            RateXml = RateXml & "<cube>" & MyXml.GetElementsByTagName("cube")(i).InnerText & "</cube> " & vbCrLf
            RateXml = RateXml & "<length>" & MyXml.GetElementsByTagName("length")(i).InnerText & "</length> " & vbCrLf
            RateXml = RateXml & "<width>" & MyXml.GetElementsByTagName("width")(i).InnerText & "</width> " & vbCrLf
            RateXml = RateXml & "<height>" & MyXml.GetElementsByTagName("height")(i).InnerText & "</height> " & vbCrLf
            RateXml = RateXml & "<cube_units>" & MyXml.GetElementsByTagName("cube_units")(i).InnerText & "</cube_units> " & vbCrLf
            RateXml = RateXml & "</item_" & i & ">" & vbCrLf
        Next

        For j As Integer = 0 To MyXml.GetElementsByTagName("option").Count - 1
            RateXml = RateXml & "<option>" & MyXml.GetElementsByTagName("option")(j).InnerText & "</option> " & vbCrLf
        Next

        RateXml = RateXml & "<opp_cod_amt>" & MyXml.GetElementsByTagName("opp_cod_amt")(0).InnerText & "</opp_cod_amt> " & vbCrLf
        RateXml = RateXml & "<opp_cod_cur>" & MyXml.GetElementsByTagName("opp_cod_cur")(0).InnerText & "</opp_cod_cur> " & vbCrLf
        RateXml = RateXml & "<opp_val_amt>" & MyXml.GetElementsByTagName("opp_val_amt")(0).InnerText & "</opp_val_amt> " & vbCrLf
        RateXml = RateXml & "<opp_val_cur>" & MyXml.GetElementsByTagName("opp_val_cur")(0).InnerText & "</opp_val_cur> " & vbCrLf
        RateXml = RateXml & "</rapidrater>" & vbCrLf
        RateXml = RateXml & "</mtdirect>"



        Dim web As New System.Net.WebClient
        web.Headers.Add("Content-Type", "application/x-www-form-urlencoded")
        Dim strData As Byte() = System.Text.Encoding.ASCII.GetBytes(RateXml)

        Dim bytResponse As Byte() = web.UploadData("https://www.mtdirect.ca/webservices/ws.cgi", "POST", strData)


        Dim strResponse As String = System.Text.Encoding.ASCII.GetString(bytResponse)

        Dim sReplyXml As String = ""
        If strResponse = "" Then
            sReplyXml = "<MDTResponse>" & vbCrLf
            sReplyXml = sReplyXml & "<Error>Enter Valid Cube Values . </Error>" & vbCrLf
            sReplyXml = sReplyXml & "</MDTResponse>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXml)
            outputFile.close()
            Return ""
        End If


        Dim responsexml As New XmlDocument
        responsexml.LoadXml(strResponse)



        If responsexml.GetElementsByTagName("errors").Count > 0 Then
            sReplyXml = "<MDTResponse>" & vbCrLf
            sReplyXml = sReplyXml & "<Error>" & responsexml.GetElementsByTagName("errors")(0).InnerText & "</Error>" & vbCrLf
            sReplyXml = sReplyXml & "</MDTResponse>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXml)
            outputFile.close()

        Else


            Try

                For j As Integer = 0 To MyXml.GetElementsByTagName("cube").Count - 1
                    strxml = strxml.Replace("<cube>" & MyXml.GetElementsByTagName("cube")(j).InnerText & "</cube>", "")
                Next
            Catch ex As Exception
            End Try
            Try
                strxml = strxml.Replace("<ProNumber>" & MyXml.GetElementsByTagName("ProNumber")(0).InnerText & "</ProNumber>", "")
            Catch ex As Exception

            End Try


            Dim webLabel As New System.Net.WebClient
            webLabel.Headers.Add("Content-Type", "application/x-www-form-urlencoded")
            Dim strDatalabel As Byte() = System.Text.Encoding.ASCII.GetBytes(strxml)

            Dim bytResponselabel As Byte() = webLabel.UploadData("https://www.mtdirect.ca/webservices/ws.cgi", "POST", strDatalabel)
            Dim strResponselabel As String = System.Text.Encoding.ASCII.GetString(bytResponselabel)



            If strResponselabel = "" Then
                sReplyXml = "<MDTResponse>" & vbCrLf
                sReplyXml = sReplyXml & "<Error>Enter all valid values . </Error>" & vbCrLf
                sReplyXml = sReplyXml & "</MDTResponse>"
                Dim fso1, outputFile1
                fso1 = CreateObject("Scripting.FileSystemObject")
                outputFile1 = fso1.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile1.Write(sReplyXml)
                outputFile1.close()
                Return ""
            End If

            Dim labelxml As New XmlDocument
            labelxml.LoadXml(strResponselabel)

            If labelxml.GetElementsByTagName("BOLPDF_Path").Count > 0 Then
                Dim labelurl As String = "https://www.mtdirect.ca" & labelxml.GetElementsByTagName("BOLPDF_Path")(0).InnerText
                Dim Data() As Byte = GetURLDataBin(labelurl)
                Dim fstream As Stream = New FileStream(labelpath & MyXml.GetElementsByTagName("ProNumber")(0).InnerText & ".pdf", FileMode.Create)
                Dim bw As New BinaryWriter(fstream)
                bw.Write(Data)
                bw.Close()
                fstream.Close()

                strpdfname = labelpath & MyXml.GetElementsByTagName("ProNumber")(0).InnerText & ".pdf"

                Dim pd As New Printing.PrintDocument
                printername = pd.PrinterSettings.PrinterName
                printlabel()
            End If

            sReplyXml = "<MDTResponse>" & vbCrLf
            sReplyXml = sReplyXml & "<HST>" & responsexml.GetElementsByTagName("HST")(0).InnerText & "</HST>" & vbCrLf
            sReplyXml = sReplyXml & "<AccessorialCharge>" & responsexml.GetElementsByTagName("accessorial_charges")(0).InnerText & "</AccessorialCharge>" & vbCrLf
            sReplyXml = sReplyXml & "<FreightCharge>" & responsexml.GetElementsByTagName("freight_charges")(0).InnerText & "</FreightCharge>" & vbCrLf
            sReplyXml = sReplyXml & "<FuelCharge>" & responsexml.GetElementsByTagName("fuel_charge")(0).InnerText & "</FuelCharge>" & vbCrLf
            sReplyXml = sReplyXml & "<TotalCharge>" & responsexml.GetElementsByTagName("total_charges")(0).InnerText & "</TotalCharge>" & vbCrLf
            sReplyXml = sReplyXml & "</MDTResponse>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(sReplyXml)
            outputFile.close()
        End If

        ' MsgBox("OK")



        Return ""
    End Function

    Public Sub printlabel()
        Try


            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub

    Private Shared Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Dim starter As New ProcessStartInfo(executable, arguments)
        starter.CreateNoWindow = True
        starter.RedirectStandardOutput = True
        starter.UseShellExecute = False
        Dim process As New Process()
        process.StartInfo = starter
        process.Start()

        System.Threading.Thread.Sleep(5000)
        Try
            process.Kill()
        Catch ex As Exception

        End Try
        'Dim buffer As New StringBuilder()
        'Using reader As StreamReader = process.StandardOutput
        '    Dim line As String = reader.ReadLine()
        '    While line IsNot Nothing
        '        buffer.Append(line)
        '        buffer.Append(Environment.NewLine)
        '        line = reader.ReadLine()
        '        Thread.Sleep(100)
        '    End While


        'End Using



    End Sub
    Public Function GetURLDataBin(ByVal URL As String, _
        Optional ByRef UserName As String = "", _
        Optional ByRef Password As String = "") As Byte()
        Dim Req As HttpWebRequest
        Dim SourceStream As System.IO.Stream
        Dim Response As HttpWebResponse
        Dim TempStream As New MemoryStream
        Try
            'Ignore bad https certificates - expired, untrusted, bad name, etc.   
            'ServicePointManager.CertificatePolicy = New MyAcceptCertificatePolicy

            'create a web request to the URL   
            Req = HttpWebRequest.Create(URL)

            'Grrrrr.... HttpWebRequest does not know rfc   
            'you cannot use http://username:password@server:port/uri   
            'Set username and password if required   
            If Len(UserName) > 0 Then
                Req.Credentials = New NetworkCredential(UserName, Password)
            End If

            'get a response from web site   
            Response = Req.GetResponse()

            'Source stream with requested document   
            SourceStream = Response.GetResponseStream()

            'SourceStream has no ReadAll, so we must read data block-by-block   
            'Temporary Buffer and block size   
            Dim Buffer(4096) As Byte, BlockSize As Integer

            'Memory stream to store data   

            Do
                BlockSize = SourceStream.Read(Buffer, 0, 4096)
                If BlockSize > 0 Then TempStream.Write(Buffer, 0, BlockSize)
            Loop While BlockSize > 0

            'return the document binary data   
            Return TempStream.ToArray()
        Catch ex As Exception
            ' MsgBox(ex.Message)
            'errdw("GetURLDataBin", ex.Message, URL)
        Finally
            'grrr... Using is great, but the command is not in VB.Net   
            'SourceStream.Close()
            'Response.Close()
        End Try
        Return TempStream.ToArray()
    End Function
End Class
