Imports System.Data.OleDb
Imports System.Threading
Imports System.IO
Imports System.IO.Ports
Imports System.Net
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.Drawing.Printing
Imports System.Drawing
Imports System.Net.Mail
Imports System.Runtime.InteropServices
Imports System
Imports System.Windows.Forms
Imports System.Web.Services.Protocols
Imports System.Web
Imports ECS_Production.UPSGEMINITest
Imports System.Diagnostics


Public Class ClsUPSGemini
    Public URL As String
    Public globalprinter As String
    Public ftpid As String
    Public ftppassword As String
    Public strSDAccount As String
    Public MyXmlDoc As New XmlDocument
    Public ManifestXml As New XmlDocument
    Public strRequest As String = ""
    Public strResponse As String = ""
    Public result As String = ""
    Public strpdfname As String
    Public printername As String
    Public strManifest As String = ""
    Public numberofprint As Integer = 1
    Dim pdfwaittime As String = "8000"

    Public Function reprintLabel(ByVal sxml As String, ByVal tar As String)


        Try

            Dim requestxml As New XmlDocument
            requestxml.LoadXml(sxml)
            Try
                If requestxml.GetElementsByTagName("PrinterName").Count > 0 Then
                    printername = requestxml.GetElementsByTagName("PrinterName")(0).InnerText
                Else
                    Dim pd As New Printing.PrintDocument
                    printername = pd.PrinterSettings.PrinterName
                End If
            Catch ex As Exception
                Dim pd As New Printing.PrintDocument
                printername = pd.PrinterSettings.PrinterName
            End Try
            Try
                If tar.ToUpper.Contains("LABEL") Then
                    If globalprinter <> "" Then
                        printername = globalprinter
                    End If
                End If
            Catch ex As Exception

            End Try



          


            Try

                If tar.ToUpper.Contains("LABEL") Then
                    For li As Integer = 0 To requestxml.GetElementsByTagName("TrackingNo").Count - 1
                        strpdfname = labelpath & requestxml.GetElementsByTagName("TrackingNo")(li).InnerText & ".PDF"
                        If System.IO.File.Exists(strpdfname) Then
                            For p As Integer = 0 To numberofprint - 1
                                PrintLabel()
                            Next
                        End If
                    Next
                Else
                    For li As Integer = 0 To requestxml.GetElementsByTagName("TrackingNo").Count - 1
                        strpdfname = labelpath & requestxml.GetElementsByTagName("TrackingNo")(li).InnerText & ".PDF"
                        If System.IO.File.Exists(strpdfname) Then
                            For p As Integer = 0 To numberofprint - 1
                                PrintLabel()
                            Next
                        End If
                    Next
                End If
                
            Catch ex As Exception
            End Try
           
            Try

                Using sr As New StreamReader(lookupfolder & "Shipping\Printers\ADOBEPDF.txt")
                    pdfwaittime = sr.ReadLine
                End Using

            Catch ex As Exception

            End Try

            Try

                For li As Integer = 0 To requestxml.GetElementsByTagName("TrackingNo").Count - 1

                    For x As Integer = 0 To 20
                        strpdfname = labelpath & requestxml.GetElementsByTagName("TrackingNo")(li).InnerText & "_" & x & ".PDF"

                        If System.IO.File.Exists(strpdfname) Then
                            For p As Integer = 0 To numberofprint - 1
                                PrintLabel()
                            Next
                        End If
                    Next

                Next

            Catch ex As Exception

            End Try




            Try

                For li As Integer = 0 To requestxml.GetElementsByTagName("TrackingNo").Count - 1
                    For x As Integer = 0 To 20
                        strpdfname = labelpath & requestxml.GetElementsByTagName("TrackingNo")(li).InnerText & "-" & x & ".PDF"

                        If System.IO.File.Exists(strpdfname) Then
                            For p As Integer = 0 To numberofprint - 1
                                PrintLabel()
                            Next
                        End If
                    Next

                Next

            Catch ex As Exception

            End Try

        Catch ex As Exception
        End Try

        Return ""
    End Function


    Public Function processRates(ByVal sxml As String, ByVal tar As String)
        Try
            Dim reqxml As String = sxml
            Dim obj As Object
            obj = New UPSGEMINILive.GeminiAPI()
            Try
                Dim cxml As New XmlDocument
                cxml.LoadXml(sxml)
                Try
                    If cxml.GetElementsByTagName("ProxyUrl")(0).InnerText <> "" Then
                        Dim prye As New System.Net.WebProxy(cxml.GetElementsByTagName("ProxyUrl")(0).InnerText, CInt(cxml.GetElementsByTagName("ProxyPort")(0).InnerText))
                        prye.Credentials = CredentialCache.DefaultCredentials
                        prye.BypassProxyOnLocal = True
                        WebRequest.DefaultWebProxy = prye
                        obj.Proxy = prye
                    End If
                Catch ex As Exception
                End Try

                If cxml.GetElementsByTagName("TEST").Count > 0 Then
                    obj = New UPSGEMINITest.BasicHttpBinding_Iweb
                End If
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                strResponse = obj.GeminiExecute(reqxml)
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(strResponse)
                End Using
            Catch ex As Exception
            End Try


        Catch ex As Exception
        End Try
        Return ""
    End Function

    Public Sub writeLog(s As String)
        Try
            Using sw As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                sw.WriteLine(Now.Hour & ":" & Now.Minute & ":" & Now.Second & " --  " & s)
            End Using
            
        Catch ex As Exception
        End Try
    End Sub

    Public Function processShipment(ByVal sxml As String, ByVal tar As String)
        Try


            Dim reqxml As String = sxml
            Dim obj As Object
            obj = New UPSGEMINILive.GeminiAPI()


            Try
                Dim cxml As New XmlDocument
                cxml.LoadXml(sxml)
                writeLog("Checking for Proxy")
                Try
                    If cxml.GetElementsByTagName("ProxyUrl")(0).InnerText <> "" Then
                        writeLog("Proxy Avilable")
                        Dim prye As New System.Net.WebProxy(cxml.GetElementsByTagName("ProxyUrl")(0).InnerText, CInt(cxml.GetElementsByTagName("ProxyPort")(0).InnerText))
                        prye.Credentials = CredentialCache.DefaultCredentials
                        prye.BypassProxyOnLocal = True
                        WebRequest.DefaultWebProxy = prye
                        obj.Proxy = prye

                        writeLog("Proxy Avilable")
                    End If
                Catch ex As Exception
                End Try

                If cxml.GetElementsByTagName("TEST").Count > 0 Then

                    writeLog("Test Shipment")
                    'obj = New UPSGEMINITest.BasicHttpBinding_Iweb

                    obj = New UPSGEMINITest.BasicHttpBinding_Iweb

                    Try
                        If cxml.GetElementsByTagName("ProxyUrl")(0).InnerText <> "" Then
                            Dim prye As New System.Net.WebProxy(cxml.GetElementsByTagName("ProxyUrl")(0).InnerText, CInt(cxml.GetElementsByTagName("ProxyPort")(0).InnerText))
                            prye.Credentials = CredentialCache.DefaultCredentials
                            prye.BypassProxyOnLocal = True
                            WebRequest.DefaultWebProxy = prye
                            obj.Proxy = prye
                        End If
                    Catch ex As Exception
                    End Try

                End If
            Catch ex As Exception
            End Try
            ''UPSGEMINITest
            ''        Dim obj As New UPSGEMINITest.GeminiAPI()

            Try
                Dim pmyxml As New XmlDocument
                pmyxml.LoadXml(reqxml)
                numberofprint = pmyxml.GetElementsByTagName("PACKAGE").Count
            Catch ex As Exception

            End Try

            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            writeLog("Calling Order Submit")

            strRequest = OrderSubmit(sxml)

            writeLog("Request is : " & strRequest)

            Try
                strResponse = obj.GeminiExecute(strRequest)
            Catch ex As Exception
                writeLog("Got Exception: " & ex.Message)
            End Try




            writeLog("Response is: " & strResponse)

            'Dim sPath As String = lookupfolder & "OrderSubmit.xml"
            Dim myxml As New XmlDocument
            myxml.LoadXml(strResponse)

            Dim sOrderNo As String = ""
            Dim sShipmentNo As String = ""
            Dim sRate As String = ""

            Dim Error_NodeList1 As System.Xml.XmlNodeList
            Try
                Error_NodeList1 = myxml.GetElementsByTagName("error")
            Catch ex As Exception

            End Try
            Dim ires As Integer = 0
            Try
                ires = myxml.GetElementsByTagName("shipment_number").Count
            Catch ex As Exception

            End Try
            'If Error_NodeList1.Count > 0 Then
            If ires = 0 Then

                Dim resmsg As String = "<UPSGeminiManifestResponse>" & vbCrLf
                resmsg = resmsg & "<Error>" & myxml.GetElementsByTagName("description")(0).InnerText & "</Error>" & vbCrLf
                resmsg = resmsg & "</UPSGeminiManifestResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
                Return ""
            Else
                Try
                    sOrderNo = myxml.GetElementsByTagName("order_number")(0).InnerText
                    sShipmentNo = myxml.GetElementsByTagName("shipment_number")(0).InnerText
                    sRate = myxml.GetElementsByTagName("amount")(0).InnerText
                Catch ex As Exception

                End Try

                strRequest = PrintLabel(sxml, sOrderNo)
                Try
                    ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
                Catch ex As Exception

                End Try
                strResponse = obj.GeminiExecute(strRequest)
                Dim myxml1 As New XmlDocument
                myxml1.LoadXml(strResponse)
                Dim sImage As String
                Dim Error_NodeList As System.Xml.XmlNodeList
                Try
                    Error_NodeList = myxml.GetElementsByTagName("errors")
                Catch ex As Exception

                End Try

                ires = 0
                Try
                    ires = myxml1.GetElementsByTagName("label").Count
                Catch ex As Exception

                End Try
                'If Error_NodeList.Count > 0 Then
                If ires = 0 Then
                    Dim resmsg As String = "<UPSGeminiManifestResponse>" & vbCrLf
                    resmsg = resmsg & "<Error>" & myxml.GetElementsByTagName("description")(0).InnerText & "</Error>" & vbCrLf
                    resmsg = resmsg & "</UPSGeminiManifestResponse>"

                    Dim fso, outputFile


                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(resmsg)
                    outputFile.close()
                     Return ""

                Else
                    sImage = myxml1.GetElementsByTagName("label")(0).InnerText

                    Dim strpath As String = lookupfolder & "shipping\" & sOrderNo & ".PDF"
                    strpdfname = strpath

                    Dim base64byte As Byte() = Convert.FromBase64String(sImage.Trim)
                    Dim obj1 As FileStream = File.Create(strpath)
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()
                End If
            End If

            Try

                Dim requestxml As New XmlDocument
                requestxml.LoadXml(reqxml)
                Try
                    If requestxml.GetElementsByTagName("PRINTERNAME").Count > 0 Then
                        printername = requestxml.GetElementsByTagName("PRINTERNAME")(0).InnerText
                    Else
                        Dim pd As New Printing.PrintDocument
                        printername = pd.PrinterSettings.PrinterName
                    End If
                Catch ex As Exception
                    Dim pd As New Printing.PrintDocument
                    printername = pd.PrinterSettings.PrinterName
                End Try
                Try
                    For p As Integer = 0 To numberofprint - 1

                        PrintLabel()
                    Next

                Catch ex As Exception

                End Try

            Catch ex As Exception
            End Try


            Try
                Dim resmsg As String = "<UPSGeminiLabelResponse>" & vbCrLf
                resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
                resmsg = resmsg & "<OrderNumber>" & sOrderNo & "</OrderNumber>" & vbCrLf
                resmsg = resmsg & "<ShipmentNumber>" & sShipmentNo & "</ShipmentNumber>" & vbCrLf
                resmsg = resmsg & "<Rate>" & sRate & "</Rate>" & vbCrLf
                resmsg = resmsg & "</UPSGeminiLabelResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception
                MsgBox(ex.Message)
            End Try

            Return ""


        Catch e As WebException

            Dim objHTTPRes As HttpWebResponse = e.Response


            Dim objXML As New XmlDocument
            Dim readStream As StreamReader = New StreamReader(objHTTPRes.GetResponseStream())
            Dim Result As String = ""
            Try
                Result = readStream.ReadToEnd()

                objXML.Load(Result)
                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(objXML.OuterXml)
                End Using
            Catch ex1 As Exception



                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write("<Response>" & vbCrLf & "<Error>" & Result & "</Error>" & vbCrLf & "</Response>")
                    sw.Dispose()
                End Using
            End Try


        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
        Return ""
    End Function
    Public Function ManifestReport(ByVal sxml As String, ByVal tar As String)
        Try
            Dim reqxml As String = sxml
            Dim obj As New UPSGEMINILive.GeminiAPI()    ''UPSGEMINITest

            ''Dim obj As New UPSGEMINITest.GeminiAPI()
            strRequest = EODSubmit(sxml)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            strResponse = obj.GeminiExecute(strRequest)

            Dim myxml As New XmlDocument
            myxml.LoadXml(strResponse)
            Dim Error_NodeList1 As System.Xml.XmlNodeList = Nothing
            Try
                Error_NodeList1 = myxml.GetElementsByTagName("error")
            Catch ex As Exception

            End Try

            'If myxml.Name.Contains("error") = True Then
            If Error_NodeList1.Count > 0 Then
                Dim resmsg As String = "<UPSGeminiManifestResponse>" & vbCrLf
                resmsg = resmsg & "<Error>" & myxml.GetElementsByTagName("description")(0).InnerText & "</Error>" & vbCrLf
                resmsg = resmsg & "</UPSGeminiManifestResponse>"

                Dim fso, outputFile

                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
                 Return ""
            Else
                strManifest = myxml.GetElementsByTagName("manifest_number")(0).InnerText

                strRequest = PrintManifest(sxml, strManifest)

                strResponse = obj.GeminiExecute(strRequest)

                Dim myxml1 As New XmlDocument
                myxml1.LoadXml(strResponse)

                Dim Error_NodeList As System.Xml.XmlNodeList = Nothing
                Try
                    Error_NodeList = myxml.GetElementsByTagName("error")
                Catch ex As Exception

                End Try
                Dim sImage As String

                If Error_NodeList.Count > 0 Then
                    Dim resmsg As String = "<UPSGeminiManifestResponse>" & vbCrLf
                    resmsg = resmsg & "<Error>" & myxml1.GetElementsByTagName("description")(0).InnerText & "</Error>" & vbCrLf
                    resmsg = resmsg & "</UPSGeminiManifestResponse>"

                    Dim fso, outputFile

                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(resmsg)
                    outputFile.close()
                     Return ""
                Else
                    sImage = myxml1.GetElementsByTagName("manifest_image")(0).InnerText

                    Dim strpath As String = lookupfolder & "shipping\" & strManifest & ".pdf"
                    strpdfname = strpath
                    Dim base64byte As Byte() = Convert.FromBase64String(sImage.Trim)
                    Dim obj1 As FileStream = File.Create(strpath)
                    obj1.Write(base64byte, 0, base64byte.Length)
                    obj1.Close()
                End If
            End If

            Try
                Dim resmsg As String = "<UPSGeminiManifestResponse>" & vbCrLf
                resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
                resmsg = resmsg & "<ManifestNumber>" & strManifest & "</ManifestNumber>" & vbCrLf
                resmsg = resmsg & "</UPSGeminiManifestResponse>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Catch ex As Exception

            End Try

            Try

                Dim requestxml As New XmlDocument
                requestxml.LoadXml(reqxml)
                Try
                    If requestxml.GetElementsByTagName("PRINTERNAME").Count > 0 Then
                        printername = requestxml.GetElementsByTagName("PRINTERNAME")(0).InnerText
                    Else
                        Dim pd As New Printing.PrintDocument
                        printername = pd.PrinterSettings.PrinterName
                    End If
                Catch ex As Exception
                    Dim pd As New Printing.PrintDocument
                    printername = pd.PrinterSettings.PrinterName
                End Try
                Try
                    For p As Integer = 0 To numberofprint - 1

                        PrintLabel()
                    Next

                Catch ex As Exception

                End Try

            Catch ex As Exception
            End Try

        Catch ex As Exception
            Dim resmsg As String = "<UPSGeminiManifestResponse>" & vbCrLf
            resmsg = resmsg & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
            resmsg = resmsg & "</UPSGeminiManifestResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try
        Return ""
    End Function
    Public Function EODSubmit(ByVal sxml As String)
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            result = "<?xml version='1.0' encoding='UTF-8' ?>"
            result = result & "<gemini xmlns='http://www.emeryworld.com/gemini'"
            result = result & " xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance'"
            result = result & " xsi:schemaLocation='http://www.emeryworld.com/gemini"
            result = result & " http://www2.emeryworld.com/GeminiAPI/Gemini.xsd'>"
            result = result & "<header>"
            result = result & "<site_id>" + myxml.GetElementsByTagName("SITE_ID")(0).InnerText + "</site_id>"
            result = result & "<user_id>" + myxml.GetElementsByTagName("USER_ID")(0).InnerText + "</user_id>"
            result = result & "<password>" + myxml.GetElementsByTagName("PASSWORD")(0).InnerText + "</password>"
            result = result & "<command>eodsubmit</command>"
            result = result & "</header>"
            result = result & "<body>"
            result = result & "<eod_submit>"
            result = result & "<shipper_account_number>" + myxml.GetElementsByTagName("ACCOUNTNUMBER")(0).InnerText + "</shipper_account_number>"
            result = result & "<ship_date>" + myxml.GetElementsByTagName("SHIPDATE")(0).InnerText + "</ship_date>"
            result = result & "</eod_submit>"
            result = result & "</body>"
            result = result & "</gemini>"
            Return result
        Catch ex As Exception

        End Try
        Return ""
    End Function

    Public Function PrintManifest(ByVal sxml As String, ByVal pManifestNo As String) As String
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)

            result = "<?xml version='1.0' encoding='UTF-8' ?>"
            result = result & "<gemini xmlns='http://www.emeryworld.com/gemini'"
            result = result & " xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance'"
            result = result & " xsi:schemaLocation='http://www.emeryworld.com/gemini"
            result = result & " http://www2.emeryworld.com/GeminiAPI/Gemini.xsd'>"
            result = result & "<header>"
            result = result & "<site_id>" + myxml.GetElementsByTagName("SITE_ID")(0).InnerText + "</site_id>"
            result = result & "<user_id>" + myxml.GetElementsByTagName("USER_ID")(0).InnerText + "</user_id>"
            result = result & "<password>" + myxml.GetElementsByTagName("PASSWORD")(0).InnerText + "</password>"
            result = result & "<command>printmanifest</command>"
            result = result & "</header>"
            result = result & "<body>"
            result = result & "<print_manifest>"
            result = result & "<shipper_account_number>" + myxml.GetElementsByTagName("ACCOUNTNUMBER")(0).InnerText + "</shipper_account_number>"
            result = result & "<manifest_type>EOD</manifest_type>"
            result = result & "<manifest_number>" & pManifestNo & "</manifest_number>"
            result = result & "<manifest_in>"
            result = result & "<manifest_format>" + myxml.GetElementsByTagName("MANIFEST_FORMAT")(0).InnerText + "</manifest_format>" 'CSV
            result = result & "<manifest_dest>RETURN</manifest_dest>"
            result = result & "</manifest_in>"
            result = result & "</print_manifest>"
            result = result & "</body>"
            result = result & "</gemini>"

            Return result
        Catch ex As Exception

        End Try
        Return ""
    End Function
    Public Function VoidShipment(ByVal sxml As String, ByVal tar As String)
        Try
            Dim reqxml As String = sxml
            Dim obj As New UPSGEMINILive.GeminiAPI()    ''UPSGEMINITest
            'Dim obj As New UPSGEMINITest.GeminiAPI()

            strRequest = ShipmentCancel(sxml)
            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception

            End Try
            strResponse = obj.GeminiExecute(strRequest)


            Dim myxml As New XmlDocument
            myxml.LoadXml(strResponse)


            Try
                If myxml.GetElementsByTagName("result")(0).InnerText = "0" Then


                    Dim resmsg As String = "<UPSGeminiVoidResponse>" & vbCrLf
                    resmsg = resmsg & "<Status>SUCCESS</Status>" & vbCrLf
                    resmsg = resmsg & "</UPSGeminiVoidResponse>"

                    Dim fso, outputFile


                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(resmsg)
                    outputFile.close()
                Else
                    Dim resmsg As String = "<UPSGeminiVoidResponse>" & vbCrLf
                    resmsg = resmsg & "<Error>" & myxml.GetElementsByTagName("description")(0).InnerText & "</Error>" & vbCrLf
                    resmsg = resmsg & "</UPSGeminiVoidResponse>"

                    Dim fso, outputFile


                    fso = CreateObject("Scripting.FileSystemObject")
                    outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                    outputFile.Write(resmsg)
                    outputFile.close()
                End If
            Catch ex As Exception

            End Try

        Catch ex As Exception
            Dim resmsg As String = "<UPSGeminiVoidResponse>" & vbCrLf
            resmsg = resmsg & "<Error>" & ex.Message.ToString & "</Error>" & vbCrLf
            resmsg = resmsg & "</UPSGeminiVoidResponse>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try
        Return ""
    End Function

    'Public Function OrderSubmit(ByVal sxml As String)
    '    Try
    '        Dim myxml As New XmlDocument
    '        myxml.LoadXml(sxml)
    '        result = "<?xml version='1.0' encoding='UTF-8' ?>"
    '        result = result + "<gemini xmlns='http://www.emeryworld.com/gemini'"
    '        result = result + " xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance'"
    '        result = result + " xsi:schemaLocation='http://www.emeryworld.com/gemini"
    '        result = result + " http://www2.emeryworld.com/GeminiAPI/Gemini.xsd'>"
    '        result = result + "<header>"
    '        result = result + "<site_id>" + myxml.GetElementsByTagName("SITE_ID")(0).InnerText + "</site_id>"
    '        result = result + "<user_id>" + myxml.GetElementsByTagName("USER_ID")(0).InnerText + "</user_id>"
    '        result = result + "<password>" + myxml.GetElementsByTagName("PASSWORD")(0).InnerText + "</password>"
    '        result = result + "<command>OrderSubmit</command>"
    '        result = result + "</header>"
    '        result = result + "<body>"
    '        result = result + "<label_in>"
    '        result = result + "<label_format>PDF</label_format>"
    '        result = result + "<label_dest>RETURN</label_dest>"
    '        result = result + "</label_in>"
    '        result = result + "<order>"
    '        result = result + "<shipper_account_number>" + myxml.GetElementsByTagName("ACCOUNTNUMBER")(0).InnerText + "</shipper_account_number>"
    '        result = result + "<ship_date>" + myxml.GetElementsByTagName("SHIPDATE")(0).InnerText + "</ship_date>"
    '        result = result + "<consignee>"
    '        result = result + "<id>3</id>"
    '        result = result + "<name>" + myxml.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText + "</name>"
    '        result = result + "<address_one>" + myxml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText + "</address_one>"
    '        result = result + "<address_two>" + myxml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText + "</address_two>"
    '        result = result + "<address_three />"
    '        result = result + "<city>" + myxml.GetElementsByTagName("SHIPTOCITY")(0).InnerText + "</city>"
    '        result = result + "<state_code>" + myxml.GetElementsByTagName("SHIPTOSTATE")(0).InnerText + "</state_code>"
    '        result = result + "<postal_code>" + myxml.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText + "</postal_code>"
    '        result = result + "<country_code>" + myxml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText + "</country_code>"
    '        result = result + "<service_center_code />"
    '        result = result + "</consignee>"
    '        result = result + "<contact_phone>" + myxml.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText + "</contact_phone>"
    '        result = result + "<contact_name>" + myxml.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText + "</contact_name>"
    '        result = result + "<contact_email>" + myxml.GetElementsByTagName("SHIPTOEMAIL")(0).InnerText + "</contact_email>"
    '        result = result + "<service>" & myxml.GetElementsByTagName("SERVICE")(0).InnerText & "</service>"
    '        result = result + "<product>3</product>"
    '        result = result + "<payment>1</payment>"
    '        result = result + "<third_party_billing_acct />"
    '        result = result + "<description>LOTS OF STUFF</description>"
    '        result = result + "<consignee_reference />"
    '        result = result + "<shipper_reference />"
    '        result = result + "<items>"
    '        result = result + "<total_weight>" + myxml.GetElementsByTagName("TOTALWEIGHT")(0).InnerText + "</total_weight>"
    '        result = result + "<uom_metric>0</uom_metric>"
    '        For i As Integer = 0 To CInt(myxml.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText) - 1
    '            result = result + "<item>"
    '            result = result + "<piece_count>" + (i + 1).ToString() + "</piece_count>"
    '            result = result + "<length>" + myxml.GetElementsByTagName("LENGTH")(i).InnerText + "</length>"
    '            result = result + "<width>" + myxml.GetElementsByTagName("WIDTH")(i).InnerText + "</width>"
    '            result = result + "<height>" + myxml.GetElementsByTagName("HEIGHT")(i).InnerText + "</height>"
    '            result = result + "<weight>" + myxml.GetElementsByTagName("WEIGHT")(i).InnerText + "</weight>"
    '            result = result + "</item>"
    '        Next
    '        result = result + "</items>"
    '        result = result + "<declared_value>"
    '        result = result + "<amount></amount>"
    '        result = result + "<authorization />"
    '        result = result + "<currency_code></currency_code>"
    '        result = result + "</declared_value>"
    '        result = result + "<insured_value>"
    '        result = result + "<amount />"
    '        result = result + "<authorization />"
    '        result = result + "<currency_code />"
    '        result = result + "</insured_value>"
    '        result = result + "<customs_value>"
    '        result = result + "<amount />"
    '        result = result + "<currency_code />"
    '        result = result + "</customs_value>"
    '        result = result + "<cts>"
    '        result = result + "<amount />"
    '        result = result + "<currency_code>USD</currency_code>"
    '        result = result + "</cts>"
    '        result = result + "<gold_authorization_code />"
    '        result = result + "<delivery_deadline />"
    '        result = result + "<country_of_original_manufacture>"
    '        result = result + "<orig1></orig1>"
    '        result = result + "<orig2 />"
    '        result = result + "<orig3 />"
    '        result = result + "<orig4 />"
    '        result = result + "<orig5 />"
    '        result = result + "</country_of_original_manufacture>"
    '        result = result + "<special_instructions>"
    '        result = result + "<hapu />"
    '        result = result + "<saturday_pickup />"
    '        result = result + "<liftgate_req />"
    '        result = result + "<two_man_deliv />"
    '        result = result + "<inside_deliv />"
    '        result = result + "<notify_arrival />"
    '        result = result + "<deliv_door>0</deliv_door>"
    '        result = result + "<free_dom_ddp />"
    '        result = result + "<free_dom_ddu />"
    '        result = result + "<customs_clearance>0</customs_clearance>"
    '        result = result + "<gbl_number />"
    '        result = result + "<remarks_to_consignee />"
    '        result = result + "</special_instructions>"
    '        result = result + "<hazmat>"
    '        result = result + "<is_hazmat>0</is_hazmat>"
    '        result = result + "<is_passenger_aircraft>1</is_passenger_aircraft>"
    '        result = result + "</hazmat>"
    '        result = result + "</order>"
    '        result = result + "</body>"
    '        result = result + "</gemini>"
    '    Catch ex As Exception

    '    End Try
    '    Return result
    'End Function

    Public Function OrderSubmit(ByVal sxml As String)
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            result = "<?xml version='1.0' encoding='UTF-8' ?>"
            result = result + "<gemini xmlns='http://www.emeryworld.com/gemini'"
            result = result + " xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance'"
            result = result + " xsi:schemaLocation='http://www.emeryworld.com/gemini"
            result = result + " http://www2.emeryworld.com/GeminiAPI/Gemini.xsd'>"
            result = result + "<header>"
            result = result + "<site_id>" + myxml.GetElementsByTagName("SITE_ID")(0).InnerText + "</site_id>"
            result = result + "<user_id>" + myxml.GetElementsByTagName("USER_ID")(0).InnerText + "</user_id>"
            result = result + "<password>" + myxml.GetElementsByTagName("PASSWORD")(0).InnerText + "</password>"
            result = result + "<command>OrderSubmit</command>"
            result = result + "</header>"
            result = result + "<body>"

            '***************************************** as per UPS SCS Tech e-mail ***********************
            result = result + "<label_in>"
            result = result + "<label_format>DATA</label_format>" 'LABELFORMAT
            result = result + "<label_dest>RETURN</label_dest>"
            result = result + "</label_in>"


            result = result + "<order>"
            result = result + "<shipper_account_number>" + myxml.GetElementsByTagName("ACCOUNTNUMBER")(0).InnerText + "</shipper_account_number>"
            result = result + "<ship_date>" + myxml.GetElementsByTagName("SHIPDATE")(0).InnerText + "</ship_date>"

           

            result = result + "<consignee>"
            ' result = result + "<id>3</id>"
            result = result + "<name>" + myxml.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText + "</name>"
            result = result + "<address_one>" + myxml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText + "</address_one>"
            result = result + "<address_two>" + myxml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText + "</address_two>"
            result = result + "<address_three />"
            result = result + "<city>" + myxml.GetElementsByTagName("SHIPTOCITY")(0).InnerText + "</city>"
            result = result + "<state_code>" + myxml.GetElementsByTagName("SHIPTOSTATE")(0).InnerText + "</state_code>"
            result = result + "<postal_code>" + myxml.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText + "</postal_code>"
            result = result + "<country_code>" + myxml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText + "</country_code>"
            result = result + "<service_center_code />"


            Try
                If myxml.GetElementsByTagName("PAYMENT_CODE")(0).InnerText = "2" Then

                    result = result + "<consignee_account_number>" + myxml.GetElementsByTagName("THIRDPARTY_ACCOUNT")(0).InnerText + "</consignee_account_number>" 'THIRDPARTY_ACCOUNT
                    
                End If
            Catch ex As Exception

            End Try

            result = result + "</consignee>"
            result = result + "<contact_phone>" + myxml.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText + "</contact_phone>"
            result = result + "<contact_name>" + myxml.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText + "</contact_name>"
            result = result + "<contact_email>" + myxml.GetElementsByTagName("SHIPTOEMAIL")(0).InnerText + "</contact_email>"
            result = result + "<service>" + myxml.GetElementsByTagName("SERVICE_CODE")(0).InnerText + "</service>" 'SERVICE_CODE
            result = result + "<product>" + myxml.GetElementsByTagName("PRODUCT_CODE")(0).InnerText + "</product>" ' PRODUCT_CODE
            result = result + "<payment>" + myxml.GetElementsByTagName("PAYMENT_CODE")(0).InnerText + "</payment>" 'PAYMENT_CODE

            Try
                If myxml.GetElementsByTagName("PAYMENT_CODE")(0).InnerText = "3" Then
                    result = result & "<third_party_billing>"
                    result = result + "<third_party_billing_acct>" + myxml.GetElementsByTagName("THIRDPARTY_ACCOUNT")(0).InnerText + "</third_party_billing_acct>" 'THIRDPARTY_ACCOUNT
                    result = result & "<third_party_billing_name>" & myxml.GetElementsByTagName("THIRDPARTY_NAME")(0).InnerText & "</third_party_billing_name>"
                    result = result & "<third_party_billing_country>" & myxml.GetElementsByTagName("THIRDPARTY_COUNTRY")(0).InnerText & "</third_party_billing_country>"
                    result = result & "<third_party_pays_dest_fees>" & myxml.GetElementsByTagName("THIRDPARTY_FEE_TYPE")(0).InnerText & "</third_party_pays_dest_fees>"
                    result = result & "</third_party_billing>"
                End If
            Catch ex As Exception

            End Try

            result = result + "<description>" & myxml.GetElementsByTagName("DESCRIPTION")(0).InnerText & "</description>"
            'result = result + "<consignee_reference />"
            'result = result + "<shipper_reference />"
            result = result + "<consignee_reference>" + myxml.GetElementsByTagName("REFERENCE1")(0).InnerText + "</consignee_reference>"
            result = result + "<shipper_reference>" + myxml.GetElementsByTagName("REFERENCE2")(0).InnerText + "</shipper_reference>"
            result = result + "<items>"
            result = result + "<total_weight>" + myxml.GetElementsByTagName("TOTALWEIGHT")(0).InnerText + "</total_weight>"
            result = result + "<uom_metric>" + myxml.GetElementsByTagName("UOM_CODE")(0).InnerText + "</uom_metric>" 'UOM_CODE

            For i As Integer = 0 To CInt(myxml.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText) - 1

                result = result + "<item>"
                result = result + "<piece_count>1</piece_count>"
                result = result + "<length>" + myxml.GetElementsByTagName("LENGTH")(i).InnerText + "</length>"
                result = result + "<width>" + myxml.GetElementsByTagName("WIDTH")(i).InnerText + "</width>"
                result = result + "<height>" + myxml.GetElementsByTagName("HEIGHT")(i).InnerText + "</height>"
                result = result + "<weight>" + myxml.GetElementsByTagName("WEIGHT")(i).InnerText + "</weight>"
                result = result + "</item>"



                ''result = result + "<item>"
                ''result = result + "<piece_count>6</piece_count>"
                ''result = result + "<length>20</length>"
                ''result = result + "<width>20</width>"
                ''result = result + "<height>20</height>"
                ''result = result + "<weight>2000</weight>"
                ''result = result + "</item>"




                ''result = result + "<item>"
                ''result = result + "<piece_count>15</piece_count>"
                ''result = result + "<length>30</length>"
                ''result = result + "<width>30</width>"
                ''result = result + "<height>30</height>"
                ''result = result + "<weight>3000</weight>"
                ''result = result + "</item>"

            Next
            result = result + "</items>"
            result = result + "<declared_value>"
            result = result + "<amount>" + myxml.GetElementsByTagName("DECLAREDVALUE")(0).InnerText + "</amount>" 'DECLAREDVALUE
            result = result + "<authorization />"
            'result = result + "<currency_code>" + myxml.GetElementsByTagName("CURRENCY_CODE")(0).InnerText + "</currency_code>" 'CURRENCY_CODE
            If myxml.GetElementsByTagName("DECLAREDVALUE")(0).InnerText <> "" Then
                result = result + "<currency_code>" + myxml.GetElementsByTagName("CURRENCY_CODE")(0).InnerText + "</currency_code>" 'CURRENCY_CODE
            Else
                result = result + "<currency_code></currency_code>"
            End If

            result = result + "</declared_value>"
            result = result + "<insured_value>"
            result = result + "<amount>" + myxml.GetElementsByTagName("INSUREDVALUE")(0).InnerText + "</amount>" ' INSUREDVALUE
            result = result + "<authorization />"
            'result = result + "<currency_code></currency_code>"

            If myxml.GetElementsByTagName("INSUREDVALUE")(0).InnerText <> "" Then
                result = result + "<currency_code>" + myxml.GetElementsByTagName("CURRENCY_CODE")(0).InnerText + "</currency_code>" 'CURRENCY_CODE
            Else
                result = result + "<currency_code></currency_code>"
            End If

            result = result + "</insured_value>"
            result = result + "<customs_value>"
            result = result + "<amount>" + myxml.GetElementsByTagName("CUSTOMSVALUE")(0).InnerText + "</amount>" ' CUSTOMSVALUE
            'result = result + "<currency_code></currency_code>"
            If myxml.GetElementsByTagName("CUSTOMSVALUE")(0).InnerText <> "" Then
                result = result + "<currency_code>" + myxml.GetElementsByTagName("CURRENCY_CODE")(0).InnerText + "</currency_code>" 'CURRENCY_CODE
            Else
                result = result + "<currency_code></currency_code>"
            End If
            result = result + "</customs_value>"
            result = result + "<cts>"
            result = result + "<amount>" + myxml.GetElementsByTagName("CTSVALUE")(0).InnerText + "</amount>" ' CTSVALUE
            'result = result + "<currency_code></currency_code>"
            If myxml.GetElementsByTagName("CTSVALUE")(0).InnerText <> "" Then
                result = result + "<currency_code>" + myxml.GetElementsByTagName("CURRENCY_CODE")(0).InnerText + "</currency_code>" 'CURRENCY_CODE
            Else
                result = result + "<currency_code></currency_code>"
            End If
            result = result + "</cts>"
            result = result + "<gold_authorization_code />" '
            result = result + "<delivery_deadline />"
            result = result + "<country_of_original_manufacture>"
            result = result + "<orig1>" + myxml.GetElementsByTagName("ORIGINAL_MANFACTURE_COUNTRY")(0).InnerText + "</orig1>" 'ORIGINAL_MANFACTURE_COUNTRY
            result = result + "<orig2 />"
            result = result + "<orig3 />"
            result = result + "<orig4 />"
            result = result + "<orig5 />"
            result = result + "</country_of_original_manufacture>"
            result = result + "<special_instructions>"
            result = result + "<hapu>" + myxml.GetElementsByTagName("HAPU")(0).InnerText + "</hapu>" 'HAPU
            result = result + "<saturday_pickup>" + myxml.GetElementsByTagName("SATURDAY_PICKUP")(0).InnerText + "</saturday_pickup>" 'SATURDAY_PICKUP
            result = result + "<liftgate_req>" + myxml.GetElementsByTagName("LIFTGATE")(0).InnerText + "</liftgate_req>" 'LIFTGATE
            result = result + "<two_man_deliv>" + myxml.GetElementsByTagName("TWOMAN_DELIVERY")(0).InnerText + "</two_man_deliv>" 'TWOMAN_DELIVERY
            result = result + "<inside_deliv>" + myxml.GetElementsByTagName("INSIDE_DELIVERY")(0).InnerText + "</inside_deliv>" 'INSIDE_DELIVERY
            result = result + "<notify_arrival>" + myxml.GetElementsByTagName("ARRIVAL_NOTIFY")(0).InnerText + "</notify_arrival>" 'ARRIVAL_NOTIFY
            result = result + "<deliv_door>" + myxml.GetElementsByTagName("DOOR_DELIVERY")(0).InnerText + "</deliv_door>" 'DOOR_DELIVERY
            result = result + "<free_dom_ddp>" + myxml.GetElementsByTagName("FREE_DOM_DDP")(0).InnerText + "</free_dom_ddp>" 'FREE_DOM_DDP
            result = result + "<free_dom_ddu>" + myxml.GetElementsByTagName("FREE_DOM_DDU")(0).InnerText + "</free_dom_ddu>" 'FREE_DOM_DDU
            result = result + "<customs_clearance>" + myxml.GetElementsByTagName("CUSTOMS_CLEARANCE")(0).InnerText + "</customs_clearance>" 'CUSTOMS_CLEARANCE
            result = result + "<gbl_number>" + myxml.GetElementsByTagName("GBLNUMBER")(0).InnerText + "</gbl_number>" 'GBLNUMBER
            result = result + "<remarks_to_consignee>" + myxml.GetElementsByTagName("CONSIGNEE_REMARKS")(0).InnerText + "</remarks_to_consignee>" 'CONSIGNEE_REMARKS
            result = result + "</special_instructions>"
            result = result + "<hazmat>"
            result = result + "<is_hazmat>" + myxml.GetElementsByTagName("HAZMAT_FLAG")(0).InnerText + "</is_hazmat>" 'HAZMAT_FLAG
            result = result + "<is_passenger_aircraft>1</is_passenger_aircraft>"
            result = result + "</hazmat>"
            result = result + "</order>"
            result = result + "</body>"
            result = result + "</gemini>"
        Catch ex As Exception

        End Try
        Return result
    End Function

    Public Function OrderSave(ByVal sxml As String)
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            result = "<?xml version='1.0' encoding='UTF-8' ?>"
            result = result + "<gemini xmlns='http://www.emeryworld.com/gemini'"
            result = result + " xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance'"
            result = result + " xsi:schemaLocation='http://www.emeryworld.com/gemini"
            result = result + " http://www2.emeryworld.com/GeminiAPI/Gemini.xsd'>"
            result = result + "<header>"
            result = result + "<site_id>" + myxml.GetElementsByTagName("SITE_ID")(0).InnerText + "</site_id>"
            result = result + "<user_id>" + myxml.GetElementsByTagName("USER_ID")(0).InnerText + "</user_id>"
            result = result + "<password>" + myxml.GetElementsByTagName("PASSWORD")(0).InnerText + "</password>"
            result = result + "<command>PrintFavor</command>"
            result = result + "</header>"
            result = result + "<body>"
            result = result + "<order>"
            result = result + "<shipper_account_number>" + myxml.GetElementsByTagName("ACCOUNTNUMBER")(0).InnerText + "</shipper_account_number>"
            result = result + "<ship_date>" + myxml.GetElementsByTagName("SHIPDATE")(0).InnerText + "</ship_date>"
            result = result + "<consignee>"
            result = result + "<id>3</id>"
            result = result + "<name>" + myxml.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText + "</name>"
            result = result + "<address_one>" + myxml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText + "</address_one>"
            result = result + "<address_two>" + myxml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText + "</address_two>"
            result = result + "<address_three />"
            result = result + "<city>" + myxml.GetElementsByTagName("SHIPTOCITY")(0).InnerText + "</city>"
            result = result + "<state_code>" + myxml.GetElementsByTagName("SHIPTOSTATE")(0).InnerText + "</state_code>"
            result = result + "<postal_code>" + myxml.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText + "</postal_code>"
            result = result + "<country_code>" + myxml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText + "</country_code>"
            result = result + "<service_center_code />"
            result = result + "</consignee>"
            result = result + "<contact_phone>" + myxml.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText + "</contact_phone>"
            result = result + "<contact_name>" + myxml.GetElementsByTagName("SHIPTOCONTACT")(0).InnerText + "</contact_name>"
            result = result + "<contact_email>" + myxml.GetElementsByTagName("SHIPTOEMAIL")(0).InnerText + "<contact_email>"
            result = result + "<service>41</service>"
            result = result + "<product>3</product>"
            result = result + "<payment>1</payment>"
            result = result + "<third_party_billing_acct />"
            result = result + "<description>LOTS OF STUFF</description>"
            result = result + "<consignee_reference />"
            result = result + "<shipper_reference />"
            result = result + "<items>"
            result = result + "<total_weight>" + myxml.GetElementsByTagName("TOTALWEIGHT")(0).InnerText + "</total_weight>"
            result = result + "<uom_metric>0</uom_metric>"
            For i As Integer = 0 To CInt(myxml.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText)
                result = result + "<item>"
                result = result + "<piece_count>" + i.ToString + "</piece_count>"
                result = result + "<length>" + myxml.GetElementsByTagName("LENGTH")(i).InnerText + "</length>"
                result = result + "<width>" + myxml.GetElementsByTagName("WIDTH")(i).InnerText + "</width>"
                result = result + "<height>" + myxml.GetElementsByTagName("HEIGHT")(i).InnerText + "</height>"
                result = result + "<weight>" + myxml.GetElementsByTagName("WEIGHT")(i).InnerText + "</weight>"
                result = result + "</item>"
            Next
            result = result + "</items>"
            result = result + "<declared_value>"
            result = result + "<amount>1000</amount>"
            result = result + "<authorization />"
            result = result + "<currency_code>USD</currency_code>"
            result = result + "</declared_value>"
            result = result + "<insured_value>"
            result = result + "<amount />"
            result = result + "<authorization />"
            result = result + "<currency_code />"
            result = result + "</insured_value>"
            result = result + "<customs_value>"
            result = result + "<amount />"
            result = result + "<currency_code />"
            result = result + "</customs_value>"
            result = result + "<cts>"
            result = result + "<amount />"
            result = result + "<currency_code>USD</currency_code>"
            result = result + "</cts>"
            result = result + "<gold_authorization_code />"
            result = result + "<delivery_deadline />"
            result = result + "<country_of_original_manufacture>"
            result = result + "<orig1>CA</orig1>"
            result = result + "<orig2 />"
            result = result + "<orig3 />"
            result = result + "<orig4 />"
            result = result + "<orig5 />"
            result = result + "</country_of_original_manufacture>"
            result = result + "<special_instructions>"
            result = result + "<hapu />"
            result = result + "<saturday_pickup />"
            result = result + "<liftgate_req />"
            result = result + "<two_man_deliv />"
            result = result + "<inside_deliv />"
            result = result + "<notify_arrival />"
            result = result + "<deliv_door>0</deliv_door>"
            result = result + "<free_dom_ddp />"
            result = result + "<free_dom_ddu />"
            result = result + "<customs_clearance>0</customs_clearance>"
            result = result + "<gbl_number />"
            result = result + "<remarks_to_consignee />"
            result = result + "</special_instructions>"
            result = result + "<hazmat>"
            result = result + "<is_hazmat>0</is_hazmat>"
            result = result + "<is_passenger_aircraft>1</is_passenger_aircraft>"
            result = result + "</hazmat>"
            result = result + "</order>"
            result = result + "</body>"
            result = result + "</gemini>"
        Catch ex As Exception

        End Try

        Return result
    End Function

    Public Function OrderRate(ByVal sxml As String)
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            result = "<?xml version='1.0' encoding='UTF-8' ?>"
            result = result + "<gemini xmlns='http://www.emeryworld.com/gemini'"
            result = result + " xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance'"
            result = result + " xsi:schemaLocation='http://www.emeryworld.com/gemini"
            result = result + " http://www2.emeryworld.com/GeminiAPI/Gemini.xsd'>"
            result = result + "<header>"
            result = result + "<site_id>" + myxml.GetElementsByTagName("SITE_ID")(0).InnerText + "</site_id>"
            result = result + "<user_id>" + myxml.GetElementsByTagName("USER_ID")(0).InnerText + "</user_id>"
            result = result + "<password>" + myxml.GetElementsByTagName("PASSWORD")(0).InnerText + "</password>"
            result = result + "<command>orderrate</command>"
            result = result + "</header>"
            result = result + "<body>"
            result = result + "<order>"
            result = result + "<shipper_account_number>" + myxml.GetElementsByTagName("ACCOUNTNUMBER")(0).InnerText + "</shipper_account_number>"
            result = result + "<ship_date>" + myxml.GetElementsByTagName("SHIPDATE")(0).InnerText + "</ship_date>"
            result = result + "<consignee>"
            result = result + "<id>3</id>"
            result = result + "<name>" + myxml.GetElementsByTagName("SHIPTOCOMPANY")(0).InnerText + "</name>"
            result = result + "<address_one>" + myxml.GetElementsByTagName("SHIPTOADDRESS1")(0).InnerText + "</address_one>"
            result = result + "<address_two>" + myxml.GetElementsByTagName("SHIPTOADDRESS2")(0).InnerText + "</address_two>"
            result = result + "<address_three />"
            result = result + "<city>" + myxml.GetElementsByTagName("SHIPTOCITY")(0).InnerText + "</city>"
            result = result + "<state_code>" + myxml.GetElementsByTagName("SHIPTOSTATE")(0).InnerText + "</state_code>"
            result = result + "<postal_code>" + myxml.GetElementsByTagName("SHIPTOZIPCODE")(0).InnerText + "</postal_code>"
            result = result + "<country_code>" + myxml.GetElementsByTagName("SHIPTOCOUNTRY")(0).InnerText + "</country_code>"
            result = result + "<service_center_code />"
            result = result + "</consignee>"
            result = result + "<contact_phone>" + myxml.GetElementsByTagName("SHIPTOPHONENUMBER")(0).InnerText + "</contact_phone>"
            result = result + "<contact_name>MIKE</contact_name>"
            result = result + "<contact_email />"
            result = result + "<service>41</service>"
            result = result + "<product>3</product>"
            result = result + "<payment>1</payment>"
            result = result + "<third_party_billing_acct />"
            result = result + "<description>LOTS OF STUFF</description>"
            result = result + "<consignee_reference>" + myxml.GetElementsByTagName("REFERENCE1")(0).InnerText + "</consignee_reference>"
            result = result + "<shipper_reference>" + myxml.GetElementsByTagName("REFERENCE2")(0).InnerText + "</shipper_reference>"
            result = result + "<items>"
            result = result + "<total_weight>" + myxml.GetElementsByTagName("TOTALWEIGHT")(0).InnerText + "</total_weight>"
            result = result + "<uom_metric>0</uom_metric>"
            result = result + "<item>"
            For i As Integer = 0 To CInt(myxml.GetElementsByTagName("NUMBEROFPACKAGES")(0).InnerText)
                result = result + "<item>"
                result = result + "<piece_count>" + i.ToString + "</piece_count>"
                result = result + "<length>" + myxml.GetElementsByTagName("LENGTH")(i).InnerText + "</length>"
                result = result + "<width>" + myxml.GetElementsByTagName("WIDTH")(i).InnerText + "</width>"
                result = result + "<height>" + myxml.GetElementsByTagName("HEIGHT")(i).InnerText + "</height>"
                result = result + "<weight>" + myxml.GetElementsByTagName("WEIGHT")(i).InnerText + "</weight>"
                result = result + "</item>"
            Next
            result = result + "</items>"
            result = result + "<declared_value>"
            result = result + "<amount>1000</amount>"
            result = result + "<authorization />"
            result = result + "<currency_code>USD</currency_code>"
            result = result + "</declared_value>"
            result = result + "<insured_value>"
            result = result + "<amount />"
            result = result + "<authorization />"
            result = result + "<currency_code />"
            result = result + "</insured_value>"
            result = result + "<customs_value>"
            result = result + "<amount />"
            result = result + "<currency_code />"
            result = result + "</customs_value>"
            result = result + "<cts>"
            result = result + "<amount />"
            result = result + "<currency_code>USD</currency_code>"
            result = result + "</cts>"
            result = result + "<gold_authorization_code />"
            result = result + "<delivery_deadline />"
            result = result + "<country_of_original_manufacture>"
            result = result + "<orig1>CA</orig1>"
            result = result + "<orig2 />"
            result = result + "<orig3 />"
            result = result + "<orig4 />"
            result = result + "<orig5 />"
            result = result + "</country_of_original_manufacture>"
            result = result + "<special_instructions>"
            result = result + "<hapu />"
            result = result + "<saturday_pickup />"
            result = result + "<liftgate_req />"
            result = result + "<two_man_deliv />"
            result = result + "<inside_deliv />"
            result = result + "<notify_arrival />"
            result = result + "<deliv_door>0</deliv_door>"
            result = result + "<free_dom_ddp />"
            result = result + "<free_dom_ddu />"
            result = result + "<customs_clearance>0</customs_clearance>"
            result = result + "<gbl_number />"
            result = result + "<remarks_to_consignee />"
            result = result + "</special_instructions>"
            result = result + "<hazmat>"
            result = result + "<is_hazmat>0</is_hazmat>"
            result = result + "<is_passenger_aircraft>1</is_passenger_aircraft>"
            result = result + "</hazmat>"
            result = result + "</order>"
            result = result + "</body>"
            result = result + "</gemini>"
        Catch ex As Exception
        End Try
        Return result
    End Function
    Public Function PrintLabel(ByVal sxml As String, ByVal sOrderNUmber As String)
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            result = "<?xml version='1.0' encoding='UTF-8' ?>"
            result = result + "<gemini xmlns='http://www.emeryworld.com/gemini'"
            result = result + " xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance'"
            result = result + " xsi:schemaLocation='http://www.emeryworld.com/gemini"
            result = result + " http://www2.emeryworld.com/GeminiAPI/Gemini.xsd'>"
            result = result + "<header>"
            result = result + "<site_id>" + myxml.GetElementsByTagName("SITE_ID")(0).InnerText + "</site_id>"
            result = result + "<user_id>" + myxml.GetElementsByTagName("USER_ID")(0).InnerText + "</user_id>"
            result = result + "<password>" + myxml.GetElementsByTagName("PASSWORD")(0).InnerText + "</password>"
            result = result + "<command>printlabel</command>"
            result = result + "</header>"
            result = result + "<body>"
            result = result + "<print_label>"
            result = result + "<shipper_account_number>" + myxml.GetElementsByTagName("ACCOUNTNUMBER")(0).InnerText + "</shipper_account_number>"
            result = result + "<order_number>" + sOrderNUmber + "</order_number>"
            result = result + "<label_in>"
            result = result + "<label_format>PDF</label_format>"
            result = result + "<label_dest>RETURN</label_dest>"
            result = result + "</label_in>"
            result = result + "</print_label>"
            result = result + "</body>"
            result = result + "</gemini>"
        Catch ex As Exception

        End Try

        Return result
    End Function
    Public Function ShipmentCancel(ByVal sxml As String)
        Try
            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            result = "<?xml version='1.0' encoding='UTF-8' ?>"
            result = result & "<gemini xmlns='http://www.emeryworld.com/gemini'"
            result = result & " xmlns:xsi='http://www.w3.org/2001/XMLSchema-instance'"
            result = result & " xsi:schemaLocation='http://www.emeryworld.com/gemini"
            result = result & " http://www2.emeryworld.com/GeminiAPI/Gemini.xsd'>"
            result = result & "<header>"
            result = result & "<site_id>" + myxml.GetElementsByTagName("SITE_ID")(0).InnerText + "</site_id>"
            result = result & "<user_id>" + myxml.GetElementsByTagName("USER_ID")(0).InnerText + "</user_id>"
            result = result & "<password>" + myxml.GetElementsByTagName("PASSWORD")(0).InnerText + "</password>"
            result = result & "<command>shipmentcancel</command>"
            result = result & "</header>"
            result = result & "<body>"
            result = result & "<shipment_cancel>"
            result = result & "<shipper_account_number>" + myxml.GetElementsByTagName("ACCOUNTNUMBER")(0).InnerText + "</shipper_account_number>"
            result = result & "<shipment_number>" + myxml.GetElementsByTagName("SHIPMENTNUMBER")(0).InnerText + "</shipment_number>"
            result = result & "</shipment_cancel>"
            result = result & "</body>"
            result = result & "</gemini>"


        Catch ex As Exception

        End Try
        Return result

    End Function


    Public Sub printlabel()
        Try


            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub

    Public Function reprintmanifest(ByVal sxml As String, ByVal tar As String)
        Return ""
    End Function

    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)
        Dim starter As New ProcessStartInfo(executable, arguments)
        starter.CreateNoWindow = True
        starter.RedirectStandardOutput = True
        starter.UseShellExecute = False
        Dim process As New Process()
        process.StartInfo = starter
        process.Start()


        ' System.Threading.Thread.Sleep(pdfwaittime)
        'Try
        '    process.Kill()
        'Catch ex As Exception

        'End Try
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


End Class
