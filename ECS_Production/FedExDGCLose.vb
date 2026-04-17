Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports ECS_Production.DGCLOSE
Public Class FedExDGCLose



    Public Function rePrintClose(ByVal sxml As String, ByVal tar As String)
        Try

            Dim MyXML As New XmlDocument
            MyXML.LoadXml(sxml)

            Dim request As New ReprintGroundCloseDocumentsRequest

            request.WebAuthenticationDetail = New WebAuthenticationDetail()
            request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential()
            request.WebAuthenticationDetail.CspCredential.Key = "Qj4m3jhLJT6RBjIw" 'MyXML.SelectSingleNode("/request/CspCredentialKey").InnerText
            request.WebAuthenticationDetail.CspCredential.Password = "6jNmryJm6vk7Vijnsop2gg59L" 'MyXML.SelectSingleNode("/request/CspCredentialPassword").InnerText
            request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential()
            request.WebAuthenticationDetail.UserCredential.Key = MyXML.SelectSingleNode("/request/UserCredentialKey").InnerText
            request.WebAuthenticationDetail.UserCredential.Password = MyXML.SelectSingleNode("/request/UserCredentialPassword").InnerText
            '
            request.ClientDetail = New ClientDetail()
            request.ClientDetail.AccountNumber = MyXML.SelectSingleNode("/request/AccountNumber").InnerText ' Assign clients account number
            request.ClientDetail.MeterNumber = MyXML.SelectSingleNode("/request/MeterNumber").InnerText ' Assign clients meter number
            request.ClientDetail.ClientProductId = "CGCS"
            request.ClientDetail.ClientProductVersion = "8386"


            request.TransactionDetail = New TransactionDetail()
            Try
                request.TransactionDetail.CustomerTransactionId = MyXML.SelectSingleNode("/request/CustomerTransactionId").InnerText ' The client will get the same value back in the response
            Catch ex As Exception
                request.TransactionDetail.CustomerTransactionId = Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second ' The client will get the same value back in the response
            End Try

            '
            request.Version = New VersionId() ' WSDL version information, value is automatically set from wsdl

            request.CloseDate = CDate(MyXML.SelectSingleNode("/request/ShipTimestamp").InnerText) ' Ship date and time
            request.CloseDateSpecified = True

            request.CloseDocumentSpecification = New CloseDocumentSpecification() ' {New CloseDocumentSpecification()}
            request.CloseDocumentSpecification.CloseDocumentTypes = New CloseDocumentType() {CloseDocumentType.OP_950} 'CloseDocumentType.OP_950

            request.CloseDocumentSpecification.Op950Detail = New Op950Detail()
            request.CloseDocumentSpecification.Op950Detail.Format = New CloseDocumentFormat
            request.CloseDocumentSpecification.Op950Detail.Format.ImageType = ShippingDocumentImageType.PDF
            request.CloseDocumentSpecification.Op950Detail.Format.ImageTypeSpecified = True

            request.CloseDocumentSpecification.Op950Detail.Format.StockType = ShippingDocumentStockType.OP_950
            request.CloseDocumentSpecification.Op950Detail.Format.StockTypeSpecified = True


            Dim service As New CloseService

            Dim response As GroundCloseDocumentsReply = service.reprintGroundCloseDocuments(request)
            Dim sErrorMsg As String = "<FedexCloseReply>" & vbCrLf

            Try
                For i As Integer = 0 To response.CloseDocuments.Length - 1


                    If response.CloseDocuments(i).Type = CloseDocumentType.OP_950 Then

                        Dim base64byte() As Byte = response.CloseDocuments(i).Parts(0).Image

                        Dim filename As String = labelpath & "OP900" & Now.Day & Now.Month & Now.Year & "_" & i & ".pdf"
                        Dim obj As FileStream = File.Create(filename)
                        obj.Write(base64byte, 0, base64byte.Length)
                        obj.Close()
                        System.Threading.Thread.Sleep(1000)


                        Dim oPS As New System.Drawing.Printing.PrinterSettings

                        Try
                            printlabel(labelpath & "OP900" & Now.Day & Now.Month & Now.Year & "_" & i & ".pdf", oPS.PrinterName)
                        Catch ex2 As Exception
                        End Try


                        Try
                            ' System.Diagnostics.Process.Start(labelpath & "OP900" & Now.Day & Now.Month & Now.Year & ".pdf")
                        Catch ex As Exception

                        End Try

                    End If

                Next





               
                sErrorMsg = sErrorMsg & "<Message>Success</Message>" & vbCrLf
                sErrorMsg = sErrorMsg & "</FedexCloseReply>"

            Catch ex As Exception



                Try
                    For errorindex As Integer = 0 To response.Notifications.Length - 1
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & response.Notifications(errorindex).Message
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                    Next
                    sErrorMsg = sErrorMsg & "</FedexCloseReply>"


                Catch ex1 As Exception

                End Try

            End Try
            Dim fso2, outputFile2
            fso2 = CreateObject("Scripting.FileSystemObject")
            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile2.Write(sErrorMsg)
            outputFile2.close()

        Catch ex As Exception

        End Try
        Return ""
    End Function


    ' Public labelpath As String = ""
    Public Function processClose(ByVal sxml As String, ByVal tar As String)
        Try

            Dim myxml As New XmlDocument
            myxml.LoadXml(sxml)
            Dim request As New GroundCloseWithDocumentsRequest

            request.WebAuthenticationDetail = New WebAuthenticationDetail()
            request.WebAuthenticationDetail.CspCredential = New WebAuthenticationCredential()
            request.WebAuthenticationDetail.CspCredential.Key = myxml.GetElementsByTagName("CspCredentialKey")(0).InnerText '"Qj4m3jhLJT6RBjIw" 'NodeValue("/request/CspCredentialKey")
            request.WebAuthenticationDetail.CspCredential.Password = myxml.GetElementsByTagName("CspCredentialPassword")(0).InnerText '"6jNmryJm6vk7Vijnsop2gg59L" 'NodeValue("/request/CspCredentialPassword")
            request.WebAuthenticationDetail.UserCredential = New WebAuthenticationCredential()
            request.WebAuthenticationDetail.UserCredential.Key = myxml.GetElementsByTagName("UserCredentialKey")(0).InnerText
            request.WebAuthenticationDetail.UserCredential.Password = myxml.GetElementsByTagName("UserCredentialPassword")(0).InnerText
            '
            request.ClientDetail = New ClientDetail()
            request.ClientDetail.AccountNumber = myxml.GetElementsByTagName("AccountNumber")(0).InnerText ' Assign clients account number
            request.ClientDetail.MeterNumber = myxml.GetElementsByTagName("MeterNumber")(0).InnerText ' Assign clients meter number
            request.ClientDetail.ClientProductId = "CGCS"
            request.ClientDetail.ClientProductVersion = "8386"


            request.TransactionDetail = New TransactionDetail()
            request.TransactionDetail.CustomerTransactionId = myxml.GetElementsByTagName("AccountNumber")(0).InnerText ' The client will get the same value back in the response
            '
            request.Version = New VersionId() ' WSDL version information, value is automatically set from wsdl

            request.CloseDate = CDate(myxml.GetElementsByTagName("ShipTimestamp")(0).InnerText) ' Ship date and time
            request.CloseDateSpecified = True

            request.CloseDocumentSpecification = New CloseDocumentSpecification() ' {New CloseDocumentSpecification()}
            request.CloseDocumentSpecification.CloseDocumentTypes = New CloseDocumentType() {CloseDocumentType.OP_950} 'CloseDocumentType.OP_950

            request.CloseDocumentSpecification.Op950Detail = New Op950Detail()
            request.CloseDocumentSpecification.Op950Detail.Format = New CloseDocumentFormat
            request.CloseDocumentSpecification.Op950Detail.Format.ImageType = ShippingDocumentImageType.PDF
            request.CloseDocumentSpecification.Op950Detail.Format.ImageTypeSpecified = True

            request.CloseDocumentSpecification.Op950Detail.Format.StockType = ShippingDocumentStockType.OP_950
            request.CloseDocumentSpecification.Op950Detail.Format.StockTypeSpecified = True


            Dim service As New CloseService

            Dim response As GroundCloseDocumentsReply = service.groundCloseWithDocuments(request)
            Dim sErrorMsg As String = "<FedexCloseReply>" & vbCrLf

            Try
                For i As Integer = 0 To response.CloseDocuments.Length - 1


                    If response.CloseDocuments(i).Type = CloseDocumentType.OP_950 Then

                        Dim base64byte() As Byte = response.CloseDocuments(i).Parts(0).Image

                        Dim filename As String = labelpath & "OP900" & Now.Day & Now.Month & Now.Year & ".pdf"
                        Dim obj As FileStream = File.Create(filename)
                        obj.Write(base64byte, 0, base64byte.Length)
                        obj.Close()
                        System.Threading.Thread.Sleep(1000)
                        Try
                            ' System.Diagnostics.Process.Start(labelpath & "OP900" & Now.Day & Now.Month & Now.Year & ".pdf")
                        Catch ex As Exception

                        End Try

                    End If

                Next





                Dim oPS As New System.Drawing.Printing.PrinterSettings

                Try
                    printlabel(labelpath & "OP900" & Now.Day & Now.Month & Now.Year & ".pdf", oPS.PrinterName)
                Catch ex2 As Exception
                End Try

                sErrorMsg = sErrorMsg & "<Message>Success</Message>" & vbCrLf
                sErrorMsg = sErrorMsg & "</FedexCloseReply>"
                ' Return sErrorMsg
            Catch ex As Exception



                Try
                    For errorindex As Integer = 0 To response.Notifications.Length - 1
                        sErrorMsg = sErrorMsg & "<Error>"
                        sErrorMsg = sErrorMsg & response.Notifications(errorindex).Message
                        sErrorMsg = sErrorMsg & "</Error>" & vbCrLf
                    Next
                    sErrorMsg = sErrorMsg & "</FedexCloseReply>"

                    '  Return sErrorMsg
                Catch ex1 As Exception

                End Try

            End Try
            Dim fso2, outputFile2
            fso2 = CreateObject("Scripting.FileSystemObject")
            outputFile2 = fso2.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile2.Write(sErrorMsg)
            outputFile2.close()

            ' MsgBox("OK")



        Catch ex2 As Exception

        End Try


        Return ""
    End Function
    Public Sub printlabel(ByVal strpdfname As String, ByVal printername As String)
        Try

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Calling Run RExecutable Thread")
                objWriter.WriteLine("PDF Path : " & strPdfEXE)
                objWriter.WriteLine("Print Command is  : " & strpdfname & """ """ & printername & """")
                objWriter.Close()
            Catch ex As Exception
            End Try
            RunExecutable(strPdfEXE, "/t """ & strpdfname & """ """ & printername & """")
        Catch ex As Exception

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Got Exception @ Runexecutable Thread: " & ex.Message)

                objWriter.Close()
            Catch ex1 As Exception
            End Try
            '   MsgBox("Printing: " & ex.Message)
        End Try
    End Sub


    Private Sub RunExecutable(ByVal executable As String, ByVal arguments As String)

        Try
            Dim starter As New Diagnostics.ProcessStartInfo(executable, arguments)

            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Printer process details are : " & executable & "         " & arguments)
                objWriter.Close()
            Catch ex As Exception
            End Try


            starter.CreateNoWindow = True
            starter.RedirectStandardOutput = True
            starter.UseShellExecute = False
            Dim process As New Diagnostics.Process()
            process.StartInfo = starter
            process.Start()
            Dim timeout As Integer = 300
            timeout = getadobeTimeout()
            System.Threading.Thread.Sleep(timeout)
            Try
                process.Kill()
            Catch ex As Exception

            End Try

        Catch ex As Exception
            Try
                Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
                objWriter.WriteLine("Got Exception inside Run Executable: " & ex.Message)
                objWriter.Close()
            Catch ex1 As Exception
            End Try
        End Try


        Try
            Dim objWriter As New System.IO.StreamWriter(lookupfolder & "Shipping\ECSLOG.txt", True)
            objWriter.WriteLine("Label Print Processed Succussfully.")
            objWriter.Close()
        Catch ex1 As Exception
        End Try

    End Sub
    Public Function getadobeTimeout() As Integer
        Try

            Try
                Dim tout As Integer = 1000
                Dim objReader As StreamReader
                objReader = New StreamReader(lookupfolder & "Shipping\Printers\ADOBEPDF.txt")
                tout = objReader.ReadToEnd()
                objReader.Close()
                objReader.Dispose()

                Return tout
            Catch ex As Exception
            End Try
        Catch ex As Exception

        End Try
        Return 1000
    End Function

End Class
