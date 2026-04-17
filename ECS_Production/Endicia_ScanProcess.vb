Imports System.IO
Imports System.Net
Imports System.Text
Imports System.Xml
Imports System.Drawing
Imports ECS_Production.endicia

Public Class Endicia_ScanProcess


    Public Function processScanProcess(ByVal sxml As String, ByVal tar As String)
        Try


            Dim service As New ELSServicesService

            Dim response() As XmlNode = service.SCANRequest(sxml)

            Dim myxml As New XmlDocument

            If response.Length > 0 Then
                myxml.LoadXml("<A>" & response(2).InnerXml & "</A>")
            End If









         

         





            If myxml.GetElementsByTagName("ErrorMsg").Count > 0 And myxml.GetElementsByTagName("ErrorMsg")(0).InnerText <> "" Then

                Dim res As String = "<Response>" & vbCrLf & "<Error>" & myxml.GetElementsByTagName("ErrorMsg")(0).InnerText & "</Error>" & vbCrLf & "</Request>"
                Dim fso, outputFile
                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(res)
                outputFile.close()
                Return ""

            Else
                Dim imgdata As String = myxml.GetElementsByTagName("SCANForm")(0).InnerText
                Dim imagebase64byte() As Byte = Convert.FromBase64String(imgdata)
                printstr = labelpath & myxml.GetElementsByTagName("SubmissionID")(0).InnerText & "." & myxml.GetElementsByTagName("ImageFormat")(0).InnerText

                Dim imgobj As FileStream = File.Create(printstr)
                imgobj.Write(imagebase64byte, 0, imagebase64byte.Length)
                imgobj.Close()

                Try
                    PrintDocument2.DefaultPageSettings.Margins.Top = 0
                    PrintDocument2.DefaultPageSettings.Margins.Left = 0
                    PrintDocument2.DefaultPageSettings.Margins.Right = 0
                    PrintDocument2.DefaultPageSettings.Margins.Bottom = 0
                    Try
                        Dim oPS As New System.Drawing.Printing.PrinterSettings
                        PrintDocument2.PrinterSettings.PrinterName = oPS.PrinterName
                    Catch ex As Exception
                    End Try
                    carrier = "SCANUSPS"

                    PrintDocument2.Print()


                    'If File.Exists(printstr) Then File.Delete(printstr)
                Catch ex As Exception
                End Try


            End If


        Catch ex As Exception

        End Try
            Return ""
    End Function


End Class
