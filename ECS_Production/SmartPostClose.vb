Imports ECS_Production.SmartClose
Imports System.Xml
Imports System.Xml.Serialization
Imports System.io
Imports System.Net
Imports System.Text
Public Class SmartPostClose


    Public Function smartclose(ByVal strxml As String, ByVal tar As String)

        Try
            Dim xmldoc As New XmlDocument
            xmldoc.LoadXml(strxml)



            



            Dim sobjReq As New SmartPostCloseRequest
            Dim sobjRes As New SmartPostCloseReply
            Dim closeObj As New CloseService

            Dim client As New ClientDetail
            client.AccountNumber = xmldoc.GetElementsByTagName("AccountNumber")(0).InnerText
            client.MeterNumber = xmldoc.GetElementsByTagName("MeterNumber")(0).InnerText
            client.ClientProductId = "CGCS"
            client.ClientProductVersion = "8386"



            Dim wobj As New WebAuthenticationDetail
            wobj.CspCredential = New WebAuthenticationCredential()


            wobj.CspCredential.Key = xmldoc.GetElementsByTagName("CSPKey")(0).InnerText
            wobj.CspCredential.Password = xmldoc.GetElementsByTagName("CSPPassword")(0).InnerText


            wobj.UserCredential = New WebAuthenticationCredential()

            wobj.UserCredential.Key = xmldoc.GetElementsByTagName("UserKey")(0).InnerText
            wobj.UserCredential.Password = xmldoc.GetElementsByTagName("UserPassword")(0).InnerText


            'Dim tobj As New TransactionDetail
            'tobj.CustomerTransactionId = "0000001038"


            sobjReq.ClientDetail = client


            sobjReq.PickUpCarrierSpecified = False
            sobjReq.SmartPostCustomerId = xmldoc.GetElementsByTagName("CustomerID")(0).InnerText
            sobjReq.HubId = xmldoc.GetElementsByTagName("HubId")(0).InnerText
            sobjReq.WebAuthenticationDetail = wobj

            sobjReq.Version = New VersionId()
            sobjReq.Version.ServiceId = "clos"
            sobjReq.Version.Major = 2
            sobjReq.Version.Minor = 0
            sobjReq.Version.Intermediate = 0
            sobjReq.Version.MajorSpecified = True
            sobjReq.Version.MinorSpecified = True
            sobjReq.Version.IntermediateSpecified = True

            sobjReq.PickUpCarrier = CarrierCodeType.FXSP
            sobjReq.PickUpCarrierSpecified = True
            'sobjReq.TransactionDetail = tobj
            '            sobjReq.Version = New Version

            Try
                WriteRequest(sobjReq, lookupfolder & "shipping\XML\Req_" & tar)
            Catch ex As Exception
            End Try










            '------------------------------------------------------- NEW CODE-------------------------------------













            Try
                ServicePointManager.SecurityProtocol = DirectCast(192, SecurityProtocolType) Or DirectCast(768, SecurityProtocolType) Or DirectCast(3072, SecurityProtocolType)
            Catch ex As Exception
            End Try

            sobjRes = closeObj.smartPostClose(sobjReq)
            Try
                WriteResponse(sobjRes, lookupfolder & "shipping\XML\Res_" & tar)
            Catch ex As Exception
            End Try
            'sobjres.
            Dim responseMsg As String
            responseMsg = "<SmartPostCloseResponse>" & vbCrLf
            responseMsg = responseMsg & "<Status>" & sobjRes.HighestSeverity.ToString & "</Status>" & vbCrLf
            responseMsg = responseMsg & "</SmartPostCloseResponse>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(responseMsg)
            outputFile.close()

            'MsgBox(sobjRes.HighestSeverity.ToString)

        Catch ex As Exception
            Dim responseMsg As String
            responseMsg = "<SmartPostCloseResponse>" & vbCrLf
            responseMsg = responseMsg & "<Status>" & ex.Message & "</Status>"
            responseMsg = responseMsg & "</SmartPostCloseResponse>"
            Dim fso, outputFile
            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(responseMsg)
            outputFile.close()
        End Try


            Return ""
    End Function
    Public Sub WriteRequest(ByVal request As SmartPostCloseRequest, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(SmartPostCloseRequest))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub
    Public Sub WriteResponse(ByVal request As SmartPostCloseReply, ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(SmartPostCloseReply))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, request)
            writer.Close()
        Catch ex As Exception
        End Try
    End Sub
End Class

