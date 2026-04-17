Public Class AACARGO_TRACKING
    Public Myxml As New Xml.XmlDocument
    Dim strMod As String = "STG"
    Public Sub ProcessRequest(ByVal sxml As String, ByVal tar As String)
        Myxml.LoadXml(sxml)
        Try
            strMod = Myxml.GetElementsByTagName("Mod")(0).InnerText
        Catch ex As Exception

        End Try
        Dim AACARGOURL As String = "https://services-qa.cargo.qcorpaa.aa.com/HandleGetAirwaybill/V1"
        Dim objaa As New AA_TRACK_SERVICES.AATRACK()
        objaa.lookupfolder = lookupfolder
        Try
            If strMod.Contains("PRD") Then
                AACARGOURL = System.Configuration.ConfigurationManager.AppSettings("AACARGOURL")
            Else
                AACARGOURL = System.Configuration.ConfigurationManager.AppSettings("STAACARGOURL")
            End If
        Catch ex As Exception
            AACARGOURL = "https://services-qa.cargo.qcorpaa.aa.com/HandleGetAirwaybill/V1"
        End Try
        objaa.strURL = AACARGOURL
        Try
            objaa.getTrack(sxml, tar)
        Catch ex As Exception

        End Try

    End Sub
End Class
