'-------------------------------------------------------------------------------------------------- 
'File : ACTQUICKRATE.cs
' 
'Description : Implements the ACT(AAA COOPER TRANSPORTATION) Carrier  
' 
'History: 
'Created  :  11-08-2010      : K.Tulasi      
'Modified :  25-08-2010      : A.Bindu Priya ,P.Vijay Kumar 
'Modified :  26-08-2010      : A.Bindu Priya ,P.Vijay Kumar 
'Added    :  11-08-2010      : Web References  : ACTQuickRate.
'Added    :  25-08-2010      : Web References  : ACTTracking,ACTImaging. 
'Added    :  26-08-2010      : Functions       : QuickRate,Tracking,Imaging,DownLoadDocument. 
'Copyright (C) 2008 by ProcessWeaver Inc.. All Rights Reserved 
'------------------------------------------------------------------------------------------------------ 
Imports System.Data
Imports System.Configuration
Imports System.Web
Imports System.Web.Security
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports System.Web.UI.WebControls.WebParts
Imports System.Web.UI.HtmlControls
Imports System.Data.OleDb
Imports System.Drawing
'using GenCode128;
Imports System.IO
Imports System.Net
Imports System.Net.Sockets
Imports System.Xml
Imports System.Text

'
Imports ECS_Production.ACTQuickRate


Imports ECS_Production.ACTImaging
Imports ECS_Production.Act_Tracking
Imports ECS_Production.ACT_TrancitTime
Imports System.Drawing.Imaging
Imports System.Web.Services.Protocols
Imports System.Xml.Serialization

' <summary>
' Summary description for PSACT
' </summary>
Public Class ClsAAACooper

    Private constr As [String]
    Private result As String = ""
    Private strResult As String = "", strXml As String = ""
    Public strConnection As String
    Public oledbCon As OleDbConnection
    Public MyXml As System.Xml.XmlDocument
    Public Sub New()
        'strConnection = ConfigurationSettings.AppSettings.[Get]("ConStr")
        strConnection = System.Configuration.ConfigurationManager.AppSettings("ConStr")
        '
        ' TODO: Add constructor logic here
        '
        oledbCon = New OleDbConnection(strConnection)
    End Sub


    '<summary>
    'This method is used to get Tracking Number from ACT Carrier Webservice
    '</summary>
    '<param>Nothing</param>
    '<returns>Tracking Number</returns>
    'public string Tracking()
    '{
    '    try
    '    {

    '        LoggedInUser lLoggedInUser = new LoggedInUser();

    '        lLoggedInUser.token = "2515e5dc-35a1-483a-aed0-fc2428dcb7e9";

    '        TrackingResult lTrackingResult = new TrackingResult();
    '        lTrackingResult.LoggedInUserValue = lLoggedInUser;
    '        //12345678 is pro no
    '        TrackingResponseVO lTrackingResponseVO = lTrackingResult.GetTrackingResult("45882730");
    '    }
    '    catch (Exception ex)
    '    {
    '    }
    '    return "";
    '}
    '<summary>
    'This method is used to get Label from ACT Carrier Webservice in TIF format.
    '</summary>
    '<param>Nothing</param>
    ' <returns>Imaging Label</returns>
    ' 
    Public Function getRateEstimate(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim MyXml As XmlDocument = New XmlDocument
            MyXml.LoadXml(sxml)
            Dim lRateEstimate As New RateEstimate()
            Dim lGetRateEstReq As New RateEstimateRequestVO()
            Dim lGetResponseGetResult As RateEstimateResponseVO = Nothing

            Dim lUserCredentials As New UserCredentialsRateEstimate()
            lUserCredentials.token = MyXml.GetElementsByTagName("TOKEN")(0).InnerText '"2515e5dc-35a1-483a-aed0-fc2428dcb7e9" '"8e3c61c7-9b7c-2d3b-b47f-ed343c4f6577"

            lRateEstimate.UserCredentialsRateEstimateValue = lUserCredentials

            lGetRateEstReq.BillDate = MyXml.GetElementsByTagName("BILLDATE")(0).InnerText '"030409"
            lGetRateEstReq.CODAmount = MyXml.GetElementsByTagName("CODAMOUNT")(0).InnerText '"10.00"

            lGetRateEstReq.DestinationCity = MyXml.GetElementsByTagName("DESTINATIONCITY")(0).InnerText
            lGetRateEstReq.DestinationState = MyXml.GetElementsByTagName("DESTINATIONSTATE")(0).InnerText
            lGetRateEstReq.DestinationZip = MyXml.GetElementsByTagName("DESTINATIONZIP")(0).InnerText
            lGetRateEstReq.DestinCountryCode = MyXml.GetElementsByTagName("DESTINATIONCOUNTRYCODE")(0).InnerText

            lGetRateEstReq.ShipperNumber = MyXml.GetElementsByTagName("SHIPPERNO")(0).InnerText ' "000000001"
            lGetRateEstReq.Discount = MyXml.GetElementsByTagName("DISCOUNT")(0).InnerText '""DISCOUNT
            Try

                lGetRateEstReq.Floor = MyXml.GetElementsByTagName("FLOOR")(0).InnerText '""
            Catch ex As Exception

            End Try

            lGetRateEstReq.OriginCity = MyXml.GetElementsByTagName("ORIGINCITY")(0).InnerText
            lGetRateEstReq.OriginState = MyXml.GetElementsByTagName("ORIGINSTATE")(0).InnerText
            lGetRateEstReq.OriginZip = MyXml.GetElementsByTagName("ORIGINZIP")(0).InnerText
            lGetRateEstReq.OriginCountryCode = MyXml.GetElementsByTagName("ORIGINCOUNTRYCODE")(0).InnerText '"USA"

            lGetRateEstReq.PrePaidCollect = MyXml.GetElementsByTagName("PREEPAIDCOLL")(0).InnerText '"P"
            lGetRateEstReq.SpecificAssc1 = MyXml.GetElementsByTagName("SPECIFICASSC1")(0).InnerText '"CFC"
            lGetRateEstReq.SpecificAssc2 = MyXml.GetElementsByTagName("SPECIFICASSC2")(0).InnerText '"MND"
            lGetRateEstReq.SpecificAssc3 = MyXml.GetElementsByTagName("SPECIFICASSC3")(0).InnerText '"INB"
            lGetRateEstReq.SpecificAssc4 = MyXml.GetElementsByTagName("SPECIFICASSC4")(0).InnerText '"ISP"


            Try


                lGetRateEstReq.DestinAssCode1 = MyXml.GetElementsByTagName("DESTASSCODE1")(0).InnerText ' "CSD"
            Catch ex As Exception

            End Try
            lGetRateEstReq.OriginAssCode1 = MyXml.GetElementsByTagName("ORIGINASSCODE1")(0).InnerText '"CSP"

            lGetRateEstReq.CODFee = MyXml.GetElementsByTagName("CODFEE")(0).InnerText '"P"

            lGetRateEstReq.DestinPickupAct = MyXml.GetElementsByTagName("DESTPICUPACT")(0).InnerText '"False"
            lGetRateEstReq.WhoAmI = MyXml.GetElementsByTagName("WHOAMI")(0).InnerText '"S"
            lGetRateEstReq.FullCoverage = MyXml.GetElementsByTagName("FULLCOVERAGE")(0).InnerText '"1000"

            Dim lGenRateEstimateRequestLines As RateEstimateRequestLine() = New RateEstimateRequestLine(0) {}
            Dim lGenRateEstimateRequestLine As New RateEstimateRequestLine()

            lGenRateEstimateRequestLine.Class = MyXml.GetElementsByTagName("CLASS")(0).InnerText '"60"
            lGenRateEstimateRequestLine.Weight = MyXml.GetElementsByTagName("WEIGHT")(0).InnerText '"10"

            lGenRateEstimateRequestLine.HandlingUnits = MyXml.GetElementsByTagName("HANDLING_UNITS")(0).InnerText ' "23"
            '-------------------------------------------------
            lGenRateEstimateRequestLine.HandlingUnitType = MyXml.GetElementsByTagName("HANDLING_UNITS_TYPE")(0).InnerText '"PALLETS"
            Try


                lGenRateEstimateRequestLine.Accessorial = MyXml.GetElementsByTagName("ACCESSORIAL")(0).InnerText '""
                lGenRateEstimateRequestLine.Description = MyXml.GetElementsByTagName("DESCRIPTION")(0).InnerText '""

                lGenRateEstimateRequestLine.Packages = MyXml.GetElementsByTagName("PACKAGES")(0).InnerText '""
                lGenRateEstimateRequestLine.PackageType = MyXml.GetElementsByTagName("PACKAGE_TYPE")(0).InnerText '""

                lGenRateEstimateRequestLine.Cube = MyXml.GetElementsByTagName("CUBE")(0).InnerText '""
                'lGenRateEstimateRequestLine.CubeUnit = "";
                lGenRateEstimateRequestLine.Length = MyXml.GetElementsByTagName("Length")(0).InnerText '""
                lGenRateEstimateRequestLine.Height = MyXml.GetElementsByTagName("Height")(0).InnerText ' ""
                lGenRateEstimateRequestLine.Width = MyXml.GetElementsByTagName("Width")(0).InnerText '""
            Catch ex As Exception

            End Try
            lGenRateEstimateRequestLines(0) = lGenRateEstimateRequestLine
            lGetRateEstReq.Line = lGenRateEstimateRequestLines
            Try
                Dim filename As String = "C:/Shipping/XML/" & tar
                If File.Exists(filename) Then File.Delete(filename)
                Dim serializer As New XmlSerializer(GetType(RateEstimateRequestVO))
                Dim writer As TextWriter = New StreamWriter(filename)
                serializer.Serialize(writer, lGetRateEstReq)
                writer.Close()
            Catch ex As Exception
            End Try
            lGetResponseGetResult = lRateEstimate.GetRateEstimate(lGetRateEstReq)

            If lGetResponseGetResult.ErrorMessage Is Nothing Then
                Dim totChrgs As String = ""
                Dim trackingno As String() = New String(0) {}
                Dim freight As String() = New String(0) {}
                freight(0) = lGetResponseGetResult.TotalCharges
                trackingno(0) = "45882730"
                'Imaging()
                Dim resmsg As String = "<ACT_RESPONSE>" & vbCrLf
                resmsg = resmsg & "<FREIGHT>" & lGetResponseGetResult.TotalCharges & "</FREIGHT>" & vbCrLf
                resmsg = resmsg & "<QUOTEID>" & lGetResponseGetResult.EstimateNumber & "</QUOTEID>" & vbCrLf
                resmsg = resmsg & "</ACT_RESPONSE>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            Else
                Dim resmsg As String = "<ACT_RESPONSE>" & vbCrLf
                resmsg = resmsg & "<Error>" & lGetResponseGetResult.ErrorMessage.ToString & "</Error>" & vbCrLf
                resmsg = resmsg & "</ACT_RESPONSE>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            End If

            Try

            Catch ex As Exception
                Dim resmsg As String = "<ACT_RESPONSE>" & vbCrLf
                resmsg = resmsg & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
                resmsg = resmsg & "</ACT_RESPONSE>"

                Dim fso, outputFile


                fso = CreateObject("Scripting.FileSystemObject")
                outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
                outputFile.Write(resmsg)
                outputFile.close()
            End Try
        Catch Ex As SoapException


        Catch ex As Exception
            Dim resmsg As String = "<ACT_RESPONSE>" & vbCrLf
            resmsg = resmsg & "<Error>" & ex.Message.ToString() & "</Error>" & vbCrLf
            resmsg = resmsg & "</ACT_RESPONSE>"

            Dim fso, outputFile


            fso = CreateObject("Scripting.FileSystemObject")
            outputFile = fso.CreateTextFile(lookupfolder & "shipping\ecs\response\" & tar, True)
            outputFile.Write(resmsg)
            outputFile.close()
        End Try
        Return ""
    End Function


    'Public Function Imaging() As String
    '    'Try
    '    '    Dim actSearch As New ActDocumentSearch()
    '    '    Dim lActImgSearchServiceRequestVO As New ActImgSearchServiceRequestVO()

    '    '    Dim lUserCredentials As New UserCredentials()
    '    '    lUserCredentials.token = "2515e5dc-35a1-483a-aed0-fc2428dcb7e9"

    '    '    actSearch.UserCredentialsValue = lUserCredentials

    '    '    lActImgSearchServiceRequestVO.ProNo = "45882730"
    '    '    lActImgSearchServiceRequestVO.ImageFormat = "TIF"
    '    '    lActImgSearchServiceRequestVO.ImageType = "Freight Documents"

    '    '    Dim lActImgSearchServiceResponseVO As ActImgSearchServiceResponseVO = actSearch.GetDocument(lActImgSearchServiceRequestVO)
    '    '    'Code for downloading Image on the requested path 

    '    '    DownLoadDocument(lActImgSearchServiceResponseVO)

    '    'Catch Ex As Exception
    '    '    Throw Ex
    '    'End Try
    '    'Return ""
    '    Try
    '        Dim actSearch As New ActDocumentSearch()
    '        Dim lActImgSearchServiceRequestVO As New ActImgSearchServiceRequestVO()

    '        Dim lUserCredentials As New UserCredentials()
    '        lUserCredentials.token = "2515e5dc-35a1-483a-aed0-fc2428dcb7e9"

    '        actSearch.UserCredentialsValue = lUserCredentials

    '        lActImgSearchServiceRequestVO.ProNo = "40009518" '"45882730"
    '        lActImgSearchServiceRequestVO.ImageFormat = "TIF"
    '        lActImgSearchServiceRequestVO.ImageType = "Freight Documents"

    '        Dim lActImgSearchServiceResponseVO As ActImgSearchServiceResponseVO = actSearch.GetDocument(lActImgSearchServiceRequestVO)
    '        'Code for downloading Image on the requested path 

    '        DownLoadDocument(lActImgSearchServiceResponseVO)
    '    Catch Ex As SoapException
    '        Throw Ex
    '    Catch Ex As Exception
    '        Throw Ex
    '    End Try

    'End Function
    'Public Function Tracing() As String

    '    Dim lWsGetTracking As New WsGetTracking()
    '    Dim lGetTrackingRequest As New GetTrackingRequest()
    '    Dim lGetTrackingResponse As GetTrackingResponse

    '    lGetTrackingRequest.token = "8e3c61c7-9b7c-2d3b-b47f-ed343c4f6577"
    '    'Sample Token id
    '    lGetTrackingRequest.ProNo = "12345678"
    '    'Sample PRO#
    '    lGetTrackingResponse = lWsGetTracking.CallWsGetTracking(lGetTrackingRequest)

    'End Function


    'Private Sub DownLoadDocument(lActImgSearchServiceResponseVO As ActImgSearchServiceResponseVO)
    '    Dim wb As New WebClient()
    '    For Each strImagePath As String In lActImgSearchServiceResponseVO.ImageUrl
    '        Dim lTempStringArray As String() = strImagePath.Split("/"c)
    '        Dim lImageFileName As String = lTempStringArray(lTempStringArray.Length - 1)
    '        wb.DownloadFile(strImagePath, lookupfolder & "" & lImageFileName)
    '    Next

    'End Sub

    Private Sub DownLoadDocument(ByVal lActImgSearchServiceResponseVO As ActImgSearchServiceResponseVO)
        Dim wb As New WebClient()
        Try
            For Each strImagePath As String In lActImgSearchServiceResponseVO.ImageUrl
                Dim lTempStringArray As String() = strImagePath.Split("/"c)
                Dim lImageFileName As String = lTempStringArray(lTempStringArray.Length - 1)
                Dim spath As [String]
                Dim spathDest As String = ""
                spath = "{0}\ACT\"
                spathDest = spath
                spath = [String].Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"))
                spathDest = [String].Format(spath, System.Web.HttpContext.Current.Server.MapPath("~"))
                spath = spath & lImageFileName
                'wb.DownloadFile(strImagePath, @lookupfolder & "" + lImageFileName);
                wb.DownloadFile(strImagePath, spath)
                lImageFileName = lImageFileName.ToUpper().Replace(".TIF", "")
                Dim bm As New system.Drawing.Bitmap(2500, 3200)
                bm = DirectCast(system.Drawing.Bitmap.FromFile(spath), system.Drawing.Bitmap)
                ' bm.Save(lImageFileName, ImageFormat.Jpeg);
                'bm.Save(


                bm.Save(spathDest & "\" & lImageFileName & ".JPG", ImageFormat.Jpeg)
            Next
        Catch ex As Exception
        End Try
    End Sub
    Public Function getTransitTime() As String

        Dim objGetTranTime As New wsGetTranTime()
        Dim objGetTranTimeReq As New GetTranTimeRequest()
        Dim objGetTranTimeRes As New GetTranTimeResponse()

        objGetTranTimeReq.TokenID = "805e4b02-2450-46eb-9535-b63bbda64bs41"
        objGetTranTimeReq.Customer = "000012345"

        objGetTranTimeReq.DestinationCity = MyXml.GetElementsByTagName("DESTINATION_CITY")(0).InnerText
        objGetTranTimeReq.DestinationCountry = MyXml.GetElementsByTagName("DESTINATION_COUNTRY_CODE")(0).InnerText
        objGetTranTimeReq.DestinationState = MyXml.GetElementsByTagName("DESTINATION_STATE")(0).InnerText
        objGetTranTimeReq.DestinationZip = MyXml.GetElementsByTagName("DESTINATION_ZIP")(0).InnerText
        objGetTranTimeReq.OriginCity = MyXml.GetElementsByTagName("ORIGIN_CITY")(0).InnerText ' "DOTHAN"
        objGetTranTimeReq.OriginCountry = MyXml.GetElementsByTagName("ORIGIN_COUNTRY_CODE")(0).InnerText
        objGetTranTimeReq.OriginState = MyXml.GetElementsByTagName("ORIGIN_STATE")(0).InnerText
        objGetTranTimeReq.OriginZip = MyXml.GetElementsByTagName("ORIGIN_ZIP")(0).InnerText
        objGetTranTimeReq.ShipDate = MyXml.GetElementsByTagName("SHIP_DATE")(0).InnerText
        Try
            Dim filename As String = "C:/Shipping/XML/ACT_Transit_Request.xml"
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(GetTranTimeRequest))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, objGetTranTimeReq)
            writer.Close()
        Catch ex As Exception
        End Try
        objGetTranTimeRes = objGetTranTime.CallwsGetTranTime(objGetTranTimeReq)
        Try
            Dim filename As String = "C:/Shipping/XML/ACT_Transit_Response.xml"
            If File.Exists(filename) Then File.Delete(filename)
            Dim serializer As New XmlSerializer(GetType(RateEstimateResponseVO))
            Dim writer As TextWriter = New StreamWriter(filename)
            serializer.Serialize(writer, objGetTranTimeRes)
            writer.Close()
        Catch ex As Exception
        End Try
        Return ""
    End Function
End Class