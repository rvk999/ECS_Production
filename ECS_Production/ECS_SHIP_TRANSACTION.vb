Imports System.IO
Imports System.Xml

Public Class ECS_SHIP_TRANSACTION
    Public labelpath As String = ""
    Public htmlpath As String = ""
    Public Function processECSRequest(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            If mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("GLSDE") Then
                Dim obj As New GLSDE_Process
                obj.labelpath = labelpath
                Dim response As String = obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("GLSAPIDE") Then

                Dim Obj As New GLSDEAPI_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("QUIKX") Then

                Dim Obj As New QUIKX_Process
                Dim response = Obj.ProcessShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("TOLLPRIORITY") Then

                Dim Obj As New TOLLPriority_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("TOLL") Then

                Dim Obj As New TOLL_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("DPDUKPARCEL") Then

                Dim Obj As New DPDUKPARCEL_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("DPDUK") Then

                Dim Obj As New DPDUK_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessShipment(sxml, tar)
                Return response

            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("URGENTCOURIER") Then

                Dim Obj As New UrgentCourier_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("COPE") Then

                Dim Obj As New Cope_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("PBTTRANSPORT") Then

                Dim Obj As New PBT_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("DASCHER") Then
                Dim Obj As New Dascher_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("PBTCOURIER") Then

                Dim Obj As New PBT_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("NEWZEALANDCOURIERS") Then

                Dim Obj As New NewZealandCouriers_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("FEDEXRESTAPI") Then
                Dim Obj As New clsFedExRestAPI_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("FEDEXIPDCONFIRMDOCS") Then
                Dim Obj As New FedExOpen_Process
                Obj.labelpath = labelpath
                Dim response = Obj.GetConfirmConsolidationResultsRequest(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("FEDEXIPDOPEN") Then
                Dim Obj As New FedExOpen_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessopenShipment_IPD(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("HAZFEDEXOPEN") Then

                Dim obj As New FedExOpen_Process
                obj.labelpath = labelpath
                Dim response = obj.ProcessHazmatShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("HAZUPSOPEN") Then
                Dim Obj As New UPSHazmatOpen_Process
                Obj.labelpath = labelpath
                Dim response = Obj.prepareUPSRequest(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("USPSEVS") Then

                Dim Obj As New USPSeVS_FreightProcess
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessShipement(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("GOLOGISTICS") Then
                Dim Obj As New GOLogistics_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("PEPTRANSPORT") Then
                Dim Obj As New PEP_Transport_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("VICTAS") Then
                Dim Obj As New Victas_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("FIRSTEXPRESSCOURIERS") Then
                Dim Obj As New FirstExpressCouriers_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("STARTRACK") Then
                Dim Obj As New StarttrackAPI_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("PUROLATORESHIP") Then
                Dim Obj As New PurolatorESHIP_Process
                Obj.labelpath = labelpath
                Dim response = Obj.preparePurolatorRequest(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("LOOMIS") Then
                Dim Obj As New LoomisExpress_Process
                Obj.labelpath = labelpath
                Dim response = Obj.prepareLOOMISRequest(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("CANPAR") Then
                Dim Obj As New Canpar_Process
                Obj.labelpath = labelpath
                Dim response = Obj.prepareCanperRequest(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("CUSTOMLABEL") Then
                Dim Obj As New CustomLabels_Process
                Obj.labelpath = labelpath
                Dim response = Obj.CustomLabels(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("DXTWOMANFREIGHT") Then
                Dim Obj As New DXFREIGHT_TWOMAN_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("DXFREIGHT") Then
                Dim Obj As New DXFREIGHT_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("CUSTOMSPECIFICLABEL") Then
                Dim obj As New CUSTOMSPECIFICLABEL_Process
                obj.labelpath = labelpath
                Dim response = obj.GenerateCustomSpecificLabel(sxml, tar)
                Try
                    Dim obj1 As New JPW_Freight_Process
                    obj1.labelpath = labelpath
                    obj1.JpwGenericlabel(sxml, tar)
                Catch ex As Exception

                End Try
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("DHLGLOBALFORWARDING") Then
                Dim Obj As New DHLGLOBALFORWARDING_PROCESS
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("DSVAPIDK") Then
                Dim Obj As New DSV_APIDK_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("GLSUSA") Then
                Dim Obj As New GLSUSA_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("USPSPB") Then
                Dim Obj As New USPSPBShipment
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("AIT") Then
                Dim Obj As New AIT_PROCESS
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("NEWGISTICS") Then
                Dim Obj As New NewgisticsShipment
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("LINNWORKS") Then
                Dim Obj As New LinnWorksAPI_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("ONTOUR") Then
                Dim Obj As New clsOntour_Process
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("AMAZONSELLERAPI") Then

                Dim obj As New AmazonSellerAPI_Process
                Dim response As String = obj.ProcessShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("CANADAPOST") Then
                Dim response As String = ""
                Try
                    Dim obj As New Canadapost_xCarrierNewProcess
                    If tar.ToUpper.Contains("XCARRIER") Then
                        '  Dim obj As New Canadapost_xCarrierProcess
                        obj.labelpath = labelpath
                        If tar.ToUpper.Contains("RETURN") Then
                            response = obj.prepareReturnCanadapostRequest(sxml, tar)
                        Else
                            response = obj.prepareCanadapostRequest(sxml, tar)
                        End If
                    Else
                        obj.labelpath = labelpath
                        '   response = prepareCanadapostRequest(sxml, tar)
                        response = obj.prepareCanadapostRequest(sxml, tar)
                    End If
                Catch ex As Exception

                End Try
                Return response
            End If

        Catch ex As Exception

        End Try
        Return ""
    End Function
    Public Function processECSLTLRequest(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            If mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("PILOT") Then
                Dim obj As New PILOT_PROCESS
                obj.labelpath = labelpath
                Dim response As String = obj.ProcessShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("XPOCONWAY") Then
                Dim Obj As New ConWayFreight_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessRequest(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("ABF") Then
                Dim Obj As New ABFFreight_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessRequest(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("TRANSPORTATIONINSIGHT") Then
                Dim Obj As New TransportationInsight_Freight
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("PITTOHIO") Then
                Dim Obj As New PITTOHIOFREIGHT_PROCESS
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("DAYANDROSS") Then
                Dim Obj As New DAYANDROSSProcess
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("MAINFREIGHT") Then
                Dim Obj As New MainFreight_PROCESS
                Obj.labelpath = labelpath
                Dim response = Obj.processShipment(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("YRCFREIGHT") Then
                Dim Obj As New YRCFREIGHT_PROCESS
                Obj.labelpath = labelpath
                Dim response = Obj.processRequest(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("FEDEXFREIGHT") Then
                Dim Obj As New FedExFreight
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessOpenAPI_Request(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("USFHOLLAND") Then
                Dim ltlObj As New USFHollandFreight_Process

                ltlObj.labelpath = labelpath
                ltlObj.htmlpath = htmlpath
                Dim response = ltlObj.processUSFHollandShip(sxml, tar)
                Return response

            End If

        Catch ex As Exception

        End Try
        Return ""
    End Function
    Public Function processECSETTRequest(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            If mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("USPSEVS") Then
                Dim obj As New ECSETT_Process
                obj.labelpath = labelpath
                Dim response As String = obj.ProcessUSPSEVS_ETT(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("DSV") Then
                Dim obj As New ECSETT_Process
                obj.labelpath = labelpath
                Dim response As String = obj.ProcessDSVETT(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("DHLGLOBALFORWARDING") Then
                Dim obj As New ECSETT_Process
                obj.labelpath = labelpath
                Dim response As String = obj.ProcessDHLGFETT(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("GLSUSA") Then
                Dim obj As New GLSUSA_Process
                obj.labelpath = labelpath
                Dim response As String = obj.ProcessGLSUSAETT(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("AIT") Then
                Dim obj As New AIT_PROCESS
                obj.labelpath = labelpath
                Dim response As String = obj.ProcessAITETT(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("DPD") Then
                Dim obj As New ECSETT_Process
                obj.labelpath = labelpath
                Dim response As String = obj.ProcessDPDTT(sxml, tar)
                Return response

            End If

        Catch ex As Exception

        End Try
        Return ""
    End Function

    Public Function processECSVOIDRequest(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            If mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("USPSEVS") Then
                Dim obj As New ECSVOID_Process
                Dim res As String = obj.voidUSPSEVS(sxml, tar)
                Return res
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("STARTRACK") Then
                Dim obj As New ECSVOID_Process
                Dim res As String = obj.voidStarTrack(sxml, tar)
                Return res
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("PUROLATORESHIP") Then
                Dim obj As New ECSVOID_Process
                Dim res As String = obj.voidPurolatorEShip(sxml, tar)
                Return res
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("LOOMIS") Then
                Dim obj As New ECSVOID_Process
                Dim res As String = obj.voidLOOMIS(sxml, tar)
                Return res
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("CANPAR") Then
                Dim obj As New ECSVOID_Process
                Dim res As String = obj.voidCanpar(sxml, tar)
                Return res
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("DXFREIGHT") Then
                Dim obj As New DXFREIGHT_Process
                Dim res As String = obj.VoidShipment(sxml, tar)
                Return res
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("GLSUSA") Then
                Dim obj As New GLSUSA_Process
                obj.labelpath = labelpath
                Dim res As String = obj.VOIDShipment(sxml, tar)
                Return res
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("USPSPB") Then
                Dim obj As New ECSVOID_Process
                Dim res As String = obj.voidUSPSPB(sxml, tar)
                Return res
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("NEWGISTICS") Then
                Dim obj As New ECSVOID_Process
                Dim res As String = obj.voidNEWGISTICS(sxml, tar)
                Return res

            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("HAZFEDEXOPEN") Then
                Dim obj As New ECSVOID_Process
                Dim res As String = obj.voidFedEx(sxml, tar)
                Return res
            End If

        Catch ex As Exception

        End Try
        Return ""
    End Function


    Public Function processEODRequest(ByVal sxml As String, ByVal tar As String) As String
        Try
            Dim mxml As New XmlDocument
            mxml.LoadXml(sxml)
            If mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("COPE") Then
                Dim Obj As New Cope_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessCopeEod(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("TOLLPRIORITY") Then

                Dim Obj As New TOLLPriority_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessTollManifest(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("TOLL") Then

                Dim Obj As New TOLL_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessEOD(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("PBTTRANSPORT") Then

                Dim Obj As New PBT_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessPBTEOD(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("PBTCOURIER") Then

                Dim Obj As New PBT_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ProcessPBTEOD(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("NEWZEALANDCOURIERS") Then

                Dim Obj As New NewZealandCouriers_Process
                Obj.labelpath = labelpath
                Dim response = Obj.ManifestNewZealand(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("GOLOGISTICS") Then
                Dim Obj As New GOLogistics_Process
                Obj.labelpath = labelpath
                Dim response = Obj.GOLOGISTICS_EOD(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("PEPTRANSPORT") Then
                Dim Obj As New PEP_Transport_Process
                Obj.labelpath = labelpath
                Dim response = Obj.PEPTRANSPORTMANIFEST(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("VICTAS") Then
                Dim Obj As New Victas_Process
                Obj.labelpath = labelpath
                Dim response = Obj.Victas_EOD(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("STARTRACK") Then
                Dim Obj As New StarttrackAPI_Process
                Obj.labelpath = labelpath
                Dim response = Obj.GetManifestID(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("NEWGISTICS_CONTAINERMANIFEST") Then
                Dim Obj As New NewgisticsShipment
                Obj.labelpath = labelpath
                Dim response = Obj.Newgistics_CONTAINERMANIFEST(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("NEWGISTICS") Then
                Dim Obj As New NewgisticsShipment
                Obj.labelpath = labelpath
                Dim response = Obj.Newgistics_EOD(sxml, tar)
                Return response
            ElseIf mxml.GetElementsByTagName("Carrier")(0).InnerText.ToUpper.StartsWith("CANADAPOST") Then
                Dim Obj As New Canadapost_xCarrierNewProcess
                Obj.labelpath = labelpath
                Dim response = Obj.Manifest_Canadapost(sxml, tar)

                Using sw As New StreamWriter(lookupfolder & "shipping\ecs\response\" & tar, True)
                    sw.Write(response)
                End Using
                Return ""

            End If

        Catch ex As Exception

        End Try
        Return ""
    End Function

End Class
