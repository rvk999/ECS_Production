Imports System.Xml
Imports System.Xml.Serialization
Imports System.Text
Imports System.IO
Imports System.Net

Public Class TransitCode
    Public orgintransitcode As String
    Public desttransitcode As String
    Public airtransitdays As String
    Public airdepature As String
    Public airarrival As String
    Public grdtransitdays As String
    Public grddepature As String
    Public grdarrival As String
End Class

Public Class UniAircodes
    Public unicode As String
    Public airportcode As String
    Public handlingtime As String
    Public fromzone As String
    Public tozone As String
End Class

Public Class Province
    Public provincecode As String
    Public abbreviation As String
    Public name As String
    Public isocountrycode As String
    Public isocountryname As String
End Class

Public Class ServicePointDescription
    Public sp_prov As String = ""
    Public sp_city As String
    Public sp_servicepoint As String
    Public sp_satdeliv As String
    Public sp_terminal_code As String
    Public sp_9am_deliv_time As String
    Public sp_transit_code As String
    Public sp_pickup_delay As String
    Public sp_delivery_delay As String
    Public sp_beyond_flag As String
    Public sp_rate_zone As String
    Public sp_1030 As String
    Public sp_before_noon_time As String
    Public sp_last_deliv_time As String
    Public sp_arrive_time As String
    Public sp_cond_key As String
    Public pz_from_postal_zone As String
    Public pz_to_postal_zone As String
End Class

Public Class IATA
    Public Country_Id As String
    Public PCL_Prov_Abbr As String
    Public City_Name As String
    Public PCode_Start As String
    Public PCode_End As String
    Public IATA As String
    Public DHL_Country_Code As String
    Public DHL_Country_Name As String
End Class

Public Class BeltCide
    Public StateCode As String
    Public ZipCodeRange As String
    Public BeltCode As String
    Public filler As String
End Class

Public Class DGService
    Public DG_prov As String = ""
    Public DG_city As String
    Public DG_servicepoint As String
    Public DG_satdeliv As String
    Public DG_terminal_code As String
    Public DG_9am_deliv_time As String
    Public DG_transit_code As String
    Public DG_pickup_delay As String
    Public DG_delivery_delay As String
    Public DG_beyond_flag As String
    Public DG_rate_zone As String
    Public DG_1030 As String
    Public DG_before_noon_time As String
    Public DG_last_deliv_time As String
    Public DG_arrive_time As String
    Public DG_cond_key As String
    Public DG_from_postal_zone As String
    Public DG_to_postal_zone As String
End Class

Public Class ClsPurolatorProcess
    Public serviceLevel As String = "GRD"
    Public OrgIATA As String = ""
    Public DestBeltCode As String = ""
    Public DestIATACode As String = ""
    Public SenderRefCode As String = ""
    Public packagecount As String = ""
    Public LiveDate As String = ""
    Public flatfilename As String = ""
    Public DestUnicode As String = ""
    Public DestAirPortCode As String = ""

    Public HRecordID As String = "DOC HEADER"
    Public HSenderID As String = "YYZGLOB"
    Public HAgencyCode As String = "X"
    Public HVersion As String = "003020"
    Public HTransType As String = "204"

    Public BRecordID As String = "BEGIN"
    Public BPayment As String = "PP"
    Public BTransCode As String = "00"
    Public Btype As String = "MF"
    Public BReferenceQual1 As String = "P1"
    Public BReference1 As String = "P2"
    Public BReferenceQual2 As String = "P3"
    Public BReference2 As String = "P4"
    Public BReferenceQual3 As String = "P5"
    Public BReference3 As String = "P6"
    Public BDate As String = "P7"
    Public BTransportMethod As String = "P8"

    Public SRecordID As String = ""
    Public SQualifier As String = ""
    Public SName As String = ""
    Public SAddress1 As String = ""
    Public SAddress2 As String = ""
    Public SCity As String = ""
    Public SState As String = ""
    Public SPostalCode As String = ""
    Public SReferenceNumber As String = ""
    Public SContactName As String = ""
    Public SContactNumber As String = ""
    Public ScontactReference As String = ""
    Public SCountry As String = ""
    Public sprovince As String = ""


    Public RRecordID As String = ""
    Public RQualifier As String = ""
    Public RName As String = ""
    Public RAddress1 As String = ""
    Public RAddress2 As String = ""
    Public RAddress3 As String = ""
    Public RCity As String = ""
    Public RState As String = ""
    Public RPostalCode As String = ""
    Public RReferenceNumber As String = ""
    Public RContactName As String = ""
    Public RContactNumber As String = ""
    Public RcontactReference As String = ""
    Public RCountry As String = ""
    Public RProvince As String = ""
    Public Rattention As String = ""
    Public RDept As String = ""


    Public SHRecordID As String = ""
    Public SHServiceCode As String = ""
    Public SHUnit1 As String = ""
    Public SHUnit2 As String = ""
    Public SHUnit3 As String = ""
    Public SHUnit4 As String = ""
    Public SHUnit5 As String = ""
    Public SHUnit6 As String = ""


    Public DRecordID() As String
    Public DReference() As String
    Public DWeight() As String
    Public DWeightUnits() As String
    Public Dfiller1() As String
    Public DLength() As String
    Public DWidth() As String
    Public DHeight() As String
    Public DMeasurementUnit() As String
    Public Dfiller2() As String
    Public DLineNumber() As String
    Public DPodStatus() As String
    Public WayBillNumber() As String
    Public DHeavyWeight() As String


    Public SMRecordID As String = ""
    Public SMWeight As String = ""
    Public SMQuantity As String = ""
    Public SMWeightUnit As String = ""
    Public SMvalue As String = ""


    Public ShipType As String = ""
    Public DelivaryType As String = ""
    Public PaymentType As String = ""
    Public shipdate As String = ""
    Public splService As String = ""
    Public dangerGoods As String = ""
    Public HeavyWeight As String = ""
    Public SerDirDate As String = ""
    Public flag As Integer = 0
    Public errormsg As String = ""
    Public ExpChkPIN As String = ""
    Public iPinNo As Integer = 0
    Public Function setHeadervalues()
        Me.HRecordID = Me.adjustValuesWithLength(HRecordID, 10)
        Me.HSenderID = Me.adjustValuesWithLength(HSenderID, 15)
        Me.HAgencyCode = Me.adjustValuesWithLength(HAgencyCode, 2)
        Me.HVersion = Me.adjustValuesWithLength(HVersion, 15)
        Me.HTransType = Me.adjustValuesWithLength(HTransType, 3)
        Return ""
    End Function


    Public Function setBeginValues()
        Me.BRecordID = Me.adjustValuesWithLength(BRecordID, 10)
        Me.BPayment = Me.adjustValuesWithLength(BPayment, 2)
        Me.BTransCode = Me.adjustValuesWithLength(BTransCode, 2)
        Me.Btype = Me.adjustValuesWithLength(Btype, 2)
        Me.BReferenceQual1 = Me.adjustValuesWithLength(BReferenceQual1, 2)
        Me.BReference1 = Me.adjustValuesWithLength(BReference1, 12)
        Me.BReferenceQual2 = Me.adjustValuesWithLength(BReferenceQual2, 2)
        Me.BReference2 = Me.adjustValuesWithLength(BReference2, 12)
        Me.BReferenceQual3 = Me.adjustValuesWithLength(BReferenceQual3, 2)
        Me.BReference3 = Me.adjustValuesWithLength(BReference3, 12)
        Me.BDate = Me.adjustValuesWithLength(BDate, 6)

        '---------------------------------------------------------------------------------------'
        'CHECKING AIR OR GROUND SERVICE AVILABILITY WITH SERVICE POINT.    CREATED : 25-03-2009.'
        '---------------------------------------------------------------------------------------'

        Try
            'Dim OBJ As ServicePointDescription = Nothing

            'OBJ = getServicePointTrasitCode(Me.RState)
            'If OBJ Is Nothing Then
            '    MsgBox("Invalid Origin!")
            'Else
            '    Dim tobj As TransitCode = Nothing
            '    tobj = gettransitcode(OBJ.sp_transit_code)
            '    If tobj Is Nothing Then
            '        Me.BTransportMethod = "MP"
            '        Me.serviceLevel = "GRD"

            '    Else
            '        If Val(tobj.grdtransitdays) > 0 Then
            '            Me.BTransportMethod = "MP"
            '            Me.serviceLevel = "GRD"
            '        ElseIf Val(tobj.airtransitdays) > 0 Then
            '            Me.BTransportMethod = "A"
            '            If Me.SCountry <> Me.RCountry Then
            '                Me.serviceLevel = "DOX"
            '            Else
            '                Me.serviceLevel = "DOX"
            '            End If

            '        Else
            '            Me.BTransportMethod = "MP"
            '            Me.serviceLevel = "GRD"
            '        End If
            '    End If

            'End If

        Catch ex As Exception

        End Try


        '--------------------------------------------------------------------------------------------'
        'CHECKING AVILABLE SERVICE COMPLETED.                                                        '
        '--------------------------------------------------------------------------------------------'


        Me.BTransportMethod = Me.adjustValuesWithLength(BTransportMethod, 2)
        Return ""
    End Function

    Public Function setReceiverValues()
        Me.RRecordID = Me.adjustValuesWithLength(RRecordID, 10)
        Me.RQualifier = Me.adjustValuesWithLength(RQualifier, 2)
        Me.RName = Me.adjustValuesWithLength(RName, 30)
        Me.RAddress1 = Me.adjustValuesWithLength(RAddress1, 30)
        Me.RAddress2 = Me.adjustValuesWithLength(RAddress2, 30)
        Me.RCity = Me.adjustValuesWithLength(RCity, 19)
        Me.RState = Me.adjustValuesWithLength(RState, 2)
        Me.RPostalCode = Me.adjustValuesWithLength(RPostalCode, 6)
        Me.RReferenceNumber = Me.adjustValuesWithLength(RReferenceNumber, 30)
        Me.RContactName = Me.adjustValuesWithLength(RContactName, 25)
        Me.RContactNumber = Me.adjustValuesWithLength(RContactNumber, 20)
        Me.RcontactReference = Me.adjustValuesWithLength(RcontactReference, 15)
        Return ""
    End Function

    Public Function setShipperValues()
        Me.SRecordID = Me.adjustValuesWithLength(SRecordID, 10)
        Me.SQualifier = Me.adjustValuesWithLength(SQualifier, 2)
        Me.SName = Me.adjustValuesWithLength(SName, 30)
        Me.SAddress1 = Me.adjustValuesWithLength(SAddress1, 30)
        Me.SAddress2 = Me.adjustValuesWithLength(SAddress2, 30)
        Me.SCity = Me.adjustValuesWithLength(SCity, 19)
        Me.SState = Me.adjustValuesWithLength(SState, 2)
        Me.SPostalCode = Me.adjustValuesWithLength(SPostalCode, 6)
        Me.SReferenceNumber = Me.adjustValuesWithLength(SReferenceNumber, 30)
        Me.SContactName = Me.adjustValuesWithLength(SContactName, 25)
        Me.SContactNumber = Me.adjustValuesWithLength(SContactNumber, 20)
        Me.ScontactReference = Me.adjustValuesWithLength(ScontactReference, 15)
        Return ""
    End Function

    Public Function setServiceValues()
        Me.SHRecordID = Me.adjustValuesWithLength(SHRecordID, 10)
        Me.SHServiceCode = Me.adjustValuesWithLength(SHServiceCode, 2)
        Me.SHUnit1 = Me.adjustValuesWithLength(SHUnit1, 3)
        Me.SHUnit2 = Me.adjustValuesWithLength(SHUnit2, 3)
        Me.SHUnit3 = Me.adjustValuesWithLength(SHUnit3, 3)
        Me.SHUnit4 = Me.adjustValuesWithLength(SHUnit4, 3)
        Me.SHUnit5 = Me.adjustValuesWithLength(SHUnit5, 3)
        Me.SHUnit6 = Me.adjustValuesWithLength(SHUnit6, 3)
        Return ""
    End Function

    Public Function serDetailvalues(ByVal count As Integer)
        For i As Integer = 0 To count - 1
            Me.DRecordID(i) = Me.adjustValuesWithLength(DRecordID(i), 10)
            Dim sLength As Integer = 6 - DWeight(i).Length
            Me.DReference(i) = Me.adjustValuesWithLength(DReference(i), 12 + sLength)
            Me.DWeight(i) = Me.adjustValuesWithLength(DWeight(i), DWeight(i).Length)
            Me.DWeightUnits(i) = Me.adjustValuesWithLength(DWeightUnits(i), 1)
            Dim len As Integer = 4 - DLength(i).Length
            Me.Dfiller1(i) = Me.adjustValuesWithLength(Dfiller1(i), 6 + len)
            Dim wlen As Integer = 4 - DWidth(i).Length
            Me.DLength(i) = Me.adjustValuesWithLength(DLength(i), DLength(i).Length + wlen)
            Dim hlen As Integer = 4 - DHeight(i).Length
            Me.DWidth(i) = Me.adjustValuesWithLength(DWidth(i), DWidth(i).Length + hlen)
            Me.DHeight(i) = Me.adjustValuesWithLength(DHeight(i), DHeight(i).Length)
            Me.DMeasurementUnit(i) = Me.adjustValuesWithLength(DMeasurementUnit(i), 1)
            Dim plen As Integer = 6 - DLineNumber(i).Length
            Me.Dfiller2(i) = Me.adjustValuesWithLength(Dfiller2(i), 1 + plen)
            Me.DLineNumber(i) = Me.adjustValuesWithLength(DLineNumber(i), DLineNumber(i).Length)
            Me.DPodStatus(i) = Me.adjustValuesWithLength(DPodStatus(i), 2)
        Next


        Return ""
    End Function

    Public Function setSummaryValues()
        Dim twlen As Integer = 8 - SMWeight.Length
        Me.SMRecordID = Me.adjustValuesWithLength(SMRecordID, 10 + twlen)
        Dim qlen As Integer = 4 - SMQuantity.Length
        Me.SMWeight = Me.adjustValuesWithLength(SMWeight, SMWeight.Length + qlen)
        Me.SMQuantity = Me.adjustValuesWithLength(SMQuantity, SMQuantity.Length)
        Me.SMWeightUnit = Me.adjustValuesWithLength(SMWeightUnit, 1)
        Me.SMvalue = Me.adjustValuesWithLength(SMvalue, 8)
        Return ""


    End Function

    '----------------------------------------------------------------------------------------------------------------------'
    'FUNCTION  : adjustValuesWithLength(PROPERTY , LENGTH)                      DATE: 21-MARCH-2008    AUTHOR: K.VENKAT    '
    '                                                                                                                      '
    'DESCRIPTION:  ADJUSTS PROPERTY VALUESWITH VALIDLENGTH                                                                 '
    '                                                                                                                      '
    '----------------------------------------------------------------------------------------------------------------------'
    Public Function adjustValuesWithLength(ByVal value As String, ByVal length As Integer) As String
        Dim validValue As String = ""
        Dim valuelength As Integer = value.Length
        If valuelength > length Then
            validValue = value.Substring(0, length)
        ElseIf valuelength = length Then
            validValue = value
        ElseIf valuelength < length Then
            validValue = value & Me.assignValues(length - valuelength)
        End If
        Return validValue
    End Function


    '----------------------------------------------------------------------------------------------------------------------'
    'FUNCTION  : assignValues(LENGTH)                                           DATE: 21-MARCH-2008    AUTHOR: K.VENKAT    '
    '                                                                                                                      '
    'DESCRIPTION:  PREPARE  VALID LENGTH NULL VALUE AND RETURN BACK.                                                       '
    '                                                                                                                      '
    '----------------------------------------------------------------------------------------------------------------------'
    Public Function assignValues(ByVal length As Integer) As String
        Dim value As String = ""
        For i As Integer = 0 To length - 1
            value = value & " "
        Next
        Return value
    End Function

    Public Function CreateFlatFile(ByVal strfile As String)
        Try
            Dim MyXML As New System.Xml.XmlDocument
            MyXML.LoadXml(strfile)
            Me.HRecordID = MyXML.GetElementsByTagName("DocRecordID")(0).InnerText
            Me.HSenderID = MyXML.GetElementsByTagName("DocSenderID")(0).InnerText
            Me.HAgencyCode = MyXML.GetElementsByTagName("DocAgencyCode")(0).InnerText
            Me.HVersion = MyXML.GetElementsByTagName("DocVersion")(0).InnerText
            Me.HTransType = MyXML.GetElementsByTagName("DocTransType")(0).InnerText


            Me.BRecordID = MyXML.GetElementsByTagName("BeginRecordID")(0).InnerText
            Me.BPayment = MyXML.GetElementsByTagName("BeginPayment")(0).InnerText
            Me.BTransCode = MyXML.GetElementsByTagName("BeginTransCode")(0).InnerText
            Me.Btype = MyXML.GetElementsByTagName("BeginType")(0).InnerText
            Me.BReferenceQual1 = MyXML.GetElementsByTagName("BeginReferenceQual")(0).InnerText
            Me.BReference1 = MyXML.GetElementsByTagName("BeginReference")(0).InnerText
            Me.BReferenceQual2 = MyXML.GetElementsByTagName("BeginReferenceQual2")(0).InnerText
            Me.BReference2 = MyXML.GetElementsByTagName("BeginReference2")(0).InnerText
            Me.BReferenceQual3 = MyXML.GetElementsByTagName("BeginReferenceQual3")(0).InnerText
            Me.BReference3 = MyXML.GetElementsByTagName("BeginReference3")(0).InnerText
            Me.BDate = MyXML.GetElementsByTagName("BeginDate")(0).InnerText
            Me.BTransportMethod = MyXML.GetElementsByTagName("BeginTransportMethod")(0).InnerText

            Me.SRecordID = MyXML.GetElementsByTagName("ShipperRecordID")(0).InnerText
            Me.SQualifier = MyXML.GetElementsByTagName("ShipperQualifier")(0).InnerText
            Me.SName = MyXML.GetElementsByTagName("ShipperName")(0).InnerText
            Me.SAddress1 = MyXML.GetElementsByTagName("ShipperAddress1")(0).InnerText
            Me.SAddress2 = MyXML.GetElementsByTagName("ShipperAddress2")(0).InnerText
            Me.SCity = MyXML.GetElementsByTagName("ShipperCity")(0).InnerText
            Me.SState = MyXML.GetElementsByTagName("ShipperProvince")(0).InnerText
            Me.SPostalCode = MyXML.GetElementsByTagName("ShipperPostalCode")(0).InnerText
            Me.SReferenceNumber = MyXML.GetElementsByTagName("ShipperReferenceNumber")(0).InnerText
            Me.SContactName = MyXML.GetElementsByTagName("ShipperContactName")(0).InnerText
            Me.SContactNumber = MyXML.GetElementsByTagName("ShipperContactNumber")(0).InnerText
            Me.ScontactReference = MyXML.GetElementsByTagName("ShipperContactReference")(0).InnerText
            Me.SCountry = MyXML.GetElementsByTagName("ShipperCountry")(0).InnerText
            Me.sprovince = MyXML.GetElementsByTagName("ShipperProvince")(0).InnerText


            Me.RRecordID = MyXML.GetElementsByTagName("ReceiverRecordID")(0).InnerText
            Me.RQualifier = MyXML.GetElementsByTagName("ReceiverQualifier")(0).InnerText
            Me.RName = MyXML.GetElementsByTagName("ReceiverName")(0).InnerText
            Me.RAddress1 = MyXML.GetElementsByTagName("ReceiverAddress1")(0).InnerText
            Me.RAddress2 = MyXML.GetElementsByTagName("ReceiverAddress2")(0).InnerText
            Me.RCity = MyXML.GetElementsByTagName("ReceiverCity")(0).InnerText
            Me.RState = MyXML.GetElementsByTagName("ReceiverProvince")(0).InnerText
            Me.RPostalCode = MyXML.GetElementsByTagName("ReceiverPostalCode")(0).InnerText
            Me.RReferenceNumber = MyXML.GetElementsByTagName("ReceiverReferenceNumber")(0).InnerText
            Me.RContactName = MyXML.GetElementsByTagName("ReceiverContactName")(0).InnerText
            Me.RContactNumber = MyXML.GetElementsByTagName("ShipperContactNumber")(0).InnerText
            Me.RcontactReference = MyXML.GetElementsByTagName("ReceiverContactReference")(0).InnerText
            Me.RCountry = MyXML.GetElementsByTagName("ReceiverCountry")(0).InnerText
            Me.RProvince = MyXML.GetElementsByTagName("ReceiverProvince")(0).InnerText
            'Me.Rattention = MyXML.GetElementsByTagName("ReceiverAttendtion")(0).InnerText
            Me.RDept = MyXML.GetElementsByTagName("ReceiverDept")(0).InnerText
            Me.RAddress3 = MyXML.GetElementsByTagName("ReceiverAddress3")(0).InnerText



            Me.DelivaryType = MyXML.GetElementsByTagName("DeliveryType")(0).InnerText
            Me.PaymentType = MyXML.GetElementsByTagName("PaymentType")(0).InnerText
            Me.shipdate = MyXML.GetElementsByTagName("ShipDate")(0).InnerText
            Me.splService = MyXML.GetElementsByTagName("SpecialService")(0).InnerText
            Me.dangerGoods = MyXML.GetElementsByTagName("DangerousGoods")(0).InnerText
            'Me.HeavyWeight = MyXML.GetElementsByTagName("HeavyWeight")(0).InnerText
            Me.SerDirDate = MyXML.GetElementsByTagName("ServiceDirDate")(0).InnerText

            Me.SHRecordID = MyXML.GetElementsByTagName("ServiceRecordID")(0).InnerText
            Me.SHServiceCode = MyXML.GetElementsByTagName("ServiceServiceCode")(0).InnerText
            Me.SHUnit1 = MyXML.GetElementsByTagName("ServiceSpecialHandling1")(0).InnerText
            Me.SHUnit2 = MyXML.GetElementsByTagName("ServiceSpecialHandling2")(0).InnerText
            Me.SHUnit3 = MyXML.GetElementsByTagName("ServiceSpecialHandling3")(0).InnerText
            Me.SHUnit4 = MyXML.GetElementsByTagName("ServiceSpecialHandling4")(0).InnerText
            Me.SHUnit5 = MyXML.GetElementsByTagName("ServiceSpecialHandling5")(0).InnerText
            Me.SHUnit6 = MyXML.GetElementsByTagName("ServiceSpecialHandling6")(0).InnerText

            Me.serviceLevel = MyXML.GetElementsByTagName("ServiceLevel")(0).InnerText

            ''**********************VALIDATION FOR SHIPMENT*******************************

            ''3.2.1 Checking the Postal Code Format for Canadian Country 
            If SCountry.Trim = "CA" Or RCountry.Trim = "CA" Then
                If CheckCAPostalCodeFormat(SPostalCode) = False Then
                    flag = 1
                    errormsg = "Illegal postal code format"
                    Return ""
                End If
                If CheckCAPostalCodeFormat(RPostalCode) = False Then
                    flag = 1
                    errormsg = "Illegal postal code format"
                    Return ""
                End If
            End If

            ''3.2.2 Candian Province and Postal Code validation
            Dim UnitFromServiceObj As ServicePointDescription = Nothing
            Dim UnitToServiceObj As ServicePointDescription = Nothing
            Try
                UnitFromServiceObj = CheckCAFromProvAndZIP(SCity, sprovince, SPostalCode)
                If UnitFromServiceObj Is Nothing Then
                    flag = 1
                    errormsg = "No service to this postal code"
                    Return ""
                End If
                UnitToServiceObj = CheckCAToProvAndZIP(RCity, RProvince, RPostalCode)
                If UnitToServiceObj Is Nothing Then
                    flag = 1
                    errormsg = "No service to this postal code"
                    Return ""
                End If
                
            Catch ex As Exception
            End Try

            ''3.2.3 Validating Canadian Domestic Origin and Destination Service Points
            '            Dim UnitserviceObj As ServicePointDescription = Nothing
            Try
                If UnitToServiceObj IsNot Nothing Then
                    If UnitToServiceObj.sp_prov.Trim = Me.RProvince.Trim Then
                        If UnitToServiceObj.sp_servicepoint.Trim = "B" Then
                            Dim objSPAIRGD As TransitCode = Nothing
                            ''Determine the Ground and AIR Service Availablity
                            objSPAIRGD = getAndCheckTransitCode(UnitFromServiceObj.sp_transit_code, UnitToServiceObj.sp_transit_code)
                            If objSPAIRGD Is Nothing Then
                                flag = 1
                                errormsg = "Air/Ground service are not available for this destination"
                                Return ""
                            End If
                            ''Determine the Ground Service Availablity
                            If Me.serviceLevel = "GROUND" Then
                                If Val(objSPAIRGD.grdtransitdays) <= 0 Then
                                    flag = 1
                                    errormsg = "Ground service is not available for this destination"
                                    Return ""
                                End If
                            End If
                            ''Determine the AIR Service Availablity
                            If Me.serviceLevel <> "GROUND" Then
                                If Val(objSPAIRGD.airtransitdays) <= 0 Then
                                    flag = 1
                                    errormsg = "AIR service is not available for this destination"
                                    Return ""
                                End If
                            End If

                            '' Determine the special Service by Ground

                            If splService <> "" And Me.serviceLevel = "GROUND" Then
                                If Val(objSPAIRGD.grdtransitdays) = 1 Then 'Ground Service is available with fastest (Overnight)
                                    Try
                                        If splService = "9AM" Then
                                            If Val(UnitToServiceObj.sp_9am_deliv_time) <= 0 Then
                                                flag = 1
                                                errormsg = "Ground Service is not offer any Premium Services to the destination Point"
                                                Return ""
                                            End If
                                        End If
                                        If splService = "10.30AM" Then
                                            If Val(UnitToServiceObj.sp_1030) <= 0 Then
                                                flag = 1
                                                errormsg = "Ground Service is not offer for 10:30AM Premium Service"
                                                Return ""
                                            End If
                                        End If
                                        If splService.ToUpper = "SATURDAY" Then
                                            Dim strDay As String = Format(CDate(Me.shipdate), "dddd").ToUpper
                                            If strDay.Contains("FRIDDAY") Then
                                                If UnitToServiceObj.sp_satdeliv.Trim = "N" Or ((UnitFromServiceObj.sp_prov.Trim = UnitToServiceObj.sp_prov.Trim) And UnitToServiceObj.sp_satdeliv.Trim = "P") Then
                                                Else
                                                    flag = 1
                                                    errormsg = "Ground Service is not offer Friday - Saturday Services to the destination Point"
                                                    Return ""
                                                End If
                                            ElseIf strDay.Contains("SATURDAY") Then
                                                If (UnitToServiceObj.sp_satdeliv.Trim = "N" And UnitFromServiceObj.sp_satdeliv.Trim = "N") Or ((UnitToServiceObj.sp_prov.Trim = UnitFromServiceObj.sp_prov.Trim) And (UnitToServiceObj.sp_satdeliv.Trim = "N" Or UnitToServiceObj.sp_satdeliv.Trim = "P") And (UnitFromServiceObj.sp_satdeliv.Trim = "N" Or UnitFromServiceObj.sp_satdeliv.Trim = "P")) Then

                                                Else
                                                    flag = 1
                                                    errormsg = "Ground Service is not offer Saturday - Moday  Services to the destination Point"
                                                    Return ""
                                                End If
                                            End If
                                        End If
                                        'If splService.ToUpper = "SATURDAY" Then
                                        '    If UnitToServiceObj.sp_satdeliv.Trim <> "N" Or UnitToServiceObj.sp_satdeliv.Trim <> "P" Then
                                        '        flag = 1
                                        '        errormsg = "Ground Service is not offer for Saturday Premium Service"
                                        '        Return ""
                                        '    End If
                                        'End If

                                    Catch ex As Exception
                                    End Try
                                Else
                                    flag = 1
                                    errormsg = "GROUND is not offer for Premium Services to the destination Point"
                                    Return ""
                                End If
                            End If

                            If splService <> "" And Me.serviceLevel <> "GROUND" Then
                                If Val(objSPAIRGD.airtransitdays) = 1 Then 'Ground Service is available with fastest (Overnight)
                                    Try
                                        If splService = "9AM" Then
                                            If Val(UnitToServiceObj.sp_9am_deliv_time) <= 0 Then
                                                flag = 1
                                                errormsg = "AIR Service is not offer any Premium Services to the destination Point"
                                                Return ""
                                            End If
                                        End If
                                        If splService = "10.30AM" Then
                                            If Val(UnitToServiceObj.sp_1030) <= 0 Then
                                                flag = 1
                                                errormsg = "AIR Service is not offer for 10:30AM Premium Service"
                                                Return ""
                                            End If
                                        End If

                                        If splService.ToUpper = "SATURDAY" Then
                                            Dim strDay As String = Format(CDate(Me.shipdate), "dddd").ToUpper
                                            If strDay.Contains("FRIDAY") Then
                                                If UnitToServiceObj.sp_satdeliv.Trim = "N" Or ((UnitFromServiceObj.sp_prov.Trim = UnitToServiceObj.sp_prov.Trim) And UnitToServiceObj.sp_satdeliv.Trim = "P") Then
                                                Else
                                                    flag = 1
                                                    errormsg = "AIR Service is not offer Friday - Saturday Services to the destination Point"
                                                    Return ""
                                                End If
                                            ElseIf strDay.Contains("SATURDAY") Then
                                                If (UnitToServiceObj.sp_satdeliv.Trim = "N" And UnitFromServiceObj.sp_satdeliv.Trim = "N") Or ((UnitToServiceObj.sp_prov.Trim = UnitFromServiceObj.sp_prov.Trim) And (UnitToServiceObj.sp_satdeliv.Trim = "N" Or UnitToServiceObj.sp_satdeliv.Trim = "P") And (UnitFromServiceObj.sp_satdeliv.Trim = "N" Or UnitFromServiceObj.sp_satdeliv.Trim = "P")) Then

                                                Else
                                                    flag = 1
                                                    errormsg = "AIR Service is not offer Saturday - Moday  Services to the destination Point"
                                                    Return ""
                                                End If
                                            End If
                                        End If

                                        'If splService.ToUpper = "SATURDAY" Then
                                        '    If UnitToServiceObj.sp_satdeliv.Trim <> "N" Or UnitToServiceObj.sp_satdeliv.Trim <> "P" Then
                                        '        flag = 1
                                        '        errormsg = "AIR Service is not offer for Saturday Premium Service"
                                        '        Return ""
                                        '    End If
                                        'End If

                                    Catch ex As Exception
                                    End Try
                                Else
                                    flag = 1
                                    errormsg = "AIR is not offer for Premium Services to the destination Point"
                                    Return ""
                                End If
                            End If

                            '' Checking the UniCode / AIRCode Availablity
                            Try
                                Dim objUniAirCodes As UniAircodes = Nothing
                                objUniAirCodes = getUnicodeAndAircode(Me.RPostalCode)
                                If Me.serviceLevel = "GROUND" Then
                                    If objUniAirCodes.unicode = Nothing Then
                                        flag = 1
                                        errormsg = "Postal Code not found _ Shipment Rejected"
                                        Return ""
                                    Else
                                        Me.DestUnicode = objUniAirCodes.unicode.Trim
                                    End If

                                Else
                                    If objUniAirCodes.unicode = Nothing And objUniAirCodes.airportcode = Nothing Then
                                        flag = 1
                                        errormsg = "Postal Code not found _ Shipment Rejected"
                                        Return ""
                                    Else
                                        Me.DestUnicode = objUniAirCodes.unicode.Trim
                                        Me.DestAirPortCode = objUniAirCodes.airportcode.Trim
                                    End If
                                End If
                            Catch ex As Exception
                            End Try
                            ''Determine the Pickup Delay Status
                            If Val(UnitFromServiceObj.sp_pickup_delay.Trim) >= 99 Then
                                flag = 1
                                errormsg = "Pickup is not available to this destination"
                                Return ""
                            End If
                            ''Determine the Delivery Delay time status
                            If Val(UnitToServiceObj.sp_delivery_delay.Trim) >= 99 Then
                                flag = 1
                                errormsg = "Delivery is not available to this destination"
                                Return ""
                            End If

                            ''Validating Danger Goods Servicess for given Postal code
                            Try
                                'If UnitserviceObj.sp_servicepoint = "B" And Me.dangerGoods <> "" And Me.serviceLevel <> "GROUND" Then
                                If Val(UnitToServiceObj.sp_beyond_flag.Trim.Substring(0, 3)) > 0 And Me.dangerGoods <> "" Then
                                    flag = 1
                                    errormsg = "Destination is a Beyond point you not ship with Dangerous Goods Service"
                                    Return ""
                                End If
                                If Val(UnitToServiceObj.sp_beyond_flag.Trim.Substring(0, 3)) > 0 And Me.dangerGoods <> "" Then
                                    Dim objDGService As DGService = Nothing
                                    objDGService = getDGServiceValid(RPostalCode, UnitToServiceObj.sp_transit_code.Trim, RProvince, RCity)
                                    If objDGService.DG_transit_code.Trim = UnitToServiceObj.sp_transit_code.Trim Then
                                        flag = 1
                                        errormsg = "This shipment must be Fully Regulated to be used DG Services to this destination"
                                        Return ""
                                    End If
                                End If

                            Catch ex As Exception
                            End Try

                        End If
                    Else
                        flag = 1
                        errormsg = "Province code is incorrect or postal code does not belong to the province code"
                        Return ""
                    End If
                Else
                    flag = 1
                    errormsg = "Postal code is incorrect or Purolator does not service this origin"
                    Return ""
                End If

            Catch ex As Exception
            End Try

            Me.ShipType = MyXML.GetElementsByTagName("ShipmentType")(0).InnerText

            If Me.ShipType = "EXPCHQ" And Me.splService <> "" Then
                flag = 1
                errormsg = "Express Cheque services Not combine with any Premium services"
                Return ""
            End If

            Me.ExpChkPIN = MyXML.GetElementsByTagName("EXPCHQPIN")(0).InnerText
            'DETAIL

            Dim rnodelist As System.Xml.XmlNodeList = MyXML.GetElementsByTagName("DETAIL")
            Dim count As Integer = rnodelist.Count

            ReDim Preserve Me.DRecordID(rnodelist.Count - 1)
            ReDim Preserve Me.DReference(rnodelist.Count - 1)
            ReDim Preserve Me.DWeight(rnodelist.Count - 1)
            ReDim Preserve Me.DWeightUnits(rnodelist.Count - 1)
            ReDim Preserve Me.Dfiller1(rnodelist.Count - 1)
            ReDim Preserve Me.DLength(rnodelist.Count - 1)
            ReDim Preserve Me.DWidth(rnodelist.Count - 1)
            ReDim Preserve Me.DHeight(rnodelist.Count - 1)
            ReDim Preserve Me.DMeasurementUnit(rnodelist.Count - 1)
            ReDim Preserve Me.Dfiller2(rnodelist.Count - 1)
            ReDim Preserve Me.DLineNumber(rnodelist.Count - 1)
            ReDim Preserve Me.DPodStatus(rnodelist.Count - 1)
            ReDim Preserve Me.WayBillNumber(rnodelist.Count - 1)
            ReDim Preserve Me.DHeavyWeight(rnodelist.Count - 1)

            Me.packagecount = count
           
            For i As Integer = 0 To rnodelist.Count - 1
                Me.DRecordID(i) = MyXML.GetElementsByTagName("RecordID")(i).InnerText
                'Me.DReference(i) = MyXML.GetElementsByTagName("Reference")(i).InnerText
                Me.DWeight(i) = MyXML.GetElementsByTagName("Weight")(i).InnerText

                If Val(Me.DWeight(i)) > 150 Then
                    flag = 1
                    'MsgBox("Please contact Purolator to arrange for Heavy Weight Service")
                    errormsg = "Please contact Purolator to arrange for Heavy Weight Service"
                    Return ""
                End If

                If Val(UnitToServiceObj.sp_beyond_flag.Trim.Substring(0, 3)) > 0 Then
                    If Val(Me.DWeight(i)) > 70 Then
                        flag = 1
                        'MsgBox("Please contact Purolator to arrange for Heavy Weight Service")
                        errormsg = "Beyond point Service does not allowed more than 70 weight per piece !"
                        Return ""
                    End If
                End If

                Me.DWeightUnits(i) = MyXML.GetElementsByTagName("WeightUnit")(i).InnerText
                Me.Dfiller1(i) = MyXML.GetElementsByTagName("Filler")(i).InnerText
                Me.DLength(i) = MyXML.GetElementsByTagName("Length")(i).InnerText
                Me.DWidth(i) = MyXML.GetElementsByTagName("Width")(i).InnerText
                Me.DHeight(i) = MyXML.GetElementsByTagName("Height")(i).InnerText
                Me.DMeasurementUnit(i) = MyXML.GetElementsByTagName("MeasurementUnit")(i).InnerText
                Me.Dfiller2(i) = MyXML.GetElementsByTagName("Filler")(i).InnerText
                Me.DLineNumber(i) = MyXML.GetElementsByTagName("LineNumber")(i).InnerText
                Me.DPodStatus(i) = MyXML.GetElementsByTagName("PODStatus")(i).InnerText
                Me.DHeavyWeight(i) = MyXML.GetElementsByTagName("HeavyWeight")(i).InnerText

                If SCountry = "CA" And RCountry = "CA" Then
                    Dim shippin As String = getpin()
                    Dim strpinnum As String = getBarcodeNumber(Me.RPostalCode, shippin, Me.serviceLevel, Me.splService, Me.ShipType, Me.DelivaryType, Me.dangerGoods, Me.HeavyWeight)
                    Me.WayBillNumber(i) = strpinnum  '"VVV00000000" + (i + 1).ToString
                    Me.DReference(i) = shippin
                Else
                    Me.WayBillNumber(i) = "80000003" + (i + 1).ToString
                    Me.DReference(i) = "80000003" + (i + 1).ToString
                End If
                Threading.Thread.Sleep(1000)
            Next

            Try
                Me.LiveDate = getLiveDate()
            Catch ex As Exception

            End Try

            Me.SMRecordID = MyXML.GetElementsByTagName("SummaryRecordID")(0).InnerText
            Me.SMWeight = MyXML.GetElementsByTagName("SummaryWeight")(0).InnerText
            Me.SMQuantity = MyXML.GetElementsByTagName("SummaryQuantity")(0).InnerText
            Me.SMWeightUnit = MyXML.GetElementsByTagName("SummaryWeightUnit")(0).InnerText
            Me.SMvalue = MyXML.GetElementsByTagName("SummaryValue")(0).InnerText

            Try
                Dim obj As IATA = Nothing
                obj = getIATACode(Me.RCountry.ToUpper, Me.RState.ToUpper, Me.RCity.ToUpper, Me.RPostalCode.ToUpper)
                If Not obj Is Nothing Then
                    Me.DestIATACode = obj.IATA
                End If

                obj = Nothing
                obj = getIATACode(Me.SCountry.ToUpper, Me.SState.ToUpper, Me.SCity.ToUpper, Me.SPostalCode.ToUpper)
                If Not obj Is Nothing Then
                    Me.OrgIATA = obj.IATA
                End If


                Dim beltobj As BeltCide = Nothing
                beltobj = getBeltCode(Me.RState.ToUpper, Me.RPostalCode.ToUpper)
                If Not beltobj Is Nothing Then
                    DestBeltCode = beltobj.BeltCode
                End If
            Catch ex As Exception
            End Try

            Dim result As String = Nothing
            setHeadervalues()
            Dim DOCHEADER As String
            DOCHEADER = HRecordID
            DOCHEADER = DOCHEADER & HSenderID
            DOCHEADER = DOCHEADER & HAgencyCode
            DOCHEADER = DOCHEADER & HVersion
            DOCHEADER = DOCHEADER & HTransType
            result = DOCHEADER & vbCrLf

            'MsgBox(DOCHEADER & "            " & DOCHEADER.Length)



            setBeginValues()
            'Me.serviceLevel = MyXML.GetElementsByTagName("ServiceLevel")(0).InnerText

            'Try
            '    Dim objUniAirCodes As UniAircodes = Nothing
            '    objUniAirCodes = getUnicodeAndAircode(Me.RPostalCode)
            '    If Me.serviceLevel = "GROUND" Then
            '        Me.DestUnicode = objUniAirCodes.unicode.Trim
            '    Else
            '        Me.DestUnicode = objUniAirCodes.unicode.Trim
            '        Me.DestAirPortCode = objUniAirCodes.airportcode.Trim
            '    End If
            'Catch ex As Exception

            'End Try

            'Me.ShipType = MyXML.GetElementsByTagName("ShipmentType")(0).InnerText


            Dim BEGIN As String
            BEGIN = BRecordID
            BEGIN = BEGIN & BPayment
            BEGIN = BEGIN & BTransCode
            BEGIN = BEGIN & Btype
            BEGIN = BEGIN & BReferenceQual1

            If BPayment.Trim = "CC" And BReference1.Trim = "" Then
                BEGIN = BEGIN & "0000000"
            Else
                BEGIN = BEGIN & BReference1
            End If

            'BEGIN = BEGIN & BReference1
            BEGIN = BEGIN & BReferenceQual2
            BEGIN = BEGIN & BReference2
            BEGIN = BEGIN & BReferenceQual3
            BEGIN = BEGIN & BReference3
            BEGIN = BEGIN & BDate

            If serviceLevel = "GROUND" Then
                BEGIN = BEGIN & "MP"
            Else
                BEGIN = BEGIN & "A"
            End If
            ' BEGIN = BEGIN & BTransportMethod

            result = result & BEGIN & vbCrLf

            'MsgBox(BEGIN & "            " & BEGIN.Length)


            setShipperValues()
            Dim ShipperAddress As String
            ShipperAddress = SRecordID
            ShipperAddress = ShipperAddress & SQualifier
            ShipperAddress = ShipperAddress & SName
            ShipperAddress = ShipperAddress & SAddress1
            ShipperAddress = ShipperAddress & SAddress2
            ShipperAddress = ShipperAddress & SCity
            ShipperAddress = ShipperAddress & SState
            ShipperAddress = ShipperAddress & SPostalCode
            ShipperAddress = ShipperAddress & SReferenceNumber
            ShipperAddress = ShipperAddress & SContactName
            ShipperAddress = ShipperAddress & SContactNumber
            ShipperAddress = ShipperAddress & ScontactReference
            result = result & ShipperAddress & vbCrLf

            ' MsgBox(ShipperAddress & "               " & ShipperAddress.Length)


            setReceiverValues()
            Dim ReceiverAddress As String

            ReceiverAddress = SRecordID
            ReceiverAddress = ReceiverAddress & RQualifier
            ReceiverAddress = ReceiverAddress & RName
            ReceiverAddress = ReceiverAddress & RAddress1
            ReceiverAddress = ReceiverAddress & RAddress2
            ReceiverAddress = ReceiverAddress & RCity
            ReceiverAddress = ReceiverAddress & RState
            ReceiverAddress = ReceiverAddress & RPostalCode
            ReceiverAddress = ReceiverAddress & RReferenceNumber
            ReceiverAddress = ReceiverAddress & RContactName
            ReceiverAddress = ReceiverAddress & RContactNumber
            ReceiverAddress = ReceiverAddress & RcontactReference

            result = result & ReceiverAddress & vbCrLf

            ' MsgBox(ReceiverAddress & "      " & ReceiverAddress.Length)


            setServiceValues()
            Dim Service As String
            Service = SHRecordID
            Service = Service & SHServiceCode

            If splService.Trim <> "" Or dangerGoods.Trim <> "" Then
                If splService.Trim = "9AM" Then
                    SHUnit1 = "260"
                ElseIf splService.Trim = "10.30AM" Then
                    SHUnit1 = "MSG"
                ElseIf splService.Trim.ToUpper = "SATURDAY" Then
                    SHUnit1 = "685"
                End If
                If dangerGoods.Trim <> "" Then
                    SHUnit1 = "HAZ"
                End If
            Else
                SHUnit1 = ""
            End If

            Service = Service & SHUnit1
            Service = Service & SHUnit2
            Service = Service & SHUnit3
            Service = Service & SHUnit4
            Service = Service & SHUnit5
            Service = Service & SHUnit6
            result = result & Service & vbCrLf

            'MsgBox(Service & "          " & Service.Length)


            serDetailvalues(count)

            For i As Integer = 0 To count - 1
                Dim Details As String
                Details = DRecordID(i)
                Details = Details & DReference(i)
                Details = Details & DWeight(i)
                Details = Details & DWeightUnits(i)
                Details = Details & Dfiller1(i)
                Details = Details & DLength(i)
                Details = Details & DWidth(i)
                Details = Details & DHeight(i)
                Details = Details & DMeasurementUnit(i)
                Details = Details & Dfiller2(i)
                Details = Details & DLineNumber(i)
                Details = Details & DPodStatus(i)
                result = result & Details & vbCrLf
                '  MsgBox(Details & "           " & Details.Length)

            Next


            setSummaryValues()
            Dim summary As String
            summary = SMRecordID
            summary = summary & SMWeight
            summary = summary & SMQuantity
            summary = summary & SMWeightUnit
            summary = summary & SMvalue

            result = result & summary
            'MsgBox(summary & "          " & summary.Length)

            'Dim fs As New FileStream(lookupfolder & "shipping\" & Now.Day & Now.Month & Now.Year & Now.Hour & Now.Minute & Now.Second & Now.Millisecond & ".204", FileMode.Create, FileAccess.Write)
            Dim fs As New FileStream(lookupfolder & "shipping\" & DReference(0) & ".204", FileMode.Create, FileAccess.Write)
            flatfilename = fs.Name
            Dim s As New StreamWriter(fs)
            s.WriteLine(result)
            s.Close()
            Return ""
        Catch ex As Exception
            flag = 1
            errormsg = ex.Message
        End Try

        Return ""
    End Function
    ''3.2.1 Checking the Postal Code Format for Canadian Country 
    Public Function CheckCAPostalCodeFormat(ByVal pStrPostalCode As String) As Boolean
        Try
            If pStrPostalCode.Length <> 6 Then
                Return False
            End If
            If Not Char.IsLetter(pStrPostalCode.Chars(0)) Or Not Char.IsLetter(pStrPostalCode.Chars(2)) Or Not Char.IsLetter(pStrPostalCode.Chars(4)) Then
                Return False
            ElseIf Not Char.IsDigit(pStrPostalCode.Chars(1)) Or Not Char.IsDigit(pStrPostalCode.Chars(3)) Or Not Char.IsDigit(pStrPostalCode.Chars(5)) Then
                Return False
            End If
            Return True
        Catch ex As Exception
        End Try
    End Function
    ''3.2.2 Candian Province and Postal Code validation
    Public Function CheckCAFromProvAndZIP(ByVal pStrCity As String, ByVal pStrProvCode As String, ByVal pStrPostalCode As String) As ServicePointDescription
        Dim serviceObj As ServicePointDescription = Nothing
        Try
            Dim sFileName As String
            Dim srFileReader As System.IO.StreamReader
            Dim sInputLine As String

            'sFileName = lookupfolder & "Sample Service Directory Files\SDV00401.txt"
            sFileName = txt401
            srFileReader = System.IO.File.OpenText(sFileName)
            sInputLine = srFileReader.ReadLine()
            Do Until sInputLine Is Nothing
                sInputLine = srFileReader.ReadLine()
                serviceObj = New ServicePointDescription
                serviceObj.sp_prov = sInputLine.Substring(0, 2)
                serviceObj.sp_city = sInputLine.Substring(2, 20)
                serviceObj.sp_servicepoint = sInputLine.Substring(22, 1)
                serviceObj.sp_satdeliv = sInputLine.Substring(26, 1)
                serviceObj.sp_terminal_code = sInputLine.Substring(32, 4)
                serviceObj.sp_9am_deliv_time = sInputLine.Substring(39, 4)
                serviceObj.sp_transit_code = sInputLine.Substring(43, 4)
                serviceObj.sp_pickup_delay = sInputLine.Substring(63, 2)
                serviceObj.sp_delivery_delay = sInputLine.Substring(65, 2)
                serviceObj.sp_beyond_flag = sInputLine.Substring(67, 5)
                serviceObj.sp_rate_zone = sInputLine.Substring(72, 4)
                serviceObj.sp_1030 = sInputLine.Substring(76, 4)
                serviceObj.sp_before_noon_time = sInputLine.Substring(80, 4)
                serviceObj.sp_last_deliv_time = sInputLine.Substring(84, 4)
                serviceObj.sp_arrive_time = sInputLine.Substring(88, 4)
                serviceObj.sp_cond_key = sInputLine.Substring(92, 3)
                serviceObj.pz_from_postal_zone = sInputLine.Substring(95, 10)
                serviceObj.pz_to_postal_zone = sInputLine.Substring(105, 10)

                If serviceObj.pz_from_postal_zone.Trim = "" Then
                    If serviceObj.sp_servicepoint.Trim = "A" Then
                        Dim _cityName As String = serviceObj.sp_city.Trim.Substring(0, serviceObj.sp_city.Trim.Length - 3)
                        If (serviceObj.sp_prov.Trim = pStrProvCode And _cityName = pStrCity) Then
                            serviceObj = Nothing
                            serviceObj = getBServicePoint(pStrProvCode.Trim & _cityName)
                            Return serviceObj
                        End If
                    ElseIf serviceObj.sp_servicepoint.Trim = "B" Then
                        If (serviceObj.sp_prov.Trim = pStrProvCode And serviceObj.sp_city.Trim = pStrCity) Then
                            Return serviceObj
                        End If
                    End If
                ElseIf zipCodeRangeValidation(serviceObj.pz_from_postal_zone.Trim, serviceObj.pz_to_postal_zone.Trim, pStrPostalCode.Trim) Then
                    If serviceObj.sp_prov.Trim = pStrProvCode Then
                        If serviceObj.sp_servicepoint.Trim = "A" Then
                            Dim _cityName As String = serviceObj.sp_city.Trim.Substring(0, serviceObj.sp_city.Trim.Length - 3)
                            If (serviceObj.sp_prov.Trim = pStrProvCode And _cityName = pStrCity) Then
                                serviceObj = Nothing
                                serviceObj = getBServicePoint(pStrProvCode.Trim & _cityName)
                                Return serviceObj
                            End If
                        ElseIf serviceObj.sp_servicepoint.Trim = "B" Then
                            If (serviceObj.sp_prov.Trim = pStrProvCode And serviceObj.sp_city.Trim = pStrCity) Then
                                Return serviceObj
                            End If
                        End If
                    End If
                End If

            Loop
            Try
                srFileReader.Close()
                srFileReader.Dispose()

            Catch ex As Exception

            End Try
        Catch ex As Exception
        End Try
        Return serviceObj
    End Function
    ''3.2.2 Candian Province and Postal Code validation
    Public Function CheckCAToProvAndZIP(ByVal pStrCity As String, ByVal pStrProvCode As String, ByVal pStrPostalCode As String) As ServicePointDescription
        Dim serviceObj As ServicePointDescription = Nothing
        Try
            Dim sFileName As String
            Dim srFileReader As System.IO.StreamReader
            Dim sInputLine As String
            'sFileName = lookupfolder & "Sample Service Directory Files\SDV00401.txt"
            sFileName = txt401
            srFileReader = System.IO.File.OpenText(sFileName)
            sInputLine = srFileReader.ReadLine()
            Do Until sInputLine Is Nothing
                sInputLine = srFileReader.ReadLine()
                serviceObj = New ServicePointDescription
                serviceObj.sp_prov = sInputLine.Substring(0, 2)
                serviceObj.sp_city = sInputLine.Substring(2, 20)
                serviceObj.sp_servicepoint = sInputLine.Substring(22, 1)
                serviceObj.sp_satdeliv = sInputLine.Substring(26, 1)
                serviceObj.sp_terminal_code = sInputLine.Substring(32, 4)
                serviceObj.sp_9am_deliv_time = sInputLine.Substring(39, 4)
                serviceObj.sp_transit_code = sInputLine.Substring(43, 4)
                serviceObj.sp_pickup_delay = sInputLine.Substring(63, 2)
                serviceObj.sp_delivery_delay = sInputLine.Substring(65, 2)
                serviceObj.sp_beyond_flag = sInputLine.Substring(67, 5)
                serviceObj.sp_rate_zone = sInputLine.Substring(72, 4)
                serviceObj.sp_1030 = sInputLine.Substring(76, 4)
                serviceObj.sp_before_noon_time = sInputLine.Substring(80, 4)
                serviceObj.sp_last_deliv_time = sInputLine.Substring(84, 4)
                serviceObj.sp_arrive_time = sInputLine.Substring(88, 4)
                serviceObj.sp_cond_key = sInputLine.Substring(92, 3)
                serviceObj.pz_from_postal_zone = sInputLine.Substring(95, 10)
                serviceObj.pz_to_postal_zone = sInputLine.Substring(105, 10)

                If serviceObj.pz_to_postal_zone.Trim = "" Then
                    If serviceObj.sp_servicepoint.Trim = "A" Then
                        Dim _cityName As String = serviceObj.sp_city.Trim.Substring(0, serviceObj.sp_city.Trim.Length - 3)
                        If (serviceObj.sp_prov.Trim = pStrProvCode And _cityName = pStrCity) Then
                            serviceObj = Nothing
                            serviceObj = getBServicePoint(pStrProvCode.Trim & _cityName)
                            Return serviceObj
                        End If
                    ElseIf serviceObj.sp_servicepoint.Trim = "B" Then
                        If (serviceObj.sp_prov.Trim = pStrProvCode And serviceObj.sp_city.Trim = pStrCity) Then
                            Return serviceObj
                        End If
                    End If
                ElseIf zipCodeRangeValidation(serviceObj.pz_from_postal_zone.Trim, serviceObj.pz_to_postal_zone.Trim, pStrPostalCode.Trim) Then
                    If serviceObj.sp_prov.Trim = pStrProvCode Then
                        If serviceObj.sp_servicepoint.Trim = "A" Then
                            Dim _cityName As String = serviceObj.sp_city.Trim.Substring(0, serviceObj.sp_city.Trim.Length - 3)
                            If (serviceObj.sp_prov.Trim = pStrProvCode And _cityName = pStrCity) Then
                                serviceObj = Nothing
                                serviceObj = getBServicePoint(pStrProvCode.Trim & _cityName)
                                Return serviceObj
                            End If
                        ElseIf serviceObj.sp_servicepoint.Trim = "B" Then
                            If (serviceObj.sp_prov.Trim = pStrProvCode And serviceObj.sp_city.Trim = pStrCity) Then
                                Return serviceObj
                            End If
                        End If
                    End If
                End If

            Loop
            Try
                srFileReader.Close()
                srFileReader.Dispose()

            Catch ex As Exception

            End Try
        Catch ex As Exception
        End Try
        Return serviceObj
    End Function
    ''3.2.3 Validating Canadian Domestic Origin and Destination Service Points
    Public Function CheckCADemesticServicePoint_RangePostalCode(ByVal pStrRCity As String, ByVal pStrRProvCode As String, ByVal pStrRPostalCode As String) As ServicePointDescription
        Dim serviceObj As ServicePointDescription = Nothing
        Try
            Dim sFileName As String
            Dim srFileReader As System.IO.StreamReader
            Dim sInputLine As String
            'sFileName = lookupfolder & "Sample Service Directory Files\comp2t.dta"
            'sFileName = lookupfolder & "Sample Service Directory Files\SDV00401.txt"
            sFileName = txt401
            srFileReader = System.IO.File.OpenText(sFileName)
            sInputLine = srFileReader.ReadLine()
            Do Until sInputLine Is Nothing
                sInputLine = srFileReader.ReadLine()
                serviceObj = New ServicePointDescription
                serviceObj.sp_prov = sInputLine.Substring(0, 2)
                serviceObj.sp_city = sInputLine.Substring(2, 20)
                serviceObj.sp_servicepoint = sInputLine.Substring(22, 1)
                serviceObj.sp_satdeliv = sInputLine.Substring(26, 1)
                serviceObj.sp_terminal_code = sInputLine.Substring(32, 4)
                serviceObj.sp_9am_deliv_time = sInputLine.Substring(39, 4)
                serviceObj.sp_transit_code = sInputLine.Substring(43, 4)
                serviceObj.sp_pickup_delay = sInputLine.Substring(63, 2)
                serviceObj.sp_delivery_delay = sInputLine.Substring(65, 2)
                serviceObj.sp_beyond_flag = sInputLine.Substring(67, 5)
                serviceObj.sp_rate_zone = sInputLine.Substring(72, 4)
                serviceObj.sp_1030 = sInputLine.Substring(76, 4)
                serviceObj.sp_before_noon_time = sInputLine.Substring(80, 4)
                serviceObj.sp_last_deliv_time = sInputLine.Substring(84, 4)
                serviceObj.sp_arrive_time = sInputLine.Substring(88, 4)
                serviceObj.sp_cond_key = sInputLine.Substring(92, 3)
                serviceObj.pz_from_postal_zone = sInputLine.Substring(95, 10)
                serviceObj.pz_to_postal_zone = sInputLine.Substring(105, 10)

                If zipCodeRangeValidation(serviceObj.pz_from_postal_zone.Trim, serviceObj.pz_to_postal_zone.Trim, pStrRPostalCode.Trim) Then
                    Return serviceObj
                    '    If serviceObj.sp_servicepoint.Trim = "A" Then
                    '        Dim _cityName As String = serviceObj.sp_city.Trim.Substring(0, serviceObj.sp_city.Trim.Length - 3)
                    '        If (serviceObj.sp_prov.Trim = pStrRProvCode.Trim And _cityName.Trim = pStrRCity.Trim) Then
                    '            Return getBServicePoint(pStrRProvCode.Trim & _cityName)
                    '        End If
                    '    ElseIf serviceObj.sp_servicepoint.Trim = "B" Then
                    '        If (serviceObj.sp_prov.Trim = pStrRProvCode.Trim And serviceObj.sp_city.Trim = pStrRCity.Trim) Then
                    '            Return serviceObj
                    '        End If
                    '    End If
                End If
            Loop
            Try
                srFileReader.Close()
                srFileReader.Dispose()
            Catch ex As Exception

            End Try
        Catch ex As Exception
        End Try
        Return serviceObj
    End Function

    Public Function CheckCADemesticServicePoint_NonPostalCode(ByVal pStrRCity As String, ByVal pStrRProvCode As String, ByVal pStrRPostalCode As String) As ServicePointDescription
        Dim serviceObj As ServicePointDescription = Nothing
        Try
            Dim sFileName As String
            Dim srFileReader As System.IO.StreamReader
            Dim sInputLine As String
            'sFileName = lookupfolder & "Sample Service Directory Files\comp2t.dta"
            'sFileName = lookupfolder & "Sample Service Directory Files\SDV00401.txt"
            sFileName = txt401
            srFileReader = System.IO.File.OpenText(sFileName)
            sInputLine = srFileReader.ReadLine()
            Do Until sInputLine Is Nothing
                sInputLine = srFileReader.ReadLine()
                serviceObj = New ServicePointDescription
                serviceObj.sp_prov = sInputLine.Substring(0, 2)
                serviceObj.sp_city = sInputLine.Substring(2, 20)
                serviceObj.sp_servicepoint = sInputLine.Substring(22, 1)
                serviceObj.sp_satdeliv = sInputLine.Substring(26, 1)
                serviceObj.sp_terminal_code = sInputLine.Substring(32, 4)
                serviceObj.sp_9am_deliv_time = sInputLine.Substring(39, 4)
                serviceObj.sp_transit_code = sInputLine.Substring(43, 4)
                serviceObj.sp_pickup_delay = sInputLine.Substring(63, 2)
                serviceObj.sp_delivery_delay = sInputLine.Substring(65, 2)
                serviceObj.sp_beyond_flag = sInputLine.Substring(67, 5)
                serviceObj.sp_rate_zone = sInputLine.Substring(72, 4)
                serviceObj.sp_1030 = sInputLine.Substring(76, 4)
                serviceObj.sp_before_noon_time = sInputLine.Substring(80, 4)
                serviceObj.sp_last_deliv_time = sInputLine.Substring(84, 4)
                serviceObj.sp_arrive_time = sInputLine.Substring(88, 4)
                serviceObj.sp_cond_key = sInputLine.Substring(92, 3)
                serviceObj.pz_from_postal_zone = sInputLine.Substring(95, 10)
                serviceObj.pz_to_postal_zone = sInputLine.Substring(105, 10)

                If serviceObj.pz_to_postal_zone.Trim = "" Then
                    If serviceObj.sp_servicepoint.Trim = "A" Then
                        Dim _cityName As String = serviceObj.sp_city.Trim.Substring(0, serviceObj.sp_city.Trim.Length - 3)
                        If (serviceObj.sp_prov.Trim = pStrRProvCode.Trim And _cityName.Trim = pStrRCity.Trim) Then
                            Return getBServicePoint(pStrRProvCode.Trim & _cityName)
                        End If
                    ElseIf serviceObj.sp_servicepoint.Trim = "B" Then
                        If (serviceObj.sp_prov.Trim = pStrRProvCode.Trim And serviceObj.sp_city.Trim = pStrRCity.Trim) Then
                            Return serviceObj
                        End If
                    End If
                ElseIf zipCodeRangeValidation(serviceObj.pz_from_postal_zone.Trim, serviceObj.pz_to_postal_zone.Trim, pStrRPostalCode.Trim) Then
                    If serviceObj.sp_servicepoint.Trim = "A" Then
                        Dim _cityName As String = serviceObj.sp_city.Trim.Substring(0, serviceObj.sp_city.Trim.Length - 3)
                        If (serviceObj.sp_prov.Trim = pStrRProvCode.Trim And _cityName.Trim = pStrRCity.Trim) Then
                            Return getBServicePoint(pStrRProvCode.Trim & _cityName)
                        End If
                    ElseIf serviceObj.sp_servicepoint.Trim = "B" Then
                        If (serviceObj.sp_prov.Trim = pStrRProvCode.Trim And serviceObj.sp_city.Trim = pStrRCity.Trim) Then
                            Return serviceObj
                        End If
                    End If

                End If
            Loop
            Try
                srFileReader.Close()
                srFileReader.Dispose()
            Catch ex As Exception

            End Try
        Catch ex As Exception
        End Try
        Return serviceObj
    End Function

    Public Function zipCodeRangeValidation(ByVal strFromZip As String, ByVal strToZip As String, ByVal strZip As String) As Boolean
        Dim _isValid As Boolean = False

        If strZip >= strFromZip And strZip <= strToZip Then
            _isValid = True
        Else
            _isValid = False
        End If

        Return _isValid
    End Function

    Public Function getBServicePoint(ByVal pStrCityNProvince As String) As ServicePointDescription
        Dim serviceObj As ServicePointDescription = Nothing
        Try
            Dim sFileName As String
            Dim srFileReader As System.IO.StreamReader
            Dim sInputLine As String

            'sFileName = lookupfolder & "Sample Service Directory Files\comp2t.dta"

            'sFileName = lookupfolder & "Sample Service Directory Files\SDV00401.txt"
            sFileName = txt401
            srFileReader = System.IO.File.OpenText(sFileName)
            sInputLine = srFileReader.ReadLine()
            Do Until sInputLine Is Nothing
                sInputLine = srFileReader.ReadLine()
                serviceObj = New ServicePointDescription
                serviceObj.sp_prov = sInputLine.Substring(0, 2)
                serviceObj.sp_city = sInputLine.Substring(2, 20)
                serviceObj.sp_servicepoint = sInputLine.Substring(22, 1)
                serviceObj.sp_satdeliv = sInputLine.Substring(26, 1)
                serviceObj.sp_terminal_code = sInputLine.Substring(32, 4)
                serviceObj.sp_9am_deliv_time = sInputLine.Substring(39, 4)
                serviceObj.sp_transit_code = sInputLine.Substring(43, 4)
                serviceObj.sp_pickup_delay = sInputLine.Substring(63, 2)
                serviceObj.sp_delivery_delay = sInputLine.Substring(65, 2)
                serviceObj.sp_beyond_flag = sInputLine.Substring(67, 5)
                serviceObj.sp_rate_zone = sInputLine.Substring(72, 4)
                serviceObj.sp_1030 = sInputLine.Substring(76, 4)
                serviceObj.sp_before_noon_time = sInputLine.Substring(80, 4)
                serviceObj.sp_last_deliv_time = sInputLine.Substring(84, 4)
                serviceObj.sp_arrive_time = sInputLine.Substring(88, 4)
                serviceObj.sp_cond_key = sInputLine.Substring(92, 3)
                serviceObj.pz_from_postal_zone = sInputLine.Substring(95, 10)
                serviceObj.pz_to_postal_zone = sInputLine.Substring(105, 10)

                'Dim cityName As String = serviceObj.sp_city.Trim.Substring(0, serviceObj.sp_city.Trim.Length - 3)
                Dim strPOCN As String = serviceObj.sp_prov.Trim & serviceObj.sp_city.Trim
                If pStrCityNProvince = strPOCN Then
                    If serviceObj.sp_servicepoint.Trim = "B" Then
                        Return serviceObj
                    End If
                End If
            Loop
            Try
                srFileReader.Close()
                srFileReader.Dispose()

            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try
        Return serviceObj
    End Function

    Public Function getAndCheckTransitCode(ByVal fromTransitcode As String, ByVal toTransitCode As String) As TransitCode
        Dim transobj As TransitCode = Nothing
        Try
            Dim sFileName As String
            Dim srFileReader As System.IO.StreamReader
            Dim sInputLine As String

            'sFileName = lookupfolder & "Sample Service Directory Files\SDV00501.TXT"
            sFileName = txt501
            srFileReader = System.IO.File.OpenText(sFileName)
            sInputLine = srFileReader.ReadLine()
            Do Until sInputLine Is Nothing
                sInputLine = srFileReader.ReadLine()
                transobj = New TransitCode
                Try
                    transobj.orgintransitcode = sInputLine.Substring(0, 4)
                    transobj.desttransitcode = sInputLine.Substring(4, 4)
                    transobj.airtransitdays = sInputLine.Substring(8, 2) ''Air Transit Days
                    transobj.airdepature = sInputLine.Substring(10, 4) '' Air Depature time
                    transobj.airarrival = sInputLine.Substring(14, 4) '' Air arriaval time
                    transobj.grdtransitdays = sInputLine.Substring(18, 2) '' Ground Transit days
                    transobj.grddepature = sInputLine.Substring(20, 4)
                    transobj.grdarrival = sInputLine.Substring(24, 4)
                Catch ex As Exception
                End Try

                If transobj.orgintransitcode.Trim = fromTransitcode.Trim And transobj.desttransitcode.Trim = toTransitCode.Trim Then

                    Return transobj

                    ' MsgBox(transobj.airarrival & "      " & transobj.airdepature & "        " & transobj.airtransitdays & "     " & transobj.grdarrival & "     " & transobj.grddepature & "        " & transobj.grdtransitdays)
                End If


            Loop
            Try
                srFileReader.Close()
                srFileReader.Dispose()

            Catch ex As Exception

            End Try
        Catch ex As Exception
            'MsgBox(ex.Message)
        End Try
        Return transobj
    End Function

    Public Function getUnicodeAndAircode(ByVal tozone As String) As UniAircodes

        Dim uniobj As UniAircodes = Nothing
        Try
            Dim sFileName As String
            Dim srFileReader As System.IO.StreamReader
            Dim sInputLine As String

            'sFileName = lookupfolder & "Sample Service Directory Files\SDV00301.TXT"
            sFileName = txt301
            srFileReader = System.IO.File.OpenText(sFileName)
            sInputLine = srFileReader.ReadLine()

            Do Until sInputLine Is Nothing
                sInputLine = srFileReader.ReadLine()
                uniobj = New UniAircodes

                uniobj.unicode = sInputLine.Substring(0, 4)
                uniobj.airportcode = sInputLine.Substring(30, 3)
                uniobj.handlingtime = sInputLine.Substring(39, 4)
                uniobj.fromzone = sInputLine.Substring(46, 10)
                uniobj.tozone = sInputLine.Substring(56, 10)

                If zipCodeRangeValidation(uniobj.fromzone.Trim, uniobj.tozone.Trim, tozone) Then
                    'MsgBox(uniobj.unicode & "       " & uniobj.airportcode & "         " & uniobj.fromzone & "       " & uniobj.handlingtime & "         " & uniobj.tozone)
                    Return uniobj
                End If


            Loop
            Try
                srFileReader.Close()
                srFileReader.Dispose()

            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try
        Return uniobj
    End Function

    Public Function getDGServiceValid(ByVal pStrRPostalCode As String, ByVal pStrTransitCode As String, ByVal pStrRProvCode As String, ByVal pStrRCity As String) As DGService
        Dim DGSObj As DGService = Nothing
        Try
            Dim sFileName As String
            Dim srFileReader As System.IO.StreamReader
            Dim sInputLine As String

            'sFileName = lookupfolder & "Sample Service Directory Files\comp2t.dta"

            'sFileName = lookupfolder & "Sample Service Directory Files\SDV00401.txt"
            sFileName = txt701
            srFileReader = System.IO.File.OpenText(sFileName)
            sInputLine = srFileReader.ReadLine()
            Do Until sInputLine Is Nothing
                sInputLine = srFileReader.ReadLine()
                DGSObj = New DGService

                DGSObj.DG_prov = sInputLine.Substring(0, 2)
                DGSObj.DG_city = sInputLine.Substring(2, 20)
                DGSObj.DG_servicepoint = sInputLine.Substring(22, 1)
                DGSObj.DG_satdeliv = sInputLine.Substring(26, 1)
                DGSObj.DG_terminal_code = sInputLine.Substring(32, 4)
                DGSObj.DG_9am_deliv_time = sInputLine.Substring(39, 4)
                DGSObj.DG_transit_code = sInputLine.Substring(43, 4)
                DGSObj.DG_pickup_delay = sInputLine.Substring(63, 2)
                DGSObj.DG_delivery_delay = sInputLine.Substring(65, 2)
                DGSObj.DG_beyond_flag = sInputLine.Substring(67, 5)
                DGSObj.DG_rate_zone = sInputLine.Substring(72, 4)
                DGSObj.DG_1030 = sInputLine.Substring(76, 4)
                DGSObj.DG_before_noon_time = sInputLine.Substring(80, 4)
                DGSObj.DG_last_deliv_time = sInputLine.Substring(84, 4)
                DGSObj.DG_arrive_time = sInputLine.Substring(88, 4)
                DGSObj.DG_cond_key = sInputLine.Substring(92, 3)
                DGSObj.DG_from_postal_zone = sInputLine.Substring(95, 10)
                DGSObj.DG_to_postal_zone = sInputLine.Substring(105, 10)

                If DGSObj.DG_to_postal_zone.Trim = "" Then
                    If (DGSObj.DG_prov.Trim = pStrRProvCode And DGSObj.DG_city.Trim = pStrRCity) And DGSObj.DG_servicepoint.Trim <> "B" And DGSObj.DG_transit_code.Trim = pStrTransitCode And zipCodeRangeValidation(DGSObj.DG_from_postal_zone.Trim, DGSObj.DG_to_postal_zone.ToCharArray, pStrRPostalCode) Then
                        Return DGSObj
                    End If
                ElseIf DGSObj.DG_servicepoint.Trim <> "B" And DGSObj.DG_transit_code.Trim = pStrTransitCode And zipCodeRangeValidation(DGSObj.DG_from_postal_zone.Trim, DGSObj.DG_to_postal_zone.ToCharArray, pStrRPostalCode) Then
                    Return DGSObj
                End If
            Loop

            Try
                srFileReader.Close()
                srFileReader.Dispose()
            Catch ex As Exception
            End Try

        Catch ex As Exception
        End Try
        Return DGSObj
    End Function

    Public Function getpin() As String
        Dim strpin As String = ""
        Dim _iPinNoTemp As Integer = 0
        strpin = strpin + "VVV"
        iPinNo += 1
        _iPinNoTemp = Val(Format(Now, "ddHHfffff"))
        _iPinNoTemp = _iPinNoTemp + iPinNo
        If _iPinNoTemp.ToString.Length > 9 Then
            _iPinNoTemp = _iPinNoTemp.ToString.Substring(0, 9)
        End If
        strpin = strpin + _iPinNoTemp.ToString

        Return strpin

    End Function
    Public Function getBarcodeNumber(ByVal toPCode As String, ByVal pin As String, ByVal TransMode As String, ByVal deltime As String, ByVal shiptype As String, ByVal deltype As String, ByVal danger As String, ByVal heavyweight As String) As String
        Dim strpin As String = ""
        If toPCode <> "" Then
            For i As Integer = 0 To toPCode.Length - 1
                strpin = strpin + getLetterNumber(toPCode(i))
            Next
        End If

        If pin <> "" Then
            For j As Integer = 0 To pin.Length - 1
                If j = 0 Or j = 1 Or j = 2 Then
                    strpin = strpin + getLetterNumber(pin(j))
                Else
                    strpin = strpin + getLetterNumber(pin(j))
                End If
            Next
        End If

        'If TransMode <> "" Then
        strpin = strpin + getTransMode(TransMode)
        'End If

        'If deltime <> "" Then
        strpin = strpin + getDelTime(deltime)

        'End If
        'If shiptype <> "" Then
        strpin = strpin + getShiptype(shiptype)
        strpin = strpin + getDeltype(deltype)
        'End If
        If deltime <> "Saturday" Then
            strpin = strpin + getDiversionCode(danger, "", heavyweight)
        Else
            strpin = strpin + getDiversionCode(danger, deltime, heavyweight)
        End If

        strpin = strpin + "0000"
        Return strpin
    End Function
    Public Function getLetterNumber(ByVal strLetter As String) As String
        Try
            If strLetter = "A" Then
                Return "01"
            ElseIf strLetter = "B" Then
                Return "02"
            ElseIf strLetter = "C" Then
                Return "03"
            ElseIf strLetter = "D" Then
                Return "04"
            ElseIf strLetter = "E" Then
                Return "05"
            ElseIf strLetter = "F" Then
                Return "06"
            ElseIf strLetter = "G" Then
                Return "07"
            ElseIf strLetter = "H" Then
                Return "08"
            ElseIf strLetter = "I" Then
                Return "09"
            ElseIf strLetter = "J" Then
                Return "10"
            ElseIf strLetter = "K" Then
                Return "11"
            ElseIf strLetter = "L" Then
                Return "12"
            ElseIf strLetter = "M" Then
                Return "13"
            ElseIf strLetter = "N" Then
                Return "14"
            ElseIf strLetter = "O" Then
                Return "15"
            ElseIf strLetter = "P" Then
                Return "16"
            ElseIf strLetter = "Q" Then
                Return "17"
            ElseIf strLetter = "R" Then
                Return "18"
            ElseIf strLetter = "S" Then
                Return "19"
            ElseIf strLetter = "T" Then
                Return "20"
            ElseIf strLetter = "U" Then
                Return "21"
            ElseIf strLetter = "V" Then
                Return "22"
            ElseIf strLetter = "W" Then
                Return "23"
            ElseIf strLetter = "X" Then
                Return "24"
            ElseIf strLetter = "Y" Then
                Return "25"
            ElseIf strLetter = "Z" Then
                Return "26"
            Else
                Return strLetter
            End If
        Catch ex As Exception
            Return ""
        End Try
    End Function
    Public Function getTransMode(ByVal strTMode As String) As String
        If strTMode = "GROUND" Then
            Return "0"
        ElseIf strTMode = "AIR" Then
            Return "1"
        End If
        Return ""
    End Function
    Public Function getDelTime(ByVal strDTime As String) As String
        If strDTime = "9AM" Then
            Return "25"
        ElseIf strDTime = "10.30AM" Then
            Return "28"
        Else
            Return "00"
        End If
        Return ""
    End Function
    Public Function getShiptype(ByVal strSType As String) As String
        If strSType = "RETURNS" Then
            Return "2"
        ElseIf strSType = "EXPCHQ" Then
            Return "1"
        Else
            Return "0"
        End If
        Return ""
    End Function
    Public Function getDeltype(ByVal strDType As String) As String
        If strDType = "OSNR" Then
            Return "1"
        ElseIf strDType = "HOLD FOR PICKUP" Then
            Return "2"
        Else
            Return "0"
        End If
        Return ""
    End Function

    Public Function getDiversionCode(ByVal dag As String, ByVal sat As String, ByVal hv As String) As String

        If dag = "" And sat = "" And hv = "" Then
            Return "0"
        ElseIf dag <> "" Then
            Return "1"
        ElseIf hv <> "" Then
            Return "3"
        ElseIf sat <> "" Then
            Return "6"
        End If
        Return ""
    End Function

    Public Function getLiveDate()
        Dim sInputLine As String = Nothing
        Try
            Dim sFileName As String
            Dim srFileReader As System.IO.StreamReader
            'sFileName = lookupfolder & "Sample Service Directory Files\LIVEDATE.TXT"
            sFileName = txtLiveDate
            srFileReader = System.IO.File.OpenText(sFileName)
            sInputLine = srFileReader.ReadLine()
            'Do Until sInputLine Is Nothing
            '    sInputLine = srFileReader.ReadLine()
            '    Return sInputLine
            'Loop
            Try
                srFileReader.Close()
                srFileReader.Dispose()
            Catch ex As Exception
            End Try
        Catch ex As Exception
        End Try
        Return sInputLine
    End Function
    Public Function getIATACode(ByVal country As String, ByVal state As String, ByVal CITY As String, ByVal ZIPcode As String) As IATA
        Dim iataObj As IATA = Nothing
        Try
            Dim sFileName As String
            Dim srFileReader As System.IO.StreamReader
            Dim sInputLine As String

            'sFileName = lookupfolder & "Sample Service Directory Files\comp2t.dta"

            ' sFileName = lookupfolder & "Sample Service Directory Files\IATA_FMS_060918.txt"
            sFileName = txtIATA
            srFileReader = System.IO.File.OpenText(sFileName)
            sInputLine = srFileReader.ReadLine()
            Do Until sInputLine Is Nothing
                sInputLine = srFileReader.ReadLine()
                Dim values() As String = sInputLine.Split("|")
                iataObj = New IATA

                iataObj.Country_Id = values(0)
                iataObj.PCL_Prov_Abbr = values(1)
                iataObj.City_Name = values(2)
                iataObj.PCode_Start = values(3)
                iataObj.PCode_End = values(4)
                iataObj.IATA = values(5)

                'iataObj.DHL_Country_Code = sInputLine.Substring(76, 3)
                'iataObj.DHL_Country_Name = sInputLine.Substring(79, 50)

                If iataObj.City_Name = CITY And iataObj.Country_Id = country And iataObj.PCL_Prov_Abbr = state Then

                    Try
                        If Val(ZIPcode) >= Val(iataObj.PCode_Start) And Val(ZIPcode) <= Val(iataObj.PCode_End) Then
                            MsgBox(iataObj.IATA)
                        End If
                    Catch ex As Exception
                    End Try

                    ' Return iataObj

                End If


            Loop
            Try
                srFileReader.Close()
                srFileReader.Dispose()

            Catch ex As Exception

            End Try
        Catch ex As Exception
        End Try

        Return iataObj
    End Function

    Public Function getBeltCode(ByVal state As String, ByVal zipcoderange As String) As BeltCide
        Dim BeltObj As BeltCide = Nothing
        Try



            Dim sFileName As String
            Dim srFileReader As System.IO.StreamReader
            Dim sInputLine As String

            sFileName = lookupfolder & "Sample Service Directory Files\comp2t.dta"
            srFileReader = System.IO.File.OpenText(sFileName)
            sInputLine = srFileReader.ReadLine()
            Do Until sInputLine Is Nothing
                sInputLine = srFileReader.ReadLine()
                BeltObj = New BeltCide

                BeltObj.StateCode = sInputLine.Substring(0, 2)
                BeltObj.ZipCodeRange = sInputLine.Substring(2, 5)

                If BeltObj.StateCode = state And BeltObj.ZipCodeRange = zipcoderange Then
                    BeltObj.BeltCode = sInputLine.Substring(7, 6)
                    Return BeltObj
                End If

            Loop
            Try
                srFileReader.Close()
                srFileReader.Dispose()

            Catch ex As Exception

            End Try

        Catch ex As Exception
        End Try

        Return BeltObj
    End Function

End Class
