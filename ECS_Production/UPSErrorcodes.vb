Imports System.Collections.Generic
Imports System.Linq
Imports System.Web
Imports System.Data.SqlClient
Imports System.Data

' <summary>
' Summary description for UPSErrorcodes
' </summary>
Public Class UPSErrorcodes
    Dim MyXml As New System.Xml.XmlDocument
    Public strConnection As String
    Public dbo As String = ""
    Dim sqlCon As SqlConnection

    Public Sub New()
        'dbo = "UPS.dbo."
        'Try
        '    strConnection = ConfigurationManager.ConnectionStrings("UPSOfflineConnectionString").ConnectionString
        'Catch ex As Exception

        'End Try

        sqlCon = New SqlConnection(strConnection)
        'Try
        '    dbo = ConfigurationManager.AppSettings.[Get]("DBO").ToString()
        'Catch ex As Exception
        '    dbo = "UPS.dbo."
        'End Try
    End Sub

    Public Function errorMessage_EOD(strxml As String, i As Integer) As [String]
        MyXml.LoadXml(strxml)
        Try
            If MyXml.GetElementsByTagName("ManifestID")(0).InnerText.Trim() = "" Then

                Return "Invalid / Missing Manifest ID"
            ElseIf MyXml.GetElementsByTagName("SenderShipperNumber")(0).InnerText.Trim() = "" Then

                Return "Invalid / Missing Shipper Account"

            ElseIf MyXml.GetElementsByTagName("ShipFromCompanyName")(0).InnerText.Trim() = "" Then

                Return "Missing Ship From Company Name"

            End If

        Catch ex As Exception

        End Try
        Return ""
    End Function

    Public Function errorMessage(strxml As String, i As Integer) As [String]
        MyXml.LoadXml(strxml)
        ' default validations
        Try
            If MyXml.GetElementsByTagName("Database")(0).InnerText.ToUpper() <> "TRUE" Then
                If MyXml.GetElementsByTagName("CompressCountryCode")(0).InnerText = "" Then
                    Return "CompressCountryCode is mandatory"
                ElseIf MyXml.GetElementsByTagName("CompressCountryCode")(0).InnerText.Length > 3 OrElse MyXml.GetElementsByTagName("CompressCountryCode")(0).InnerText.Length < 3 Then
                    Return "CompressCountryCode should be 3 digit value"
                End If
                If MyXml.GetElementsByTagName("VersionNumber")(0).InnerText = "" Then
                    Return "VersionNumber is mandatory"
                ElseIf MyXml.GetElementsByTagName("VersionNumber")(0).InnerText.Length > 4 OrElse MyXml.GetElementsByTagName("VersionNumber")(0).InnerText.Length < 4 Then
                    Return "VersionNumber should be 4 digit value"
                End If
                If MyXml.GetElementsByTagName("DataSource")(0).InnerText = "" Then
                    Return "DataSource is mandatory"
                ElseIf MyXml.GetElementsByTagName("DataSource")(0).InnerText.Length > 2 OrElse MyXml.GetElementsByTagName("DataSource")(0).InnerText.Length < 2 Then
                    Return "DataSource should be 2 digit value"
                End If
                If MyXml.GetElementsByTagName("MailBoxID")(0).InnerText = "" Then
                    Return "MailBoxID is mandatory"
                ElseIf MyXml.GetElementsByTagName("MailBoxID")(0).InnerText.Length > 24 OrElse MyXml.GetElementsByTagName("MailBoxID")(0).InnerText.Length < 24 Then
                    Return "MailBoxID should be 24 digit value"
                End If
                If MyXml.GetElementsByTagName("ClientSoftwareVersion")(0).InnerText = "" Then
                    Return "ClientSoftwareVersion is mandatory"
                ElseIf MyXml.GetElementsByTagName("ClientSoftwareVersion")(0).InnerText.Length > 10 Then
                    Return "ClientSoftwareVersion should be lessthan or equal to 10 digit"
                End If
                If MyXml.GetElementsByTagName("MailBoxID")(0).InnerText = "" Then
                    Return "MailBoxID is mandatory"
                ElseIf MyXml.GetElementsByTagName("MailBoxID")(0).InnerText.Length > 24 OrElse MyXml.GetElementsByTagName("MailBoxID")(0).InnerText.Length < 24 Then
                    Return "MailBoxID should be 24 digit value"
                End If
                If MyXml.GetElementsByTagName("PLDSequenceNumber")(0).InnerText = "" Then
                    Return "PLDSequenceNumber is mandatory"
                ElseIf MyXml.GetElementsByTagName("PLDSequenceNumber")(0).InnerText.Length > 2 OrElse MyXml.GetElementsByTagName("PLDSequenceNumber")(0).InnerText.Length < 2 Then
                    Return "PLDSequenceNumber should be 2 digit value"
                End If
                If MyXml.GetElementsByTagName("BookNum")(0).InnerText = "" Then
                    Return "BookNum is mandatory"
                ElseIf MyXml.GetElementsByTagName("BookNum")(0).InnerText.Length > 7 OrElse MyXml.GetElementsByTagName("BookNum")(0).InnerText.Length < 7 Then
                    Return "BookNum should be 7 digit value"
                End If
                If MyXml.GetElementsByTagName("PageNum")(0).InnerText = "" Then
                    Return "PageNum is mandatory"
                ElseIf MyXml.GetElementsByTagName("PageNum")(0).InnerText.Length > 3 OrElse MyXml.GetElementsByTagName("PageNum")(0).InnerText.Length < 3 Then
                    Return "PageNum should be 3 digit value"
                End If
                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "" Then
                    Return "ServiceCode is mandatory"
                End If
                If MyXml.GetElementsByTagName("ServiceIndicator")(0).InnerText = "" Then
                    Return "ServiceIndicator is mandatory"
                End If
                If MyXml.GetElementsByTagName("ServiceIcon")(0).InnerText = "" Then
                    Return "ServiceIcon is mandatory"
                End If
                If MyXml.GetElementsByTagName("ClassOfService")(0).InnerText = "" Then
                    Return "ClassOfService is mandatory"
                End If
            End If

            'If MyXml.GetElementsByTagName("Description")(0).InnerXml = "" Then
            '    Return "Description is mandatory"
            'End If
        Catch ex As Exception

        End Try
        Try
            Dim sqlcon As SqlConnection = New SqlConnection(strConnection)
            Dim sda As New SqlDataAdapter("select * from " & dbo & " UPSPLDData where SenderShipperNumber='" + NodeValue("SenderShipperNumber", 0) + "'", sqlcon)
            Dim shipperdata As DataSet = New System.Data.DataSet()
            sda.Fill(shipperdata)
            If shipperdata.Tables(0).Rows.Count = 0 Then
                'Return "Invalid Shpper Number for the Shippment"
            End If
            If (sqlcon.State = ConnectionState.Open) Then
                sqlcon.Close()
            End If

        Catch ex As Exception
            sqlCon.Close()
        End Try

        Try


            If NodeValue("Payment", 0) = "THIRD_PARTY" OrElse NodeValue("Payment", 0) = "Freight Collect" OrElse NodeValue("Payment", 0) = "T/P" OrElse NodeValue("Payment", 0) = "F/C" Then
                If NodeValue("BillToAccountNumber", 0) = "" Then
                    Return " Third Party / Freight Collect AccountNumber is required."
                End If
            End If

            If NodeValue("Payment", 0) = "THIRD_PARTY" Or NodeValue("Payment", 0) = "T/P" Then


                If NodeValue("BillToCountry", 0) = "" Then
                    Return "ThirdPary Country is required."
                End If

                If NodeValue("BillToZipCode", 0) = "" Then
                    Return "ThirdPary Bill To Zip Code is required."
                End If
                If NodeValue("BillToCountry", 0) = "US" Or NodeValue("BillToCountry", 0) = "PR" Or NodeValue("BillToCountry", 0) = "CA" Then
                    If NodeValue("BillToState", 0) = "" Then
                        Return "Bill To / Third Party State is required"
                    End If
                End If
            End If




        Catch ex As Exception

        End Try

        Try

            If NodeValue("SenderShipperNumber", 0) <> "" Then
                If NodeValue("SenderShipperNumber", 0).Trim = NodeValue("BillToAccountNumber", 0).Trim Then
                    Return "Bill Third Party Account# and Shipper Account # should not be the same."
                End If
            End If

        Catch ex As Exception

        End Try


        Try
            Dim PaymentType As String = NodeValue("Payment", 0)
            If PaymentType = "SENDER" Or PaymentType = "P/P" Then

            ElseIf PaymentType = "Free On Board" Or PaymentType = "FOB" Then


            ElseIf PaymentType = "THIRD_PARTY" Or PaymentType = "T/P" Then

            ElseIf PaymentType = "Cost & Freight" Or PaymentType = "C/F" Then

            ElseIf PaymentType = "Delivery Duty Paid" Or PaymentType = "SDV" Then

            ElseIf PaymentType = "Shipping Duty & Tax" Or PaymentType = "F/D" Then

            ElseIf PaymentType = "Freight Collect" Or PaymentType = "F/C" Then

            Else
                Return "Invalid Payment/Billing option"
            End If

            '}
            Return ""

        Catch ex As Exception
            Return ex.Message
        End Try


        Dim hazitems As System.Xml.XmlNodeList = MyXml.SelectNodes("ECSShipRequest/SpecialServices/DangerousGoodsDetail/HazMatCertificateData")
        If hazitems.Count > 3 Then
            Return "A maximum of three (3) occurrences per package only"
        End If
        Try
            Dim units As String = ""
            Dim ds3 As DataSet = New System.Data.DataSet()
            'If NodeValue("DGShipment", 0).ToUpper() = "TRUE" Then

            '    For haz As Integer = 0 To hazitems.Count - 1
            '        Dim con As New SqlConnection()
            '        con.ConnectionString = strConnection
            '        If NodeValue("ServiceCode", 0) = "96" Then
            '            Return "Regulatory set is not allowed"
            '        ElseIf NodeValue("RegulationSet", 0).ToUpper() = "" Then
            '            Return "Regulatory set is required."
            '        End If
            '        If NodeValue("RegulationSet", 0).ToUpper() = "CFR" Then
            '            If NodeValue("ShipFromCountry", 0).ToUpper() <> "US" And NodeValue("ShipToCountry", 0).ToUpper() <> "US" Then
            '                Return "49CFR is not a Supported Regulatory set"
            '            End If
            '            If NodeValue("ShipToCountry", 0).ToUpper() = "CA" Then
            '                If NodeValue("ServiceCode", 0) <> "03" Or NodeValue("ServiceCode", 0) <> "11" Then
            '                    Return "49CFR is not a Supported Regulatory set"
            '                End If
            '            End If
            '            Dim ds As DataSet = New System.Data.DataSet()
            '            Try
            '                Dim da As New SqlDataAdapter("select * from CFR49ChemicalTable where UNNO='" + NodeValue3("DotIdNumber", haz) + "'", con)
            '                da.Fill(ds)
            '                con.Close()

            '                If ds.Tables(0).Rows.Count = 0 Then
            '                    Return "Invalid UN Number / Hazmat data not available."
            '                End If
            '                Dim propershippingname As String = ""
            '                For k As Integer = 0 To ds.Tables(0).Rows.Count - 1
            '                    If ds.Tables(0).Rows(k)("HazardClassOrDivision").ToString() = "Forbidden" Then
            '                        Return "DangerousGood item is not supported"
            '                    End If
            '                    If NodeValue3("DotProperShippingName", haz).Replace(" ", "").ToUpper() = ds.Tables(0).Rows(k)("HAZARDOUSMATERIALSDESCRIPTIONS").ToString().Replace(" ", "").ToUpper() Then
            '                        propershippingname = ds.Tables(0).Rows(k)("HAZARDOUSMATERIALSDESCRIPTIONS").ToString()
            '                    End If
            '                Next
            '                If propershippingname = "" Then
            '                    Return "Invalid Proper shippingname"
            '                Else
            '                    Dim ds1 As DataSet = New System.Data.DataSet()
            '                    Dim iatapackinggroup As String = ""
            '                    Try
            '                        Dim da1 As New SqlDataAdapter("select * from CFR49ChemicalTable where UNNO='" + NodeValue3("DotIdNumber", haz) + "' and HAZARDOUSMATERIALSDESCRIPTIONS='" + propershippingname + "'", con)
            '                        da1.Fill(ds1)
            '                        con.Close()
            '                        For p As Integer = 0 To ds1.Tables(0).Rows.Count - 1
            '                            If NodeValue3("PackingGroup", haz).ToUpper() = ds1.Tables(0).Rows(p)("PACKINGGROUP").ToString().ToUpper() Then
            '                                iatapackinggroup = ds1.Tables(0).Rows(p)("PACKINGGROUP").ToString()
            '                            End If
            '                        Next
            '                        If iatapackinggroup = "" Then
            '                            Return "Invalid Packing Group"
            '                        Else

            '                            Dim hazclass As String = ""
            '                            Dim subriskclass As String = ""
            '                            Try
            '                                Dim ds2 As DataSet = New System.Data.DataSet()
            '                                Dim da2 As New SqlDataAdapter("select * from CFR49ChemicalTable where UNNO='" + NodeValue3("DotIdNumber", haz) + "' and HAZARDOUSMATERIALSDESCRIPTIONS='" + propershippingname + "' and PACKINGGROUP='" + iatapackinggroup + "'", con)
            '                                da2.Fill(ds2)
            '                                con.Close()
            '                                For h As Integer = 0 To ds2.Tables(0).Rows.Count - 1
            '                                    If NodeValue3("DotHazardClassOrDivision", haz).ToUpper() = ds2.Tables(0).Rows(h)("HazardClassOrDivision").ToString().ToUpper() Then
            '                                        hazclass = ds2.Tables(0).Rows(h)("HazardClassOrDivision").ToString()
            '                                    End If
            '                                Next
            '                                If hazclass = "" Then
            '                                    Return "Invalid HazardClass"
            '                                End If
            '                            Catch ex As Exception
            '                            End Try

            '                            Try
            '                                If NodeValue3("DotHazardSubrisk", haz).Replace(" ", "") = "" Then

            '                                Else
            '                                    subriskclass = NodeValue3("DotHazardSubrisk", haz).Replace(" ", "")
            '                                End If
            '                                Dim da3 As New SqlDataAdapter("select * from CFR49ChemicalTable where UNNO='" + NodeValue3("DotIdNumber", haz) + "' and HAZARDOUSMATERIALSDESCRIPTIONS='" + propershippingname + "' and PACKINGGROUP='" + iatapackinggroup + "' and HazardClassOrDivision='" + hazclass + "'and SubRiskClass='" + subriskclass + "'", con)
            '                                da3.Fill(ds3)
            '                                con.Close()
            '                                If ds3.Tables(0).Rows.Count <= 0 Then
            '                                    Return "Invalid SubRiskClass"
            '                                End If
            '                                For h As Integer = 0 To ds3.Tables(0).Rows.Count - 1
            '                                    If NodeValue3("DotHazardClassOrDivision", haz).ToUpper() = ds3.Tables(0).Rows(h)("HazardClassOrDivision").ToString().ToUpper() Then
            '                                        hazclass = ds3.Tables(0).Rows(h)("HazardClassOrDivision").ToString()
            '                                    End If
            '                                    If subriskclass <> ds3.Tables(0).Rows(h)("SubRiskClass").ToString() Then
            '                                        Return "Invalid subriskclass"
            '                                    End If
            '                                Next

            '                            Catch ex As Exception
            '                            End Try

            '                        End If
            '                    Catch ex As Exception

            '                    End Try



            '                End If
            '                If NodeValue("ServiceCode", 0) <> "03" Or NodeValue("ServiceCode", 0) <> "11" Then
            '                    If NodeValue("PassengerAircraftOnly", 0).ToUpper() = "TRUE" Then
            '                        'Dim passengerairmaxweight As String = ds3.Tables(0).Rows(0)("AIRMAXIMUMNETQTY").ToString()
            '                        'If passengerairmaxweight = "Forbidden" Then
            '                        '    Return "DangerousGoods item is not supported"
            '                        'ElseIf passengerairmaxweight = "Not Accepted" Then
            '                        '    Return "DangerousGoods item not supported by UPS."
            '                        'End If
            '                        'If passengerairmaxweight.ToUpper().Contains("L") Then
            '                        '    units = "L"
            '                        '    If NodeValue3("Units", haz).ToUpper() <> units Then
            '                        '        Return "Invalid Unit Type"
            '                        '    End If
            '                        '    passengerairmaxweight = passengerairmaxweight.ToUpper().Replace("L", "")
            '                        'ElseIf passengerairmaxweight.ToUpper().Contains("KG") Then
            '                        '    units = "KG"
            '                        '    If NodeValue3("Units", haz).ToUpper() <> units Then
            '                        '        Return "Invalid Unit Type"
            '                        '    End If
            '                        '    passengerairmaxweight = passengerairmaxweight.ToUpper().Replace("KG", "")
            '                        'ElseIf passengerairmaxweight.ToUpper().Contains("KG G") Then
            '                        '    units = "KG G"
            '                        '    If NodeValue3("Units", haz).ToUpper() <> units Then
            '                        '        Return "Invalid Unit Type"
            '                        '    End If
            '                        '    passengerairmaxweight = passengerairmaxweight.ToUpper().Replace("KG G", "")
            '                        'End If
            '                        'If passengerairmaxweight <> "" Then
            '                        '    If Convert.ToDouble(NodeValue3("Quantity", haz)) > Convert.ToDouble(passengerairmaxweight) Then
            '                        '        Return "Maximum limit exceeds for PassengerAirCraft"
            '                        '    End If
            '                        'End If
            '                        ' Return "PassengerAircraft not allowed for this RegulationSet"
            '                    ElseIf NodeValue("CargoAircraftOnly", 0).ToUpper() = "TRUE" Then
            '                        'Dim cargoairmaxweight As String = ds3.Tables(0).Rows(0)("AIRCARGOAIRCRAFTMAXNET").ToString()
            '                        'If cargoairmaxweight = "Forbidden" Then
            '                        '    Return "DangerousGoods item is not supported"
            '                        'ElseIf cargoairmaxweight = "Not Accepted" Then
            '                        '    Return "DangerousGoods item not supported by UPS."
            '                        'End If
            '                        'If cargoairmaxweight.ToUpper().Contains("L") Then
            '                        '    units = "L"
            '                        '    If NodeValue3("Units", haz).ToUpper() <> units Then
            '                        '        Return "Invalid Unit Type"
            '                        '    End If
            '                        '    cargoairmaxweight = cargoairmaxweight.ToUpper().Replace("L", "")
            '                        'ElseIf cargoairmaxweight.ToUpper().Contains("KG") Then
            '                        '    units = "KG"
            '                        '    If NodeValue3("Units", haz).ToUpper() <> units Then
            '                        '        Return "Invalid Unit Type"
            '                        '    End If
            '                        '    cargoairmaxweight = cargoairmaxweight.ToUpper().Replace("KG", "")
            '                        'ElseIf cargoairmaxweight.ToUpper().Contains("KG G") Then
            '                        '    units = "KG G"
            '                        '    If NodeValue3("Units", haz).ToUpper() <> units Then
            '                        '        Return "Invalid Unit Type"
            '                        '    End If
            '                        '    cargoairmaxweight = cargoairmaxweight.ToUpper().Replace("KG G", "")
            '                        'End If
            '                        'If cargoairmaxweight <> "" Then
            '                        '    If Convert.ToDouble(NodeValue3("Quantity", haz)) > Convert.ToDouble(cargoairmaxweight) Then
            '                        '        Return "Maximum limit exceeds for CargoAircraft"
            '                        '    End If
            '                        'End If
            '                        ' Return "CargoAircraft not allowed for this RegulationSet"
            '                    Else
            '                        Dim ltdmaxweight As String = ds3.Tables(0).Rows(0)("AIRLTDQTY").ToString()
            '                        If ltdmaxweight = "Forbidden" Then
            '                            Return "DangerousGoods item is not supported"
            '                        ElseIf ltdmaxweight = "Not Accepted" Then
            '                            Return "DangerousGoods item not supported by UPS."
            '                        End If
            '                        If ltdmaxweight.ToUpper().Contains("L") Then
            '                            units = "L"
            '                            If NodeValue3("Units", haz).ToUpper() <> units Then
            '                                Return "Invalid Unit Type"
            '                            End If
            '                            ltdmaxweight = ltdmaxweight.ToUpper().Replace("L", "")
            '                        ElseIf ltdmaxweight.ToUpper().Contains("KG") Then
            '                            units = "KG"
            '                            If NodeValue3("Units", haz).ToUpper() <> units Then
            '                                Return "Invalid Unit Type"
            '                            End If
            '                            ltdmaxweight = ltdmaxweight.ToUpper().Replace("KG", "")
            '                        ElseIf ltdmaxweight.ToUpper().Contains("KG G") Then
            '                            units = "KG G"
            '                            If NodeValue3("Units", haz).ToUpper() <> units Then
            '                                Return "Invalid Unit Type"
            '                            End If
            '                            ltdmaxweight = ltdmaxweight.ToUpper().Replace("KG G", "")
            '                        End If
            '                        If ltdmaxweight <> "" Then
            '                            If Convert.ToDouble(NodeValue3("Quantity", haz)) > Convert.ToDouble(ltdmaxweight) Then
            '                                Return "Maximum limit exceeds for LimitedQuantity"
            '                            End If
            '                        End If

            '                    End If
            '                End If
            '            Catch ex As Exception

            '                'MessageBox.Show(ex.Message)
            '            End Try
            '        End If
            '        If NodeValue("RegulationSet", 0).ToUpper() = "IATA" Then
            '            Dim hazclass As String = ""
            '            If NodeValue("ServiceCode", 0) = "03" Or NodeValue("ServiceCode", 0) = "11" Then
            '                Return "IATA is not a Supported Regulatory set"
            '            End If
            '            Dim ds As DataSet = New System.Data.DataSet()
            '            Try
            '                Dim da As New SqlDataAdapter("select * from IATAChemicalTable where UNID='" + NodeValue3("DotIdNumber", haz) + "'", con)
            '                da.Fill(ds)
            '                con.Close()

            '                If ds.Tables(0).Rows.Count = 0 Then
            '                    Return "Invalid UN Number / Hazmat data not available."
            '                End If
            '                Dim propershippingname As String = ""
            '                For k As Integer = 0 To ds.Tables(0).Rows.Count - 1

            '                    If NodeValue3("DotProperShippingName", haz).Replace(" ", "").ToUpper() = ds.Tables(0).Rows(k)("HAZARDOUSMATERIALSDESCRIPTIONS").ToString().Replace(" ", "").ToUpper() Then
            '                        propershippingname = ds.Tables(0).Rows(k)("HAZARDOUSMATERIALSDESCRIPTIONS").ToString()
            '                    End If
            '                Next
            '                If propershippingname = "" Then

            '                    Return "Invalid Proper shippingname"
            '                Else
            '                    Dim ds1 As DataSet = New System.Data.DataSet()
            '                    Dim iatapackinggroup As String = ""
            '                    Try
            '                        Dim da1 As New SqlDataAdapter("select * from IATAChemicalTable where UNID='" + NodeValue3("DotIdNumber", haz) + "' and HAZARDOUSMATERIALSDESCRIPTIONS='" + propershippingname + "'", con)
            '                        da1.Fill(ds1)
            '                        con.Close()
            '                        For p As Integer = 0 To ds1.Tables(0).Rows.Count - 1
            '                            If NodeValue3("PackingGroup", haz).ToUpper() = ds1.Tables(0).Rows(p)("PACKING").ToString().ToUpper() Then
            '                                iatapackinggroup = ds1.Tables(0).Rows(p)("PACKING").ToString()
            '                            End If
            '                        Next
            '                        If iatapackinggroup = "" Then
            '                            Return "Invalid Packing Group"
            '                        Else



            '                            Try
            '                                Dim ds2 As DataSet = New System.Data.DataSet()
            '                                Dim da2 As New SqlDataAdapter("select * from IATAChemicalTable where UNID='" + NodeValue3("DotIdNumber", haz) + "' and HAZARDOUSMATERIALSDESCRIPTIONS='" + propershippingname + "' and PACKING='" + iatapackinggroup + "'", con)
            '                                da2.Fill(ds2)
            '                                con.Close()
            '                                For h As Integer = 0 To ds2.Tables(0).Rows.Count - 1
            '                                    If NodeValue3("DotHazardClassOrDivision", haz).ToUpper() = ds2.Tables(0).Rows(h)("HAZARDCLASS").ToString().ToUpper() Then
            '                                        hazclass = ds2.Tables(0).Rows(h)("HAZARDCLASS").ToString()
            '                                    End If
            '                                    'If hazitems(0)("DotHazardSubrisk").InnerText = ds3.Tables(0).Rows(h)("SubriskClass").ToString() Then
            '                                    '    subriskclass = ds3.Tables(0).Rows(h)("SubriskClass").ToString()
            '                                    'End If
            '                                    If hazclass.ToString() = "Forbidden" Then
            '                                        Return "DangerousGood item is not supported"
            '                                    End If
            '                                Next
            '                                If hazclass = "" Then
            '                                    Return "Invalid HazardClass"
            '                                End If

            '                            Catch ex As Exception
            '                            End Try

            '                        End If
            '                    Catch ex As Exception

            '                    End Try

            '                    Try
            '                        Dim subriskclass As String = ""
            '                        If NodeValue3("DotHazardSubrisk", haz).Replace(" ", "") = "" Then

            '                        Else
            '                            subriskclass = NodeValue3("DotHazardSubrisk", haz).Replace(" ", "")
            '                        End If
            '                        Dim da3 As New SqlDataAdapter("select * from IATAChemicalTable where UNID='" + NodeValue3("DotIdNumber", haz) + "' and HAZARDOUSMATERIALSDESCRIPTIONS='" + propershippingname + "' and PACKING='" + iatapackinggroup + "' and HAZARDCLASS='" + hazclass + "'and SubriskClass='" + subriskclass + "'", con)
            '                        da3.Fill(ds3)
            '                        con.Close()
            '                        If ds3.Tables(0).Rows.Count <= 0 Then
            '                            Return "Invalid SubRiskClass"
            '                        End If
            '                        For h As Integer = 0 To ds3.Tables(0).Rows.Count - 1

            '                            If subriskclass <> ds3.Tables(0).Rows(h)("SubriskClass").ToString() Then
            '                                Return "Invalid subriskclass"
            '                            End If
            '                        Next

            '                    Catch ex As Exception
            '                    End Try


            '                End If
            '                If NodeValue("PassengerAircraftOnly", 0).ToUpper() = "TRUE" Then
            '                    Dim passengerairmaxweight As String = ds3.Tables(0).Rows(0)("PASSENGER AIR MAX").ToString()
            '                    If passengerairmaxweight = "Forbidden" Then
            '                        Return "DangerousGoods item is not supported"
            '                    ElseIf passengerairmaxweight = "Not Accepted" Then
            '                        Return "DangerousGoods item not supported by UPS."
            '                    End If
            '                    If passengerairmaxweight.ToUpper().Contains("L") Then
            '                        units = "L"
            '                        If NodeValue3("Units", haz).ToUpper() <> units Then
            '                            Return "Invalid Unit Type"
            '                        End If
            '                        passengerairmaxweight = passengerairmaxweight.ToUpper().Replace("L", "")
            '                    ElseIf passengerairmaxweight.ToUpper().Contains("KG") Then
            '                        units = "KG"
            '                        If NodeValue3("Units", haz).ToUpper() <> units Then
            '                            Return "Invalid Unit Type"
            '                        End If
            '                        passengerairmaxweight = passengerairmaxweight.ToUpper().Replace("KG", "")
            '                    ElseIf passengerairmaxweight.ToUpper().Contains("KG G") Then
            '                        units = "KG G"
            '                        If NodeValue3("Units", haz).ToUpper() <> units Then
            '                            Return "Invalid Unit Type"
            '                        End If
            '                        passengerairmaxweight = passengerairmaxweight.ToUpper().Replace("KG G", "")
            '                    End If
            '                    If passengerairmaxweight <> "" Then
            '                        If Convert.ToDouble(NodeValue3("Quantity", haz)) > Convert.ToDouble(passengerairmaxweight) Then
            '                            Return "Maximum limit exceeds for PassengerAirCraft"
            '                        End If
            '                    End If

            '                    If NodeValue3("PackingInstruction", haz).ToUpper() <> ds3.Tables(0).Rows(0)("PASSENGER AIR PACKING INSTRUCTION").ToString().ToUpper() Then
            '                        Return "Invalid Packing Instruction"
            '                    End If
            '                ElseIf NodeValue("CargoAircraftOnly", 0).ToUpper() = "TRUE" Then
            '                    Dim cargoairmaxweight As String = ds3.Tables(0).Rows(0)("CARGO AIR MAX").ToString()
            '                    If cargoairmaxweight = "Forbidden" Then
            '                        Return "DangerousGoods item is not supported"
            '                    ElseIf cargoairmaxweight = "Not Accepted" Then
            '                        Return "DangerousGoods item not supported by UPS."
            '                    End If
            '                    If cargoairmaxweight.ToUpper().Contains("L") Then
            '                        units = "L"
            '                        If NodeValue3("Units", haz).ToUpper() <> units Then
            '                            Return "Invalid Unit Type"
            '                        End If
            '                        cargoairmaxweight = cargoairmaxweight.ToUpper().Replace("L", "")
            '                    ElseIf cargoairmaxweight.ToUpper().Contains("KG") Then
            '                        units = "KG"
            '                        If NodeValue3("Units", haz).ToUpper() <> units Then
            '                            Return "Invalid Unit Type"
            '                        End If
            '                        cargoairmaxweight = cargoairmaxweight.ToUpper().Replace("KG", "")
            '                    ElseIf cargoairmaxweight.ToUpper().Contains("KG G") Then
            '                        units = "KG G"
            '                        If NodeValue3("Units", haz).ToUpper() <> units Then
            '                            Return "Invalid Unit Type"
            '                        End If
            '                        cargoairmaxweight = cargoairmaxweight.ToUpper().Replace("KG G", "")
            '                    End If
            '                    If cargoairmaxweight <> "" Then
            '                        If Convert.ToDouble(NodeValue3("Quantity", haz)) > Convert.ToDouble(cargoairmaxweight) Then
            '                            Return "Maximum limit exceeds for CargoAircraft"
            '                        End If
            '                    End If

            '                    If NodeValue3("PackingInstruction", haz).ToUpper() <> ds3.Tables(0).Rows(0)("CARGO AIR PACKING INSTRUCTION").ToString().ToUpper() Then
            '                        Return "Invalid Packing Instruction"
            '                    End If
            '                Else
            '                    Dim ltdmaxweight As String = ds3.Tables(0).Rows(0)("LTD QTY MAX").ToString()
            '                    If ltdmaxweight = "Forbidden" Then
            '                        Return "DangerousGoods item is not supported"
            '                    ElseIf ltdmaxweight = "Not Accepted" Then
            '                        Return "DangerousGoods item not supported by UPS."
            '                    End If
            '                    If ltdmaxweight.ToUpper().Contains("L") Then
            '                        units = "L"
            '                        If NodeValue3("Units", haz).ToUpper() <> units Then
            '                            Return "Invalid Unit Type"
            '                        End If
            '                        ltdmaxweight = ltdmaxweight.ToUpper().Replace("L", "")
            '                    ElseIf ltdmaxweight.ToUpper().Contains("KG") Then
            '                        units = "KG"
            '                        If NodeValue3("Units", haz).ToUpper() <> units Then
            '                            Return "Invalid Unit Type"
            '                        End If
            '                        ltdmaxweight = ltdmaxweight.ToUpper().Replace("KG", "")
            '                    ElseIf ltdmaxweight.ToUpper().Contains("KG G") Then
            '                        units = "KG G"
            '                        If NodeValue3("Units", haz).ToUpper() <> units Then
            '                            Return "Invalid Unit Type"
            '                        End If
            '                        ltdmaxweight = ltdmaxweight.ToUpper().Replace("KG G", "")
            '                    End If
            '                    If ltdmaxweight <> "" Then
            '                        If Convert.ToDouble(NodeValue3("Quantity", haz)) > Convert.ToDouble(ltdmaxweight) Then
            '                            Return "Maximum limit exceeds for LimitedQuantity"
            '                        End If
            '                    End If

            '                    If NodeValue3("PackingInstruction", haz).ToUpper() <> ds3.Tables(0).Rows(0)("LTD QTY PACKING INSTRUCTION").ToString().ToUpper() Then
            '                        Return "Invalid Packing Instruction"
            '                    End If
            '                End If
            '            Catch ex As Exception

            '                'MessageBox.Show(ex.Message)
            '            End Try
            '        End If
            '    Next
            'End If
        Catch ex As Exception

        End Try
        Try

            If NodeValue("UPSWorldEaseMaster", 0).ToUpper() = "TRUE" And NodeValue("UPSWorldEase", 0).ToUpper() = "TRUE" Then
                Return "Invalid Worldease shipment process."
            End If
            If NodeValue("UPSWorldEase", 0).ToUpper() = "TRUE" Then
                If NodeValue("WEChildCount", 0) = "" Then
                    Return "WEChildCount is required"
                End If
            End If

            If NodeValue("UPSWorldEaseMaster", 0).ToUpper() = "TRUE" Then
                Try
                    Dim serviceindcation As String = NodeValue("MasterTrackingNumber", 0).Substring(8, 2)
                    Dim sqlcon As SqlConnection = New SqlConnection(strConnection)
                    Dim sda As New SqlDataAdapter("select ServiceCode from " & dbo & "UPSServiceIndicator where ServiceIndicator='" + serviceindcation + "'", sqlcon)
                    Dim shipperdata As DataSet = New System.Data.DataSet()
                    sda.Fill(shipperdata)
                    If shipperdata.Tables(0).Rows(0)(0).ToString() <> NodeValue("ServiceCode", 0) Then
                        Return "please select another valid for Master."
                    End If
                    If (sqlcon.State = ConnectionState.Open) Then
                        sqlcon.Close()
                    End If

                Catch ex As Exception
                    sqlCon.Close()
                End Try
                If Integer.Parse(NodeValue("WEChildCount", 0)) < 1 Then
                    Return "Atleaset one child shipment is required."
                End If


            End If
            If NodeValue("UPSWorldEase", 0).ToUpper() = "TRUE" Then
                If NodeValue("WEChildCount", 0) <> "1" And NodeValue("MasterTrackingNumber", 0) = "" Then
                    Return "MasterTrackingNumber is required"
                End If
                If NodeValue("WEChildCount", 0) <> "1" And NodeValue("MasterShipmentNumber", 0) = "" Then
                    Return "Mastershipmentnumber is required"
                End If
            End If
            If NodeValue("UPSWorldEaseMaster", 0).ToUpper() = "TRUE" Then

            End If
        Catch ex As Exception

        End Try
        Try
            If MyXml.GetElementsByTagName("ShipFromCompanyName")(0).InnerText = "" Then
                Return "ShipFromCompanyName is required"
            ElseIf MyXml.GetElementsByTagName("ShipFromCompanyName")(0).InnerText.Length > 35 Then
                Return "ShipFromCompanyName maximum length should be 35"
            End If
            If MyXml.GetElementsByTagName("ShipFromAddressLine1")(0).InnerText = "" Then
                Return "ShipFromAddressLine1 is required"
            ElseIf MyXml.GetElementsByTagName("ShipFromAddressLine1")(0).InnerText.Length > 35 Then
                Return "ShipFromAddressLine1 maximum length should be 35"
            End If

            If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "" Then
                Return "PackageType is required"
            End If
            If MyXml.GetElementsByTagName("TotalWeightID")(0).InnerText = "" Then
                Return "TotalWeightID is required"
            End If
            If removespecialcharForPhone(NodeValue("ShipToPhoneNumber", 0).Replace("-", "").Replace("(", "").Replace(")", "").Replace(".", "").Replace("+", "")) = "" OrElse removespecialcharForPhone(NodeValue("ShipToPhoneNumber", 0).Replace("-", "").Replace("(", "").Replace(")", "").Replace(".", "").Replace("+", "")).Length < 10 Then
                Return "ShipTo PhoneNumber must be at least 10 alphanumeric characters"
            End If
        Catch ex As Exception

        End Try

        Try

        Catch ex As Exception

        End Try
        Dim packagelevelservices As System.Xml.XmlNodeList = MyXml.SelectNodes("ECSShipRequest/SpecialServices/packagelevelservices/packservices")
        Dim packagelevellpk As System.Xml.XmlNodeList = MyXml.SelectNodes("ECSShipRequest/SpecialServices/SplServicesLargePack/LargePackItems")
        Dim PackageWeight As [Double] = [Double].Parse(MyXml.GetElementsByTagName("Weight")(i).InnerText)
        Dim dblOunceWeiight As Double = PackageWeight * 16
        Dim length As Double = 0.0
        Dim width As Double = 0.0
        Dim height As Double = 0.0
        Dim Dimension As [String] = ""
        Dim PackageLength As [Double] = 0.0
        Dim Flongside As [Double] = 0.0
        Dim SlongSide As [Double] = 0.0
        If NodeValue("Length", 0) <> "" And NodeValue("Width", 0) <> "" And NodeValue("Height", 0) <> "" Then
            Dimension = NodeValue("Length", i) & "X" & NodeValue("Width", i) & "X" & NodeValue("Height", i)
        Else
            Dimension = NodeValue("Dimensions", i)
        End If

        Dim split As [String]() = Dimension.Split(New [Char]() {"X"c})
        Try
            If split.Length > 0 Then


                length = [Double].Parse(split(0).ToString())
                width = [Double].Parse(split(1).ToString())
                height = [Double].Parse(split(2).ToString())
                PackageLength = length + (2 * width + 2 * height)
                Flongside = If(length > width, length, width)
                SlongSide = If(width > height, width, height)
            End If
        Catch ex As Exception
        End Try

        If MyXml.GetElementsByTagName("Carrier")(0).InnerText = "UPSLink" Then
            'DGShipment
            Try
                If (NodeValue("DGShipment", 0).ToUpper() = "TRUE") Then
                    If (MyXml.GetElementsByTagName("PassengerAircraftOnly")(0).InnerText.ToUpper() = "TRUE" And MyXml.GetElementsByTagName("CargoAircraftOnly")(0).InnerText.ToUpper() = "TRUE") Then
                        Return "Please select PassengerAircraftOnly or CargoAircraftOnly only"
                    End If
                End If
            Catch ex As Exception

            End Try

            'Domestic Error Codes
            If NodeValue("HundredWeight", 0).ToUpper() = "TRUE" Then
                If MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText.ToUpper() = "US" OrElse MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText.ToUpper() = "PR" Then
                Else
                    Return "HundredWeight is not allowed for selected  Origin and Destinations."
                End If
                If NodeValue("HundredWeight", 0).ToUpper() = "TRUE" Then
                    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText.ToUpper() = "03" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText.ToUpper() = "12" Then
                        If Integer.Parse(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText) < 200 Then
                            Return "Total shipment billable weight  200 pounds or more"
                        End If
                    End If
                    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "01" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "13" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "59" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "02" Then
                        If Integer.Parse(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText) < 100 Then
                            Return "Total shipment billable weight  100 pounds or more"
                        End If
                    End If

                End If
            End If
            If NodeValue("HundredWeight", 0).ToUpper() = "TRUE" Then

                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "01" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "02" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "13" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "59" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "12" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "03" Then
                Else
                    Return "HundredWeight not allowed for the selected service."
                End If
            End If
            If NodeValue("SaturdayDelivery", 0).ToUpper() = "TRUE" AndAlso NodeValue("SaturdayPickup", 0).ToUpper() = "TRUE" Then
                Return "SaturdayDelivery and SaturdayPickup are mutually exclusive."
            End If
            If MyXml.GetElementsByTagName("ShipFromCountry")(0).InnerText = MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText Then
                ' Double ShipmentTotalWeight = Double.Parse(MyXml.GetElementsByTagName("TotalWeight")[0].InnerText);

                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "65" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "11" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "07" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "08" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "54" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "64" Then

                    Return "International service is not allowed for Domestic shipments"
                End If

                If MyXml.GetElementsByTagName("Payment")(0).InnerText = "Freight Collect" OrElse MyXml.GetElementsByTagName("Payment")(0).InnerText = "Delivery Duty Paid" OrElse MyXml.GetElementsByTagName("Payment")(0).InnerText = "Shipping Duty & Tax" Then



                    Return "Selected billing option is not allowed for Domestic shipments"
                End If
                Try
                    If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Express Box - Small" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Express Box - Medium" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Express Box - Large" Then

                        If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "01" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "02" Then
                        ElseIf MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Express Box - Small" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Express Box - Medium" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Express Box - Large" Then
                            Return "Package Type is not allowed for this service"
                        End If
                    End If


                    If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Express Box - Small" Then
                        'return "";
                        If length = 13 AndAlso width = 11 AndAlso height = 2 Then
                        Else
                            Return "package dimensions are suited for ups express box-small is 13X11X2"
                        End If
                    End If

                    If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Express Box - Medium" Then

                        'return "";
                        If length = 15 AndAlso width = 11 AndAlso height = 3 Then
                        Else
                            Return "package dimensions are suited for ups express box-medium is 15X11X3"
                        End If
                    End If
                    If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Express Box - Large" Then

                        If PackageWeight > 30 Then
                            Return "For UPS Express Box-Large package weight must be less than or equal to 30 LBS"
                        End If
                        'return "";
                        If length = 18 AndAlso width = 13 AndAlso height = 3 Then
                        Else
                            Return "package dimensions are suited for ups express box is 18X13X3"


                        End If
                    End If
                Catch ex As Exception
                End Try

                'If NodeValue("ShipperPaidDeclaredValue", 0) <> "" OrElse NodeValue("UPSInsuredValue", 0) <> "" Then
                If (Double.Parse(NodeValue("ShipperPaidDeclaredValue", 0))) > 0 OrElse (Double.Parse(NodeValue("UPSInsuredValue", 0))) > 0 OrElse NodeValue("TimeInTransitAmount", 0) <> "" OrElse NodeValue("upsFlexibleParcelBasic", 0).ToUpper() = "TRUE" Then
                    Return "Accessory may not be allowed at shipment level."
                End If
                'End If

                Try
                    If NodeValue("DeliveryConfirmation", 0) <> "" AndAlso NodeValue1("shipperrelease", i).ToUpper() = "TRUE" Then
                        Return "Accessory may not be allowed at shipment level."
                    End If
                    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "14" Then
                        If NodeValue1("upssignaturetype", i) = "1-Delivery Confirmation" OrElse NodeValue1("upssignaturetype", i) = "2-Signature Required" Then

                            Return "Accessory may not be combined with the product."
                        End If
                        If NodeValue1("shipperrelease", i).ToUpper() = "TRUE" AndAlso NodeValue1("upssignaturetype", i) = "3-Adult Signature Required" Then
                            Return "Accessory may not be combined with the product."
                        End If
                    End If
                Catch ex As Exception
                End Try


                If NodeValue("UPSPackandCollect", 0) <> "" Then
                    Return "UPS Pack and Collect not suppoted for Domestic Shipments."
                End If
                If NodeValue("upsImportControl", 0).ToUpper() = "TRUE" Then
                    Return "UPS ImportControl not suppoted for Domestic Shipments."
                End If

                If NodeValue("DeliveryConfirmation", 0) <> "" Then

                    Return "Accessory may not be allowed at shipment level."
                End If

                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "13" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "59" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "12" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "03" Then
                    If NodeValue("SaturdayDelivery", 0).ToUpper() = "TRUE" Then
                        Return "The Saturday Delivery option is unavailable with the requested service."

                    End If
                End If
            End If

            'if (MyXml.GetElementsByTagName("Service")[0].InnerText == "UPS Next Day Air®" || MyXml.GetElementsByTagName("Service")[0].InnerText == "UPS 2nd Day Air ®" || MyXml.GetElementsByTagName("Service")[0].InnerText == "UPS Next Day Air Saver®" || MyXml.GetElementsByTagName("Service")[0].InnerText == "UPS 2nd Day Air A.M.®" || MyXml.GetElementsByTagName("Service")[0].InnerText == "UPS 3 Day Select®" || MyXml.GetElementsByTagName("Service")[0].InnerText == "UPS Ground")
            '{
            '    if (MyXml.GetElementsByTagName("DeliveryConfirmation")[0].InnerText == "1-Delivery Confirmation" || MyXml.GetElementsByTagName("DeliveryConfirmation")[0].InnerText == "2-Signature Required" || MyXml.GetElementsByTagName("DeliveryConfirmation")[0].InnerText == "3-Adult Signature Required")
            '    {
            '        return "Accessory may not be allowed at shipment level.";

            '    }

            Try
                If NodeValue1("codfundscode", i) <> "" Then
                    If NodeValue1("upssignaturetype", i) = "1-Delivery Confirmation" OrElse NodeValue1("upssignaturetype", i) = "2-Signature Required" Then

                        Return "Accessory may not be combined with the product."

                    End If
                End If
                If NodeValue1("shipperrelease", i).ToUpper() = "TRUE" Then
                    If NodeValue1("upssignaturetype", i) = "2-Signature Required" OrElse NodeValue1("upssignaturetype", i) = "3-Adult Signature Required" Then
                        Return "Shipper Release not allowed with Signature required or Adult Signature."
                    End If
                End If
            Catch ex As Exception
            End Try
            '}

            If NodeValue("ReturnService", 0) <> "" Then

                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "14" Then
                End If
            End If
            If NodeValue("upsproactiveresponse", 0).ToUpper() = "TRUE" Then
                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "02" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "13" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "59" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "12" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "03" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "14" Then
                    Return "Accessory may not be allowed"
                End If
                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "08" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "11" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "96" Then
                    Return "Accessory may not be allowed"
                Else
                    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "54" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "65" Then
                        If MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                            Return "Accessory may not be allowed at shipment level."
                        End If
                    End If
                End If
            End If




            'INTERNATIONAL ERROR CODES


            If MyXml.GetElementsByTagName("ShipFromCountry")(0).InnerText <> MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText Then

                'shipper release
                If MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText.ToUpper() <> "PR" Then
                    Try
                        If NodeValue("shipperrelease", i).ToUpper() = "TRUE" Then
                            Return "Shipper Release not allowend for International Shipments"
                        End If
                    Catch ex As Exception
                    End Try
                End If

                If MyXml.GetElementsByTagName("ShipFromCountry")(0).InnerText.ToUpper() = "US" AndAlso MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText.ToUpper() = "PR" Then
                    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "13" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "59" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "12" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "03" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "14" Then
                        Return "Domestic service is not allowed for Interanational shipments"
                    End If

                    If NodeValue("DeliveryConfirmation", 0) = "2-Signature Required" OrElse NodeValue("DeliveryConfirmation", 0) = "3-Adult Signature Required" Then
                        Return "Accessory may not be allowed shipment level."

                    End If
                End If
                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "08" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "11" Then
                    If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "10KG Box" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "25KG Box" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Letter" Then
                        Return "Selected PackageType not allowed fro the Selected Service."
                    End If
                ElseIf MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "01" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "13" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "02" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "59" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "12" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "03" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "14" Then

                    Return "Domestic service is not allowed for Interanational shipments"
                End If
                Try

                    If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Express Box - Small" Then
                        'return "";
                        If length = 13 AndAlso width = 11 AndAlso height = 2 Then
                        Else
                            Return "package dimensions are suited for ups express box-small is 13X11X2"
                        End If
                    End If

                    If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Express Box - Medium" Then

                        'return "";
                        If length = 15 AndAlso width = 11 AndAlso height = 3 Then
                        Else
                            Return "package dimensions are suited for ups express box-medium is 15X11X3"
                        End If
                    End If
                    If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "UPS Express Box - Large" Then

                        If PackageWeight > 30 Then
                            Return "For UPS Express Box-Large package weight must be less than or equal to 30 LBS"
                        End If
                        'return "";
                        If length = 18 AndAlso width = 13 AndAlso height = 3 Then
                        Else
                            Return "package dimensions are suited for ups express box is 18X13X3"


                        End If
                    End If
                Catch ex As Exception
                End Try


                If MyXml.GetElementsByTagName("Payment")(0).InnerText = "THIRD_PARTY" OrElse MyXml.GetElementsByTagName("Payment")(0).InnerText = "Consignee" Then
                    If MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText.ToUpper() <> "PR" Then
                        Return "Selected billing option is not allowed for Interanational shipments"

                    End If
                End If


                If NodeValue("DeliveryConfirmation", 0) = "1-Delivery Confirmation" OrElse NodeValue1("upssignaturetype", i) = "1-Delivery Confirmation" Then

                    If MyXml.GetElementsByTagName("SaturdayDelivery")(0).InnerText.ToUpper() = "TRUE" Then
                        Return "Accessory may not be allowed for the selected service."
                    End If
                End If
                If NodeValue("DeliveryConfirmation", 0) = "1-Delivery Confirmation" OrElse NodeValue1("upssignaturetype", i) = "1-Delivery Confirmation" Then



                    Return "Accessory may not be allowed for the selected service."
                End If

                If NodeValue1("upssignaturetype", i) = "3-Adult Signature Required" OrElse NodeValue1("upssignaturetype", i) = "2-Signature Required" Then
                    Return "Accessory may not be allowed at package level."
                End If

                Try
                    If NodeValue("codfundscode", i) <> "" AndAlso NodeValue("CODFundsCode", 0) <> "" Then

                        Return "Accessory may not be allowed For international Shipments"
                    End If
                Catch ex As Exception
                End Try



                If NodeValue("UPSReturnsExchange", 0) = "UPS Returns Exchange(forward)" OrElse NodeValue("UPSReturnsExchange", 0) = "UPS Returns Exchange(return)" Then
                    If MyXml.GetElementsByTagName("ShipFromCountry")(0).InnerText.ToUpper() = "US" OrElse MyXml.GetElementsByTagName("ShipFromCountry")(0).InnerText.ToUpper() = "PR" Then
                        Return "Accessory may not be allowed for the selected country."
                    End If
                End If




                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "54" Then
                    If NodeValue("ReturnService", 0) <> "" AndAlso NodeValue("SaturdayDelivery", 0).ToUpper() = "TRUE" Then
                        Return "Combination of accessory is not valid for the selected service."
                    End If
                    Try
                        If NodeValue("ReturnService", 0) <> "" Then
                            If NodeValue("CODFundsCode", 0) <> "" OrElse NodeValue1("codfundscode", i) <> "" OrElse NodeValue1("shipperrelease", i).ToUpper() = "TRUE" OrElse NodeValue("upsImportControl", 0).ToUpper() = "TRUE" OrElse NodeValue("upsLabelDeliveryMethod", 0).ToUpper() <> "" Then
                                Return "Accessory may not be combined with the product."
                            End If
                        End If
                    Catch ex As Exception
                    End Try
                    If NodeValue("upsImportControl", 0).ToUpper() = "TRUE" AndAlso NodeValue("SaturdayDelivery", 0).ToUpper() = "TRUE" Then
                        Return "Combination of accessory is not valid for the selected service."

                    End If
                End If


                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "07" Then

                    Try
                        If NodeValue("ReturnService", 0) <> "" Then
                            If NodeValue("CODFundsCode", 0) <> "" OrElse NodeValue1("codfundscode", i) <> "" OrElse NodeValue1("shipperrelease", i).ToUpper() = "TRUE" OrElse NodeValue("upsImportControl", 0).ToUpper() = "TRUE" OrElse NodeValue("upsLabelDeliveryMethod", 0).ToUpper() <> "" Then
                                Return "Accessory may not be combined with the product."
                            End If
                        End If
                    Catch ex As Exception

                    End Try
                End If

                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "65" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "08" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "11" Then
                    If NodeValue("SaturdayDelivery", 0).ToUpper() = "TRUE" Then
                        Return "Accessory may not be allowed with Selected Service."
                    End If


                    If NodeValue("ReturnService", 0) <> "" AndAlso NodeValue("SaturdayDelivery", 0).ToUpper() = "TRUE" Then
                        Return "Combination of accessory is not valid for the selected service."
                    End If

                    If NodeValue("ReturnService", 0) <> "" Then
                        If NodeValue("CODFundsCode", 0) <> "" OrElse NodeValue1("codfundscode", i) <> "" OrElse NodeValue1("shipperrelease", i).ToUpper() = "TRUE" OrElse NodeValue("upsImportControl", 0).ToUpper() = "TRUE" OrElse NodeValue("upsLabelDeliveryMethod", 0).ToUpper() <> "" Then
                            Return "Accessory may not be combined with the product."
                        End If
                    End If

                    If NodeValue("upsImportControl", 0).ToUpper() = "TRUE" AndAlso NodeValue("SaturdayDelivery", 0).ToUpper() = "TRUE" Then
                        Return "Accessory may not be allowed at shipment level."

                    End If
                End If



                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "64" Then


                    If NodeValue("ReturnService", 0) = "UPS Electronic Return Label" OrElse NodeValue("ReturnService", 0) = "UPS Print Return Label" OrElse NodeValue("ReturnService", 0) = "UPS Print and Mail" OrElse NodeValue("upsImportControl", 0).ToUpper() = "TRUE" Then
                        'return "";
                        If NodeValue("SaturdayDelivery", 0).ToUpper() = "TRUE" Then
                        Else
                            'return "";



                        End If
                    Else

                        Return "Service not allowed for the selected accessory."

                    End If
                End If



                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "96" Then
                    'return "";
                    If NodeValue1("upssignaturetype", i) = "2-Signature Required" OrElse NodeValue1("upssignaturetype", i) = "3-Adult Signature Required" Then
                    End If
                    If NodeValue("SaturdayDelivery", 0).ToUpper() = "TRUE" OrElse NodeValue("ReturnService", 0) <> "" OrElse NodeValue("CODFundsCode", 0) <> "" OrElse NodeValue1("codfundscode", i) <> "" OrElse NodeValue1("shipperrelease", i).ToUpper() = "TRUE" OrElse NodeValue("upsImportControl", 0).ToUpper() = "TRUE" OrElse NodeValue("upsLabelDeliveryMethod", 0).ToUpper() <> "" Then
                        Return "Accessory may not be allowed at shipment level."
                    End If
                    If MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() <> "PALLET" Then
                        Return "Select Pallet as Package type."

                    End If

                End If
            End If

            If NodeValue("UPSPackandCollect", 0) <> "" Then
                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "54" AndAlso MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "07" AndAlso MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "65" AndAlso MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "08" AndAlso MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "11" Then
                    Return "UPS pack and collect not allowed with selected service"
                End If
                If NodeValue("upsLabelDeliveryMethod", 0) = "" Then
                    Return "Label Delivery Method One Attempt or Three Attempt is Required"
                End If
                If NodeValue("upsLabelDeliveryMethod", 0) <> "One Attempt" AndAlso NodeValue("upsLabelDeliveryMethod", 0) <> "Three Attempt" Then
                    Return "Label Delivery Method One Attempt or Three Attempt is Required"
                End If
                If MyXml.GetElementsByTagName("PackageCount")(0).InnerText <> "1" Then
                    Return "UPS Pack and Collect allowed only for single piece shipments only"
                End If
                If MyXml.GetElementsByTagName("PackageType")(0).InnerText <> "Customer-supplied box" Then
                    Return "UPS Pack and Collect allowed packagetype Customer-supplied box Only"
                End If
            End If





            If NodeValue("upsImportControl", 0).ToUpper() = "TRUE" Then
                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "54" AndAlso MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "64" AndAlso MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "07" AndAlso MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "65" AndAlso MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "08" AndAlso MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "11" Then
                    Return "UPS ImportControl not allowed with selected service"
                End If
                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "12" Then
                    Return "UPS ImportControl Valid for packages traveling from Canada to the United States"
                End If
                If NodeValue("upsLabelDeliveryMethod", 0) = "" Then
                    Return "Label Delivery Method is Required"
                End If
                If NodeValue("UPSWorldEase", 0).ToUpper() = "TRUE" Then
                    Return "UPS Import Control not allowed with WorldEase"
                End If
                If NodeValue("upsPaperlessInvoice", 0).ToUpper() = "TRUE" Then
                    Return "UPS Import Control not allowed with PaperlessInvoice"
                End If
                If NodeValue("ReturnService", 0) <> "" Then
                    Return "UPS Import Control not allowed with any ReturnService"
                End If
                If NodeValue("CODFundsCode", 0) <> "" Then
                    Return "UPS Import Control not allowed with Collect On Delivery"
                End If
                If NodeValue("DeliveryConfirmation", 0) <> "" Then
                    Return "UPS Import Control not allowed with Delivery Confirmation"
                End If
                If NodeValue("upsLabelDeliveryMethod", 0) = "Electronic Label" Then
                    If NodeValue("upsQuantumViewShipNotification", 0) = "" Then
                        Return "Select the Electron Label in the Quantum View shipment at shipment level"
                    End If
                End If
            End If


            'Sai Manohar Dt:21/11/2013 Origin:::: US,CA,PR,VB

            If MyXml.GetElementsByTagName("ShipFromCountry")(0).InnerText.ToUpper() = "US" OrElse MyXml.GetElementsByTagName("ShipFromCountry")(0).InnerText.ToUpper() = "CA" OrElse MyXml.GetElementsByTagName("ShipFromCountry")(0).InnerText.ToUpper() = "PR" OrElse MyXml.GetElementsByTagName("ShipFromCountry")(0).InnerText.ToUpper() = "VB" Then
                If NodeValue("AdditionalHandling", 0).ToUpper() = "TRUE" OrElse NodeValue("LargePackageIndicator", 0).ToUpper() = "TRUE" Then
                    Return "Accessory is not valid for the selected origin country at the shipment level."
                End If
                If NodeValue2("LargePack", i).ToUpper() = "TRUE" AndAlso NodeValue2("LAddlHandling", i).ToUpper() = "TRUE" Then
                    Return "Large package and additional handling are mutually exclusive"
                End If

                If NodeValue("CODFundsCode", 0) <> "" Then
                    Return "COD is not valid for the selected origin country at the shipment level"
                End If
                If MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() = "UPS LETTER" Then
                    Dim PackageCount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
                    If PackageCount > 1 Then
                        Return "Letter shipment is only allowed for single package."
                    End If
                    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "12" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "03" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "08" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "11" Then
                        Return "Shipment not allowed with the Selected Service."
                    End If
                    If NodeValue2("LargePack", i).ToUpper() = "TRUE" OrElse NodeValue2("LAddlHandling", i).ToUpper() = "TRUE" Then
                        Return ("Large Package and additional handling charges are not allowed for letter shipments.")
                    End If
                End If
                If MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() = "10KG Box" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() = "25KG Box" Then
                    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "08" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "11" Then
                        Return "Shipment not allowed with the Selected Service."
                    End If
                End If
                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M2" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M3" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M4" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M5" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M6" Then
                ElseIf MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "96" Then
                    If [Double].Parse(MyXml.GetElementsByTagName("TotalWeight")(0).InnerText) > 99999.9 Then
                        Return "Maximum weight exceeded."
                    End If
                ElseIf MyXml.GetElementsByTagName("TotalWeight")(0).InnerText <> "" Then

                    If Flongside > 108 OrElse SlongSide > 108 Then
                        Return "Package Maximum Length 108 inches is exceeded"
                    End If

                    If PackageLength > 165 Then
                        Return "Package length should be less than 165 inches."
                    Else
                        If PackageWeight > 150 Then
                            Return "Maximum package weight 150 LBS exceeded"
                        End If
                    End If
                    If PackageWeight >= 70 Then
                        If NodeValue2("LAddlHandling", i).ToUpper() <> "TRUE" AndAlso NodeValue2("LargePack", i).ToUpper() <> "TRUE" Then

                            ' Return "Select Either Large package indicator or Additional Handling"
                        End If
                        If PackageLength >= 0 Then

                            If NodeValue2("LargePack", i).ToUpper() = "TRUE" Then
                                'return "";
                                If PackageLength > 130 AndAlso PackageLength < 165 Then
                                Else
                                    Return "Package length should be in between 130 and 165 inches for large packages."
                                End If
                            ElseIf PackageLength > 130 AndAlso PackageLength < 165 AndAlso NodeValue2("LAddlHandling", i).ToUpper() <> "TRUE" Then
                                Return "Select Large package indicator"
                            End If

                        ElseIf NodeValue2("LAddlHandling", i).ToUpper() = "TRUE" Then
                            Return "For Additional handling 60 X 30 dimensions needed"


                        End If
                    End If
                    If Flongside >= 60 OrElse SlongSide >= 30 Then
                        'if (Flongside >= 30 || SlongSide >= 30)
                        '{
                        'return "";
                        If NodeValue2("LAddlHandling", i).ToUpper() = "TRUE" Then
                        ElseIf NodeValue2("LargePack", i).ToUpper() <> "TRUE" Then
                            Return "Select Additional Handling indicator"
                            '}
                        End If
                    End If
                End If
                'Declared value limitations
                Try

                    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "96" Then
                        'If NodeValue("UPSInsuredValue", 0) <> "" OrElse NodeValue("ShipperPaidDeclaredValue", 0) <> "" Then
                        If (Double.Parse(NodeValue("UPSInsuredValue", 0))) > 100000.0 OrElse (Double.Parse(NodeValue("ShipperPaidDeclaredValue", 0))) > 100000.0 OrElse [Double].Parse(NodeValue1("Insuredordeclaredvalue", i)) > 100000.0 OrElse [Double].Parse(NodeValue1("ShipperPaidValue", i)) > 100000.0 Then

                            Return "Declared value should be maximum $100,000"
                        End If
                        'End If

                    Else
                        'If NodeValue("UPSInsuredValue", 0) <> "" OrElse NodeValue("ShipperPaidDeclaredValue", 0) <> "" Then
                        If (Double.Parse(NodeValue("UPSInsuredValue", 0))) > 50000.0 OrElse (Double.Parse(NodeValue("ShipperPaidDeclaredValue", 0))) > 50000.0 OrElse [Double].Parse(NodeValue1("Insuredordeclaredvalue", i)) > 50000.0 OrElse [Double].Parse(NodeValue1("ShipperPaidValue", i)) > 50000.0 Then

                            Return "Declared value should be maximum $50000"
                        ElseIf NodeValue("ReturnService", 0) <> "" Then
                            If NodeValue("ReturnService", 0) <> "UPS Return Service 3-Attempt" Then
                                If (Double.Parse(NodeValue("UPSInsuredValue", 0))) > 1000.0 OrElse (Double.Parse(NodeValue("ShipperPaidDeclaredValue", 0))) > 1000.0 OrElse [Double].Parse(NodeValue1("Insuredordeclaredvalue", i)) > 1000.0 OrElse [Double].Parse(NodeValue1("ShipperPaidValue", i)) > 1000.0 Then
                                    Return "Declared value should be maximum $1000"
                                End If
                            End If
                        ElseIf NodeValue1("shipperrelease", i).ToUpper() = "TRUE" Then
                            If (Double.Parse(NodeValue("UPSInsuredValue", 0))) > 999.0 OrElse (Double.Parse(NodeValue("ShipperPaidDeclaredValue", 0))) > 999.0 OrElse [Double].Parse(NodeValue1("Insuredordeclaredvalue", i)) > 999.0 OrElse [Double].Parse(NodeValue1("ShipperPaidValue", i)) > 999.0 Then
                                Return "Declared value should be maximum $999 for shipper release."
                            End If
                        End If
                        'End If


                    End If
                Catch ex As Exception
                End Try



                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "96" Then
                    If NodeValue("UPSDropOffAtFacility", 0).ToUpper() = "TRUE" Then
                        If NodeValue("UPSLiftGatePickup", 0).ToUpper() = "TRUE" Then

                            Return "Lift gate pickup is not allowed with Dropoff facility"
                        End If
                    End If

                    If NodeValue("UPSHoldForPickup", 0).ToUpper() = "TRUE" Then
                        If NodeValue("UPSLiftGateDelivery", 0).ToUpper() = "TRUE" Then

                            Return "Lift gate delivery is not allowed with Hold for pickup"
                        End If
                    End If
                End If
                'if (packagelevelservices[i].SelectSingleNode("LargePack").InnerText.ToUpper() == "TRUE")
                '{
                '    if (packagelevelservices[i].SelectSingleNode("LAddlHandling").InnerText.ToUpper() == "TRUE")
                '    {
                '        return "Additional handling is not valid with large package.";
                '    }
                '}

                'Refrigiration
                If NodeValue1("Refregiration", i).ToUpper() = "TRUE" Then
                    If NodeValue("ReturnService", 0) <> "" OrElse NodeValue("upsImportControl", 0).ToUpper() = "TRUE" OrElse NodeValue("UPSWorldEase", 0).ToUpper() = "TRUE" OrElse NodeValue("UPSWorldEaseMaster", 0).ToUpper() = "TRUE" Then
                        Return "Refrigeration not allowed with selected combination."
                    End If
                    If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "02" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "59" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "07" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "08" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "54" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "01" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "14" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "13" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "65" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "64" Then
                        Return "Refrigeration not alowed with Selected Service."
                    End If
                End If
                'Verbal Delivery Confirmation
                If NodeValue1("VerbalConformation", i).ToUpper() = "TRUE" AndAlso MyXml.GetElementsByTagName("ServiceCode")(0).InnerText <> "14" Then
                    Return "VerbalConformation not allowed for the selected service."




                End If
            End If


            If NodeValue("upsReturnsFlexibleAccess", 0).ToUpper() = "TRUE" Then
                If NodeValue("Carbonneutral", 0).ToUpper() = "TRUE" Then
                    Return "Carbonneutral is not valid for the selected Accessory"
                End If
            End If
            'if ((double.Parse)(MyXml.GetElementsByTagName("ShipperPaidDeclaredValue")[0].InnerText) > 0 || (double.Parse)(MyXml.GetElementsByTagName("UPSInsuredValue")[0].InnerText) > 0 || MyXml.GetElementsByTagName("TimeInTransitAmount")[0].InnerText != "" || MyXml.GetElementsByTagName("upsFlexibleParcelBasic")[0].InnerText.ToUpper() == "TRUE")
            '{
            '    return "Accessory may not be allowed at shipment level.";
            '}
            If NodeValue("upsproactiveresponse", 0).ToUpper() = "TRUE" Then

                Return "Accessory may not be allowed at shipment level."
            End If
            'if (MyXml.GetElementsByTagName("ReturnService")[0].InnerText == "UPS Electronic Return Label")
            '{
            '    return "Select Electronic Return Label at Shipment level";
            '}
            If NodeValue("UPSReturnsExchange", 0) <> "" Then
                Dim PackageCount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
                If PackageCount > 1 Then
                    Return "Return Exchange is valid for only sigle piece shipments"
                End If
            End If
            Try
                If [Double].Parse(NodeValue1("ShipperPaidValue", i)) > 0 OrElse (Double.Parse(NodeValue("ShipperPaidDeclaredValue", 0))) > 0 Then
                    If MyXml.GetElementsByTagName("Payment")(0).InnerText <> "THIRD_PARTY" AndAlso MyXml.GetElementsByTagName("Payment")(0).InnerText <> "Freight Collect" Then
                        Return "Shipper Paid declare value is valid for third party and freight collect only."

                    End If
                End If

            Catch ex As Exception
            End Try

            If NodeValue("upsQuantumViewShipNotification", 0) <> "" OrElse NodeValue1("quantumview", i) <> "" Then
                If MyXml.GetElementsByTagName("Reason")(0).InnerText = "" Then
                    Return "Enter Notification Memo text in the Reason Field"
                End If
                If NodeValue("upsQuantumViewShipNotification", 0) = "Electronic Return/Electronic Label" OrElse NodeValue1("quantumview", i) = "Electronic Return/Electronic Label" Then


                    'return "";
                    If NodeValue("ReturnService", 0) = "UPS Electronic Return Label" OrElse NodeValue("upsLabelDeliveryMethod", 0) = "Electronic Label" Then
                    Else
                        Return "Select any any one of the service Return Service or Label Delivery Method"


                    End If
                ElseIf NodeValue("upsQuantumViewShipNotification", 0) = "Return/QV Label Created Notification" OrElse NodeValue("upsQuantumViewShipNotification", 0) = "Quantum View In-Transit Notification" OrElse NodeValue1("quantumview", i) = "Return/QV Label Created Notification" OrElse NodeValue1("quantumview", i) = "Quantum View In-Transit Notification" Then
                    Dim retser As Integer = If(NodeValue("ReturnService", 0) <> "", 1, 0)
                    Dim pakser As Integer = If(NodeValue("UPSPackandCollect", 0) <> "", 1, 0)
                    'return "";
                    If retser = 1 OrElse pakser = 1 OrElse NodeValue("upsImportControl", 0).ToUpper() = "TRUE" Then
                    Else
                        Return "Select any any one of the service Return Service or Import Control or Pack and collect or return exchange"
                    End If
                ElseIf NodeValue("upsQuantumViewShipNotification", 0) = "Inbound Return Notification" OrElse NodeValue1("quantumview", i) = "Inbound Return Notification" Then
                    If NodeValue("upsQuantumViewShipNotification", 0) = "Inbound Return Notification" Then
                        Return "Inbound return is not valid at shipment level."
                    End If
                    If NodeValue("ReturnService", 0) = "" Then
                        Return "Select any Return Service "
                    End If
                ElseIf NodeValue("upsQuantumViewShipNotification", 0) = "Quantum View Ship Notification" OrElse NodeValue1("quantumview", i) = "Quantum View Ship Notification" Then
                    If NodeValue("ReturnService", 0) <> "" OrElse NodeValue("upsImportControl", 0).ToUpper() = "TRUE" OrElse NodeValue("UPSReturnsExchange", 0) <> "" OrElse NodeValue("UPSPackandCollect", 0) <> "" Then
                        Return "Not allowed with Return Service or Import Control or Pack and collect or return exchange"
                    End If

                ElseIf NodeValue("upsQuantumViewShipNotification", 0) = "Quantum View Pre-Alert Notification" Then
                    Dim retex As Integer = If(NodeValue("UPSReturnsExchange", 0) <> "", 1, 0)
                    Dim pakser As Integer = If(NodeValue("UPSPackandCollect", 0) <> "", 1, 0)

                    'return "";
                    If retex = 1 OrElse pakser = 1 Then
                    Else
                        Return "Select any any one of the service Pack and collect or return exchange"

                    End If
                End If
                Try
                    If NodeValue1("quantumview", i) = "Quantum View Pre-Alert Notification" Then
                        Return "Quantum View Pre-Alert Notification is not valid at package level."


                    End If
                Catch ex As Exception


                End Try
            End If
            If MyXml.GetElementsByTagName("Payment")(0).InnerText = "Consignee" AndAlso NodeValue("ReturnService", 0) <> "" Then
                Return "Invalid Billing option for Return Service"
            End If


            Try
                If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M2" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M3" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M4" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M5" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M6" Then

                    Dim PackageCount As Integer = Convert.ToInt32(MyXml.GetElementsByTagName("PackageCount")(0).InnerText)
                    If PackageCount > 1 Then
                        Return "UPS Mail Innovation is only allowed for single package."
                    End If

                    If MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText = "US" OrElse MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText = "AS" OrElse MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText = "GU" OrElse MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText = "PR" OrElse MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText = "VI" OrElse MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText = "MP" OrElse MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText = "FM" OrElse MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText = "MH" OrElse MyXml.GetElementsByTagName("ShipToCountry")(0).InnerText = "PW" Then


                        If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Priority" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "First Class" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Parcel Select Lightweight" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Parcel Select" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "BPM Flats" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "BPM Parcel" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Media Mail" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Standard Flats" Then
                        Else
                            Return "Invalid package type for domestic shipments."
                        End If
                        If MyXml.GetElementsByTagName("CostCenter")(0).InnerText = "" Then
                            Return "Select Cost Center"
                        End If
                        If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M3" Then
                            If PackageWeight < 0.9 OrElse PackageWeight > 70 Then
                                Return "Weight Sould be in between 0.9 to 70 LBS"
                            End If
                            If PackageLength > 108 Then
                                Return "Package length should be less than 108 inches."
                            End If
                            If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Priority" Then
                            Else
                                Return "Package type should be Priority"
                            End If
                        End If

                        If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M2" Then
                            If dblOunceWeiight > 13 Then
                                Return "Exceeded maximum weight 13 ozs"
                            End If
                            If PackageLength > 108 Then
                                Return "Package length should be less than 108 inches."
                            End If
                            If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "First Class" Then
                            Else
                                Return "Package type should be First Class."
                            End If
                        End If
                        If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M4" Then
                            If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Parcel Select Lightweight" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Parcel Select" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "BPM Flats" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "BPM Parcel" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Media Mail" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Standard Flats" Then
                            Else
                                Return "Invalid PackageType for the Selected Service."
                            End If
                        End If
                        If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M4" Then
                            If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Parcel Select Lightweight" Then
                                If dblOunceWeiight < 1 OrElse dblOunceWeiight > 15.99 Then
                                    Return "Weight Sould be in between 1 to 15.99 ozS"
                                End If
                                If PackageLength > 108 Then
                                    Return "Package length should be less than 108 inches."
                                End If
                                'if (MyXml.GetElementsByTagName("PackageType")[0].InnerText == "Parcel Select Lightweight")
                                '{ }
                                'else
                                '{ return "Package type should be Parcel Select Lightweight"; }
                                If MyXml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText = "1-Delivery Confirmation" Then

                                    If MyXml.GetElementsByTagName("upsEndrosementText")(0).InnerText <> "" Then
                                    Else
                                        Return "Endrosement text should not be empty."
                                    End If
                                End If

                            End If
                        End If

                        If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M4" Then
                            If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Parcel Select" Then
                                If PackageWeight < 0.9 OrElse PackageWeight > 70 Then
                                    Return "Weight Sould be in between 0.9 to 70 LBS"
                                End If
                                If PackageLength > 130 Then
                                    Return "Package length should not be greater than 130 inches."
                                    'if (MyXml.GetElementsByTagName("PackageType")[0].InnerText == "Parcel Select")
                                    '{ }
                                    'else
                                    '{ return "Package type should be Parcel Select"; }

                                End If
                            End If
                        End If

                        If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M4" Then
                            'if (PackageWeight < 1 || PackageWeight > 15)
                            '{
                            '    return "Weight Sould be in between 1 to 15 LBS";
                            '}
                            'if (PackageLength > 108)
                            '{
                            '    return "Package length should be less than 108 inches.";
                            '}
                            If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "BPM Flats" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText = "BPM Parcel" Then
                                If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "BPM Flats" Then
                                    If PackageWeight < 1 OrElse PackageWeight > 15 Then
                                        Return "Weight Sould be in between 1 to 15 LBS"
                                    End If
                                    'return ("package dimensions should not be less than 11.5X0.25X6.125");
                                    If length < 11.5 OrElse height < 6.125 OrElse width < 0.25 Then
                                    Else

                                        Return ("package dimensions should not be less than 11.5X0.25X6.125")
                                    End If
                                    If length > 15 OrElse height > 12 OrElse width > 0.75 Then
                                        Return ("package dimensions should not exceed 15X0.75X12")
                                    End If
                                    If MyXml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText = "1-Delivery Confirmation" Then
                                        Return ("Delivery Confirmation is not required")
                                    End If
                                    If MyXml.GetElementsByTagName("upsEndrosementText")(0).InnerText <> "" Then
                                        Return ("Endrosement Text is not required")
                                    End If
                                End If
                                'else
                                '{ return "Package type should be BPM Flats or BPM Parcel"; }

                            End If
                        End If
                        If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M4" Then
                            If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Media Mail" Then
                                If PackageWeight < 1 OrElse PackageWeight > 70 Then
                                    Return "Weight Sould be in between 1 to 70 LBS"
                                End If

                                If PackageLength > 108 Then
                                    Return "Package length should be less than 108 inches."
                                    'if (MyXml.GetElementsByTagName("PackageType")[0].InnerText == "Media Mail")
                                    '{ }
                                    'else
                                    '{ return "Package type should be Media Mail"; }

                                End If
                            End If
                        End If
                        If MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M4" Then
                            If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Standard Flats" Then
                                If PackageWeight < 1 OrElse PackageWeight > 15.99 Then
                                    Return "Weight Sould be in between 1 to 15.99 LBS"
                                End If
                                'return ("package dimensions should not be less than 11.5X0.25X6.125");
                                If length > 11.5 OrElse height > 6.125 OrElse width > 0.25 Then
                                Else
                                    Return ("package dimensions should not be less than 11.5X0.25X6.125")
                                End If
                                If length > 15 OrElse height > 12 OrElse width > 0.75 Then
                                    Return ("package dimensions should not exceed 15X0.75X12")
                                End If
                                If MyXml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText = "1-Delivery Confirmation" Then
                                    Return ("Delivery Confirmation is not required")
                                End If
                                If MyXml.GetElementsByTagName("upsEndrosementText")(0).InnerText <> "" Then
                                    Return ("Endrosement Text is not required")
                                End If
                            End If

                        End If
                    ElseIf MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M5" OrElse MyXml.GetElementsByTagName("ServiceCode")(0).InnerText = "M6" Then

                        If MyXml.GetElementsByTagName("DeliveryConfirmation")(0).InnerText = "1-Delivery Confirmation" Then
                            Return ("Delivery Confirmation is not available for International Shipments")
                        End If

                        If MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() = "FLATS" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() = "PARCELS" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() = "LETTERS" OrElse MyXml.GetElementsByTagName("PackageType")(0).InnerText.ToUpper() = "PACKETS" Then
                        Else
                            Return "Domestic package type is not allowed for International Shipments."
                        End If
                        If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Letters" Then
                            If length >= 9.65 OrElse width >= 6.5 Then
                                Return ("package length and width should be lessthan 9.65 and 6.5")
                            End If

                            If MyXml.GetElementsByTagName("upsEndrosementText")(0).InnerText <> "" Then
                                Return ("Endrosement Text is not required")
                            End If
                            If dblOunceWeiight >= 3.53 Then
                                Return ("weight should be lessthan 3.53 ozs")

                            End If
                        End If

                        If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Flats" Then

                            If length = 15 AndAlso height = 0.79 AndAlso width = 12.01 Then
                            Else
                                Return ("package dimensions should be  15X12.01X0.79")
                            End If

                            If MyXml.GetElementsByTagName("upsEndrosementText")(0).InnerText <> "" Then
                                Return ("Endrosement Text is not required")
                            End If
                            If dblOunceWeiight > 17.65 Then
                                Return ("weight should be lessthan 17.65 ozs")
                            End If
                        End If
                        If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Packets" Then
                            If length < 15 OrElse height < 0.79 OrElse width < 12.01 Then
                                Return ("package dimensions should be greater than 15X12.01X0.79")
                            End If

                            If MyXml.GetElementsByTagName("upsEndrosementText")(0).InnerText <> "" Then
                                Return ("Endrosement Text is not required")
                            End If
                            If dblOunceWeiight < 17.65 OrElse PackageWeight > 4 Then
                                Return ("weight should not be lessthan 17.65ozs and not greater than 4 lbs")
                            End If
                        End If
                        If MyXml.GetElementsByTagName("PackageType")(0).InnerText = "Parcels" Then

                            If MyXml.GetElementsByTagName("upsEndrosementText")(0).InnerText <> "" Then
                                Return ("Endrosement Text is not required")
                            End If
                            If PackageWeight < 1 OrElse PackageWeight > 70 Then
                                Return ("weight should  be inbetween 1 to 70 lbs")
                            End If
                            If PackageLength > 130 Then
                                Return "Package length should not be greater than 130 inches."
                            End If



                        End If
                    Else
                        Return ("Invalid Service for the selected origin and destination.")

                    End If

                End If
            Catch ex As Exception



            End Try
        End If


        Return ""
    End Function
    Public Function removespecialcharForPhone(ByVal strvalue As String) As String
        Dim sshiptophone As String
        sshiptophone = strvalue
        sshiptophone = sshiptophone.Replace("-", "")
        sshiptophone = sshiptophone.Replace("+", "")
        sshiptophone = sshiptophone.Replace(" ", "")
        sshiptophone = sshiptophone.Replace("[", "")
        sshiptophone = sshiptophone.Replace("]", "")
        sshiptophone = sshiptophone.Replace("(", "")
        sshiptophone = sshiptophone.Replace(")", "")
        sshiptophone = sshiptophone.Replace("ext", "")
        sshiptophone = sshiptophone.Replace(" ", "")
        sshiptophone = sshiptophone.Replace(".", "")
        sshiptophone = sshiptophone.Replace("*", "")
        Return sshiptophone
    End Function
    Function NodeValue2(ByVal sNode As String, ByVal i As Integer) As String
        Try
            Return MyXml.SelectNodes("ECSShipRequest/SpecialServices/SplServicesLargePack/LargePackItems")(i).SelectSingleNode(sNode).InnerText
        Catch ex As Exception
            Return ""
        End Try
    End Function
    Function NodeValue1(ByVal sNode As String, ByVal i As Integer) As String
        Try
            Return MyXml.SelectNodes("ECSShipRequest/SpecialServices/packagelevelservices/packservices")(i).SelectSingleNode(sNode).InnerText
        Catch ex As Exception
            If sNode = "Insuredordeclaredvalue" OrElse sNode = "ShipperPaidValue" Then
                Return "0.0"
            Else
                Return ""
            End If

        End Try
    End Function
    Function NodeValue3(ByVal sNode As String, ByVal i As Integer) As String
        Try
            Return MyXml.SelectNodes("ECSShipRequest/SpecialServices/DangerousGoodsDetail/HazMatCertificateData")(i).SelectSingleNode(sNode).InnerText
        Catch ex As Exception
            If sNode = "Insuredordeclaredvalue" OrElse sNode = "ShipperPaidValue" Then
                Return "0.0"
            Else
                Return ""
            End If

        End Try
    End Function
    Function NodeValue(ByVal sNode As String, ByVal index As Integer) As String
        Try

            Return MyXml.GetElementsByTagName(sNode)(index).InnerText
        Catch ex As Exception
            If sNode = "ShipperPaidDeclaredValue" OrElse sNode = "UPSInsuredValue" Then
                Return "0.0"
            Else
                Return ""
            End If
        End Try
    End Function

    Public Function getRegion(country As String) As String

        Select Case country
            Case "AT"
                Return "EA"
            Case "BE"
                Return "EA"
            Case "BG"
                Return "EA"
            Case "CH"
                Return "EA"
            Case "CZ"
                Return "EA"
            Case "DE"
                Return "EA"
            Case "DK"
                Return "EA"
            Case "EE"
                Return "EA"
            Case "ES"
                Return "EA"
            Case "FI"
                Return "EA"
            Case "FR"
                Return "EA"
            Case "GB"
                Return "EA"
            Case "GR"
                Return "EA"
            Case "HU"
                Return "EA"
            Case "IE"
                Return "EA"
            Case "IS"
                Return "EA"
            Case "IT"
                Return "EA"
            Case "LT"
                Return "EA"
            Case "LU"
                Return "EA"
            Case "LV"
                Return "EA"
            Case "NL"
                Return "EA"
                'Case "NO"
                '    Return "EA"
            Case "PL"
                Return "EA"
            Case "PT"
                Return "EA"
            Case "RO"
                Return "EA"
            Case "SE"
                Return "EA"
            Case "SI"
                Return "EA"
            Case "SK"
                Return "EA"
        End Select

        Return ""

    End Function
End Class